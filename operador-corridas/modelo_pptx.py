# -*- coding: utf-8 -*-
"""
modelo_pptx.py - transforma a arte do telão entregue em PowerPoint (.pptx) em modelo do painel.

O designer manda um slide 16:9 com as imagens e uma caixa de texto com as linhas
que mudam a cada atleta ("ATLETA:", "TEMPO:" ...). Este módulo:

  1. lê as linhas de texto do slide (posição, fonte, cor, tamanho);
  2. descobre sozinho qual linha é o NOME, qual é o TEMPO e qual é a COLOCAÇÃO;
  3. gera a imagem de fundo SEM esses textos, para o painel escrever por cima.

Uso normal:  importar("arte.pptx", "pasta/do/modelo")

Só usa a biblioteca padrão. Quando o PowerPoint está instalado ele é usado (via
PowerShell + COM) porque só ele sabe a posição real de cada linha e sabe desenhar
o slide; sem ele o arquivo é lido direto do XML, com posições estimadas.

Formatos devolvidos (posições e tamanhos são frações do slide, de 0 a 1):

  LINHA  {"indice", "forma" (id da forma no PowerPoint), "nome_forma", "texto",
          "x", "w" (área de texto da caixa), "y", "h" (faixa vertical desta linha),
          "fonte", "tamanho" (altura da fonte / altura do slide), "negrito", "italico",
          "cor" "#rrggbb", "alinhar" "esquerda"|"centro"|"direita", "rotacao" (graus),
          "campo" "nome"|"tempo"|"colocacao"|None,
          e dois extras: "quebra" (False = caixa sem quebra automática de linha) e
          "cor_incerta" (True = a cor não pôde ser confirmada sem o PowerPoint)}

  CAMPO  {"ativo", "x", "y", "w", "h", "prefixo", "sufixo", "fonte", "peso" 400|700,
          "italico", "cor", "alinhar", "vertical" "meio", "tamanho", "maiusculas",
          "linhas" 1, "exemplo"}   - é o que o painel guarda e desenha.

Na detecção automática: ordinal só é colocação quando vem sozinho ou seguido de "lugar",
"colocado", "geral"... ("6ª CORRIDA" e "3ª NIGHT RUN" são nome de evento); hora de programação
("LARGADA 07:00") não é tempo; rótulo solto só vale quando a linha é só o rótulo ("PARABÉNS,
ATLETA!" é texto fixo); texto inteiro fora do slide (anotação do designer) nunca vira campo.

Regras de segurança com o PowerPoint do operador (ver _SCRIPT_PS):
  - o arquivo é sempre aberto a partir de uma CÓPIA particular, só leitura e sem janela;
  - só a cópia é fechada, e nunca é salva;
  - o PowerPoint só é encerrado se foi este módulo que o abriu e não há mais nada aberto;
  - depois do tempo máximo só são finalizados processos que este módulo iniciou;
  - se o PowerPoint do operador está parado numa janela (Salvar como, aviso), a importação
    desiste em TEMPO_OCUPADO segundos e segue pelo XML, sem mexer nele.
"""

import colorsys
import json
import math
import os
import posixpath
import queue
import re
import shutil
import struct
import subprocess
import tempfile
import threading
import time
import unicodedata
import xml.etree.ElementTree as ET
import zipfile

__all__ = ["importar", "analisar", "detectar_campos", "renderizar_fundo"]

# Pasta para arquivos temporários (None = a pasta temporária do sistema).
PASTA_TEMP = None
# Tempo máximo (segundos) de uma conversa com o PowerPoint antes de desistir.
TEMPO_MAXIMO = 90
# Tempo máximo esperando outra importação terminar (só uma usa o PowerPoint por vez).
TEMPO_FILA = 150
# Um PowerPoint que JÁ estava aberto responde em um ou dois segundos. Se passar disto sem resposta,
# ele está parado numa janela (Salvar como, aviso...) e não adianta esperar o tempo máximo inteiro.
TEMPO_OCUPADO = 20

CAMPOS = ("nome", "tempo", "colocacao")
_NOME_DO_CAMPO = {"nome": "nome do atleta", "tempo": "tempo", "colocacao": "colocação"}

_MSG_EXPORTAR = (
    "Abra o arquivo no PowerPoint, apague os textos que mudam a cada atleta (nome, tempo), "
    "vá em Arquivo > Exportar > Alterar Tipo de Arquivo > PNG, salve o slide e envie essa "
    "imagem no lugar do PowerPoint."
)
_MSG_PROTEGIDO = (
    "O arquivo está protegido contra alterações (tem senha de gravação), por isso não consigo tirar do fundo os "
    "textos que mudam a cada atleta. Peça ao designer o arquivo sem essa senha (no PowerPoint: Arquivo > Salvar "
    "como > Ferramentas > Opções Gerais, apagar a senha de gravação) e envie de novo."
)
_MSG_SEM_CAMPOS = (
    "Não encontrei no slide os textos de nome, tempo ou colocação. "
    "Você pode posicionar os campos manualmente no painel."
)


class _Erro(Exception):
    """Erro com mensagem pronta para mostrar ao operador."""


# ---------------------------------------------------------------------------
# Leitura direta do XML (.pptx é um zip de XMLs)
# ---------------------------------------------------------------------------

_NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
_NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_A = "{%s}" % _NS_A
_P = "{%s}" % _NS_P
_R = "{%s}" % _NS_R
_MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"

# Arquivos salvos como "Strict Open XML" usam outros endereços de namespace.
_ESTRITO = (
    (b"http://purl.oclc.org/ooxml/drawingml/main", _NS_A.encode()),
    (b"http://purl.oclc.org/ooxml/presentationml/main", _NS_P.encode()),
    (b"http://purl.oclc.org/ooxml/officeDocument/relationships", _NS_R.encode()),
)

_EMU_POR_PONTO = 12700.0

# Tipo de conteúdo da apresentação -> extensão que o PowerPoint espera.
_EXTENSOES = (
    ("presentationml.presentation.main", ".pptx"),
    ("presentation.macroEnabled.main", ".pptm"),
    ("presentationml.slideshow.main", ".ppsx"),
    ("slideshow.macroEnabled.main", ".ppsm"),
    ("presentationml.template.main", ".potx"),
    ("template.macroEnabled.main", ".potm"),
)

_CORES_PRONTAS = {
    "black": "000000", "white": "ffffff", "red": "ff0000", "green": "008000", "blue": "0000ff",
    "yellow": "ffff00", "gray": "808080", "grey": "808080", "orange": "ffa500", "navy": "000080",
}


def _local(tag):
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def _inteiro(valor, padrao=0):
    try:
        return int(valor)
    except (TypeError, ValueError):
        return padrao


def _para_linear(c):
    """Componente de cor sRGB (0..1) -> luz linear."""
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def _de_linear(c):
    c = min(1.0, max(0.0, c))
    return c * 12.92 if c <= 0.0031308 else 1.055 * (c ** (1 / 2.4)) - 0.055


def _conferir_arquivo(caminho):
    """Confere se o arquivo parece um .pptx. Devolve o caminho em texto ou levanta _Erro."""
    try:
        caminho = os.fspath(caminho)
    except TypeError:
        raise _Erro("Nenhum arquivo de PowerPoint foi informado.")
    if isinstance(caminho, bytes):
        caminho = os.fsdecode(caminho)
    if not caminho.strip():
        raise _Erro("Nenhum arquivo de PowerPoint foi informado.")
    nome = os.path.basename(caminho)
    if os.path.isdir(caminho):
        raise _Erro('"%s" é uma pasta, não um arquivo de PowerPoint. Escolha o arquivo .pptx.' % nome)
    if not os.path.isfile(caminho):
        raise _Erro('Não encontrei o arquivo "%s". Envie o PowerPoint de novo.' % nome)
    try:
        tamanho = os.path.getsize(caminho)
        with open(caminho, "rb") as f:
            inicio = f.read(8)
            resto = f.read(64 * 1024 * 1024) if inicio.startswith(b"\xd0\xcf\x11\xe0") else b""
    except OSError as e:
        raise _Erro('Não consegui ler o arquivo "%s" (%s). Feche o arquivo em outros programas e tente de novo.'
                    % (nome, e.strerror or e))
    if tamanho == 0:
        raise _Erro('O arquivo "%s" está vazio (0 bytes). O envio deve ter falhado: envie o PowerPoint de novo.' % nome)
    if inicio.startswith(b"\xd0\xcf\x11\xe0"):
        # Formato antigo do Office: ou é um .ppt, ou é um .pptx com senha (que vem embrulhado assim).
        if "EncryptedPackage".encode("utf-16-le") in resto:
            raise _Erro('O arquivo "%s" está protegido por senha. Abra no PowerPoint, vá em Arquivo > Informações > '
                        "Proteger Apresentação > Criptografar com Senha, apague a senha, salve e envie de novo." % nome)
        if "PowerPoint Document".encode("utf-16-le") in resto:
            raise _Erro('O arquivo "%s" está no formato antigo do PowerPoint (.ppt). Abra no PowerPoint, use '
                        "Arquivo > Salvar como > Apresentação do PowerPoint (.pptx) e envie o novo arquivo." % nome)
        raise _Erro('O arquivo "%s" não é uma apresentação .pptx (parece outro tipo de arquivo do Office). '
                    "Envie o arquivo .pptx da arte." % nome)
    if inicio.startswith(b"\x89PNG") or inicio.startswith(b"\xff\xd8"):
        raise _Erro('O arquivo "%s" é uma imagem, não um PowerPoint. Envie-o como imagem de fundo.' % nome)
    if inicio.startswith(b"%PDF"):
        raise _Erro('O arquivo "%s" é um PDF, não um PowerPoint. Peça ao designer o arquivo .pptx ou uma imagem PNG.' % nome)
    if not zipfile.is_zipfile(caminho):
        raise _Erro('O arquivo "%s" não é um PowerPoint .pptx válido (pode estar corrompido ou ser outro tipo de '
                    "arquivo renomeado). Peça o arquivo de novo ao designer." % nome)
    return caminho


class _Deck:
    """Um .pptx aberto para leitura direta do XML."""

    def __init__(self, caminho):
        self.caminho = _conferir_arquivo(caminho)
        self.nome = os.path.basename(self.caminho)
        self._cache = {}
        try:
            self.zip = zipfile.ZipFile(self.caminho)
            self.nomes = set(self.zip.namelist())
        except Exception:
            raise _Erro(self._msg_danificado())
        try:
            self._abrir()
        except _Erro:
            self.fechar()
            raise
        except Exception:
            self.fechar()
            raise _Erro(self._msg_danificado())

    def _msg_danificado(self):
        return ('O arquivo "%s" está danificado e não pôde ser lido. Peça o PowerPoint de novo ao designer.' % self.nome)

    def fechar(self):
        try:
            self.zip.close()
        except Exception:
            pass

    def _abrir(self):
        self.principal = None
        for _tipo, alvo in self.rels("").values():
            if _tipo.endswith("/officeDocument") and alvo in self.nomes:
                self.principal = alvo
        if self.principal is None and "ppt/presentation.xml" in self.nomes:
            self.principal = "ppt/presentation.xml"
        if self.principal is None or not self.principal.startswith("ppt/"):
            if "word/document.xml" in self.nomes:
                raise _Erro('O arquivo "%s" é um documento do Word, não um PowerPoint. Envie o arquivo .pptx da arte.' % self.nome)
            if "xl/workbook.xml" in self.nomes:
                raise _Erro('O arquivo "%s" é uma planilha do Excel, não um PowerPoint. Envie o arquivo .pptx da arte.' % self.nome)
            raise _Erro('O arquivo "%s" é um arquivo compactado, mas não é uma apresentação do PowerPoint. '
                        "Envie o arquivo .pptx da arte." % self.nome)
        raiz = self.xml(self.principal)
        tam = raiz.find(_P + "sldSz")
        self.largura = float(_inteiro(tam.get("cx") if tam is not None else None, 9144000)) or 9144000.0
        self.altura = float(_inteiro(tam.get("cy") if tam is not None else None, 6858000)) or 6858000.0
        rels = self.rels(self.principal)
        self.slides = []
        lista = raiz.find(_P + "sldIdLst")
        for item in (lista if lista is not None else []):
            alvo = rels.get(item.get(_R + "id"), ("", None))[1]
            if alvo and alvo in self.nomes:
                self.slides.append(alvo)
        self.estilo_padrao = raiz.find(_P + "defaultTextStyle")
        # senha de gravação: o PowerPoint abre, mas não deixa mexer em nada (nem ocultar uma caixa)
        self.protegido = raiz.find(_P + "modifyVerifier") is not None

    def extensao(self):
        """Extensão certa para a cópia que o PowerPoint vai abrir (ele confere o tipo do conteúdo)."""
        try:
            tipos = self.zip.read("[Content_Types].xml").decode("utf-8", "replace")
            for trecho, ext in _EXTENSOES:
                if trecho in tipos:
                    return ext
        except Exception:
            pass
        return ".pptx"

    def bytes(self, nome):
        return self.zip.read(nome)

    def xml(self, nome):
        if nome not in self._cache:
            dados = self.zip.read(nome)
            # .pptx de verdade nunca traz DTD; recusar evita XML malicioso que explode a memória.
            if b"<!DOCTYPE" in dados or b"<!ENTITY" in dados:
                raise _Erro(self._msg_danificado())
            if b"purl.oclc.org" in dados:
                for de, para in _ESTRITO:
                    dados = dados.replace(de, para)
            self._cache[nome] = ET.fromstring(dados)
        return self._cache[nome]

    def rels(self, parte):
        """Relações de uma parte: {id: (tipo, caminho dentro do zip)}."""
        pasta, arq = posixpath.split(parte)
        nome = posixpath.join(pasta, "_rels", arq + ".rels") if parte else "_rels/.rels"
        saida = {}
        if nome not in self.nomes:
            return saida
        for rel in self.xml(nome):
            alvo = rel.get("Target") or ""
            if rel.get("TargetMode") == "External" or not alvo:
                saida[rel.get("Id")] = (rel.get("Type") or "", None)
                continue
            alvo = alvo[1:] if alvo.startswith("/") else posixpath.normpath(posixpath.join(pasta, alvo))
            saida[rel.get("Id")] = (rel.get("Type") or "", alvo)
        return saida

    def _rel_do_tipo(self, parte, final):
        for tipo, alvo in self.rels(parte).values():
            if tipo.endswith(final) and alvo in self.nomes:
                return alvo
        return None

    # -- contexto do slide: layout, mestre e tema (de onde vêm fontes e cores herdadas) --

    def contexto(self, parte_slide):
        ctx = {"slide": parte_slide, "layout": None, "mestre": None, "cores": {}, "fontes": {}, "mapa": {}}
        try:
            layout = self._rel_do_tipo(parte_slide, "/slideLayout")
            mestre = self._rel_do_tipo(layout, "/slideMaster") if layout else None
            tema = self._rel_do_tipo(mestre, "/theme") if mestre else None
            tema = tema or self._rel_do_tipo(self.principal, "/theme")
            ctx["layout"] = self.xml(layout) if layout else None
            ctx["mestre"] = self.xml(mestre) if mestre else None
            if ctx["mestre"] is not None:
                mapa = ctx["mestre"].find(_P + "clrMap")
                if mapa is not None:
                    ctx["mapa"] = dict(mapa.attrib)
            troca = self.xml(parte_slide).find(_P + "clrMapOvr/" + _A + "overrideClrMapping")
            if troca is not None:
                ctx["mapa"] = dict(troca.attrib)
            if tema:
                raiz = self.xml(tema)
                esquema = raiz.find(_A + "themeElements/" + _A + "clrScheme")
                for cor in (esquema if esquema is not None else []):
                    for filho in cor:
                        valor = filho.get("lastClr") if _local(filho.tag) == "sysClr" else filho.get("val")
                        if valor and re.fullmatch(r"[0-9a-fA-F]{6}", valor):
                            ctx["cores"][_local(cor.tag)] = valor.lower()
                fontes = raiz.find(_A + "themeElements/" + _A + "fontScheme")
                for sigla, tag in (("mj", "majorFont"), ("mn", "minorFont")):
                    latina = fontes.find(_A + tag + "/" + _A + "latin") if fontes is not None else None
                    if latina is not None and latina.get("typeface"):
                        ctx["fontes"][sigla] = latina.get("typeface")
        except _Erro:
            raise
        except Exception:
            pass  # sem tema legível: fontes e cores herdadas ficam desconhecidas
        return ctx

    # -- cores --

    def _cor(self, el, ctx):
        """Converte um elemento de cor (srgbClr, schemeClr...) em 'rrggbb' ou None."""
        tag = _local(el.tag)
        valor = None
        if tag == "srgbClr":
            valor = el.get("val")
        elif tag == "sysClr":
            valor = el.get("lastClr") or {"windowText": "000000", "window": "ffffff"}.get(el.get("val"))
        elif tag == "schemeClr":
            nome = el.get("val") or ""
            valor = ctx["cores"].get(ctx["mapa"].get(nome, nome))
        elif tag == "prstClr":
            valor = _CORES_PRONTAS.get((el.get("val") or "").lower())
        if not valor or not re.fullmatch(r"[0-9a-fA-F]{6}", valor):
            return None
        r, g, b = (int(valor[i:i + 2], 16) / 255.0 for i in (0, 2, 4))
        for mod in el:
            try:
                v = int(mod.get("val")) / 100000.0
            except (TypeError, ValueError):
                continue
            nome = _local(mod.tag)
            if nome in ("lumMod", "lumOff"):
                h, l, s = colorsys.rgb_to_hls(r, g, b)
                l = min(1.0, max(0.0, l * v if nome == "lumMod" else l + v))
                r, g, b = colorsys.hls_to_rgb(h, l, s)
            elif nome in ("tint", "shade"):
                # o PowerPoint clareia/escurece na luz "linear", não nos números da cor
                # (preto com tint 75% dá #898989, e não #404040)
                r, g, b = (_de_linear(_para_linear(c) * v + ((1 - v) if nome == "tint" else 0.0)) for c in (r, g, b))
        return "%02x%02x%02x" % tuple(int(round(min(1.0, max(0.0, c)) * 255)) for c in (r, g, b))

    def _cor_do_texto(self, rpr, ctx):
        """Cor escrita num a:rPr. Devolve (cor ou None, achou_definicao)."""
        if rpr is None:
            return None, False
        solido = rpr.find(_A + "solidFill")
        if solido is not None and len(solido):
            return self._cor(solido[0], ctx), True
        for outro in ("gradFill", "pattFill", "blipFill", "noFill"):
            if rpr.find(_A + outro) is not None:
                return None, True   # degradê/textura: sem o PowerPoint não dá para saber a cor
        return None, False

    # -- espaços reservados (título, corpo...) herdam posição e estilo do layout e do mestre --

    @staticmethod
    def _ph_de(forma):
        return forma.find(_P + "nvSpPr/" + _P + "nvPr/" + _P + "ph")

    def _achar_ph(self, raiz, ph, por_indice):
        if raiz is None or ph is None:
            return None
        iguais = {"ctrTitle": "title", "subTitle": "body", "obj": "body"}
        tipo = ph.get("type", "obj")
        tipo = iguais.get(tipo, tipo)
        achado = None
        for forma in raiz.iter(_P + "sp"):
            outro = self._ph_de(forma)
            if outro is None:
                continue
            if por_indice and ph.get("idx") is not None and outro.get("idx") == ph.get("idx"):
                return forma
            tipo_outro = outro.get("type", "obj")
            if achado is None and iguais.get(tipo_outro, tipo_outro) == tipo:
                achado = forma
        return achado

    def _herdados(self, forma, ctx):
        """Formas do layout e do mestre das quais esta forma herda (lista, da mais próxima à mais distante)."""
        ph = self._ph_de(forma) if _local(forma.tag) == "sp" else None
        if ph is None:
            return []
        do_layout = self._achar_ph(ctx["layout"], ph, True)
        ph_mestre = self._ph_de(do_layout) if do_layout is not None else ph
        do_mestre = self._achar_ph(ctx["mestre"], ph_mestre, False)
        return [f for f in (do_layout, do_mestre) if f is not None]

    # -- percorre as formas do slide (entrando nos grupos) --

    def formas(self, parte_slide, ctx):
        raiz = self.xml(parte_slide)
        arvore = raiz.find(_P + "cSld/" + _P + "spTree")
        saida = []
        if arvore is not None:
            self._andar(arvore, (0.0, 0.0, 1.0, 1.0), [], False, [], ctx, saida)
        return saida

    def _andar(self, el, transf, cadeia, oculto, grupos, ctx, saida):
        """cadeia = giro e espelhamento de cada grupo em volta (de fora para dentro):
        (centro x, centro y, graus, espelhado na horizontal, espelhado na vertical)."""
        ox, oy, sx, sy = transf
        for filho in el:
            tag = _local(filho.tag)
            if filho.tag == _MC + "AlternateContent":
                # conteúdo alternativo: usa a primeira opção (a que o PowerPoint atual entende)
                opcao = filho.find(_MC + "Choice")
                opcao = opcao if opcao is not None else filho.find(_MC + "Fallback")
                if opcao is not None:
                    self._andar(opcao, transf, cadeia, oculto, grupos, ctx, saida)
                continue
            if tag not in ("sp", "pic", "cxnSp", "graphicFrame", "grpSp"):
                continue
            dados = filho.find(".//" + _P + "cNvPr")
            ident = _inteiro(dados.get("id") if dados is not None else None, 0)
            nome = (dados.get("name") if dados is not None else "") or ""
            some = oculto or (dados is not None and dados.get("hidden") in ("1", "true"))
            if tag == "grpSp":
                xf = filho.find(_P + "grpSpPr/" + _A + "xfrm")
            elif tag == "graphicFrame":
                xf = filho.find(_P + "xfrm")
            else:
                xf = filho.find(_P + "spPr/" + _A + "xfrm")
            if xf is None and tag == "sp":
                for pai in self._herdados(filho, ctx):
                    xf = pai.find(_P + "spPr/" + _A + "xfrm")
                    if xf is not None:
                        break
            caixa = None
            giro_forma = 0.0
            esp_h = esp_v = False
            if xf is not None:
                pos, ext = xf.find(_A + "off"), xf.find(_A + "ext")
                if pos is not None and ext is not None:
                    caixa = (ox + _inteiro(pos.get("x")) * sx, oy + _inteiro(pos.get("y")) * sy,
                             _inteiro(ext.get("cx")) * sx, _inteiro(ext.get("cy")) * sy)
                giro_forma = _inteiro(xf.get("rot")) / 60000.0
                esp_h = xf.get("flipH") in ("1", "true")
                esp_v = xf.get("flipV") in ("1", "true")
            if tag == "grpSp":
                nova, nova_cadeia = transf, cadeia
                if xf is not None and caixa is not None:
                    fpos, fext = xf.find(_A + "chOff"), xf.find(_A + "chExt")
                    if fpos is not None and fext is not None:
                        # os filhos do grupo usam coordenadas próprias: escala e desloca para o slide
                        ex = caixa[2] / _inteiro(fext.get("cx")) if _inteiro(fext.get("cx")) else 1.0
                        ey = caixa[3] / _inteiro(fext.get("cy")) if _inteiro(fext.get("cy")) else 1.0
                        nova = (caixa[0] - _inteiro(fpos.get("x")) * ex, caixa[1] - _inteiro(fpos.get("y")) * ey, ex, ey)
                    if giro_forma or esp_h or esp_v:
                        nova_cadeia = cadeia + [(caixa[0] + caixa[2] / 2.0, caixa[1] + caixa[3] / 2.0, giro_forma, esp_h, esp_v)]
                self._andar(filho, nova, nova_cadeia, some, grupos + [ident], ctx, saida)
                continue
            # grupo girado ou espelhado leva os filhos junto: o centro da forma gira/espelha em volta
            # do centro de cada grupo, do mais de dentro para o mais de fora
            invertido = esp_v          # espelhar na vertical deixa o texto de cabeça para baixo
            virado = esp_h or esp_v
            if cadeia and caixa is not None:
                cx, cy = caixa[0] + caixa[2] / 2.0, caixa[1] + caixa[3] / 2.0
                for gx, gy, graus, g_h, g_v in reversed(cadeia):
                    if g_h:
                        cx = 2.0 * gx - cx
                    if g_v:
                        cy = 2.0 * gy - cy
                        invertido = not invertido
                    if g_h != g_v:
                        giro_forma = -giro_forma
                    if graus:
                        ang = math.radians(graus)
                        dx, dy = cx - gx, cy - gy
                        cx = gx + dx * math.cos(ang) - dy * math.sin(ang)
                        cy = gy + dx * math.sin(ang) + dy * math.cos(ang)
                        giro_forma += graus
                    virado = virado or g_h or g_v
                caixa = (cx - caixa[2] / 2.0, cy - caixa[3] / 2.0, caixa[2], caixa[3])
            saida.append({"id": ident, "nome": nome, "tipo": tag, "el": filho, "caixa": caixa,
                          "rot": giro_forma % 360.0, "virado": virado, "invertido": invertido,
                          "oculto": some, "grupos": list(grupos)})

    # -- texto de uma forma --

    def linhas_da_forma(self, forma, ctx):
        """Linhas de texto de uma forma, com posição estimada. Lista de LINHA (sem índice)."""
        el = forma["el"]
        corpo = el.find(_P + "txBody")
        if forma["tipo"] != "sp" or corpo is None or forma["caixa"] is None:
            return []
        herdados = self._herdados(el, ctx)
        ph = self._ph_de(el)

        # cadeia de estilos de texto, do mais forte ao mais fraco
        estilos = [corpo.find(_A + "lstStyle")]
        for pai in herdados:
            estilos.append(pai.find(_P + "txBody/" + _A + "lstStyle"))
        fracos = []
        if ph is not None:
            tipo = ph.get("type", "obj")
            chave = "titleStyle" if tipo in ("title", "ctrTitle") else (
                "otherStyle" if tipo in ("dt", "ftr", "sldNum") else "bodyStyle")
            if ctx["mestre"] is not None:
                estilos.append(ctx["mestre"].find(_P + "txStyles/" + _P + chave))
        else:
            fracos.append(self.estilo_padrao)
        ref_fonte = el.find(_P + "style/" + _A + "fontRef")

        corpos = [corpo.find(_A + "bodyPr")] + [pai.find(_P + "txBody/" + _A + "bodyPr") for pai in herdados]
        corpos = [c for c in corpos if c is not None]

        def do_corpo(atributo, padrao):
            for c in corpos:
                if c.get(atributo) is not None:
                    return c.get(atributo)
            return padrao

        escala = 1.0
        for c in corpos:
            ajuste = c.find(_A + "normAutofit")
            if ajuste is not None:
                escala = _inteiro(ajuste.get("fontScale"), 100000) / 100000.0
            if len(c):
                break   # o primeiro bodyPr que define o ajuste de texto manda
        quebra = do_corpo("wrap", "square") != "none"
        ancora = do_corpo("anchor", "t")
        vertical = do_corpo("vert", "horz")
        x0, y0, larg, alt = forma["caixa"]
        esq, dir_ = _inteiro(do_corpo("lIns", 91440), 91440), _inteiro(do_corpo("rIns", 91440), 91440)
        topo, base = _inteiro(do_corpo("tIns", 45720), 45720), _inteiro(do_corpo("bIns", 45720), 45720)
        ix, iw = x0 + esq, larg - esq - dir_
        iy, ih = y0 + topo, alt - topo - base
        if iw <= 0:
            ix, iw = x0, larg
        if ih <= 0:
            iy, ih = y0, alt
        rot = forma["rot"]
        if forma.get("invertido"):
            rot = (rot + 180.0) % 360.0
        de_ponta_cabeca = abs(rot - 180.0) < 1.0
        if vertical in ("vert", "eaVert", "wordArtVert", "mongolianVert"):
            rot = (rot + 90.0) % 360.0
        elif vertical == "vert270":
            rot = (rot + 270.0) % 360.0

        brutas = []   # uma por linha visual, inclusive as vazias (elas ocupam altura)
        for par in corpo.findall(_A + "p"):
            ppr = par.find(_A + "pPr")
            nivel = min(8, max(0, _inteiro(ppr.get("lvl") if ppr is not None else None, 0)))
            niveis = [e.find(_A + "lvl%dpPr" % (nivel + 1)) for e in estilos if e is not None]
            niveis_fracos = [e.find(_A + "lvl%dpPr" % (nivel + 1)) for e in fracos if e is not None]
            niveis = [n for n in niveis if n is not None]
            niveis_fracos = [n for n in niveis_fracos if n is not None]
            fim_par = par.find(_A + "endParaRPr")
            trechos = [[]]
            for item in par:
                tag = _local(item.tag)
                if tag == "br":
                    trechos.append([])
                elif tag in ("r", "fld"):
                    texto = "".join(t.text or "" for t in item.findall(_A + "t"))
                    # "_x000B_" é como a quebra de linha (tabulação vertical) fica gravada no XML
                    partes = re.split(r"_x000[Bb]_|[\v\n]", texto)
                    for k, parte in enumerate(partes):
                        if k:
                            trechos.append([])
                        if parte:
                            trechos[-1].append((parte, item.find(_A + "rPr")))
            for trecho in trechos:
                texto = "".join(t for t, _ in trecho)
                principal = None
                maior = -1
                for t, rpr in trecho:
                    if len(t.strip()) > maior:
                        maior, principal = len(t.strip()), rpr
                if not trecho:
                    principal = fim_par
                fortes = [principal] + [n.find(_A + "defRPr") for n in niveis]
                fracas = [n.find(_A + "defRPr") for n in niveis_fracos]
                todas = [r for r in fortes + fracas if r is not None]

                def atributo(nome, padrao=None):
                    for r in todas:
                        if r.get(nome) is not None:
                            return r.get(nome)
                    return padrao

                tamanho = _inteiro(atributo("sz"), 1800) / 100.0 * escala
                fonte = ""
                for r in [r for r in fortes if r is not None] + [ref_fonte] + [r for r in fracas if r is not None]:
                    if r is None:
                        continue
                    if r is ref_fonte:
                        nome_fonte = {"major": "+mj-lt", "minor": "+mn-lt"}.get(r.get("idx"), "")
                    else:
                        latina = r.find(_A + "latin")
                        nome_fonte = latina.get("typeface") if latina is not None else ""
                    if nome_fonte:
                        if nome_fonte.startswith("+"):
                            nome_fonte = ctx["fontes"].get(nome_fonte[1:3], "")
                        fonte = nome_fonte
                        break
                cor, incerta = None, True
                for r in [r for r in fortes if r is not None] + [ref_fonte] + [r for r in fracas if r is not None]:
                    if r is None:
                        continue
                    if r is ref_fonte:
                        achada, definida = (self._cor(r[0], ctx), True) if len(r) else (None, False)
                    else:
                        achada, definida = self._cor_do_texto(r, ctx)
                    if definida:
                        cor, incerta = achada, achada is None
                        break
                alinhamento = None
                for p in [ppr] + niveis + niveis_fracos:
                    if p is not None and p.get("algn"):
                        alinhamento = p.get("algn")
                        break
                # altura da linha: espaçamento exato do parágrafo, se houver
                passo, fator = None, 1.0
                for p in [ppr] + niveis + niveis_fracos:
                    esp = p.find(_A + "lnSpc") if p is not None else None
                    if esp is not None:
                        pts, pct = esp.find(_A + "spcPts"), esp.find(_A + "spcPct")
                        if pts is not None:
                            passo = _inteiro(pts.get("val"), 0) / 100.0 or None
                        elif pct is not None:
                            fator = _inteiro(pct.get("val"), 100000) / 100000.0
                        break
                brutas.append({
                    "texto": texto, "tamanho_pt": tamanho, "passo": passo, "fator": fator,
                    "fonte": fonte, "negrito": atributo("b") in ("1", "true"), "italico": atributo("i") in ("1", "true"),
                    "cor": "#" + (cor or "000000"), "cor_incerta": bool(incerta),
                    "alinhar": {"ctr": "centro", "r": "direita"}.get(alinhamento, "esquerda"),
                })
        if not any(b["texto"].strip() for b in brutas):
            return []

        # Estimativa da posição vertical de cada linha (sem o PowerPoint não há medida real).
        ih_pt = ih / _EMU_POR_PONTO
        iw_pt = iw / _EMU_POR_PONTO
        naturais, empilhadas = [], []
        for b in brutas:
            voltas = 1
            if quebra and iw_pt > 0:
                # texto comprido demais para a largura: conta as voltas (largura média ~ metade do tamanho)
                voltas = min(6, max(1, int(math.ceil(len(b["texto"].strip()) * b["tamanho_pt"] * 0.5 / iw_pt))))
            naturais.append((b["passo"] or b["tamanho_pt"] * 1.2 * b["fator"]) * voltas)
            empilhadas.append((b["passo"] or b["tamanho_pt"] * 1.25 * b["fator"]) * voltas)
        if sum(naturais) >= 0.7 * ih_pt:
            # as linhas enchem a caixa: reparte a altura interna entre elas
            alturas = [ih_pt * n / sum(naturais) for n in naturais]
            inicio = 0.0
        else:
            alturas = empilhadas
            sobra = ih_pt - sum(alturas)
            inicio = {"ctr": sobra / 2.0, "b": sobra}.get(ancora, 0.0)
        linhas = []
        y_pt = iy / _EMU_POR_PONTO + inicio
        altura_slide_pt = self.altura / _EMU_POR_PONTO
        for b, h_pt in zip(brutas, alturas):
            if b["texto"].strip():
                y_linha = y_pt
                if de_ponta_cabeca:
                    # caixa de cabeça para baixo: a primeira linha aparece embaixo
                    y_linha = (2.0 * y0 + alt) / _EMU_POR_PONTO - y_pt - h_pt
                linhas.append({
                    "forma": forma["id"], "nome_forma": forma["nome"], "texto": b["texto"].strip(),
                    "x": ix / self.largura, "y": y_linha / altura_slide_pt,
                    "w": iw / self.largura, "h": h_pt / altura_slide_pt,
                    "fonte": b["fonte"], "tamanho": b["tamanho_pt"] / altura_slide_pt,
                    "negrito": b["negrito"], "italico": b["italico"], "cor": b["cor"],
                    "alinhar": b["alinhar"], "rotacao": rot, "campo": None,
                    "quebra": quebra, "cor_incerta": b["cor_incerta"],
                })
            y_pt += h_pt
        return linhas

    # -- formas que aparecem no slide (para saber se o fundo é uma imagem só) --

    def _imagem_da_forma(self, forma, parte_slide):
        """Se a forma é uma imagem (ou tem preenchimento de imagem), devolve os dados dela."""
        el = forma["el"]
        if forma["tipo"] == "pic":
            preench = el.find(_P + "blipFill")
        elif forma["tipo"] == "sp":
            preench = el.find(_P + "spPr/" + _A + "blipFill")
        else:
            preench = None
        blip = preench.find(_A + "blip") if preench is not None else None
        if blip is None:
            return None
        alvo = self.rels(parte_slide).get(blip.get(_R + "embed"), ("", None))[1]
        info = {"parte": alvo if alvo in self.nomes else None, "simples": True}
        # efeitos na imagem (transparência, recolorir...) só o PowerPoint sabe aplicar
        if any(_local(c.tag) != "extLst" for c in blip):
            info["simples"] = False
        recortes = []
        fonte = preench.find(_A + "srcRect")
        estica = preench.find(_A + "stretch")
        cheio = estica.find(_A + "fillRect") if estica is not None else None
        for parte in (fonte, cheio):
            if parte is not None:
                recortes += [abs(_inteiro(parte.get(k))) / 100000.0 for k in ("l", "t", "r", "b")]
        if estica is None or preench.find(_A + "tile") is not None:
            info["simples"] = False
        info["recorte"] = max(recortes) if recortes else 0.0
        geom = el.find(_P + "spPr/" + _A + "prstGeom")
        livre = el.find(_P + "spPr/" + _A + "custGeom")
        if geom is not None and geom.get("prst") != "rect":
            info["simples"] = False
        if livre is not None and not _desenho_retangular(livre):
            info["simples"] = False
        if forma["virado"] or abs(forma["rot"]) > 0.01:
            info["simples"] = False
        return info

    def _sem_desenho(self, forma, sem_o_texto=False):
        """True se a forma não desenha nada (caixa vazia, sem preenchimento e sem contorno).
        sem_o_texto=True responde como ficaria a forma se o texto dela fosse apagado."""
        el = forma["el"]
        if forma["tipo"] != "sp":
            return False
        tem_texto = any((t.text or "").strip() for t in el.iter(_A + "t"))
        if tem_texto and not sem_o_texto:
            return False
        pr = el.find(_P + "spPr")
        if self._ph_de(el) is not None and not tem_texto and (pr is None or len(pr) == 0):
            return True   # espaço reservado vazio não aparece na exportação
        # forma com estilo do tema (retângulo desenhado no PowerPoint) ganha fundo e contorno do tema,
        # a não ser que a própria forma desligue os dois ("sem preenchimento" e "sem contorno")
        estilo = el.find(_P + "style") is not None
        if pr is None:
            return not estilo
        if any(pr.find(_A + t) is not None for t in ("solidFill", "gradFill", "blipFill", "pattFill", "grpFill")):
            return False
        linha = pr.find(_A + "ln")
        sem_contorno = linha is not None and linha.find(_A + "noFill") is not None
        if linha is not None and not sem_contorno and len(linha):
            return False
        if estilo:
            return pr.find(_A + "noFill") is not None and sem_contorno
        return True

    def ler_slide(self, numero):
        """Lê um slide. Devolve {"linhas": [...], "formas": [...], "ignoradas": [...]}."""
        parte = self.slides[numero - 1]
        ctx = self.contexto(parte)
        formas = self.formas(parte, ctx)
        linhas, ignoradas = [], []
        for forma in formas:
            forma["imagem"] = self._imagem_da_forma(forma, parte)
            forma["sem_desenho"] = self._sem_desenho(forma)
            forma["so_texto"] = self._sem_desenho(forma, sem_o_texto=True)
            if forma["oculto"]:
                continue
            if forma["tipo"] == "graphicFrame":
                # tabela traz o texto aqui mesmo; gráfico e SmartArt guardam o texto em outra parte do arquivo
                dados = forma["el"].find(_A + "graphic/" + _A + "graphicData")
                tipo = (dados.get("uri") or "") if dados is not None else ""
                if tipo.endswith(("/chart", "/diagram")) or any((t.text or "").strip() for t in forma["el"].iter(_A + "t")):
                    ignoradas.append(forma["nome"])
                continue
            try:
                linhas += self.linhas_da_forma(forma, ctx)
            except _Erro:
                raise
            except Exception:
                ignoradas.append(forma["nome"])
        return {"linhas": linhas, "formas": formas, "ignoradas": ignoradas, "parte": parte}

    def imagem_unica(self, lido, ocultar):
        """Fundo sem PowerPoint: só dá quando o slide (fora as formas ocultas) é UMA imagem
        que ocupa o slide inteiro. Devolve (bytes, extensão) ou levanta _Erro com o motivo."""
        ocultar = set(ocultar)
        visiveis = []
        for f in lido["formas"]:
            if f["oculto"] or ocultar.intersection(f["grupos"]) or f["sem_desenho"]:
                continue
            if f["id"] in ocultar and (f["so_texto"] or f["tipo"] != "sp"):
                continue   # caixa só de texto some inteira; se também for arte, ela continua no slide
            if f["caixa"] is not None:
                x, y, w, h = f["caixa"]
                if x >= self.largura or y >= self.altura or x + w <= 0 or y + h <= 0:
                    continue   # totalmente fora do slide
            visiveis.append(f)
        if not visiveis:
            raise _Erro("o slide não tem uma imagem de fundo")
        if len(visiveis) > 1:
            raise _Erro("o slide é montado com %d elementos, e só o PowerPoint sabe juntá-los" % len(visiveis))
        f = visiveis[0]
        img = f["imagem"]
        if img is None or not img["parte"] or f["caixa"] is None:
            raise _Erro("o slide não é uma imagem única")
        if any((t.text or "").strip() for t in f["el"].iter(_A + "t")):
            raise _Erro("a imagem do slide tem texto por cima")
        x, y, w, h = f["caixa"]
        visto_w = max(0.0, min(x + w, self.largura) - max(x, 0.0))
        visto_h = max(0.0, min(y + h, self.altura) - max(y, 0.0))
        if visto_w * visto_h < 0.95 * self.largura * self.altura:
            raise _Erro("a imagem não cobre o slide inteiro")
        folga = 0.025
        passa = (x < -folga * self.largura or y < -folga * self.altura or
                 x + w > (1 + folga) * self.largura or y + h > (1 + folga) * self.altura)
        if passa or not img["simples"] or img["recorte"] > folga:
            # copiar o arquivo da imagem daria um fundo diferente do que aparece no slide
            raise _Erro("a imagem está recortada, esticada ou com efeitos dentro do slide")
        dados = self.bytes(img["parte"])
        medida = _medir_imagem(dados)
        if medida is None:
            raise _Erro("a imagem do slide não é PNG nem JPG")
        ext, pw, ph = medida
        if ph <= 0 or abs((pw / float(ph)) / (self.largura / self.altura) - 1.0) > 0.03:
            raise _Erro("a imagem tem proporção diferente da do slide")
        return dados, ext


def _desenho_retangular(geom):
    """True se a forma livre (custGeom) é só um retângulo do tamanho da própria caixa."""
    caminhos = geom.findall(_A + "pathLst/" + _A + "path")
    if len(caminhos) != 1:
        return False
    caminho = caminhos[0]
    w, h = _inteiro(caminho.get("w"), -1), _inteiro(caminho.get("h"), -1)
    cantos = set()
    for comando in caminho:
        tag = _local(comando.tag)
        if tag == "close":
            continue
        if tag not in ("moveTo", "lnTo"):
            return False
        for pt in comando.findall(_A + "pt"):
            px, py = _inteiro(pt.get("x"), -1), _inteiro(pt.get("y"), -1)
            if px not in (0, w) or py not in (0, h):
                return False
            cantos.add((px, py))
    return len(cantos) == 4


def _medir_imagem(dados):
    """Tipo e tamanho em pixels de um PNG ou JPG: ('png'|'jpg', largura, altura) ou None."""
    try:
        if dados[:8] == b"\x89PNG\r\n\x1a\n" and dados[12:16] == b"IHDR":
            w, h = struct.unpack(">II", dados[16:24])
            return "png", w, h
        if dados[:2] == b"\xff\xd8":
            i = 2
            while i + 9 < len(dados):
                if dados[i] != 0xFF:
                    i += 1
                    continue
                marca = dados[i + 1]
                if marca == 0xFF:
                    i += 1
                    continue
                if marca in (0xD8, 0x01) or 0xD0 <= marca <= 0xD7:
                    i += 2
                    continue
                tam = struct.unpack(">H", dados[i + 2:i + 4])[0]
                if 0xC0 <= marca <= 0xCF and marca not in (0xC4, 0xC8, 0xCC):
                    h, w = struct.unpack(">HH", dados[i + 5:i + 9])
                    return "jpg", w, h
                i += 2 + tam
    except Exception:
        pass
    return None


# ---------------------------------------------------------------------------
# PowerPoint via PowerShell + COM
# ---------------------------------------------------------------------------

# Parâmetros chegam por variáveis de ambiente (MPX_*); as respostas saem em JSON, uma por linha.
# Só aspas simples no script: ele viaja inteiro na linha de comando.
_SCRIPT_PS = r'''
$ErrorActionPreference = 'Stop'
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch {}

function Emitir($obj) {
    $j = ConvertTo-Json -InputObject $obj -Depth 6 -Compress
    # tudo que nao for ASCII vira \uXXXX: assim a codificacao do console nao estraga os acentos
    $j = [regex]::Replace($j, '[^\x20-\x7e]', { param($m) '\u{0:x4}' -f [int][char]$m.Value })
    [Console]::Out.WriteLine($j)
    [Console]::Out.Flush()
}

function LerFormas($formas, $linhas, $vistas, $ignoradas) {
    foreach ($s in $formas) {
        $nome = ''
        try {
            $id = [int]$s.Id
            $nome = [string]$s.Name
            if ($vistas.ContainsKey($id)) { continue }
            $vistas[$id] = 1
            if ([int]$s.Visible -eq 0) { continue }
            if ([int]$s.Type -eq 6) { LerFormas $s.GroupItems $linhas $vistas $ignoradas; continue }
            if ([int]$s.HasTextFrame -eq 0) {
                # tabela, grafico e SmartArt tem texto, mas nao sao lidos
                $outro = $false
                try { if ([int]$s.HasTable -ne 0) { $outro = $true } } catch {}
                try { if ([int]$s.HasSmartArt -ne 0) { $outro = $true } } catch {}
                try { if ([int]$s.HasChart -ne 0) { $outro = $true } } catch {}
                if ($outro) { [void]$ignoradas.Add($nome) }
                continue
            }
            $tf = $s.TextFrame
            if ([int]$tf.HasText -eq 0) { continue }
            $tr = $tf.TextRange
            $texto = [string]$tr.Text
            $ori = 1
            try { $ori = [int]$tf.Orientation } catch {}
            # paragrafo termina em \r e quebra de linha (Shift+Enter) em \v: cada pedaco e uma linha
            foreach ($m in [regex]::Matches($texto, '[^\r\n\x0b]+')) {
                if ($m.Value.Trim().Length -eq 0) { continue }
                $r = $tr.Characters($m.Index + 1, $m.Length)
                $f = $r.Font
                $n = 1
                try { $n = [int]$r.Runs().Count } catch {}
                if ($n -gt 1) {
                    # formatacao misturada na linha: vale o trecho mais comprido
                    $maior = -1
                    for ($k = 1; $k -le $n; $k++) {
                        $ru = $r.Runs($k, 1)
                        $tam = ([string]$ru.Text).Trim().Length
                        if ($tam -gt $maior) { $maior = $tam; $f = $ru.Font }
                    }
                }
                $cor = -1
                try { $cor = [int]$f.Color.RGB } catch {}
                $bl = -1.0; $bt = -1.0; $bw = -1.0; $bh = -1.0
                try { $bl = [double]$r.BoundLeft; $bt = [double]$r.BoundTop; $bw = [double]$r.BoundWidth; $bh = [double]$r.BoundHeight } catch {}
                $linha = @{
                    forma = $id; nome_forma = $nome; texto = [string]$m.Value
                    fx = [double]$s.Left; fy = [double]$s.Top; fw = [double]$s.Width; fh = [double]$s.Height
                    ml = [double]$tf.MarginLeft; mr = [double]$tf.MarginRight; mt = [double]$tf.MarginTop; mb = [double]$tf.MarginBottom
                    bl = $bl; bt = $bt; bw = $bw; bh = $bh
                    quebra = [int]$tf.WordWrap; rot = [double]$s.Rotation; ori = $ori
                    fonte = [string]$f.Name; tam = [double]$f.Size; neg = [int]$f.Bold; ita = [int]$f.Italic; cor = $cor
                    alin = [int]$r.ParagraphFormat.Alignment
                }
                [void]$linhas.Add($linha)
            }
        } catch {
            [void]$ignoradas.Add($nome)
        }
    }
}

function OcultarFormas($formas, $ids, $achadas) {
    foreach ($s in $formas) {
        $id = [int]$s.Id
        if ($ids -contains $id) {
            $achadas[$id] = 1
            # forma que tambem e arte (tem preenchimento ou contorno, ex.: uma placa colorida com o
            # texto dentro): a forma fica e so o texto sai. Caixa que e so texto some inteira.
            $arte = $false
            try { if ([int]$s.HasTextFrame -ne 0 -and ([int]$s.Fill.Visible -ne 0 -or [int]$s.Line.Visible -ne 0)) { $arte = $true } } catch {}
            if ($arte) {
                try {
                    $s.TextFrame.AutoSize = 0   # sem isto a forma encolheria ao perder o texto
                    $s.TextFrame.TextRange.Text = ''
                } catch { $s.Visible = 0 }
            } else {
                $s.Visible = 0
            }
        }
        elseif ([int]$s.Type -eq 6) { OcultarFormas $s.GroupItems $ids $achadas }
    }
}

# PowerPoint que ja estava aberto antes de comecarmos pertence ao operador: nunca sera encerrado
$antes = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue | ForEach-Object { [int]$_.Id })
Emitir @{ tipo = 'inicio'; pids_antes = $antes }
$fim = @{ tipo = 'fim'; ok = $false; etapa = 'abrir-powerpoint'; erro = ''; exportou = $false; ocultas = @(); saiu = $false; duvida = $false; slides = 0; pids_antes = $antes }
$app = $null; $pres = $null; $alertas = $null
try {
    $app = New-Object -ComObject PowerPoint.Application
    # processos que nasceram enquanto o PowerPoint subia: sao os nossos (os unicos que podem ser finalizados)
    $novos = @(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue | ForEach-Object { [int]$_.Id } | Where-Object { $antes -notcontains $_ })
    Emitir @{ tipo = 'conectado'; pids_novos = $novos }
    try { $alertas = [int]$app.DisplayAlerts; $app.DisplayAlerts = 1 } catch {}
    # macros do arquivo nunca rodam (3 = desabilitar tudo); volta ao valor anterior logo apos abrir
    $seg = $null
    try { $seg = [int]$app.AutomationSecurity; $app.AutomationSecurity = 3 } catch {}
    $fim.etapa = 'abrir-arquivo'
    try {
        # somente leitura (-1), sem virar "sem titulo" (0), sem janela (0)
        $pres = $app.Presentations.Open($env:MPX_ARQUIVO, -1, 0, 0)
    } finally {
        if ($seg -ne $null) { try { $app.AutomationSecurity = $seg } catch {} }
    }
    # confere que o que abriu e mesmo a nossa copia (pasta de nome unico); se nao for, nao encosta
    if (([string]$pres.FullName).IndexOf($env:MPX_MARCA, [StringComparison]::OrdinalIgnoreCase) -lt 0) {
        $pres = $null
        throw 'apresentacao-errada'
    }
    $fim.etapa = 'ler-slide'
    $total = [int]$pres.Slides.Count
    $fim.slides = $total
    $num = [int]$env:MPX_SLIDE
    if ($num -lt 1 -or $num -gt $total) { throw 'slide-inexistente' }
    $sl = $pres.Slides.Item($num)
    $W = [double]$pres.PageSetup.SlideWidth
    $H = [double]$pres.PageSetup.SlideHeight
    $ocultar = @()
    if ($env:MPX_OCULTAR) {
        $ocultar = @($env:MPX_OCULTAR -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^\d+$' } | ForEach-Object { [int]$_ })
    }
    $exportar = [bool]$env:MPX_SAIDA
    if ($env:MPX_ANALISAR -eq '1') {
        $linhas = New-Object System.Collections.ArrayList
        $ignoradas = New-Object System.Collections.ArrayList
        LerFormas $sl.Shapes $linhas @{} $ignoradas
        Emitir @{ tipo = 'analise'; largura = $W; altura = $H; slides = $total; linhas = $linhas; ignoradas = $ignoradas }
        if ($env:MPX_ESPERAR -eq '1') {
            # o Python decide quais formas somem do fundo e responde em uma linha
            $resp = [Console]::In.ReadLine()
            if ($resp -ne $null -and $resp.StartsWith('OCULTAR')) {
                $ocultar = @($resp.Substring(7) -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^\d+$' } | ForEach-Object { [int]$_ })
            } else {
                $exportar = $false
            }
        }
    }
    if ($exportar) {
        $fim.etapa = 'exportar'
        $achadas = @{}
        # a mudanca e so na memoria: a apresentacao e fechada sem salvar
        if ($ocultar.Count -gt 0) {
            # arquivo "marcado como final" recusa mudancas: desmarca, tambem so na memoria
            try { if ([int]$pres.Final -ne 0) { $pres.Final = 0 } } catch {}
            OcultarFormas $sl.Shapes $ocultar $achadas
        }
        $fim.ocultas = @($achadas.Keys | ForEach-Object { [int]$_ })
        $larg = [int]$env:MPX_LARGURA
        $alt = [int][math]::Round($larg * $H / $W)
        $sl.Export($env:MPX_SAIDA, 'PNG', $larg, $alt)
        $fim.exportou = $true
    }
    $fim.ok = $true
    $fim.etapa = 'fim'
} catch {
    $fim.erro = [string]$_.Exception.Message
} finally {
    # fecha SOMENTE a apresentacao que este script abriu, sem salvar
    if ($pres -ne $null) {
        try { $pres.Saved = -1 } catch {}
        try { $pres.Close() } catch {}
    }
    if ($app -ne $null) {
        if ($alertas -ne $null) { try { $app.DisplayAlerts = $alertas } catch {} }
        if ($antes.Count -eq 0) {
            # so encerra o PowerPoint se fomos nos que o abrimos, se nao ha mais nada aberto
            # e se ele continua invisivel (se o operador abriu algo nesse meio tempo, fica)
            $outras = -1; $visivel = -1
            try { $outras = [int]$app.Presentations.Count; $visivel = [int]$app.Visible } catch { $fim.duvida = $true }
            if ($outras -eq 0 -and $visivel -eq 0) {
                try { $app.Quit(); $fim.saiu = $true } catch { $fim.duvida = $true }
            }
        }
    } elseif ($antes.Count -eq 0) {
        # o PowerPoint pode ter subido sem conseguir responder: o Python confere se sobrou algum
        $fim.duvida = $true
    }
    Emitir $fim
}
'''

# Finaliza processos do PowerPoint da lista MPX_PIDS, mas só os que não têm janela
# (um PowerPoint com janela está sendo usado por alguém e não é tocado).
_SCRIPT_MATAR = r'''
foreach ($i in ($env:MPX_PIDS -split ',')) {
    if ($i -notmatch '^\d+$') { continue }
    $p = Get-Process -Id ([int]$i) -ErrorAction SilentlyContinue
    if ($p -ne $null -and $p.ProcessName -eq 'POWERPNT' -and $p.MainWindowHandle -eq 0) {
        Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
    }
}
'''

_SEM_JANELA = 0x08000000   # CREATE_NO_WINDOW: não pisca janela preta na tela do operador
_OBSERVAR = 2.5            # segundos olhando se um PowerPoint que estava subindo apareceu depois de uma falha
_PAUSA_NOVA_TENTATIVA = 1.5   # espera antes de chamar o PowerPoint pela segunda vez
_TRAVA = threading.Lock()  # uma conversa com o PowerPoint por vez


def _powershell():
    raiz = os.environ.get("SystemRoot") or r"C:\Windows"
    caminho = os.path.join(raiz, "System32", "WindowsPowerShell", "v1.0", "powershell.exe")
    return caminho if os.path.isfile(caminho) else "powershell.exe"


def _powerpoint_instalado():
    """True se o PowerPoint está registrado neste Windows."""
    if os.name != "nt":
        return False
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application\\CLSID"))
        return True
    except OSError:
        return False
    except Exception:
        return True   # na dúvida, tenta


def _pids_powerpoint():
    """Números dos processos POWERPNT.EXE em execução (lista), ou None se não deu para consultar."""
    try:
        raiz = os.environ.get("SystemRoot") or r"C:\Windows"
        programa = os.path.join(raiz, "System32", "tasklist.exe")
        comando = [programa if os.path.isfile(programa) else "tasklist",
                   "/FI", "IMAGENAME eq POWERPNT.EXE", "/FO", "CSV", "/NH"]
        saida = subprocess.run(comando, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                               timeout=20, creationflags=_SEM_JANELA).stdout.decode("ascii", "ignore")
    except Exception:
        return None
    return [int(p) for p in re.findall(r'"POWERPNT\.EXE","(\d+)"', saida, re.I)]


def _encerrar_iniciados(antes, espera, observar=0.0, nossos=None):
    """Garante que não sobra PowerPoint invisível iniciado por nós. 'antes' = processos que já
    existiam (esses nunca são tocados). 'nossos' = processos que nasceram quando chamamos o
    PowerPoint (None = não deu para saber: vale qualquer um que não existia antes).
    Espera até 'espera' segundos eles saírem sozinhos; 'observar' = tempo mínimo olhando, para
    pegar um PowerPoint que ainda estava subindo. Devolve os processos novos que continuaram vivos."""
    antes = set(antes or [])
    nossos = None if nossos is None else set(nossos)
    inicio = time.monotonic()
    novos = []
    while True:
        atuais = _pids_powerpoint()
        if atuais is None:
            return []
        novos = [p for p in atuais if p not in antes and (nossos is None or p in nossos)]
        passou = time.monotonic() - inicio
        if (not novos and passou >= observar) or passou >= espera:
            break
        time.sleep(0.25)
    if not novos:
        return []
    try:
        ambiente = dict(os.environ, MPX_PIDS=",".join(str(p) for p in novos))
        subprocess.run([_powershell(), "-NoProfile", "-NonInteractive", "-Command", _SCRIPT_MATAR],
                       stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                       timeout=30, env=ambiente, creationflags=_SEM_JANELA)
    except Exception:
        pass
    time.sleep(0.3)
    return [p for p in (_pids_powerpoint() or []) if p in novos]


def _ler_saida(fluxo, fila):
    """Roda em outra thread: lê as linhas JSON do PowerShell e põe na fila (None = acabou)."""
    try:
        for bruto in iter(fluxo.readline, b""):
            texto = bruto.decode("utf-8", "replace").strip()
            if texto.startswith("{"):
                try:
                    fila.put(json.loads(texto))
                except ValueError:
                    pass
    except Exception:
        pass
    fila.put(None)


def _travar_entre_processos():
    """Trava em arquivo para dois programas não conversarem com o PowerPoint ao mesmo tempo."""
    try:
        import msvcrt
        pasta = PASTA_TEMP or tempfile.gettempdir()
        os.makedirs(pasta, exist_ok=True)
        arq = open(os.path.join(pasta, "modelo_pptx.trava"), "a+b")
    except Exception:
        return None
    limite = time.monotonic() + TEMPO_FILA
    while True:
        try:
            arq.seek(0)
            msvcrt.locking(arq.fileno(), msvcrt.LK_NBLCK, 1)
            return arq
        except OSError:
            if time.monotonic() >= limite:
                arq.close()
                return False
            time.sleep(0.25)


def _destravar(arq):
    if not arq:
        return
    try:
        import msvcrt
        arq.seek(0)
        msvcrt.locking(arq.fileno(), msvcrt.LK_UNLCK, 1)
    except Exception:
        pass
    try:
        nome = arq.name
        arq.close()
        os.remove(nome)   # se outro programa estiver esperando a trava, o Windows recusa e tudo bem
    except Exception:
        pass


def _conversar_com_powerpoint(arquivo, slide, analisar_slide, saida_png, largura, ocultar=None, decidir=None):
    """Uma ida ao PowerPoint: abre a cópia, (opcional) lê as linhas, (opcional) exporta o fundo.

    decidir(dados_da_analise) -> lista de ids para ocultar: permite ler e exportar na mesma
    abertura do PowerPoint (a detecção dos campos acontece no meio, aqui no Python).
    Devolve {"analise", "exportou", "ocultas", "slides", "erro", "etapa", "tempo_esgotado", "sobrou"}.
    """
    r = {"analise": None, "exportou": False, "ocultas": [], "slides": 0, "erro": "", "etapa": "iniciar",
         "tempo_esgotado": False, "ocupado": False, "sobrou": []}
    if not _TRAVA.acquire(timeout=TEMPO_FILA):
        r["erro"] = "ocupado"
        return r
    trava_arquivo = None
    proc = None
    antes = None
    try:
        trava_arquivo = _travar_entre_processos()
        if trava_arquivo is False:
            r["erro"] = "ocupado"
            return r
        # retrato dos PowerPoints que já existiam, caso o script morra antes de mandar o dele
        antes = _pids_powerpoint()
        ambiente = dict(os.environ)
        ambiente.update({
            "MPX_MARCA": os.path.basename(os.path.dirname(arquivo)),
            "MPX_ARQUIVO": arquivo, "MPX_SLIDE": str(int(slide)), "MPX_ANALISAR": "1" if analisar_slide else "0",
            "MPX_SAIDA": saida_png or "", "MPX_LARGURA": str(int(largura)),
            "MPX_OCULTAR": ",".join(str(int(i)) for i in (ocultar or [])),
            "MPX_ESPERAR": "1" if decidir else "0",
        })
        try:
            proc = subprocess.Popen([_powershell(), "-NoProfile", "-NonInteractive", "-Command", _SCRIPT_PS],
                                    stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                                    env=ambiente, creationflags=_SEM_JANELA)
        except Exception as e:
            r["erro"] = "não consegui iniciar o PowerShell (%s)" % e
            return r
        fila = queue.Queue()
        threading.Thread(target=_ler_saida, args=(proc.stdout, fila), daemon=True).start()
        limite = time.monotonic() + TEMPO_MAXIMO

        def proxima(tipos, ate=None):
            """Espera a próxima resposta de um dos tipos; None se o script acabou ou o tempo esgotou."""
            while True:
                falta = (limite if ate is None else min(limite, ate)) - time.monotonic()
                if falta <= 0:
                    r["tempo_esgotado"] = True
                    return None
                try:
                    msg = fila.get(timeout=falta)
                except queue.Empty:
                    r["tempo_esgotado"] = True
                    return None
                if msg is None:
                    return None
                if isinstance(msg, dict) and msg.get("tipo") in tipos:
                    return msg

        fim = None
        nossos = None   # processos do PowerPoint que nasceram com esta conversa (None = não se sabe)
        msg = proxima(("inicio", "fim"))
        if msg and msg.get("tipo") == "inicio":
            antes = [int(p) for p in (msg.get("pids_antes") or [])]
            r["etapa"] = "abrir-powerpoint"
            esperados = ("analise", "fim") if analisar_slide else ("fim",)
            # PowerPoint já aberto atende na hora; se não atende, está parado numa janela de aviso
            curto = time.monotonic() + TEMPO_OCUPADO if antes else None
            msg = proxima(("conectado",) + esperados, curto)
            if msg is None and curto is not None and r["tempo_esgotado"] and time.monotonic() < limite:
                r["ocupado"] = True
            if msg and msg.get("tipo") == "conectado":
                nossos = [int(p) for p in (msg.get("pids_novos") or [])]
                r["etapa"] = "conversar"   # daqui em diante uma falha não é mais "o PowerPoint não abriu"
                msg = proxima(esperados)
            if msg and msg.get("tipo") == "analise":
                r["analise"] = msg
                if decidir:
                    resposta = "CANCELAR"
                    try:
                        ids = decidir(msg)
                        if ids is not None:
                            resposta = "OCULTAR " + ",".join(str(int(i)) for i in ids)
                    except Exception as e:
                        r["erro"] = "falha ao detectar os campos (%s)" % e
                    try:
                        proc.stdin.write((resposta + "\n").encode("ascii"))
                        proc.stdin.flush()
                    except Exception:
                        pass
                msg = proxima(("fim",))
        if msg and msg.get("tipo") == "fim":
            fim = msg
        if fim is not None:
            r["exportou"] = bool(fim.get("exportou"))
            r["ocultas"] = [int(i) for i in (fim.get("ocultas") or [])]
            r["slides"] = _inteiro(fim.get("slides"), 0)
            r["etapa"] = str(fim.get("etapa") or "")
            if not fim.get("ok"):
                r["erro"] = r["erro"] or str(fim.get("erro") or "erro desconhecido")
            try:
                proc.stdin.close()
            except Exception:
                pass
            try:
                proc.wait(timeout=20)
            except Exception:
                proc.kill()
            if fim.get("saiu") or fim.get("duvida"):
                # o PowerPoint que abrimos recebeu a ordem de sair: confere que saiu mesmo
                r["sobrou"] = _encerrar_iniciados(antes, 10, nossos=nossos)
        else:
            # o script travou ou morreu sem responder: derruba o que é nosso
            if not r["erro"]:
                r["erro"] = "o PowerPoint não respondeu a tempo" if r["tempo_esgotado"] else "o PowerPoint parou de responder"
            try:
                proc.kill()
                proc.wait(timeout=10)
            except Exception:
                pass
            if nossos is not None:
                # sabemos exatamente qual PowerPoint é o nosso: não há o que observar, só dar um instante para ele sair
                r["sobrou"] = _encerrar_iniciados(antes, 1.5, nossos=nossos)
            elif antes is not None:
                r["sobrou"] = _encerrar_iniciados(antes, 4, observar=1.0 if r["ocupado"] else _OBSERVAR)
        return r
    finally:
        if proc is not None:
            for fluxo in (proc.stdin, proc.stdout):
                try:
                    fluxo.close()
                except Exception:
                    pass
        _destravar(trava_arquivo)
        _TRAVA.release()


def _explicar_erro_powerpoint(r):
    """Frase curta, em português, sobre por que o PowerPoint não ajudou."""
    erro = r.get("erro") or ""
    if erro == "ocupado":
        return "outra importação ainda está usando o PowerPoint"
    if r.get("ocupado"):
        return ("o PowerPoint que já está aberto neste computador não respondeu; ele deve estar parado em uma "
                "janela aberta, como Salvar como ou um aviso")
    if r.get("tempo_esgotado"):
        return "o PowerPoint demorou demais para responder"
    etapa = r.get("etapa")
    if etapa == "abrir-powerpoint":
        return "não consegui abrir o PowerPoint deste computador (%s)" % erro
    if etapa == "abrir-arquivo":
        return "o PowerPoint não conseguiu abrir este arquivo (%s)" % erro
    if etapa == "exportar":
        return "o PowerPoint não conseguiu exportar a imagem do slide (%s)" % erro
    return "o PowerPoint falhou (%s)" % erro


# ---------------------------------------------------------------------------
# Montagem das LINHAs (formato único para os dois caminhos)
# ---------------------------------------------------------------------------

_CHAVES_LINHA = ("indice", "forma", "nome_forma", "texto", "x", "y", "w", "h", "fonte", "tamanho",
                 "negrito", "italico", "cor", "alinhar", "rotacao", "campo", "quebra", "cor_incerta")


def _finalizar_linhas(linhas):
    """Põe as linhas em ordem de leitura (de cima para baixo, esquerda para direita) e numera."""
    marcadas = sorted(enumerate(linhas), key=lambda p: (p[1]["y"] + p[1]["h"] / 2.0, p[0]))
    faixas = []
    for pos, linha in marcadas:
        meio = linha["y"] + linha["h"] / 2.0
        ultima = faixas[-1] if faixas else None
        # mesma faixa = quase a mesma altura, em caixas diferentes (ex.: rótulo e valor lado a lado)
        if (ultima is not None and linha["forma"] not in ultima["formas"]
                and abs(meio - ultima["meio"]) <= 0.5 * min(linha["h"], ultima["h"])):
            ultima["itens"].append((pos, linha))
            ultima["formas"].add(linha["forma"])
        else:
            faixas.append({"meio": meio, "h": linha["h"], "formas": {linha["forma"]}, "itens": [(pos, linha)]})
    saida = []
    for faixa in faixas:
        for _pos, linha in sorted(faixa["itens"], key=lambda p: (p[1]["x"], p[0])):
            limpa = {}
            for chave in _CHAVES_LINHA:
                valor = linha.get(chave)
                if chave in ("x", "y", "w", "h", "tamanho"):
                    valor = round(float(valor), 5)
                elif chave == "rotacao":
                    valor = round(float(valor or 0.0), 2)
                limpa[chave] = valor
            limpa["indice"] = len(saida)
            limpa["campo"] = None
            saida.append(limpa)
    return saida


def _linhas_do_powerpoint(dados, linhas_xml, invertidas=()):
    """Converte a resposta do PowerPoint (pontos) em LINHAs (frações do slide).
    linhas_xml serve só para completar o que o PowerPoint não soube dizer; invertidas = ids das
    formas com o texto de cabeça para baixo (espelhadas na vertical), que o PowerPoint informa com giro 0."""
    largura = float(dados.get("largura") or 0) or 960.0
    altura = float(dados.get("altura") or 0) or 540.0
    do_xml, conta = {}, {}
    for l in linhas_xml:
        ordem = conta.get(l["forma"], 0)
        conta[l["forma"]] = ordem + 1
        do_xml[(l["forma"], ordem)] = l
    conta = {}
    saida = []
    for b in dados.get("linhas") or []:
        forma = _inteiro(b.get("forma"), 0)
        ordem = conta.get(forma, 0)
        conta[forma] = ordem + 1
        texto = str(b.get("texto") or "").strip()
        ref = do_xml.get((forma, ordem))
        if ref is not None and ref["texto"] != texto:
            ref = None
        fx, fy, fw, fh = (float(b.get(k) or 0) for k in ("fx", "fy", "fw", "fh"))
        ml, mr, mt, mb = (float(b.get(k) or 0) for k in ("ml", "mr", "mt", "mb"))
        bl, bt, bw, bh = (float(b.get(k) or 0) for k in ("bl", "bt", "bw", "bh"))
        x, w = fx + ml, fw - ml - mr
        if w <= 0:
            x, w = (bl, bw) if bw > 0 else (fx, max(fw, 1.0))
        y, h = bt, bh
        if h <= 0:
            y, h = fy + mt, max(fh - mt - mb, 1.0)
        cor = _inteiro(b.get("cor"), -1)
        incerta = False
        if 0 <= cor <= 0xFFFFFF:
            # o COM entrega a cor como BGR (vermelho no byte mais baixo)
            cor_txt = "#%02x%02x%02x" % (cor & 255, (cor >> 8) & 255, (cor >> 16) & 255)
        elif ref is not None and not ref["cor_incerta"]:
            cor_txt = ref["cor"]
        else:
            cor_txt, incerta = "#000000", True
        tam = float(b.get("tam") or 0)
        if tam <= 0:
            tam = ref["tamanho"] * altura if ref is not None else 18.0
        negrito, italico = _inteiro(b.get("neg"), 0), _inteiro(b.get("ita"), 0)
        rot = float(b.get("rot") or 0) % 360.0
        if forma in invertidas:
            rot = (rot + 180.0) % 360.0
        ori = _inteiro(b.get("ori"), 1)
        if ori != 1:
            # texto na vertical dentro da caixa (2 = de baixo para cima)
            rot = (rot + (270.0 if ori == 2 else 90.0)) % 360.0
        saida.append({
            "forma": forma, "nome_forma": str(b.get("nome_forma") or ""), "texto": texto,
            "x": x / largura, "y": y / altura, "w": w / largura, "h": h / altura,
            "fonte": str(b.get("fonte") or "") or (ref["fonte"] if ref is not None else ""),
            "tamanho": tam / altura,
            "negrito": (negrito == -1) if negrito in (0, -1) else bool(ref and ref["negrito"]),
            "italico": (italico == -1) if italico in (0, -1) else bool(ref and ref["italico"]),
            "cor": cor_txt, "alinhar": {2: "centro", 3: "direita"}.get(_inteiro(b.get("alin"), 1), "esquerda"),
            "rotacao": rot, "campo": None, "quebra": _inteiro(b.get("quebra"), -1) != 0, "cor_incerta": incerta,
        })
    return saida


# ---------------------------------------------------------------------------
# Detecção dos campos (função pura: só olha os textos e as posições)
# ---------------------------------------------------------------------------

# em cada campo, da palavra mais exata para a menos exata (serve de desempate entre duas linhas)
_PALAVRAS = {
    "nome": ("nome", "atleta", "corredor", "corredora", "participante", "competidor", "competidora"),
    "tempo": ("tempo", "chegada", "time", "pace"),
    "colocacao": ("colocacao", "posicao", "lugar", "classificacao", "podio"),
}
_CAMPO_DA_PALAVRA = {p: c for c, ps in _PALAVRAS.items() for p in ps}
_RE_ROTULO = re.compile(r"(?<![a-z0-9])(%s)(?![a-z0-9])"
                        % "|".join(sorted(_CAMPO_DA_PALAVRA, key=len, reverse=True)))
# 00:25:13, 3:53, 00:25:13.4, 1h23, 1h23min45s, 3'53"
_RE_TEMPO = re.compile(r"(?<!\d)(?:\d{1,2}:\d{2}(?::\d{2})?(?:[.,]\d{1,3})?"
                       r"|\d{1,2} ?h ?\d{2}(?: ?m(?:in)?(?: ?\d{2} ?s)?)?"
                       r"|\d{1,2}['\u2019\u2032] ?\d{2}(?:\"|\u201d|\u2033|'')?)(?![\d:])")
# 1º, 2ª, 3°, 1.º, "1o lugar"
_RE_ORDINAL = re.compile(r"(?<![\d:.,])\d{1,3}\.? ?(?:[\u00ba\u00aa]|\u00b0(?! ?c(?![a-z]))|o(?= +lugar(?![a-z])))")
# Um ordinal só é colocação quando vem sozinho ("1º", "1º - GERAL") ou seguido de uma destas palavras.
# "6ª CORRIDA", "3ª NIGHT RUN", "CORRIDA 1º DE MAIO", "360° DE EMOÇÃO" são nome de evento: ficam no fundo.
_DEPOIS_DA_COLOCACAO = {"lugar", "colocado", "colocada", "colocacao", "posicao", "geral", "masculino", "feminino", "masc",
                        "fem", "categoria", "faixa", "na", "no", "da", "do", "pcd", "absoluto", "absoluta", "classificado",
                        "classificada", "podio", "place", "overall"}
# Hora marcada da programação ("LARGADA 07:00", "DOMINGO 28/12 ÀS 07:00") não é o tempo do atleta.
_NAO_E_TEMPO = {"largada", "horario", "inicio", "concentracao", "abertura", "encerramento", "retirada", "entrega",
                "premiacao", "data", "domingo", "sabado", "as"}
_RE_DATA = re.compile(r"(?<!\d)\d{1,2}/\d{1,2}(?:/\d{2,4})?(?!\d)")
# Palavras que podem acompanhar um rótulo solto sem mudar o sentido: "NOME DO ATLETA", "TEMPO LÍQUIDO", "SEU TEMPO AQUI".
# Com qualquer outra palavra ("PARABÉNS, ATLETA!", "LINHA DE CHEGADA") a linha é texto fixo da arte.
_ENFEITE_DE_ROTULO = {"do", "da", "de", "dos", "das", "e", "o", "a", "na", "no", "seu", "sua", "aqui", "completo",
                      "sobrenome", "liquido", "bruto", "final", "oficial", "total", "geral", "medio", "prova", "categoria"}
_RE_NUMERO = re.compile(r"(?<![\w.,:])\d{1,4}(?![\w:])")
# {nome}, {{tempo}}, [colocacao], <<atleta>>, «lugar», <posicao>
_RE_MARCADOR = re.compile(r"(\{\{|\{|\[\[|\[|<<|\u00ab|<)\s*([a-z0-9_ ]{1,40}?)\s*(\}\}|\}|\]\]|\]|>>|\u00bb|>)")
_RE_PALAVRA_DE_NOME = re.compile(r"^[^\W\d_]+(?:['\u2019.\-][^\W\d_]*)*$")

# força de cada tipo de pista (maior ganha)
_MARCADOR, _ROTULO_DOIS_PONTOS, _VALOR, _ROTULO_SOLTO, _MANUAL = 4, 3, 2, 1, 9


def _sem_acento(texto):
    """Minúsculas e sem acentos, com o MESMO comprimento do original (as posições batem)."""
    saida = []
    for c in texto:
        if c.isspace():
            saida.append(" ")
            continue
        base = "".join(ch for ch in unicodedata.normalize("NFD", c) if not unicodedata.combining(ch)).lower()
        saida.append(base[0] if base else " ")
    return "".join(saida)


def _pista(tipo, prefixo, exemplo, sufixo, rotulo=None):
    return {"tipo": tipo, "prefixo": prefixo, "exemplo": exemplo, "sufixo": sufixo,
            "rotulo": (prefixo + sufixo) if rotulo is None else rotulo}


def _mascarar_tempos(normal):
    """Troca os tempos por zeros, para o ':' de 00:25:13 não ser confundido com o de 'TEMPO:'."""
    return _RE_TEMPO.sub(lambda m: "0" * len(m.group(0)), normal)


def _achar_ordinal(normal, inicio=0):
    """Primeiro ordinal que é colocação: sozinho ou seguido de "lugar", "colocado", "geral"...
    (pula "6ª corrida", "3ª night run", "1º de maio")."""
    for m in _RE_ORDINAL.finditer(normal, inicio):
        seguinte = re.match(r"[^a-z0-9]*([a-z]+)", normal[m.end():])
        if seguinte is None or seguinte.group(1) in _DEPOIS_DA_COLOCACAO:
            return m
    return None


def _valor_do_campo(campo, normal, inicio):
    """Onde está o valor de exemplo do campo, a partir de 'inicio' (match ou None)."""
    if campo == "tempo":
        return _RE_TEMPO.search(normal, inicio)
    if campo == "colocacao":
        # depois de um rótulo ("POSIÇÃO: 3º M3034") qualquer ordinal ou número serve
        return _RE_ORDINAL.search(normal, inicio) or _RE_NUMERO.search(normal, inicio)
    return None


def _hora_marcada(normal):
    """True se a linha fala de programação do evento (largada, horário, data), sem rótulo de tempo."""
    if _RE_DATA.search(normal) or _NAO_E_TEMPO.intersection(re.findall(r"[a-z]+", normal)):
        return not any(_CAMPO_DA_PALAVRA[m.group(1)] == "tempo" for m in _RE_ROTULO.finditer(normal))
    return False


def _separar_rotulo(texto, normal, fim_rotulo, campo, tipo):
    """'ROTULO: valor resto' -> prefixo 'ROTULO: ', exemplo 'valor', sufixo ' resto'."""
    m = _valor_do_campo(campo, normal, fim_rotulo)
    if m is not None:
        return _pista(tipo, texto[:m.start()], texto[m.start():m.end()], texto[m.end():])
    resto = texto[fim_rotulo:]
    if resto.strip():
        inicio = fim_rotulo + len(resto) - len(resto.lstrip())
        return _pista(tipo, texto[:inicio], resto.strip(), "")
    # só o rótulo: o valor entra depois dele, com um espaço
    return _pista(tipo, texto[:fim_rotulo].rstrip() + " ", "", "")


def _pistas_da_linha(texto):
    """O que uma linha pode ser: {campo: pista}. Uma linha pode servir para mais de um campo."""
    t = (texto or "").strip()
    if not t:
        return {}
    n = _sem_acento(t)
    pistas = {}
    # 1) marcador explícito ganha de tudo: {nome}, [tempo], <<colocacao>>
    for m in _RE_MARCADOR.finditer(n):
        rot = _RE_ROTULO.search(m.group(2))
        if rot:
            pistas.setdefault(_CAMPO_DA_PALAVRA[rot.group(1)], _pista(_MARCADOR, t[:m.start()], "", t[m.end():]))
    if pistas:
        return pistas
    mascara = _mascarar_tempos(n)
    dois_pontos = mascara.find(":")
    # 2) rótulo com dois-pontos: "ATLETA:", "NOME: Ariane Liba", "PACE: 03:53 minutos"
    if dois_pontos >= 0:
        cabeca = n[:dois_pontos]
        palavras = [m.group(1) for m in _RE_ROTULO.finditer(cabeca)]
        rotulos = [_CAMPO_DA_PALAVRA[p] for p in palavras]
        tem_valor = _RE_TEMPO.search(cabeca) or _achar_ordinal(cabeca)
        if rotulos and not tem_valor and len(cabeca.split()) <= 5:
            campo = rotulos[0]
            # "TEMPO DO ATLETA: 00:25:13" tem rótulo de dois campos: o valor desempata
            if "tempo" in rotulos and _RE_TEMPO.search(n, dois_pontos + 1):
                campo = "tempo"
            elif "colocacao" in rotulos and _RE_ORDINAL.search(n, dois_pontos + 1):
                campo = "colocacao"
            pista = _separar_rotulo(t, n, dois_pontos + 1, campo, _ROTULO_DOIS_PONTOS)
            # "TIME: Corre Liber" é a equipe do atleta ("time" em português), não o tempo
            equipe = (campo == "tempo" and "tempo" not in palavras and "time" in palavras
                      and not _RE_TEMPO.search(n, dois_pontos + 1) and re.search(r"[a-z]{3}", n[dois_pontos + 1:])
                      and not re.fullmatch(r"[xhms0: ]+", n[dois_pontos + 1:]))
            if not equipe:
                pista["palavra"] = next((p for p in palavras if _CAMPO_DA_PALAVRA[p] == campo), "")
                pistas[campo] = pista
    # 3) valor sozinho: "00:25:13", "1º LUGAR"
    if "tempo" not in pistas and not _hora_marcada(n):
        m = _RE_TEMPO.search(n)
        if m:
            pistas["tempo"] = _pista(_VALOR, t[:m.start()], t[m.start():m.end()], t[m.end():])
    if "colocacao" not in pistas:
        m = _achar_ordinal(n)
        if m:
            pistas["colocacao"] = _pista(_VALOR, t[:m.start()], t[m.start():m.end()], t[m.end():])
    # 4) rótulo solto, sem dois-pontos: "ATLETA", "NOME DO ATLETA", "TEMPO" - a linha inteira é o lugar do valor.
    #    Só vale quando a linha é SÓ o rótulo: "PARABÉNS, ATLETA!" e "LINHA DE CHEGADA" são texto fixo.
    palavras = re.findall(r"[a-z0-9]+", n)
    if dois_pontos < 0 and 0 < len(palavras) <= 4 and all(p in _CAMPO_DA_PALAVRA or p in _ENFEITE_DE_ROTULO for p in palavras):
        m = _RE_ROTULO.search(n)
        if m and _CAMPO_DA_PALAVRA[m.group(1)] not in pistas:
            pistas[_CAMPO_DA_PALAVRA[m.group(1)]] = dict(_pista(_ROTULO_SOLTO, "", "", "", rotulo=t), palavra=m.group(1))
    return pistas


def _pista_manual(texto, campo):
    """Como dividir uma linha que o operador marcou à mão como sendo de um campo."""
    t = (texto or "").strip()
    n = _sem_acento(t)
    m = _RE_MARCADOR.search(n)
    if m and _RE_ROTULO.search(m.group(2)):
        return _pista(_MANUAL, t[:m.start()], "", t[m.end():])
    mascara = _mascarar_tempos(n)
    dois_pontos = mascara.find(":")
    if dois_pontos >= 0 and len(n[:dois_pontos].split()) <= 5:
        cabeca = n[:dois_pontos]
        if not (_RE_TEMPO.search(cabeca) or _achar_ordinal(cabeca)):
            return _separar_rotulo(t, n, dois_pontos + 1, campo, _MANUAL)
    m = _valor_do_campo(campo, n, 0) if campo == "tempo" else (_RE_ORDINAL.search(n) if campo == "colocacao" else None)
    if m is not None:
        return _pista(_MANUAL, t[:m.start()], t[m.start():m.end()], t[m.end():])
    rot = _RE_ROTULO.search(n)
    if rot and _CAMPO_DA_PALAVRA[rot.group(1)] == campo and len(t.split()) <= 4:
        return _pista(_MANUAL, "", "", "", rotulo=t)
    return _pista(_MANUAL, "", t, "", rotulo=t)   # o texto todo é o exemplo


def _parece_nome(texto):
    """Parece nome de gente: de 2 a 5 palavras só com letras."""
    palavras = (texto or "").split()
    return 2 <= len(palavras) <= 5 and all(_RE_PALAVRA_DE_NOME.match(p) for p in palavras)


def _num(linha, chave, padrao=0.0):
    try:
        return float(linha.get(chave))
    except (TypeError, ValueError):
        return padrao


def _fora_do_slide(linha):
    """True se a linha está inteira fora da área do slide (linha sem posição conhecida não conta)."""
    x, y, w, h = (_num(linha, k) for k in ("x", "y", "w", "h"))
    return x >= 1.0 or y >= 1.0 or (w > 0 and x + w <= 0.0) or (h > 0 and y + h <= 0.0)


def _distancia(rotulo, outra):
    """Se 'outra' está logo abaixo ou logo à direita de 'rotulo', devolve a distância; senão None."""
    rx, ry, rw, rh = (_num(rotulo, k) for k in ("x", "y", "w", "h"))
    ox, oy, ow, oh = (_num(outra, k) for k in ("x", "y", "w", "h"))
    maior = max(rh, oh, 0.001)
    # abaixo: começa depois do meio do rótulo, perto dele, e as caixas se cruzam na horizontal
    if oy >= ry + 0.5 * rh and oy - (ry + rh) <= 1.5 * maior and ox < rx + rw and rx < ox + ow:
        return max(0.0, oy - (ry + rh))
    # à direita: mesma altura, caixa mais à direita
    if abs((oy + oh / 2.0) - (ry + rh / 2.0)) <= 0.6 * maior and ox + ow / 2.0 > rx + rw / 2.0:
        vao = ox - (rx + rw)
        if vao <= 0.35:
            return max(0.0, vao) + 0.001
    return None


def _ajustar_horizontal(x, w, alinhar, expandir):
    """Área horizontal do campo. A âncora do alinhamento (borda esquerda, centro ou borda direita)
    fica onde estava; 'expandir' abre a caixa até a margem do slide."""
    margem = 0.02
    esq, dir_ = x, x + w
    if alinhar == "centro":
        centro = x + w / 2.0
        if expandir and margem < centro < 1 - margem:
            meia = max(w / 2.0, min(centro - margem, 1 - margem - centro))
            esq, dir_ = centro - meia, centro + meia
        if 0.0 < centro < 1.0 and (esq < 0.0 or dir_ > 1.0):
            meia = min(centro, 1.0 - centro)
            esq, dir_ = centro - meia, centro + meia
    elif alinhar == "direita":
        if expandir and dir_ > margem:
            esq = min(esq, margem)
    else:
        if expandir and esq < 1 - margem:
            dir_ = max(dir_, 1 - margem)
    esq2, dir2 = max(0.0, esq), min(1.0, dir_)
    if dir2 - esq2 < 0.005:
        return x, w   # caixa fora do slide: deixa como veio
    return esq2, dir2 - esq2


def _um_espaco(texto):
    """Tabulação e espaço "duro" do PowerPoint viram espaço comum (o painel desenha uma linha só)."""
    return re.sub(r"\s", " ", texto or "")


def _sem_minusculas(texto):
    return not any(c.islower() for c in texto if c.isalpha() and c not in "\u00ba\u00aa")


def _montar_campo(linha, pista):
    """Monta o CAMPO (formato guardado e desenhado pelo painel) a partir da linha e da pista."""
    alinhar = linha.get("alinhar") if linha.get("alinhar") in ("esquerda", "centro", "direita") else "esquerda"
    # caixa sem quebra automática (ou sem largura) só abraça o texto de exemplo: o nome de verdade
    # pode ser bem maior, então a área do campo abre até a margem do slide
    estreita = linha.get("quebra") is False or _num(linha, "w") < 0.02
    x, w = _ajustar_horizontal(_num(linha, "x"), _num(linha, "w"), alinhar, estreita)
    y, h = _num(linha, "y"), _num(linha, "h")
    if h < 0.005:
        # sem altura conhecida: uma linha de texto em volta do mesmo meio
        meio, h = y + h / 2.0, max(0.02, _num(linha, "tamanho") * 1.2)
        y = meio - h / 2.0
    topo, base = max(0.0, y), min(1.0, y + h)
    if base - topo >= 0.005:
        y, h = topo, base - topo
    exemplo = _um_espaco(pista["exemplo"]).strip()
    # maiúsculas: decide pelo exemplo; sem letras no exemplo, pelo rótulo
    referencia = exemplo if any(c.isalpha() and c not in "\u00ba\u00aa" for c in exemplo) else (pista["rotulo"] or exemplo)
    return {
        "ativo": True,
        "x": round(x, 5), "y": round(y, 5), "w": round(w, 5), "h": round(h, 5),
        "prefixo": _um_espaco(pista["prefixo"]), "sufixo": _um_espaco(pista["sufixo"]),
        "fonte": str(linha.get("fonte") or ""),
        "peso": 700 if linha.get("negrito") else 400,
        "italico": bool(linha.get("italico")),
        "cor": str(linha.get("cor") or "#000000"),
        "alinhar": alinhar, "vertical": "meio",
        "tamanho": round(_num(linha, "tamanho"), 5),
        "maiusculas": _sem_minusculas(referencia),
        "linhas": 1,
        "exemplo": exemplo,
    }


def _resumir(texto, limite=60):
    texto = " ".join(str(texto).split())
    return texto if len(texto) <= limite else texto[:limite - 1] + "…"


def detectar_campos(linhas, atribuicoes=None):
    """Descobre qual linha é o nome, o tempo e a colocação.

    linhas: lista de LINHA (de analisar/importar). atribuicoes: correção manual vinda da tela,
    {indice_da_linha: "nome"|"tempo"|"colocacao"|"nenhum"}.
    Devolve {"campos": {...}, "formas_ocultar": [ids], "avisos": [...]} e preenche "campo" em cada linha.
    Não lê nem grava nada em disco.
    """
    avisos = []
    linhas = [l for l in (linhas or []) if isinstance(l, dict)]
    textos = [str(l.get("texto") or "") for l in linhas]
    # texto inteiro fora do slide é anotação do designer ("ATLETA: usar fonte Anton"): não aparece
    # na arte, então nunca vira campo sozinho (o operador ainda pode marcar à mão)
    fora = [_fora_do_slide(l) for l in linhas]
    pistas = [{} if fora[i] else _pistas_da_linha(t) for i, t in enumerate(textos)]

    # disputa: pista mais forte > fonte maior > palavra mais exata do rótulo ("TEMPO:" antes de
    # "PACE:" quando tudo o mais empata) > linha que vem antes
    disputa = []
    for i, ps in enumerate(pistas):
        for campo, p in ps.items():
            palavra = p.get("palavra") or ""
            exata = _PALAVRAS[campo].index(palavra) if palavra in _PALAVRAS[campo] else 0
            disputa.append((-p["tipo"], -round(_num(linhas[i], "tamanho"), 4), exata, i, CAMPOS.index(campo), campo))
    disputa.sort()
    dono, usada = {}, {}   # campo -> (linha, pista)   e   linha -> campo
    for _tipo, _tam, _exata, i, _ordem, campo in disputa:
        if campo in dono or i in usada:
            continue
        dono[campo] = (i, pistas[i][campo])
        usada[i] = campo

    # rótulo sem valor ("ATLETA", "TEMPO:") com o valor de exemplo em outra linha ali perto:
    # o campo passa a ser a linha do valor e o rótulo continua no fundo como arte
    for campo in CAMPOS:
        if campo not in dono:
            continue
        i, p = dono[campo]
        if p["exemplo"] or p["tipo"] not in (_ROTULO_SOLTO, _ROTULO_DOIS_PONTOS):
            continue
        melhor = None
        for j, outra in enumerate(linhas):
            if j == i or j in usada:
                continue
            # rótulo com dois-pontos na mesma caixa fica como está (assim ele continua aparecendo, como prefixo)
            if p["tipo"] == _ROTULO_DOIS_PONTOS and outra.get("forma") == linhas[i].get("forma"):
                continue
            if campo == "nome":
                if pistas[j] or fora[j] or not _parece_nome(textos[j]):
                    continue
                candidata = _pista(_VALOR, "", textos[j].strip(), "", rotulo=textos[j].strip())
            else:
                candidata = pistas[j].get(campo)
                if candidata is None or candidata["tipo"] != _VALOR:
                    continue
            d = _distancia(linhas[i], outra)
            if d is not None and (melhor is None or d < melhor[0]):
                melhor = (d, j, candidata)
        if melhor is not None:
            del usada[i]
            dono[campo] = (melhor[1], melhor[2])
            usada[melhor[1]] = campo

    # duas pistas fortes na mesma linha: só uma vale
    for i, ps in enumerate(pistas):
        fortes = [c for c, p in ps.items() if p["tipo"] == _MARCADOR]
        if len(fortes) > 1 and i in usada:
            avisos.append('A linha "%s" tem mais de um campo; o painel aceita um campo por linha, então ficou só o %s. '
                          "No PowerPoint, deixe cada campo em uma linha separada."
                          % (_resumir(textos[i]), _NOME_DO_CAMPO[usada[i]]))

    # correções feitas à mão na tela
    if atribuicoes:
        posicao = {}
        for k, l in enumerate(linhas):
            posicao.setdefault(_inteiro(l.get("indice"), k), k)
        pedidos = {}
        try:
            pares = list(dict(atribuicoes).items())
        except (TypeError, ValueError):
            pares = []
            avisos.append("Ignorei as correções manuais: elas chegaram em um formato que não entendi.")
        for chave, valor in pares:
            try:
                indice = int(str(chave).strip())
            except ValueError:
                avisos.append('Ignorei a correção da linha "%s": não é um número de linha.' % (chave,))
                continue
            if indice not in posicao:
                avisos.append("Ignorei a correção da linha %d: essa linha não existe neste slide." % indice)
                continue
            escolha = _sem_acento(str(valor if valor is not None else "nenhum")).strip()
            if escolha in ("", "nenhum", "none", "null"):
                escolha = "nenhum"
            if escolha not in CAMPOS and escolha != "nenhum":
                avisos.append('Ignorei a correção da linha %d: "%s" não é nome, tempo, colocacao nem nenhum.' % (indice, valor))
                continue
            pedidos[posicao[indice]] = escolha
        feitos = set()
        for i in sorted(pedidos):
            escolha = pedidos[i]
            antigo = usada.pop(i, None)
            if antigo is not None:
                del dono[antigo]
            if escolha == "nenhum":
                continue
            if escolha in feitos:
                avisos.append('Mais de uma linha foi marcada como %s; ficou valendo a primeira ("%s").'
                              % (_NOME_DO_CAMPO[escolha], _resumir(textos[dono[escolha][0]])))
                continue
            if escolha in dono:
                usada.pop(dono[escolha][0], None)   # o campo sai da linha que o tinha automaticamente
            p = pistas[i].get(escolha)
            p = dict(p, tipo=_MANUAL) if p is not None else _pista_manual(textos[i], escolha)
            dono[escolha] = (i, p)
            usada[i] = escolha
            feitos.add(escolha)

    campos = {c: None for c in CAMPOS}
    for l in linhas:
        l["campo"] = None
    for campo in CAMPOS:
        if campo not in dono:
            continue
        i, p = dono[campo]
        linha = linhas[i]
        linha["campo"] = campo
        campos[campo] = _montar_campo(linha, p)
        giro = _num(linha, "rotacao") % 360.0
        if min(giro, 360.0 - giro) > 0.5:
            avisos.append("O texto do campo %s está girado %s° no PowerPoint; o painel escreve o texto reto, sem girar."
                          % (_NOME_DO_CAMPO[campo], ("%.1f" % giro).rstrip("0").rstrip(".")))
        if linha.get("cor_incerta"):
            avisos.append("Não consegui confirmar a cor do texto do campo %s sem o PowerPoint; usei preto. "
                          "Confira a cor no painel." % _NOME_DO_CAMPO[campo])
        if p["tipo"] == _ROTULO_SOLTO and (len(textos[i].split()) > 1 or "podio" in _sem_acento(textos[i])):
            avisos.append('O texto "%s" foi tratado como o lugar do campo %s e saiu do fundo. Se ele for um texto fixo '
                          'da arte, marque essa linha como "nenhum".' % (_resumir(textos[i]), _NOME_DO_CAMPO[campo]))

    formas = []
    for i in sorted(usada):
        forma = _inteiro(linhas[i].get("forma"), 0)
        if forma not in formas:
            formas.append(forma)
    for forma in formas:
        junto = [_resumir(textos[k]) for k, l in enumerate(linhas)
                 if _inteiro(l.get("forma"), 0) == forma and k not in usada and textos[k].strip()]
        if junto:
            nome_forma = next((str(l.get("nome_forma") or "") for l in linhas if _inteiro(l.get("forma"), 0) == forma), "")
            avisos.append('A caixa de texto "%s" também tinha %s, que saiu do fundo junto com o campo. Se esse texto '
                          "for fixo, coloque-o em outra caixa de texto no PowerPoint."
                          % (nome_forma, ", ".join('"%s"' % t for t in junto)))

    if not dono:
        avisos.append(_MSG_SEM_CAMPOS)
    else:
        faltam = [_NOME_DO_CAMPO[c] for c in ("nome", "tempo") if campos[c] is None]
        if faltam:
            avisos.append("Não encontrei no slide onde fica o %s. Se precisar, posicione esse campo manualmente no painel."
                          % " nem o ".join(faltam))
    return {"campos": campos, "formas_ocultar": sorted(formas), "avisos": avisos}


# ---------------------------------------------------------------------------
# Funções públicas
# ---------------------------------------------------------------------------

def _pasta_temporaria():
    if PASTA_TEMP:
        os.makedirs(PASTA_TEMP, exist_ok=True)
    return tempfile.mkdtemp(prefix="modelo_pptx_", dir=PASTA_TEMP or None)


def _numero_do_slide(slide):
    """Aceita 2, "2", " 2 " e também 2.0 / "2.0" (é assim que o número pode chegar da tela)."""
    achado = None
    if slide is None or (isinstance(slide, str) and not slide.strip()):
        return 1   # a tela não informou o slide: vale o primeiro
    if not isinstance(slide, bool):
        achado = re.fullmatch(r"([+-]?\d{1,9})(?:[.,]0+)?", str(slide).strip())
    if achado is None:
        raise _Erro('O número do slide ("%s") não é válido. Informe um número, começando em 1.' % (slide,))
    return int(achado.group(1))


def _slide_para_devolver(slide):
    """O "slide" das respostas é sempre um inteiro: 0 quando o valor recebido não era um número."""
    try:
        return _numero_do_slide(slide)
    except _Erro:
        return 0


def _conferir_slide(deck, numero):
    total = len(deck.slides)
    if total == 0:
        raise _Erro('O arquivo "%s" não tem nenhum slide. Peça o PowerPoint de novo ao designer.' % deck.nome)
    if numero < 1 or numero > total:
        if total == 1:
            raise _Erro("A apresentação só tem 1 slide; o slide %d não existe." % numero)
        raise _Erro("A apresentação tem %d slides; o slide %d não existe. Escolha um número de 1 a %d."
                    % (total, numero, total))


def _aviso_ignoradas(nomes):
    nomes = [n for n in dict.fromkeys(nomes) if n]
    if not nomes:
        return []
    return ["O slide tem tabela, gráfico ou diagrama (%s). Textos dentro deles não são lidos; se o nome ou o tempo "
            "estiverem ali, use uma caixa de texto comum." % ", ".join('"%s"' % n for n in nomes[:4])]


def _copiar_para_o_powerpoint(deck, pasta):
    """O PowerPoint só abre uma CÓPIA: o arquivo original nunca é aberto nem travado, e não há
    risco de pegarmos por engano a mesma apresentação que o operador está editando."""
    copia = os.path.join(pasta, "modelo" + deck.extensao())
    shutil.copyfile(deck.caminho, copia)
    return copia


def _invertidas(lido):
    """Ids das formas cujo texto aparece de cabeça para baixo (espelhadas na vertical)."""
    return {f["id"] for f in lido["formas"] if f.get("invertido")}


def _analise_vazia(slide):
    return {"ok": False, "mensagem": "", "slides": 0, "slide": _slide_para_devolver(slide), "origem": "xml",
            "linhas": [], "avisos": []}


def analisar(caminho_pptx, slide=1, usar_powerpoint=True):
    """Lê as linhas de texto de um slide.

    Devolve {"ok", "mensagem", "slides", "slide", "origem": "powerpoint"|"xml", "linhas": [LINHA], "avisos"}.
    """
    res = _analise_vazia(slide)
    deck = None
    pasta = None
    try:
        numero = _numero_do_slide(slide)
        res["slide"] = numero
        deck = _Deck(caminho_pptx)
        res["slides"] = len(deck.slides)
        _conferir_slide(deck, numero)
        lido = deck.ler_slide(numero)
        linhas, ignoradas = lido["linhas"], lido["ignoradas"]
        if usar_powerpoint and _powerpoint_instalado():
            pasta = _pasta_temporaria()
            r = _conversar_com_powerpoint(_copiar_para_o_powerpoint(deck, pasta), numero, True, None, 1920)
            if r["analise"] is not None:
                linhas = _linhas_do_powerpoint(r["analise"], lido["linhas"], _invertidas(lido))
                ignoradas = r["analise"].get("ignoradas") or []
                res["origem"] = "powerpoint"
            else:
                res["avisos"].append("Li o arquivo sem a ajuda do PowerPoint (%s); as posições dos textos são "
                                     "aproximadas." % _explicar_erro_powerpoint(r))
            if r["sobrou"]:
                res["avisos"].append("Um PowerPoint aberto por esta importação não fechou sozinho; feche-o pelo Gerenciador de Tarefas.")
        elif usar_powerpoint:
            res["avisos"].append("O PowerPoint não está instalado neste computador; as posições dos textos são aproximadas.")
        res["linhas"] = _finalizar_linhas(linhas)
        res["avisos"] += _aviso_ignoradas(ignoradas)
        res["ok"] = True
        n = len(res["linhas"])
        res["mensagem"] = ("Encontrei %d linha%s de texto no slide %d." % (n, "" if n == 1 else "s", numero)) if n else \
            ("O slide %d não tem nenhum texto." % numero)
    except _Erro as e:
        res["mensagem"] = str(e)
    except Exception as e:   # nunca deixa um erro estourar na tela do painel
        res["mensagem"] = "Não consegui ler o PowerPoint (erro inesperado: %s). %s" % (e, _MSG_EXPORTAR)
    finally:
        if deck is not None:
            deck.fechar()
        if pasta:
            shutil.rmtree(pasta, ignore_errors=True)
    return res


def _largura_valida(largura):
    try:
        valor = int(largura)
    except (TypeError, ValueError):
        valor = 1920
    return min(8192, max(320, valor))


def _ids(formas_ocultar):
    saida = []
    for item in (formas_ocultar or []):
        try:
            valor = int(str(item).strip())
        except (TypeError, ValueError):
            continue
        if valor not in saida:
            saida.append(valor)
    return saida


def _png_valido(caminho):
    try:
        with open(caminho, "rb") as f:
            return f.read(8) == b"\x89PNG\r\n\x1a\n"
    except OSError:
        return False


_TRAVA_GRAVAR = threading.Lock()   # uma troca de arquivo por vez dentro deste programa
_ESPERA_GRAVAR = 4.0               # segundos insistindo quando a imagem antiga está em uso


def _gravar(origem_ou_bytes, destino):
    """Grava o fundo no destino sem deixar arquivo pela metade (grava ao lado e troca)."""
    pasta = os.path.dirname(os.path.abspath(destino))
    os.makedirs(pasta, exist_ok=True)
    # nome provisório único: duas importações ao mesmo tempo (dois cliques) não brigam pelo mesmo arquivo
    provisorio = "%s.%d-%d.gravando" % (destino, os.getpid(), threading.get_ident())
    try:
        if isinstance(origem_ou_bytes, (bytes, bytearray)):
            with open(provisorio, "wb") as f:
                f.write(origem_ou_bytes)
        else:
            shutil.copyfile(origem_ou_bytes, provisorio)
        with _TRAVA_GRAVAR:
            limite = time.monotonic() + _ESPERA_GRAVAR
            while True:
                try:
                    os.replace(provisorio, destino)
                    break
                except PermissionError:
                    # o Windows recusa a troca enquanto alguém lê a imagem antiga (o painel mostrando o
                    # fundo, o navegador...): isso dura um instante, então insiste por alguns segundos
                    if time.monotonic() >= limite:
                        raise
                    time.sleep(0.2)
    finally:
        try:
            if os.path.exists(provisorio):
                os.remove(provisorio)
        except OSError:
            pass


def _msg_gravar(destino, erro, pasta=False):
    """Mensagem para falha ao gravar a imagem de fundo."""
    texto = "Não consegui gravar a imagem de fundo %s \"%s\" (%s)." % ("na pasta" if pasta else "em", destino, erro.strerror or erro)
    if isinstance(erro, PermissionError):
        texto += " A imagem antiga pode estar aberta em outro programa: feche-o e tente importar de novo."
    return texto


def _mensagem_sem_fundo(motivo, erro_imagem, powerpoint_falhou):
    """Mensagem para quando não há como gerar o fundo: diz o porquê e o que o operador deve fazer."""
    texto = "Não consegui gerar a imagem de fundo: %s e %s. " % (motivo, erro_imagem)
    if powerpoint_falhou:
        texto += ("Se o PowerPoint estiver aberto com alguma janela de aviso na tela, feche-a e tente importar "
                  "de novo. Se não resolver: ")
    return texto + _MSG_EXPORTAR


def _fundo_sem_powerpoint(deck, lido, ocultar, saida_sem_extensao, motivo, powerpoint_falhou=False):
    """Plano B do fundo: copiar a imagem única do slide. Devolve o dicionário de renderizar_fundo."""
    try:
        dados, ext = deck.imagem_unica(lido, ocultar)
    except _Erro as e:
        return {"ok": False, "arquivo": None, "metodo": None,
                "mensagem": _mensagem_sem_fundo(motivo, e, powerpoint_falhou)}
    destino = saida_sem_extensao + "." + ext
    try:
        _gravar(dados, destino)
    except OSError as e:
        return {"ok": False, "arquivo": None, "metodo": None,
                "mensagem": _msg_gravar(destino, e)}
    return {"ok": True, "arquivo": destino, "metodo": "imagem-unica",
            "mensagem": "Fundo copiado da imagem do slide (sem usar o PowerPoint)."}


def _motivo_sem_powerpoint(usar_powerpoint):
    if not usar_powerpoint:
        return "o uso do PowerPoint está desligado"
    return "o PowerPoint não está instalado neste computador"


def renderizar_fundo(caminho_pptx, slide, formas_ocultar, saida_sem_extensao, largura=1920, usar_powerpoint=True):
    """Gera a imagem de fundo do slide sem as formas listadas (ids de formas_ocultar).

    Grava saida_sem_extensao + ".png" (ou ".jpg" no plano B) e devolve
    {"ok", "arquivo": caminho completo gravado ou None, "metodo": "powerpoint"|"imagem-unica"|None, "mensagem"}.
    """
    res = {"ok": False, "arquivo": None, "metodo": None, "mensagem": ""}
    deck = None
    pasta = None
    try:
        numero = _numero_do_slide(slide)
        ocultar = _ids(formas_ocultar)
        saida_sem_extensao = os.fspath(saida_sem_extensao)
        deck = _Deck(caminho_pptx)
        _conferir_slide(deck, numero)
        lido = deck.ler_slide(numero)
        motivo = _motivo_sem_powerpoint(usar_powerpoint)
        falhou = False
        bloqueado = bool(deck.protegido and ocultar)
        if usar_powerpoint and _powerpoint_instalado() and not bloqueado:
            pasta = _pasta_temporaria()
            provisorio = os.path.join(pasta, "fundo.png")
            r = _conversar_com_powerpoint(_copiar_para_o_powerpoint(deck, pasta), numero, False, provisorio,
                                          _largura_valida(largura), ocultar=ocultar)
            if r["exportou"] and _png_valido(provisorio):
                destino = saida_sem_extensao + ".png"
                try:
                    _gravar(provisorio, destino)
                except OSError as e:
                    raise _Erro(_msg_gravar(destino, e))
                faltou = [i for i in ocultar if i not in r["ocultas"]]
                res.update(ok=True, arquivo=destino, metodo="powerpoint",
                           mensagem="Fundo gerado pelo PowerPoint." if not faltou else
                           "Fundo gerado pelo PowerPoint, mas não achei no slide as formas %s para ocultar."
                           % ", ".join(str(i) for i in faltou))
                return res
            motivo = _explicar_erro_powerpoint(r)
            falhou = True
        res.update(_fundo_sem_powerpoint(deck, lido, ocultar, saida_sem_extensao, motivo, falhou))
        if bloqueado and not res["ok"]:
            res["mensagem"] = _MSG_PROTEGIDO
    except _Erro as e:
        res["mensagem"] = str(e)
    except Exception as e:
        res["mensagem"] = "Não consegui gerar a imagem de fundo (erro inesperado: %s). %s" % (e, _MSG_EXPORTAR)
    finally:
        if deck is not None:
            deck.fechar()
        if pasta:
            shutil.rmtree(pasta, ignore_errors=True)
    return res


def _mensagem_final(campos):
    achados = [_NOME_DO_CAMPO[c] for c in CAMPOS if campos.get(c)]
    if not achados:
        return ("Modelo importado, mas não encontrei no slide onde ficam o nome e o tempo. "
                "Posicione os campos manualmente no painel.")
    lista = achados[0] if len(achados) == 1 else ", ".join(achados[:-1]) + " e " + achados[-1]
    return "Modelo importado. Encontrei automaticamente: %s. Confira a posição no painel." % lista


def importar(caminho_pptx, pasta_saida, slide=1, atribuicoes=None, usar_powerpoint=True, largura=1920):
    """Faz tudo de uma vez: lê o slide, detecta os campos e grava o fundo em pasta_saida.

    Devolve {"ok", "mensagem", "slides", "slide", "fundo": "fundo.png"|"fundo.jpg"|None,
             "metodo": "powerpoint"|"imagem-unica"|None, "campos": {...}, "linhas": [...], "avisos": [...]}.
    """
    res = {"ok": False, "mensagem": "", "slides": 0, "slide": _slide_para_devolver(slide), "fundo": None, "metodo": None,
           "campos": {c: None for c in CAMPOS}, "linhas": [], "avisos": []}
    deck = None
    pasta = None
    try:
        numero = _numero_do_slide(slide)
        res["slide"] = numero
        try:
            pasta_saida = os.fspath(pasta_saida)
        except TypeError:
            raise _Erro("A pasta onde o modelo deve ser gravado não foi informada.")
        deck = _Deck(caminho_pptx)
        res["slides"] = len(deck.slides)
        _conferir_slide(deck, numero)
        lido = deck.ler_slide(numero)
        try:
            os.makedirs(pasta_saida, exist_ok=True)
        except OSError as e:
            raise _Erro('Não consegui criar a pasta do modelo "%s" (%s).' % (pasta_saida, e.strerror or e))
        largura = _largura_valida(largura)
        estado = {"linhas": None, "deteccao": None, "bloqueado": False}

        def detectar(linhas_brutas):
            estado["linhas"] = _finalizar_linhas(linhas_brutas)
            estado["deteccao"] = detectar_campos(estado["linhas"], atribuicoes)
            return estado["deteccao"]["formas_ocultar"]

        def decidir(dados):
            ids = detectar(_linhas_do_powerpoint(dados, lido["linhas"], _invertidas(lido)))
            if ids and deck.protegido:
                estado["bloqueado"] = True
                return None   # arquivo com senha de gravação: o PowerPoint não deixa ocultar nada
            return ids

        fundo = None       # (arquivo de origem ou bytes, extensão, método)
        ignoradas = lido["ignoradas"]
        motivo = _motivo_sem_powerpoint(usar_powerpoint)
        falhou = False
        if usar_powerpoint and _powerpoint_instalado():
            pasta = _pasta_temporaria()
            copia = _copiar_para_o_powerpoint(deck, pasta)
            provisorio = os.path.join(pasta, "fundo.png")
            r = None
            for tentativa in (1, 2):
                estado["linhas"] = estado["deteccao"] = None
                estado["bloqueado"] = False
                # uma abertura só do PowerPoint: lê as linhas, o Python detecta os campos no meio
                # do caminho e o PowerPoint já exporta o fundo sem as caixas dos campos
                r = _conversar_com_powerpoint(copia, numero, True, provisorio, largura, decidir=decidir)
                if r["sobrou"]:
                    res["avisos"].append("Um PowerPoint aberto por esta importação não fechou sozinho; feche-o pelo Gerenciador de Tarefas.")
                # falha logo ao chamar o PowerPoint costuma ser passageira: tenta só mais uma vez
                if r["analise"] is not None or r["etapa"] != "abrir-powerpoint" or r["tempo_esgotado"] or tentativa == 2:
                    break
                time.sleep(_PAUSA_NOVA_TENTATIVA)
            if r["analise"] is not None and estado["deteccao"] is not None:
                ignoradas = r["analise"].get("ignoradas") or []
            else:
                estado["linhas"] = estado["deteccao"] = None
            if r["exportou"] and _png_valido(provisorio) and estado["deteccao"] is not None:
                fundo = (provisorio, "png", "powerpoint")
            elif estado["bloqueado"]:
                motivo = "o arquivo tem senha de gravação"
            else:
                motivo = _explicar_erro_powerpoint(r)
                falhou = True
                if estado["deteccao"] is None:
                    res["avisos"].append("Li o arquivo sem a ajuda do PowerPoint (%s); as posições dos textos são "
                                         "aproximadas. Confira no painel." % motivo)
        elif usar_powerpoint:
            res["avisos"].append("O PowerPoint não está instalado neste computador; as posições dos textos são "
                                 "aproximadas. Confira no painel.")
        if estado["deteccao"] is None:
            detectar(lido["linhas"])
        deteccao = estado["deteccao"]
        res["linhas"] = estado["linhas"]
        res["campos"] = deteccao["campos"]
        res["avisos"] += _aviso_ignoradas(ignoradas) + deteccao["avisos"]
        if len(deck.slides) > 1 and not any(deteccao["campos"].values()):
            res["avisos"].append("Este arquivo tem %d slides e eu li o slide %d. Se a arte com o nome e o tempo está em "
                                 "outro slide, importe de novo escolhendo o número dele." % (len(deck.slides), numero))

        if fundo is None:
            try:
                dados, ext = deck.imagem_unica(lido, deteccao["formas_ocultar"])
                fundo = (dados, ext, "imagem-unica")
            except _Erro as e:
                res["mensagem"] = _MSG_PROTEGIDO if estado["bloqueado"] else _mensagem_sem_fundo(motivo, e, falhou)
                return res
        origem, ext, metodo = fundo
        nome_fundo = "fundo." + ext
        try:
            _gravar(origem, os.path.join(pasta_saida, nome_fundo))
        except OSError as e:
            raise _Erro(_msg_gravar(pasta_saida, e, pasta=True))
        res.update(ok=True, fundo=nome_fundo, metodo=metodo, mensagem=_mensagem_final(deteccao["campos"]))
    except _Erro as e:
        res["mensagem"] = str(e)
    except Exception as e:   # nunca deixa um erro estourar na tela do painel
        res["mensagem"] = "Não consegui importar o PowerPoint (erro inesperado: %s). %s" % (e, _MSG_EXPORTAR)
    finally:
        if deck is not None:
            deck.fechar()
        if pasta:
            shutil.rmtree(pasta, ignore_errors=True)
    return res


if __name__ == "__main__":
    # uso manual:  python modelo_pptx.py arte.pptx pasta_de_saida [slide]
    import sys
    if len(sys.argv) < 3:
        print("uso: python modelo_pptx.py arquivo.pptx pasta_de_saida [slide]")
        sys.exit(2)
    resultado = importar(sys.argv[1], sys.argv[2], sys.argv[3] if len(sys.argv) > 3 else 1)
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    print(json.dumps(resultado, ensure_ascii=False, indent=2))
    sys.exit(0 if resultado["ok"] else 1)
