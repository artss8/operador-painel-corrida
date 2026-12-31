"""Operador de corridas AM LEDS.

Cada corrida fica em corridas/<id>/ com:
  corrida.json          nome, link do resultado e onde ficam nome, tempo e colocação na arte
  fundo.png (ou .jpg)   a arte genérica do painel, sem os textos que mudam
  arte-<id>.png         as outras artes da corrida (por exemplo, com a pessoa à esquerda)
  fundo-escuro.png      versão escura de cada arte, para o tema escuro (arte-<id>-escuro.png nas outras)
  logo.png              logo móvel: uma imagem por corrida; cada arte guarda onde ela fica
  cache_atletas.json    atletas já baixados do site        contador_buscas.json   contador
  dados_atleta.json     quem está no painel agora
A busca nos sites de resultado está em busca.py e a leitura de PowerPoint em modelo_pptx.py.
As telas estão em paginas/ e static/.
"""
import json
import logging
import os
import re
import shutil
import socket
import sys
import threading
import time
import unicodedata
import urllib.parse
from pathlib import Path
from typing import Any, Dict, List, Optional

from flask import Flask, jsonify, request, send_from_directory

import busca

ERRO_PPTX = "Este computador está sem o arquivo modelo_pptx.py."
try:
    import modelo_pptx
except Exception as e:  # sem o leitor, só o envio de imagem funciona
    modelo_pptx = None
    if not (isinstance(e, ModuleNotFoundError) and e.name == "modelo_pptx"):
        ERRO_PPTX = f"O leitor de PowerPoint (modelo_pptx.py) não abriu: {type(e).__name__}: {e}."
        print("AVISO:", ERRO_PPTX)

BASE_DIR = Path(__file__).resolve().parent
CORRIDAS_DIR = BASE_DIR / "corridas"
ATUAL_PATH = BASE_DIR / "corrida_atual.json"
PAGINAS_DIR = BASE_DIR / "paginas"
PRONTAS_DIR = BASE_DIR / "corridas-prontas"  # só são copiadas na primeira vez que o sistema abre

CAMPOS = ("colocacao", "nome", "tempo")
# Extensão aceita -> como o arquivo começa (para não aceitar outra coisa renomeada).
IMAGENS = {".png": b"\x89PNG\r\n\x1a\n", ".jpg": b"\xff\xd8\xff", ".jpeg": b"\xff\xd8\xff", ".webp": b"RIFF"}
ID_RE = re.compile(r"[a-z0-9][a-z0-9-]{0,70}")
FUNDO_RE = re.compile(r"(fundo(-escuro)?|arte-[a-z0-9-]{1,40})\.(png|jpg|webp)")
LOGO_RE = re.compile(r"logo\.(png|jpg|webp)")
ARTE_RE = re.compile(r"[a-z0-9][a-z0-9-]{0,39}")
LUGARES = ("1º", "2º", "3º", "4º", "5º")
# Para que serve uma arte: uma colocação (no automático) ou a foto geral, sem atleta.
LUGARES_ARTE = LUGARES + ("geral",)
TEMAS = ("", "escuro")  # "" = tema claro, a arte de sempre
MAX_ARTES = 12

app = Flask(__name__, static_folder="static")
app.config["MAX_CONTENT_LENGTH"] = 400 * 1024 * 1024
# O navegador confere sempre se as telas mudaram (senão, depois de atualizar o sistema, fica a tela velha).
app.config["SEND_FILE_MAX_AGE_DEFAULT"] = 0
app.json.ensure_ascii = False
# Sem uma linha por pedido na janela preta: no console do Windows 10, um clique dentro da janela
# trava quem escreve nela, e o servidor parava de responder. Os erros continuam aparecendo.
logging.getLogger("werkzeug").setLevel(logging.ERROR)

# Uma trava só para tudo que troca de corrida, de link ou de arte.
trava = threading.RLock()
ID_ATUAL = ""
VERSAO = 1  # sobe a cada mudança na arte ou nos campos; o painel recarrega quando ela muda
DADOS: Dict[str, str] = {}
# "arte" é a arte que está no painel ("" = a genérica); "tema" é claro ("") ou "escuro".
DADOS_VAZIOS = {"codigo": "", "colocacao": "", "nome": "", "tempo": "", "arte": "", "tema": ""}


# ---------------------------------------------------------------- arquivos

def gravar_json(caminho: Path, dados: Any) -> None:
    """Grava num arquivo ao lado e troca de uma vez, para nunca ficar um JSON pela metade."""
    tmp = caminho.with_name(caminho.name + ".tmp")
    tmp.write_text(json.dumps(dados, ensure_ascii=False, indent=2), encoding="utf-8")
    for _ in range(8):
        try:
            os.replace(tmp, caminho)
            return
        except PermissionError:  # antivírus ou sincronizador segurando o arquivo por um instante
            time.sleep(0.05)
    os.replace(tmp, caminho)


def ler_json(caminho: Path, padrao: Any) -> Any:
    for _ in range(8):
        try:
            return json.loads(caminho.read_text(encoding="utf-8-sig"))  # utf-8-sig: aceita arquivo salvo com BOM
        except PermissionError:  # preso por outro programa por um instante: tenta de novo, como o gravar_json
            time.sleep(0.05)
        except Exception:
            return padrao
    return padrao


# ---------------------------------------------------------------- campos da arte

def campo_padrao(chave: str) -> Dict[str, Any]:
    """Posição e estilo de um campo. x, y, w, h e tamanho são frações da arte (0 a 1)."""
    c = {"ativo": True, "x": 0.1, "y": 0.4, "w": 0.8, "h": 0.16, "prefixo": "", "sufixo": "",
         "fonte": "", "peso": 900, "italico": False, "cor": "#ffffff", "corExtra": "", "escalaExtra": 1.0,
         "alinhar": "centro", "vertical": "meio", "tamanho": 0.14, "maiusculas": True, "linhas": 1, "exemplo": ""}
    if chave == "colocacao":
        c.update(ativo=False, y=0.08, h=0.2, tamanho=0.2, sufixo=" LUGAR", escalaExtra=0.45)
    elif chave == "nome":
        c.update(y=0.36, h=0.24, linhas=2)
    elif chave == "tempo":
        c.update(y=0.68, h=0.18, tamanho=0.18)
    return c


def _num(v: Any, padrao: float, minimo: float, maximo: float) -> float:
    try:
        v = float(v)
    except (TypeError, ValueError):
        return padrao
    if v != v:  # NaN
        return padrao
    return min(maximo, max(minimo, v))


def _cor(v: Any, padrao: str) -> str:
    v = str(v or "").strip().lower()
    return v if re.fullmatch(r"#[0-9a-f]{6}", v) else padrao


def limpar_campo(chave: str, bruto: Any) -> Dict[str, Any]:
    """Aceita o que veio da tela ou do PowerPoint e devolve um campo completo e dentro dos limites."""
    p = campo_padrao(chave)
    b = bruto if isinstance(bruto, dict) else {}
    c: Dict[str, Any] = {"ativo": bool(b.get("ativo", p["ativo"]))}
    c["w"] = _num(b.get("w"), p["w"], 0.01, 2)
    c["h"] = _num(b.get("h"), p["h"], 0.01, 2)
    c["x"] = _num(b.get("x"), p["x"], -1, 1)
    c["y"] = _num(b.get("y"), p["y"], -1, 1)
    for k in ("prefixo", "sufixo", "exemplo"):
        c[k] = str(b.get(k, p[k]) or "")[:80]
    # O nome da fonte entra no estilo da página: só letras, números, espaço, ponto e hífen.
    c["fonte"] = re.sub(r"[^\w .\-]", "", str(b.get("fonte", p["fonte"]) or ""))[:60].strip()
    c["peso"] = int(round(_num(b.get("peso"), p["peso"], 100, 900) / 100) * 100)
    c["italico"] = bool(b.get("italico", p["italico"]))
    c["cor"] = _cor(b.get("cor"), p["cor"])
    c["corExtra"] = _cor(b.get("corExtra"), "")
    c["escalaExtra"] = _num(b.get("escalaExtra"), p["escalaExtra"], 0.1, 1)
    c["alinhar"] = b.get("alinhar") if b.get("alinhar") in ("esquerda", "centro", "direita") else p["alinhar"]
    c["vertical"] = b.get("vertical") if b.get("vertical") in ("topo", "meio", "base") else p["vertical"]
    c["tamanho"] = _num(b.get("tamanho"), p["tamanho"], 0.01, 1)
    c["maiusculas"] = bool(b.get("maiusculas", p["maiusculas"]))
    c["linhas"] = int(_num(b.get("linhas"), p["linhas"], 1, 3))
    return c


def limpar_logo(bruto: Any) -> Dict[str, Any]:
    """Caixa da logo móvel numa arte. A imagem é uma só por corrida (logo.png)."""
    b = bruto if isinstance(bruto, dict) else {}
    return {"ativo": bool(b.get("ativo", False)), "x": _num(b.get("x"), 0.84, -1, 1), "y": _num(b.get("y"), 0.04, -1, 1),
            "w": _num(b.get("w"), 0.12, 0.01, 2), "h": _num(b.get("h"), 0.18, 0.01, 2)}


def limpar_campos(campos: Any) -> Dict[str, Any]:
    """Os três textos e a caixa da logo de uma arte."""
    campos = campos if isinstance(campos, dict) else {}
    return {**{k: limpar_campo(k, campos.get(k)) for k in CAMPOS}, "logo": limpar_logo(campos.get("logo"))}


# ---------------------------------------------------------------- corridas

def criar_id(nome: str) -> str:
    s = unicodedata.normalize("NFKD", nome).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", "-", s).strip("-")[:60] or "corrida"


def pasta(id_: str) -> Path:
    if not ID_RE.fullmatch(id_ or ""):
        raise ValueError("corrida inválida")
    return CORRIDAS_DIR / id_


def _arte_limpa(p: Path, bruto: Dict[str, Any], base: str) -> Dict[str, Any]:
    """Fundo, posição dos textos e dados do PowerPoint de uma arte. base = nome do arquivo sem a extensão."""
    campos = bruto.get("campos") if isinstance(bruto.get("campos"), dict) else {}
    fundo = os.path.basename(str(bruto.get("fundo") or ""))
    escuro = os.path.basename(str(bruto.get("fundo_escuro") or ""))
    return {"fundo": fundo if FUNDO_RE.fullmatch(fundo) and Path(fundo).stem == base and (p / fundo).is_file() else "",
            "fundo_escuro": escuro if FUNDO_RE.fullmatch(escuro) and Path(escuro).stem == base + "-escuro" and (p / escuro).is_file() else "",
            "campos": limpar_campos(campos),
            "pptx": bruto.get("pptx") if isinstance(bruto.get("pptx"), dict) else None}


def achar_arte(c: Dict[str, Any], arte: str) -> Optional[Dict[str, Any]]:
    """A própria corrida guarda a arte genérica (""); as outras ficam em c["artes"]."""
    return c if not arte else next((a for a in c["artes"] if a["id"] == arte), None)


def base_arte(arte: str) -> str:
    return "arte-" + arte if arte else "fundo"


def original_pptx(p: Path, arte: str) -> Path:
    return p / (f"arte-{arte}.original.pptx" if arte else "arte-original.pptx")


def ler_corrida(id_: str) -> Dict[str, Any]:
    p = pasta(id_)
    arquivo = p / "corrida.json"
    bruto = ler_json(arquivo, None)
    preso = False
    if not isinstance(bruto, dict):
        try:
            if arquivo.exists():
                bruto = json.loads(arquivo.read_text(encoding="utf-8-sig"))  # soltou agora: vale o que está nele
        except OSError:
            preso = True  # existe mas não deu para ler agora: não é para salvar o padrão por cima
        except ValueError:
            pass
    if not isinstance(bruto, dict):
        # Arquivo estragado: guarda como está antes que um salvamento passe por cima.
        if arquivo.exists() and arquivo.stat().st_size:
            try:
                shutil.copy2(arquivo, p / "corrida.estragado.json")
            except OSError:
                pass
        bruto = {}
    artes, vistos = [], set()
    for a in bruto.get("artes") if isinstance(bruto.get("artes"), list) else []:
        # Id terminado em "-escuro" confundiria o arquivo dela com a versão escura de outra arte.
        if not isinstance(a, dict) or not ARTE_RE.fullmatch(str(a.get("id") or "")) or a["id"] in vistos or a["id"].endswith("-escuro"):
            continue
        vistos.add(a["id"])
        artes.append({"id": a["id"], "nome": str(a.get("nome") or a["id"])[:60],
                      "lugar": a.get("lugar") if a.get("lugar") in LUGARES_ARTE else "", **_arte_limpa(p, a, "arte-" + a["id"])})
    logo = os.path.basename(str(bruto.get("logo") or ""))
    return {
        "id": id_,
        "nome": str(bruto.get("nome") or id_)[:80],
        "link": str(bruto.get("link") or "").strip(),
        "versao": int(_num(bruto.get("versao"), 1, 1, 10 ** 9)),
        **_arte_limpa(p, bruto, "fundo"),
        "logo": logo if LOGO_RE.fullmatch(logo) and (p / logo).is_file() else "",
        "artes": artes,
        "preso": preso,
    }


def salvar_corrida(c: Dict[str, Any]) -> None:
    """Grava a corrida com a versão seguinte (é ela que avisa o painel para recarregar)."""
    global VERSAO
    if c.get("preso"):
        raise PermissionError("não consegui ler o corrida.json desta corrida agora (outro programa está usando); nada foi alterado, tente de novo")
    c["versao"] = int(c.get("versao") or 1) + 1
    gravar_json(pasta(c["id"]) / "corrida.json", {k: c[k] for k in ("nome", "link", "fundo", "fundo_escuro", "logo", "versao", "campos", "pptx", "artes")})
    if c["id"] == ID_ATUAL:
        VERSAO = c["versao"]


def listar_corridas() -> List[Dict[str, str]]:
    lista = []
    if CORRIDAS_DIR.is_dir():
        for p in CORRIDAS_DIR.iterdir():
            if p.is_dir() and ID_RE.fullmatch(p.name) and (p / "corrida.json").is_file():
                dados = ler_json(p / "corrida.json", {})
                nome = str(dados.get("nome") or p.name) if isinstance(dados, dict) else p.name
                lista.append({"id": p.name, "nome": nome[:80]})
    return sorted(lista, key=lambda c: c["nome"].lower())


def pastas_ignoradas() -> List[str]:
    """Pastas de corrida que não entram na lista porque o nome da pasta está fora do padrão."""
    if not CORRIDAS_DIR.is_dir():
        return []
    return sorted(p.name for p in CORRIDAS_DIR.iterdir()
                  if p.is_dir() and not ID_RE.fullmatch(p.name) and (p / "corrida.json").is_file())


def usar_corrida(id_: str, abrindo: bool = False) -> None:
    """Passa a trabalhar com esta corrida: link da busca, quem está no painel, contador."""
    global ID_ATUAL, VERSAO, DADOS
    with trava:
        c = ler_corrida(id_)
        if c["preso"]:  # senão a corrida entraria sem arte e sem link
            raise PermissionError(PRESO)
        ID_ATUAL = id_
        VERSAO = c["versao"]
        busca.RESULTADO_URL = c["link"]
        busca.NOME_CORRIDA = c["nome"]
        salvos = ler_json(arq("dados_atleta.json"), {})
        DADOS = dict(DADOS_VAZIOS)
        if isinstance(salvos, dict):
            DADOS.update({k: str(salvos.get(k) or "") for k in DADOS_VAZIOS})
        if DADOS["tema"] not in TEMAS:
            DADOS["tema"] = ""
        try:
            gravar_json(ATUAL_PATH, {"id": id_})
        except OSError as e:  # só serve para abrir na mesma corrida da próxima vez
            if abrindo:
                raise
            app.logger.warning("corrida_atual.json não gravou: %s", e)


def nova_corrida(nome: str, copiar_de: str = "") -> str:
    if copiar_de and ler_corrida(copiar_de)["preso"]:
        raise PermissionError(PRESO)
    base = criar_id(nome)
    id_, n = base, 2
    while (CORRIDAS_DIR / id_).exists():
        id_, n = f"{base}-{n}", n + 1
    p = pasta(id_)
    p.mkdir(parents=True)
    c = {"id": id_, "nome": nome, "link": "", "fundo": "", "versao": 0, "pptx": None, "artes": [], "fundo_escuro": "", "logo": "",
         "campos": {k: campo_padrao(k) for k in CAMPOS}}
    if copiar_de:
        origem = ler_corrida(copiar_de)
        c["campos"] = origem["campos"]
        for chave in ("fundo", "fundo_escuro", "logo"):
            if origem[chave]:
                shutil.copy2(pasta(copiar_de) / origem[chave], p / origem[chave])
                c[chave] = origem[chave]
        for a in origem["artes"]:
            for chave in ("fundo", "fundo_escuro"):
                if a[chave]:
                    shutil.copy2(pasta(copiar_de) / a[chave], p / a[chave])
            c["artes"].append({**a, "pptx": None})
    salvar_corrida(c)
    return id_


def arq(nome: str) -> Path:
    return pasta(ID_ATUAL) / nome


def iniciar() -> None:
    """Abre a última corrida usada; se não houver nenhuma, cria uma vazia."""
    primeira = ""
    if not CORRIDAS_DIR.exists() and PRONTAS_DIR.is_dir():
        # Primeira vez nesta pasta: entram as corridas que vêm prontas. Depois disso a pasta
        # corridas\ é só do operador, e atualizar o sistema nunca mexe nela.
        # Copia ao lado e só então dá o nome: se parar no meio, a próxima abertura começa de novo.
        copia = BASE_DIR / "corridas.copiando"
        shutil.rmtree(copia, ignore_errors=True)
        shutil.copytree(PRONTAS_DIR, copia, ignore=shutil.ignore_patterns("primeira.json"))
        _trocar(copia, CORRIDAS_DIR)
        dados = ler_json(PRONTAS_DIR / "primeira.json", {})
        primeira = dados.get("id", "") if isinstance(dados, dict) else ""
    CORRIDAS_DIR.mkdir(exist_ok=True)
    existentes = [c["id"] for c in listar_corridas()]
    salvo = ler_json(ATUAL_PATH, {})
    id_ = salvo.get("id") if isinstance(salvo, dict) else ""
    if id_ not in existentes:
        id_ = primeira if primeira in existentes else existentes[0] if existentes else nova_corrida("Minha corrida")
    usar_corrida(id_, abrindo=True)


# ---------------------------------------------------------------- dados da corrida em uso

def carregar_cache_atletas() -> Dict[str, Any]:
    cache = ler_json(arq("cache_atletas.json"), {})
    return cache if isinstance(cache, dict) else {}


def salvar_cache_atletas(cache: Dict[str, Any]) -> None:
    gravar_json(arq("cache_atletas.json"), cache)


def ler_contador_buscas() -> int:
    dados = ler_json(arq("contador_buscas.json"), {})
    try:
        return int(dados.get("total", 0))
    except Exception:
        return 0


def salvar_contador_buscas(total: int) -> int:
    gravar_json(arq("contador_buscas.json"), {"total": total})
    return total


def incrementar_contador_buscas() -> int:
    with trava:
        return salvar_contador_buscas(ler_contador_buscas() + 1)


def descrever_fonte() -> str:
    """Nome da prova e do site de onde a busca está vindo, para aparecer no topo da tela."""
    link = busca.RESULTADO_URL
    if not link:
        return ""
    chip, race = busca._chiptiming_config(), busca._racetag_config()
    if race:
        # Link da página geral do cronometrista: a prova é achada pelo nome da corrida ou pela data de hoje.
        return (race["link"].replace("-", " ").capitalize() or "Prova achada pelo nome ou pela data") + " (RaceTag)"
    for cfg, site in ((busca._openresults_config(), "Open Results"), (busca._gotrilha_config(), "GoTrilha")):
        if cfg:
            return f"{cfg['slug'].replace('-', ' ').capitalize()} ({site})"
    if chip:
        return f"{chip['slug'].replace('-', ' ').capitalize()} {chip['ano']} (ChipTiming)"
    # Outros sites: além do endereço, mostra o pedaço do link que identifica a prova
    # (dois eventos no mesmo site não podem aparecer iguais no topo da tela).
    partes = urllib.parse.urlparse(link)
    pedacos = re.split(r"[/?&=#]+", urllib.parse.unquote(f"{partes.path}?{partes.query}#{partes.fragment}"))
    comuns = {"resultados", "resultado", "results", "eventos", "evento", "ranking", "classificacao"}
    provas = [p for p in pedacos if len(p) >= 5 and "." not in p and not p.isdigit() and p.lower() not in comuns]
    site = partes.netloc or link
    return f"{provas[-1].replace('-', ' ').replace('_', ' ').capitalize()} ({site})" if provas else site


def estado() -> Dict[str, Any]:
    with trava:
        c = ler_corrida(ID_ATUAL)
        c["fonte"] = descrever_fonte()
        def url(arte: str, tema: str) -> str:
            return f"/corridas/{c['id']}/fundo?{'arte=' + arte + '&' if arte else ''}{'tema=escuro&' if tema else ''}v={c['versao']}"
        c["fundo"] = url("", "") if c["fundo"] else ""
        c["fundo_escuro"] = url("", "escuro") if c["fundo_escuro"] else ""
        c["logo"] = f"/corridas/{c['id']}/logo?v={c['versao']}" if c["logo"] else ""
        c["tem_pptx"] = original_pptx(pasta(c["id"]), "").is_file()
        for a in c["artes"]:
            a["fundo"] = url(a["id"], "") if a["fundo"] else ""
            a["fundo_escuro"] = url(a["id"], "escuro") if a["fundo_escuro"] else ""
            a["tem_pptx"] = original_pptx(pasta(c["id"]), a["id"]).is_file()
        return {"corrida": c, "corridas": listar_corridas(), "total_buscas": ler_contador_buscas(),
                "le_pptx": modelo_pptx is not None, "ignoradas": pastas_ignoradas()}


def erro(mensagem: str, codigo: int = 200, **extra):
    return jsonify({"ok": False, "mensagem": mensagem, **extra}), codigo


def sem_meio_emoji(v: Any) -> Any:
    """Troca por "?" o caractere que não dá para gravar em UTF-8 (metade de um emoji)."""
    if isinstance(v, str):
        return v.encode("utf-8", "replace").decode("utf-8")
    if isinstance(v, dict):
        return {sem_meio_emoji(k): sem_meio_emoji(x) for k, x in v.items()}
    if isinstance(v, list):
        return [sem_meio_emoji(x) for x in v]
    return v


MUDOU = "A corrida em uso mudou em outra aba. Atualize esta tela (F5)."


def de_outra_corrida(corpo: Any) -> bool:
    """A tela que mandou o pedido ainda estava mostrando outra corrida?"""
    return corpo.get("corrida") not in (None, "", ID_ATUAL)


def corpo_json() -> Optional[Dict[str, Any]]:
    corpo = sem_meio_emoji(request.get_json(silent=True))
    return corpo if isinstance(corpo, dict) else None


# ---------------------------------------------------------------- telas

@app.before_request
def so_as_telas_do_operador():
    # Toda alteração precisa deste cabeçalho, que só as telas daqui mandam. Assim um site
    # qualquer aberto em outra aba do navegador não consegue mexer no painel nem trocar o link.
    # A busca também entra aqui porque cada uma soma no contador.
    if (request.method != "GET" or request.path == "/buscar") and request.headers.get("X-Operador") != "1":
        return erro("Pedido inválido.", 400)


@app.route("/")
def operador():
    return send_from_directory(PAGINAS_DIR, "operador.html")


@app.route("/painel")
def painel():
    return send_from_directory(PAGINAS_DIR, "painel.html")


@app.route("/configurar")
def configurar():
    return send_from_directory(PAGINAS_DIR, "configurar.html")


@app.route("/estado.json")
def estado_json():
    e = estado()
    if e["corrida"]["preso"]:  # senão a tela mostraria (e salvaria) os ajustes padrão no lugar dos da corrida
        return erro(PRESO, 503)
    return jsonify(e)


@app.route("/corridas/<id_>/fundo")
def fundo(id_):
    try:
        c = ler_corrida(id_)
    except ValueError:
        return erro("Corrida inválida.", 404)
    a = achar_arte(c, request.args.get("arte", ""))
    chave = "fundo_escuro" if request.args.get("tema") == "escuro" else "fundo"
    if not a or not a[chave]:
        return erro("Esta corrida ainda não tem arte.", 404)
    return send_from_directory(pasta(id_), a[chave])


@app.route("/corridas/<id_>/logo")
def logo(id_):
    try:
        c = ler_corrida(id_)
    except ValueError:
        return erro("Corrida inválida.", 404)
    if not c["logo"]:
        return erro("Esta corrida não tem logo.", 404)
    return send_from_directory(pasta(id_), c["logo"])


# ---------------------------------------------------------------- painel e contador

@app.route("/dados.json")
def dados_json():
    with trava:
        return jsonify({**DADOS, "corrida": ID_ATUAL, "versao": VERSAO})


@app.route("/atualizar", methods=["POST"])
def atualizar():
    corpo = corpo_json()
    if corpo is None:
        return erro("Pedido inválido.", 400)
    with trava:
        for k in DADOS_VAZIOS:
            if k != "tema":  # o tema tem botão próprio (/tema): mandar ou limpar o atleta não mexe nele
                DADOS[k] = str(corpo.get(k) or "").strip()[:120]
        if DADOS["arte"] and not achar_arte(ler_corrida(ID_ATUAL), DADOS["arte"]):
            DADOS["arte"] = ""  # arte apagada em outra aba: vai com a genérica
        aviso = ""
        try:
            gravar_json(arq("dados_atleta.json"), DADOS)
        except (OSError, ValueError) as e:
            aviso = ("Foi para o painel, mas não consegui gravar na pasta da corrida. Se o operador for fechado, "
                     f"o painel volta para o atleta anterior. ({e})")
        return jsonify({"ok": True, "aviso": aviso, "dados": {**DADOS, "corrida": ID_ATUAL, "versao": VERSAO}})


@app.route("/contador")
def contador():
    with trava:
        return jsonify({"total_buscas": ler_contador_buscas()})


@app.route("/contador/zerar", methods=["POST"])
def zerar_contador():
    with trava:
        return jsonify({"total_buscas": salvar_contador_buscas(0)})


# ---------------------------------------------------------------- busca

@app.route("/buscar")
def buscar():
    codigo = request.args.get("codigo", "").strip()
    vazio = {"nome": "", "tempo": "", "trecho": ""}
    if not codigo:
        return jsonify({"ok": False, "mensagem": "Código vazio.", **vazio, "total_buscas": ler_contador_buscas()})

    try:
        total_buscas = incrementar_contador_buscas()
    except OSError as e:  # o contador não pode parar a busca
        app.logger.warning("contador de buscas não gravou: %s", e)
        total_buscas = ler_contador_buscas()
    # Botão "Atualizar tempo": pula o que já foi baixado e busca no site de novo.
    forcar = request.args.get("forcar") == "1"

    with trava:
        da_busca = (ID_ATUAL, busca.RESULTADO_URL)
        # Sem link não há de onde ter baixado: nunca responde com atleta guardado.
        do_cache = {} if forcar or not busca.RESULTADO_URL else carregar_cache_atletas().get(codigo, {})
        if not isinstance(do_cache, dict):
            do_cache = {}
    if do_cache.get("nome") or do_cache.get("tempo"):
        return jsonify({
            "ok": True,
            "mensagem": "Atleta encontrado (baixado antes). Se o tempo mudou, clique em Atualizar tempo no site.",
            "nome": do_cache.get("nome", ""), "tempo": do_cache.get("tempo", ""),
            "trecho": do_cache.get("trecho", ""), "total_buscas": total_buscas,
        })

    # Não está guardado: baixa o resultado completo do site e guarda quem já tem tempo.
    try:
        download = busca.baixar_para(codigo, forcar)
    except Exception as e:  # a tela nunca fica sem resposta
        download = {"ok": False, "mensagem": f"Erro na busca automática: {e}"}
    if not download.get("ok"):
        return jsonify({"ok": False, "mensagem": download.get("mensagem", "Erro desconhecido."), **vazio, "total_buscas": total_buscas})

    baixados = sem_meio_emoji(download.get("atletas", {}))
    with trava:
        if (ID_ATUAL, busca.RESULTADO_URL) != da_busca:
            return jsonify({"ok": False, "mensagem": "A corrida ou o link mudou durante a busca. Busque de novo.", **vazio, "total_buscas": total_buscas})
        cache = carregar_cache_atletas()
        # Link da página geral do cronometrista: a prova escolhida pode mudar sem o link mudar (a prova
        # certa entra na lista). O que estava guardado era da outra corrida e não vale mais.
        prova = str(download.get("prova") or "")
        if prova:
            guardada = ler_json(arq("prova_do_cache.json"), None)
            if guardada not in (None, prova):
                cache = {}
            if guardada != prova:
                try:
                    gravar_json(arq("prova_do_cache.json"), prova)
                except OSError:
                    pass
        if forcar:
            # "Atualizar tempo": se o site tirou o tempo ou o atleta, o guardado não vale mais.
            cache.pop(codigo, None)
        # Só guarda quem já tem tempo; inscrito sem tempo é buscado de novo na próxima vez.
        cache.update({c: a for c, a in baixados.items() if a.get("tempo")})
        try:
            salvar_cache_atletas(cache)
        except OSError as e:  # sem guardar, a próxima busca baixa de novo; esta responde assim mesmo
            app.logger.warning("cache_atletas.json não gravou: %s", e)

    do_cache = cache.get(codigo, {})
    inscrito = baixados.get(codigo, {})
    if not do_cache and inscrito.get("nome"):
        return jsonify({
            "ok": True,
            "mensagem": "Atleta inscrito, mas ainda SEM TEMPO no site (pode estar correndo). Busque de novo quando ele chegar.",
            "nome": inscrito.get("nome", ""), "tempo": "", "trecho": inscrito.get("trecho", ""), "total_buscas": total_buscas,
        })
    if do_cache.get("nome") or do_cache.get("tempo"):
        return jsonify({
            "ok": True, "mensagem": "Atleta encontrado no resultado.",
            "nome": do_cache.get("nome", ""), "tempo": do_cache.get("tempo", ""),
            "trecho": do_cache.get("trecho", ""), "total_buscas": total_buscas,
        })
    return jsonify({
        "ok": False,
        # Site que ainda não publicou a prova diz isso, em vez de parecer número errado.
        "mensagem": download.get("sem_resultado") or "Código ainda não consta no resultado (atleta pode estar correndo ainda, ou código incorreto).",
        **vazio, "total_buscas": total_buscas,
    })


# ---------------------------------------------------------------- link do resultado

def guardar_atletas_do_link_anterior() -> str:
    """Tira de uso os atletas baixados com o link antigo (o mesmo número de peito existe em
    outra prova) e guarda numa pasta backup_... dentro da corrida. Devolve o nome da pasta."""
    arquivo = arq("cache_atletas.json")
    if not arquivo.exists():
        return ""
    texto = arquivo.read_bytes()  # se não der para ler, a troca de link é recusada; letra estragada conta como arquivo estragado
    try:
        if not json.loads(texto):
            return ""
    except ValueError:
        pass  # arquivo estragado também sai de uso (a cópia fica no backup)
    destino = pasta(ID_ATUAL) / f"backup_{time.strftime('%Y%m%d-%H%M%S')}"
    n = 2
    while destino.exists():
        destino = destino.with_name(f"{destino.name.split('_n')[0]}_n{n}")
        n += 1
    destino.mkdir()
    for nome in ("cache_atletas.json", "contador_buscas.json", "dados_atleta.json"):
        if arq(nome).exists():
            shutil.copy2(arq(nome), destino / nome)
    salvar_cache_atletas({})
    return destino.name


@app.route("/link", methods=["POST"])
def trocar_link():
    corpo = corpo_json()
    if corpo is None:
        return erro("Pedido inválido.", 400)
    link = str(corpo.get("link") or "").strip()
    if link and "://" not in link:
        link = "https://" + link
    if link:
        try:
            partes = urllib.parse.urlparse(link)
            valido = partes.scheme in ("http", "https") and "." in (partes.hostname or "") and not re.search(r"\s", link)
        except ValueError:
            valido = False
        if not valido:
            return erro("Isso não parece um link. Copie o endereço inteiro da página de resultado.")

    backup, trocou = "", False
    with trava:
        if de_outra_corrida(corpo):
            return erro(MUDOU)
        if link != busca.RESULTADO_URL:
            try:
                c = ler_corrida(ID_ATUAL)
                c["link"] = link
                # Primeiro tira de uso os atletas do link antigo; se depois o link não gravar,
                # o pior que acontece é baixar a lista de novo.
                backup = guardar_atletas_do_link_anterior()
                salvar_corrida(c)
                busca.RESULTADO_URL, trocou = link, True
                # Quem está no painel continua lá, mas o número dele era do link anterior.
                DADOS["codigo"] = ""
                gravar_json(arq("dados_atleta.json"), DADOS)
            except OSError as e:
                return erro(f"Não consegui salvar nesta pasta: {e}")
        da_busca = (ID_ATUAL, busca.RESULTADO_URL)

    if link:
        try:
            teste = busca.baixar_todos_atletas()
        except Exception as e:
            teste = {"ok": False, "mensagem": f"Erro na busca automática: {e}"}
        achou = bool(teste.get("ok") and teste.get("atletas"))
        mensagem = "Link salvo. " + teste.get("mensagem", "")
        if not achou:
            mensagem += " Confira o link; se a prova ainda não foi publicada, busque de novo mais tarde."
    else:
        achou, mensagem = True, "Sem link: digite nome e tempo na mão."
    if backup:
        mensagem += f" Os atletas baixados com o link anterior estão guardados em {backup}."
    with trava:
        atual = (ID_ATUAL, busca.RESULTADO_URL) == da_busca
        return jsonify({"ok": True, "trocou": trocou, "mensagem": mensagem, "tipo": "bom" if achou else "atencao",
                        **(estado() if atual else {})})


# ---------------------------------------------------------------- corridas

@app.route("/corridas/usar", methods=["POST"])
def rota_usar_corrida():
    corpo = corpo_json() or {}
    id_ = str(corpo.get("id") or "")
    if id_ not in [c["id"] for c in listar_corridas()]:
        return erro("Não achei essa corrida.")
    with trava:
        mudou = id_ != ID_ATUAL
        try:
            usar_corrida(id_)
        except OSError as e:
            return erro(str(e))
        if mudou:  # nunca devolve ao painel o último atleta (ou o teste) da outra vez que esta corrida foi usada
            DADOS.update(DADOS_VAZIOS)
            try:
                gravar_json(arq("dados_atleta.json"), DADOS)
            except OSError:
                pass
    return jsonify({"ok": True, "mensagem": "Corrida trocada. O painel já mostra a arte dela, sem atleta.", **estado()})


@app.route("/corridas/nova", methods=["POST"])
def rota_nova_corrida():
    corpo = corpo_json() or {}
    nome = re.sub(r"\s+", " ", str(corpo.get("nome") or "")).strip()[:80]
    if not nome:
        return erro("Dê um nome para a corrida.")
    if any(c["nome"].casefold() == nome.casefold() for c in listar_corridas()):
        return erro("Já existe uma corrida com esse nome. Use outro (por exemplo, com o ano).")
    try:
        with trava:
            if corpo.get("copiar") and de_outra_corrida(corpo):
                return erro(MUDOU)
            id_ = nova_corrida(nome, ID_ATUAL if corpo.get("copiar") else "")
            usar_corrida(id_)
    except OSError as e:
        return erro(f"Não consegui criar a pasta da corrida: {e}")
    return jsonify({"ok": True, "mensagem": "Corrida criada e em uso. Agora coloque o link e a arte.", **estado()})


@app.route("/corridas/nome", methods=["POST"])
def rota_nome_corrida():
    corpo = corpo_json() or {}
    nome = re.sub(r"\s+", " ", str(corpo.get("nome") or "")).strip()[:80]
    if not nome:
        return erro("O nome não pode ficar vazio.")
    with trava:
        if de_outra_corrida(corpo):
            return erro(MUDOU)
        c = ler_corrida(ID_ATUAL)
        c["nome"] = nome
        try:
            salvar_corrida(c)
        except OSError as e:
            return erro(f"Não consegui salvar nesta pasta: {e}")
        busca.NOME_CORRIDA = nome
        return jsonify({"ok": True, "mensagem": "Nome salvo.", **estado()})


@app.route("/tema", methods=["POST"])
def trocar_tema():
    """Tema claro ou escuro do painel. Vale na hora, em toda arte que tiver a versão escura."""
    corpo = corpo_json()
    if corpo is None:
        return erro("Pedido inválido.", 400)
    tema = str(corpo.get("tema") or "")
    if tema not in TEMAS:
        return erro("Tema inválido.", 400)
    with trava:
        if de_outra_corrida(corpo):
            return erro(MUDOU)
        DADOS["tema"] = tema
        aviso = ""
        try:
            gravar_json(arq("dados_atleta.json"), DADOS)
        except (OSError, ValueError) as e:
            aviso = f"O tema mudou no painel, mas não consegui gravar na pasta da corrida. Se o operador for fechado, volta o tema anterior. ({e})"
        return jsonify({"ok": True, "aviso": aviso, "dados": {**DADOS, "corrida": ID_ATUAL, "versao": VERSAO}})


# ---------------------------------------------------------------- arte do painel

SEM_ARTE = "Essa arte não existe mais nesta corrida. Atualize esta tela (F5)."


def _guardar_anterior(p: Path, c: Dict[str, Any], base: str = "fundo") -> None:
    """Antes de trocar a arte, deixa a anterior guardada na pasta da corrida."""
    if (p / "corrida.json").is_file():
        shutil.copy2(p / "corrida.json", p / "corrida.anterior.json")
    if c["fundo"]:
        ext = Path(c["fundo"]).suffix
        copia = p / f"{base}.copiando{ext}"
        shutil.copy2(p / c["fundo"], copia)  # copia: a arte em uso só sai quando a nova já entrou
        _trocar(copia, p / f"{base}.anterior{ext}")
        for velho in p.glob(f"{base}.anterior.*"):
            if velho.suffix != ext:
                try:
                    velho.unlink()
                except OSError:
                    pass


def _trocar(origem: Path, destino: Path) -> None:
    """os.replace com as mesmas tentativas do gravar_json (arquivo preso por um instante)."""
    for _ in range(8):
        try:
            os.replace(origem, destino)
            return
        except PermissionError:
            time.sleep(0.05)
    os.replace(origem, destino)


PRESO = "Outro programa está usando o arquivo corrida.json desta corrida. Nada foi alterado: tente de novo."
lendo_pptx = threading.Lock()  # uma leitura de PowerPoint por vez (os arquivos de trabalho têm nome fixo)
OCUPADO = "Já tem um PowerPoint sendo lido. Espere terminar (uns 30 segundos), atualize a tela (F5) e confira."


def _resumo(achados: List[str]) -> str:
    nomes = {"nome": "nome", "tempo": "tempo", "colocacao": "colocação"}
    sim = [nomes[k] for k in ("nome", "tempo", "colocacao") if k in achados]
    nao = [nomes[k] for k in ("nome", "tempo", "colocacao") if k not in achados]
    if not sim:
        return "Arte recebida. Não achei textos de nome, tempo ou colocação: arraste as caixas para o lugar certo."
    texto = "Arte recebida. Achei onde vai: " + ", ".join(sim) + "."
    if nao:
        texto += " Não achei: " + ", ".join(nao) + " (ative e posicione, se a arte tiver)."
    return texto


def importar_pptx(id_: str, caminho: Path, slide: int, atribuicoes: Optional[Dict[str, str]], manter: bool = False, guardar: bool = True, arte: str = ""):
    """Lê o PowerPoint, gera o fundo sem os textos que mudam e guarda onde cada um fica."""
    p = pasta(id_)
    if modelo_pptx is None:
        return erro(ERRO_PPTX + " Envie a arte como imagem (.png).")
    saida = p / "importando"
    saida.mkdir(exist_ok=True)
    try:
        r = modelo_pptx.importar(str(caminho), str(saida), slide=slide, atribuicoes=atribuicoes)
    except Exception as e:
        r = {"ok": False, "mensagem": f"Não consegui ler o PowerPoint: {e}"}
    if not r.get("ok") or not r.get("fundo"):
        return erro(r.get("mensagem") or "Não consegui ler o PowerPoint.", avisos=r.get("avisos") or [])

    ext = Path(r["fundo"]).suffix.lower().replace(".jpeg", ".jpg")
    with trava:
        if id_ != ID_ATUAL:
            return erro("A corrida em uso mudou enquanto o PowerPoint era lido. Nada foi trocado: confira a corrida e envie a arte de novo.")
        c = ler_corrida(id_)
        if c.get("preso"):
            return erro(PRESO)
        a = achar_arte(c, arte)
        if a is None:
            return erro(SEM_ARTE)
        try:
            salvar_corrida(c)  # se o corrida.json não grava, para aqui: a arte ainda não mudou
            original = original_pptx(p, arte)
            if caminho != original:
                _trocar(caminho, original)  # primeiro o que mais falha (arquivo aberto no PowerPoint); a arte ainda não mudou
            if guardar:  # "Aplicar" e troca de slide não passam por cima do backup de antes do PowerPoint
                _guardar_anterior(p, a, base_arte(arte))
            _trocar(saida / r["fundo"], p / f"{base_arte(arte)}{ext}")
        except OSError as e:
            return erro(f"Não consegui salvar a arte nesta pasta (a arte de antes continua valendo): {e}")
        achados = {k: v for k, v in (r.get("campos") or {}).items() if k in CAMPOS and isinstance(v, dict)}
        linhas = [{"indice": l.get("indice"), "texto": str(l.get("texto") or "")[:120], "campo": l.get("campo")}
                  for l in (r.get("linhas") or []) if isinstance(l, dict)][:60]
        velho = a["pptx"] if isinstance(a["pptx"], dict) else {}
        mesmo = manter and velho.get("slide") == int(r.get("slide") or slide)
        antes = {l.get("campo"): l.get("indice") for l in (velho.get("linhas") or []) if isinstance(l, dict) and l.get("campo") in CAMPOS} if mesmo else {}
        agora = {l["campo"]: l["indice"] for l in linhas if l["campo"] in CAMPOS}
        if achados:
            for k in CAMPOS:
                if k in achados and k in antes and antes[k] == agora.get(k):
                    continue  # mesma linha de antes: ficam os ajustes ja salvos
                if k not in achados and mesmo and k not in antes:
                    continue  # nunca veio do PowerPoint: fica como o operador deixou
                if k in achados:
                    # O que veio do PowerPoint manda; o resto fica no padrão simples (sem "LUGAR" etc.).
                    a["campos"][k] = limpar_campo(k, {"sufixo": "", "escalaExtra": 1, "linhas": 1, **achados[k], "ativo": True})
                elif k != "nome":  # o nome nunca sai do painel sozinho
                    a["campos"][k]["ativo"] = False
        a["fundo"] = f"{base_arte(arte)}{ext}"
        a["pptx"] = {"slides": int(r.get("slides") or 1), "slide": int(r.get("slide") or slide), "linhas": linhas}
        try:
            salvar_corrida(c)
        except OSError as e:
            return erro(f"A arte entrou, mas não consegui salvar a posição dos textos: {e}")
        sem_nome = "nome" not in achados
        mensagem = _resumo(list(achados)) + (" O NOME não foi achado: arraste a caixa do nome para o lugar e salve." if sem_nome and achados else "")
        return jsonify({"ok": True, "mensagem": mensagem, "tipo": "atencao" if sem_nome else "bom", "avisos": r.get("avisos") or [], "arte_de": id_, **estado()})


def tipo_de_imagem(f) -> str:
    """Extensão pelo que o arquivo é de verdade, não pelo nome (PNG salvo como .jpg é comum). "" se não for imagem."""
    inicio = f.stream.read(16)
    f.stream.seek(0)
    return next((e for e in (".png", ".jpg", ".webp")
                 if inicio.startswith(IMAGENS[e]) and (e != ".webp" or inicio[8:12] == b"WEBP")), "")


@app.route("/arte", methods=["POST"])
def enviar_arte():
    f = request.files.get("arquivo")
    if not f or not f.filename:
        return erro("Escolha um arquivo.")
    ext = Path(f.filename).suffix.lower()
    with trava:
        id_ = ID_ATUAL
        if de_outra_corrida(request.form):
            return erro(MUDOU)
        arte = str(request.form.get("arte") or "")
        if achar_arte(ler_corrida(id_), arte) is None:
            return erro(SEM_ARTE)
    # tema=escuro: o arquivo é a versão escura desta arte (só imagem; os textos ficam onde já estão).
    tema = str(request.form.get("tema") or "")
    if tema not in TEMAS:
        return erro("Tema inválido.", 400)
    base, chave = base_arte(arte) + ("-escuro" if tema else ""), "fundo_escuro" if tema else "fundo"
    p = pasta(id_)
    try:
        if ext == ".pptx" and tema:
            return erro("A versão escura entra como imagem (.png ou .jpg). No PowerPoint, exporte o slide escuro como imagem e envie.")
        if ext == ".pptx":
            if modelo_pptx is None:
                return erro(ERRO_PPTX + " Envie a arte como imagem (.png).")
            if not lendo_pptx.acquire(blocking=False):
                return erro(OCUPADO)
            try:
                recebido = p / "arte-recebida.pptx"
                f.save(recebido)
                return importar_pptx(id_, recebido, 1, None, arte=arte)
            finally:
                lendo_pptx.release()
        if ext in IMAGENS:
            ext = tipo_de_imagem(f)
            if not ext:
                return erro("Esse arquivo não é uma imagem de verdade. Exporte de novo como PNG ou JPG.")
            recebido = p / f"{base}.recebido{ext}"
            f.save(recebido)
            with trava:
                if id_ != ID_ATUAL:
                    return erro("A corrida em uso mudou enquanto a imagem era enviada. Nada foi trocado: envie de novo.")
                c = ler_corrida(id_)
                if c.get("preso"):
                    return erro(PRESO)
                a = achar_arte(c, arte)
                if a is None:
                    return erro(SEM_ARTE)
                salvar_corrida(c)  # se o corrida.json não grava, para aqui: a arte ainda não mudou
                _guardar_anterior(p, {"fundo": a[chave]}, base)
                _trocar(recebido, p / f"{base}{ext}")
                a[chave] = f"{base}{ext}"
                if not tema:
                    a["pptx"] = None
                salvar_corrida(c)
                return jsonify({"ok": True, "avisos": [], **estado(),
                                "mensagem": "Versão escura recebida. No operador, o botão Escuro já usa esta imagem." if tema
                                else "Imagem recebida. Confira na prévia se as caixas dos textos estão no lugar."})
    except OSError as e:
        return erro(f"Não consegui salvar a arte nesta pasta: {e}")
    if ext == ".ppt":
        return erro("Esse é um PowerPoint antigo (.ppt). Abra no PowerPoint, salve como .pptx e envie de novo.")
    return erro("Envie um PowerPoint (.pptx) ou uma imagem (.png ou .jpg).")


@app.route("/arte/escuro/tirar", methods=["POST"])
def tirar_escuro():
    """A arte deixa de ter versão escura (no tema escuro ela aparece como no claro). O arquivo continua na pasta."""
    corpo = corpo_json() or {}
    with trava:
        if de_outra_corrida(corpo):
            return erro(MUDOU)
        c = ler_corrida(ID_ATUAL)
        if c.get("preso"):
            return erro(PRESO)
        a = achar_arte(c, str(corpo.get("arte") or ""))
        if a is None:
            return erro(SEM_ARTE)
        a["fundo_escuro"] = ""
        try:
            salvar_corrida(c)
        except OSError as e:
            return erro(f"Não consegui salvar nesta pasta: {e}")
        return jsonify({"ok": True, "avisos": [], "mensagem": "Versão escura tirada desta arte. O arquivo dela continua na pasta da corrida.", **estado()})


@app.route("/logo", methods=["POST"])
def enviar_logo():
    """Imagem da logo móvel (uma por corrida). Liga a caixa da logo na arte que está aberta no Configurar."""
    f = request.files.get("arquivo")
    if not f or not f.filename:
        return erro("Escolha um arquivo.")
    with trava:
        id_ = ID_ATUAL
        if de_outra_corrida(request.form):
            return erro(MUDOU)
        arte = str(request.form.get("arte") or "")
        if achar_arte(ler_corrida(id_), arte) is None:
            return erro(SEM_ARTE)
    ext = tipo_de_imagem(f)
    if not ext:
        return erro("A logo precisa ser uma imagem (.png ou .jpg). PNG com fundo transparente fica melhor.")
    p = pasta(id_)
    try:
        recebido = p / f"logo.recebido{ext}"
        f.save(recebido)
        with trava:
            if id_ != ID_ATUAL:
                return erro("A corrida em uso mudou enquanto a logo era enviada. Nada foi trocado: envie de novo.")
            c = ler_corrida(id_)
            if c.get("preso"):
                return erro(PRESO)
            a = achar_arte(c, arte)
            if a is None:
                return erro(SEM_ARTE)
            salvar_corrida(c)  # se o corrida.json não grava, para aqui: a logo ainda não mudou
            _trocar(recebido, p / f"logo{ext}")
            c["logo"] = f"logo{ext}"
            a["campos"]["logo"]["ativo"] = True
            salvar_corrida(c)
            return jsonify({"ok": True, "avisos": [], **estado(),
                            "mensagem": "Logo recebida. Arraste a caixa Logo para o lugar e clique em Salvar ajustes."})
    except OSError as e:
        return erro(f"Não consegui salvar a logo nesta pasta: {e}")


@app.route("/arte/linhas", methods=["POST"])
def reler_arte():
    """O operador corrigiu qual texto é o nome, o tempo ou a colocação (ou trocou de slide)."""
    corpo = corpo_json() or {}
    with trava:
        id_ = ID_ATUAL
        if de_outra_corrida(corpo):
            return erro(MUDOU)
        arte = str(corpo.get("arte") or "")
        if achar_arte(ler_corrida(id_), arte) is None:
            return erro(SEM_ARTE)
    original = original_pptx(pasta(id_), arte)
    if not original.is_file():
        return erro("Envie o PowerPoint de novo.")
    bruto = corpo.get("atribuicoes") if isinstance(corpo.get("atribuicoes"), dict) else {}
    atribuicoes = {str(k): str(v) for k, v in bruto.items() if str(v) in ("nome", "tempo", "colocacao", "nenhum")}
    if not lendo_pptx.acquire(blocking=False):
        return erro(OCUPADO)
    try:
        return importar_pptx(id_, original, int(_num(corpo.get("slide"), 1, 1, 999)), atribuicoes, manter=True, guardar=False, arte=arte)
    finally:
        lendo_pptx.release()


@app.route("/artes/nova", methods=["POST"])
def rota_nova_arte():
    """Mais uma arte para esta corrida. Começa igual à genérica; depois é só enviar o arquivo dela."""
    corpo = corpo_json() or {}
    nome = re.sub(r"\s+", " ", str(corpo.get("nome") or "")).strip()[:60]
    if not nome:
        return erro("Dê um nome para a arte.")
    with trava:
        if de_outra_corrida(corpo):
            return erro(MUDOU)
        c, p = ler_corrida(ID_ATUAL), pasta(ID_ATUAL)
        if any(a["nome"].casefold() == nome.casefold() for a in c["artes"]):
            return erro("Já existe uma arte com esse nome nesta corrida.")
        if len(c["artes"]) >= MAX_ARTES:
            return erro(f"Esta corrida já tem {MAX_ARTES} artes. Apague uma antes de criar outra.")
        base = re.sub(r"(-escuro)+$", "", criar_id(nome)[:30].strip("-")) or "arte"
        id_, n = base, 2
        # Arte apagada deixa o arquivo na pasta: o número seguinte evita passar por cima dele.
        while achar_arte(c, id_) or any(p.glob(f"arte-{id_}.*")):
            id_, n = f"{base}-{n}", n + 1
        nova = {"id": id_, "nome": nome, "lugar": corpo.get("lugar") if corpo.get("lugar") in LUGARES_ARTE else "",
                "fundo": "", "fundo_escuro": "", "campos": c["campos"], "pptx": None}
        try:
            for chave, fim in (("fundo", ""), ("fundo_escuro", "-escuro")):
                if c[chave]:
                    nova[chave] = f"arte-{id_}{fim}{Path(c[chave]).suffix}"
                    shutil.copy2(p / c[chave], p / nova[chave])
            if nova["lugar"]:  # cada colocação só tem uma arte no automático
                for a in c["artes"]:
                    if a["lugar"] == nova["lugar"]:
                        a["lugar"] = ""
            c["artes"].append(nova)
            salvar_corrida(c)
        except OSError as e:
            return erro(f"Não consegui salvar nesta pasta: {e}")
        return jsonify({"ok": True, "arte": id_, "mensagem": "Arte criada, igual à genérica. Agora envie o arquivo dela.", **estado()})


@app.route("/artes/apagar", methods=["POST"])
def rota_apagar_arte():
    """Tira a arte da lista. O arquivo dela continua na pasta da corrida."""
    corpo = corpo_json() or {}
    with trava:
        if de_outra_corrida(corpo):
            return erro(MUDOU)
        c = ler_corrida(ID_ATUAL)
        arte = str(corpo.get("arte") or "")
        if not arte or not achar_arte(c, arte):
            return erro(SEM_ARTE)
        c["artes"] = [a for a in c["artes"] if a["id"] != arte]
        try:
            salvar_corrida(c)
            if DADOS["arte"] == arte:
                DADOS["arte"] = ""
                gravar_json(arq("dados_atleta.json"), DADOS)
        except OSError as e:
            return erro(f"Não consegui salvar nesta pasta: {e}")
        return jsonify({"ok": True, "mensagem": "Arte tirada da lista. O arquivo dela continua na pasta da corrida.", **estado()})


@app.route("/campos", methods=["POST"])
def salvar_campos():
    corpo = corpo_json() or {}
    campos = corpo.get("campos")
    if not isinstance(campos, dict):
        return erro("Pedido inválido.", 400)
    with trava:
        if corpo.get("corrida") not in (None, ID_ATUAL):
            return erro("A corrida em uso mudou em outra aba. Atualize esta tela (F5).")
        c = ler_corrida(ID_ATUAL)
        a = achar_arte(c, str(corpo.get("arte") or ""))
        if a is None:
            return erro(SEM_ARTE)
        a["campos"] = limpar_campos(campos)
        try:
            salvar_corrida(c)
        except OSError as e:
            return erro(f"Não consegui salvar nesta pasta: {e}")
        return jsonify({"ok": True, "mensagem": "Ajustes salvos. O painel já está com eles.", **estado()})


@app.errorhandler(413)
def grande_demais(_):
    return erro("Arquivo grande demais (o limite é 400 MB).", 413)


@app.errorhandler(Exception)
def qualquer_erro(e):
    # A tela sempre recebe uma resposta que ela sabe mostrar.
    from werkzeug.exceptions import HTTPException
    if isinstance(e, HTTPException):
        return erro(e.description or "Pedido inválido.", e.code or 500)
    app.logger.exception("erro inesperado")
    return erro(f"Erro inesperado: {e}", 500)


try:
    iniciar()
except OSError as e:
    print("\nNão consegui gravar na pasta do operador:\n  ", e)
    print("A pasta (ou um arquivo dela) está protegida contra gravação. Copie a pasta inteira do operador para")
    print("Downloads, tire o 'Somente leitura' nas Propriedades da pasta e abra de novo.")
    sys.exit(1)

def porta_em_uso(porta: int) -> bool:
    """No Windows dois programas conseguem abrir a mesma porta sem erro, e o navegador
    continua falando com o que abriu primeiro. Por isso a conferência antes de subir."""
    try:
        with socket.create_connection(("127.0.0.1", porta), timeout=1):
            return True
    except OSError:
        return False


if __name__ == "__main__":
    PORTA = 5000
    if porta_em_uso(PORTA):
        print(f"\nJá existe um operador aberto neste computador (porta {PORTA}).")
        print("Feche a outra janela preta do operador (a antiga, se for o caso) e abra esta de novo.")
        try:
            input("\nAperte Enter para fechar.")
        except EOFError:
            pass
        sys.exit(1)
    print("Corrida em uso:", ID_ATUAL, "| link:", busca.RESULTADO_URL or "NENHUM")
    print(f"Operador: http://127.0.0.1:{PORTA}   Painel: http://127.0.0.1:{PORTA}/painel")
    if os.environ.get("OPERADOR_ABRIR") == "1":  # o iniciar-operador.bat pede para abrir o navegador
        import webbrowser
        threading.Timer(1.5, webbrowser.open, [f"http://127.0.0.1:{PORTA}"]).start()
    app.run(host="127.0.0.1", port=PORTA, debug=False, threaded=True)
