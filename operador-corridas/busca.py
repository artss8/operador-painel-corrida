"""Busca de atletas nos sites de resultado (RaceTag, ChipTiming, Open Results, GoTrilha ou, nos outros, pelo navegador).

Este arquivo é a busca que já rodou nas corridas anteriores, sem mudança de comportamento.
O app.py coloca em RESULTADO_URL o link da corrida em uso antes de chamar baixar_todos_atletas().
"""
import html
import json
import re
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from typing import Dict, Any, List, Optional, Tuple

RESULTADO_URL = ""
# Nome da corrida em uso (o app.py preenche). Serve para achar a prova quando o link é o da
# página geral do cronometrista no RaceTag, antes de a prova ter link próprio.
NOME_CORRIDA = ""


def limpar_linha(linha: str) -> str:
    return re.sub(r"\s+", " ", linha).strip()


def parece_linha_de_categoria_ou_sistema(valor: str) -> bool:
    v = valor.strip().lower()
    if not v:
        return True

    invalidos_exatos = {
        "resultados", "atletas", "live", "ao vivo", "mapa", "procurar um atleta",
        "nome ou número", "nome ou número de peito", "idioma", "powered by wiclax",
        "masculino", "feminino", "geral", "categoria", "equipe", "clube", "sexo"
    }
    if v in invalidos_exatos:
        return True

    # Ex.: 5KM GERAL MAS5, 18-29MAS, 5KM GF, 10KM FEM, etc.
    padroes_categoria = [
        r"\b\d+\s*km\b",
        r"\bgeral\b",
        r"\bmas\d*\b",
        r"\bfem\d*\b",
        r"\b\d{2}\s*-\s*\d{2}\s*mas\b",
        r"\b\d{2}\s*-\s*\d{2}\s*fem\b",
    ]
    return any(re.search(padrao, v) for padrao in padroes_categoria)


def parece_nome_de_atleta(valor: str, codigo: str, tempo_regex: re.Pattern) -> bool:
    v = valor.strip()
    if not v:
        return False
    if re.fullmatch(r"#?" + re.escape(codigo), v):
        return False
    if re.fullmatch(r"\d+[\.]?", v):
        return False
    if tempo_regex.search(v):
        return False
    if parece_linha_de_categoria_ou_sistema(v):
        return False
    # Nome precisa ter letras. Isso evita ranking, colocação e número soltos.
    if not re.search(r"[A-Za-zÀ-ÿ]", v):
        return False
    return True


def formatar_tempo_hhmmss(tempo: str) -> str:
    """Converte um tempo no formato H:MM:SS(.fff) para MM:SS (sem a parte de horas;
    se passar de 59 minutos, os minutos continuam somando normalmente, ex.: 75:32)."""
    tempo = (tempo or "").strip()
    if not tempo:
        return ""
    m = re.match(r"(\d{1,2}):(\d{2}):(\d{2})", tempo)
    if not m:
        return tempo
    horas, minutos, segundos = (int(x) for x in m.groups())
    total_minutos = horas * 60 + minutos
    return f"{total_minutos:02d}:{segundos:02d}"


def extrair_atletas_de_linhas(linhas_dom) -> Dict[str, Dict[str, str]]:
    """
    Converte todas as linhas da tabela (inscritos ou resultado) em um dicionário {codigo: atleta}.

    Não assume colunas fixas, porque o site de inscritos (NUM., NOME, EQUIPE, FX.ET.,
    sem posição e sem tempo) e o site de resultado (COLOC./CL.FX.ET., NUM., NOME,
    EQUIPE, FX.ET., [CL.GERAL ou RITMO], LIQUIDO) têm layouts diferentes. Em vez de
    depender de posições fixas, procura a primeira célula só com números (o código)
    cuja célula seguinte parece um nome de atleta, e a partir daí procura o tempo.

    Quando há mais de um valor em formato de tempo na linha (ex.: RITMO = ritmo por km
    e LIQUIDO = tempo final da prova), usa o ÚLTIMO, pois no site da apuração de tempos
    a coluna LIQUIDO (tempo oficial) sempre vem depois da coluna RITMO.
    """
    tempo_regex = re.compile(r"(?<![+\d])\b\d{1,2}:\d{2}:\d{2}(?:[\.,]\d{1,3})?\b")
    atletas: Dict[str, Dict[str, str]] = {}

    for celulas in linhas_dom or []:
        itens = [limpar_linha(str(c or "")) for c in (celulas or []) if limpar_linha(str(c or ""))]
        if len(itens) < 2:
            continue

        codigo = None
        nome = ""
        idx_nome = -1
        for i, item in enumerate(itens[:-1]):
            if re.fullmatch(r"\d+", item) and parece_nome_de_atleta(itens[i + 1], item, tempo_regex):
                codigo = item
                nome = _formatar_nome_atleta(itens[i + 1])
                idx_nome = i + 1
                break

        if codigo is None:
            continue

        tempo = ""
        for item in reversed(itens[idx_nome + 1:]):
            m = tempo_regex.search(item)
            if m:
                tempo = formatar_tempo_hhmmss(m.group(0).replace(",", "."))
                break

        atletas[codigo] = {
            "nome": nome,
            "tempo": tempo,
            "trecho": "Linha da tabela:\n" + "\n".join(itens)
        }

    return atletas


CHIPTIMING_URL_RE = re.compile(
    r"https?://(?P<sub>[\w-]+)\.chiptiming\.com\.br/resultados/(?P<ano>\d{4})/(?P<slug>[\w-]+)",
    re.IGNORECASE,
)


def _chiptiming_config() -> Optional[Dict[str, str]]:
    """Se RESULTADO_URL for uma página de resultado do ChipTiming, extrai os dados
    necessários (subdomínio/ano/slug do evento) para chamar a API JSON deles direto,
    em vez de depender de raspagem de tela (mais rápido e não quebra com mudança de layout)."""
    m = CHIPTIMING_URL_RE.search(RESULTADO_URL)
    if not m:
        return None
    return {"sub": m.group("sub"), "ano": m.group("ano"), "slug": m.group("slug")}


def _formatar_nome_atleta(nome: str) -> str:
    """Reduz o nome completo a primeiro + último nome (ex.: 'Gabriela Maria Balista
    Ferreira' -> 'Gabriela Ferreira'), pra caber melhor no painel."""
    nome = (nome or "").strip().title()
    partes = nome.split()
    if len(partes) <= 1:
        return nome
    return f"{partes[0]} {partes[-1]}"


def baixar_todos_atletas_chiptiming(cfg: Dict[str, str]) -> Dict[str, Any]:
    """
    Busca todos os resultados publicados de um evento no ChipTiming via API JSON oficial
    deles (a mesma que a página de resultados usa por baixo dos panos). Como o evento pode
    ainda não ter resultados publicados (prova não aconteceu / ainda está sendo apurada),
    isso é tratado como sucesso com 0 atletas, não como erro.
    """
    base = f"https://{cfg['sub']}.chiptiming.com.br/api/v1/resultados/{cfg['ano']}/{cfg['slug']}"
    atletas: Dict[str, Dict[str, str]] = {}
    nome_evento = ""
    pagina = 1
    total_paginas = 1

    try:
        while pagina <= total_paginas:
            params = {
                "nome": "", "genero": "", "distanciaId": "", "faixaEtaria": "",
                "tipoClassificacao": "Geral", "pagina": pagina, "limite": 1000,
            }
            url = base + "?" + urllib.parse.urlencode(params)
            req = urllib.request.Request(url, headers={"Accept": "application/json", "User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=20) as resp:
                dados = json.loads(resp.read().decode("utf-8"))

            nome_evento = (dados.get("evento") or {}).get("nomeOficial", "") or nome_evento
            total_paginas = max(1, int(dados.get("totalPaginas") or 1))

            for r in dados.get("resultados", []) or []:
                codigo = str(r.get("numeroPeito") or "").strip()
                if not codigo:
                    continue
                atletas[codigo] = {
                    "nome": _formatar_nome_atleta(r.get("nomeAtleta")),
                    "tempo": formatar_tempo_hhmmss(r.get("tempoLiquido") or ""),
                    "trecho": (
                        f"ChipTiming - {nome_evento}\n"
                        f"Número: {codigo}\n"
                        f"Nome: {r.get('nomeAtleta', '')}\n"
                        f"Tempo líquido: {r.get('tempoLiquido', '')}\n"
                        f"Tempo bruto: {r.get('tempoBruto', '')}\n"
                        f"Pace: {r.get('pace', '')}\n"
                        f"Colocação geral: {r.get('posicaoGeral', '')}"
                    ),
                }
            pagina += 1

        if atletas:
            mensagem = f"{len(atletas)} atletas encontrados no resultado."
        else:
            mensagem = "O site ainda não publicou resultados dessa prova (nenhum atleta com tempo ainda)."
        return {"ok": True, "mensagem": mensagem, "atletas": atletas}
    except urllib.error.URLError as e:
        return {"ok": False, "mensagem": f"Erro ao acessar o site de resultados: {e}", "atletas": {}}
    except Exception as e:
        return {"ok": False, "mensagem": f"Erro na busca automática: {e}", "atletas": {}}


RACETAG_URL_RE = re.compile(
    r"https?://(?P<host>resultados\.racetag\.com\.br)/(?P<org>[\w-]+)/?(?:index\.html)?(?:\?[^#\s]*)?#/(?P<link>[\w-]+)",
    re.IGNORECASE,
)
# Página geral do cronometrista (sem prova no fim): .../clutchesportes/ ou .../clutchesportes/#/
RACETAG_GERAL_RE = re.compile(
    r"https?://(?P<host>resultados\.racetag\.com\.br)/(?P<org>[\w-]+)/?(?:index\.html)?(?:\?[^#\s]*)?(?:#/?)?\s*$",
    re.IGNORECASE,
)


def _racetag_config() -> Optional[Dict[str, str]]:
    """Se RESULTADO_URL for uma página do RaceTag (ex.: .../clutchesportes/#/nome-da-prova),
    extrai organizador e link da prova. O site do RaceTag lê arquivos JSON estáticos em
    /<org>/data/..., então dá pra baixar direto sem navegador."""
    m = RACETAG_URL_RE.search(RESULTADO_URL)
    if m:
        return {"base": f"https://{m.group('host')}/{m.group('org')}/data", "link": m.group("link")}
    # Sem a prova no link: ela é achada na lista do cronometrista, pelo nome da corrida ou pela data de hoje.
    m = RACETAG_GERAL_RE.match(RESULTADO_URL.strip())
    if m:
        return {"base": f"https://{m.group('host')}/{m.group('org')}/data", "link": ""}
    return None


_PALAVRAS_COMUNS = {"corrida", "corridas", "prova", "etapa", "circuito", "caminhada", "corre", "race", "running", "anos", "edicao"}


def _palavras(texto: str) -> set:
    """Palavras que identificam uma prova: sem acento, minúsculas, com 4 letras ou mais."""
    s = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode().lower()
    return {p for p in re.findall(r"[a-z]{4,}", s) if p not in _PALAVRAS_COMUNS}


def _racetag_achar_prova(eventos: List[Dict[str, Any]], hoje: str = "") -> Optional[Dict[str, Any]]:
    """Escolhe a prova na lista do cronometrista quando o link não diz qual é.

    Vale a prova de hoje (ou de ontem/amanhã) que tenha palavra do nome da corrida em uso; com duas
    palavras iguais vale até 60 dias de distância (mais que isso é a edição do ano passado); sem
    nome que bata, vale a única prova de hoje. No empate, fica a de nome mais parecido.
    """
    hoje = hoje or time.strftime("%Y-%m-%d")
    alvo = _palavras(NOME_CORRIDA)

    def dias(e: Dict[str, Any]) -> int:
        try:
            a, b = (time.mktime(time.strptime(d, "%Y-%m-%d")) for d in (str(e.get("startDate") or ""), hoje))
            return abs(int(round((a - b) / 86400)))
        except (ValueError, OverflowError):
            return 9999

    melhor, nota = None, (0, 0, 0)
    for e in eventos:
        iguais = len(alvo & _palavras(e.get("name")))
        if (iguais >= 2 and dias(e) <= 60) or (iguais == 1 and dias(e) <= 1):
            n = (iguais, -dias(e), -len(_palavras(e.get("name")) - alvo))  # "... Kids" perde para a prova principal
            if melhor is None or n > nota:
                melhor, nota = e, n
    if melhor:
        return melhor
    de_hoje = [e for e in eventos if str(e.get("startDate") or "") == hoje]
    return de_hoje[0] if len(de_hoje) == 1 else None


def _baixar_json(url: str) -> Any:
    req = urllib.request.Request(url, headers={"Accept": "application/json", "User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=20) as resp:
        return json.loads(resp.read().decode("utf-8"))


def baixar_todos_atletas_racetag(cfg: Dict[str, str]) -> Dict[str, Any]:
    """
    Busca o resultado no RaceTag. O results.json traz todos os inscritos desde antes da
    largada; o tempo só aparece em "tn" (líquido) / "tg" (bruto) quando o atleta cruza a
    chegada ("00:00:00.000" = sem tempo). Só entram no cache atletas que já têm tempo, para
    que quem ainda está correndo seja buscado de novo na próxima consulta.
    """
    try:
        sufixo = f"?ver={int(time.time())}"
        eventos = _baixar_json(f"{cfg['base']}/events.json{sufixo}") or []
        if cfg["link"]:
            evento = next((e for e in eventos if str(e.get("link", "")).lower() == cfg["link"].lower()), None)
            if not evento:
                return {"ok": False, "mensagem": f"Prova '{cfg['link']}' não encontrada no RaceTag.", "atletas": {}}
        else:
            evento = _racetag_achar_prova(eventos)
            if not evento:
                de_hoje = [e for e in eventos if str(e.get("startDate") or "") == time.strftime("%Y-%m-%d")]
                if len(de_hoje) > 1:
                    aviso = (f"O RaceTag do cronometrista tem {len(de_hoje)} provas de hoje e nenhuma com o nome da corrida em uso. "
                             "Abra a prova certa no site e cole o link dela em Trocar link.")
                    return {"ok": True, "mensagem": aviso, "sem_resultado": aviso, "atletas": {}}
                datas = sorted((str(e.get("startDate") or ""), str(e.get("name") or "")) for e in eventos)
                ultima = f' A mais nova lá é "{datas[-1][1]}", de {datas[-1][0]}.' if datas else ""
                aviso = ("A prova ainda não apareceu no RaceTag do cronometrista "
                         f"({len(eventos)} provas publicadas).{ultima} Busque de novo mais tarde.")
                return {"ok": True, "mensagem": aviso, "sem_resultado": aviso, "atletas": {}}

        resultados = _baixar_json(f"{cfg['base']}/{evento['id']}/results.json{sufixo}") or []
        sem_tempo = {"", "00:00:00.000", "00:00:00"}
        atletas: Dict[str, Dict[str, str]] = {}
        for r in resultados:
            codigo = str(r.get("n") or "").strip()
            liquido = str(r.get("tn") or "").strip()
            bruto = str(r.get("tg") or "").strip()
            tempo_bruto = liquido if liquido not in sem_tempo else bruto
            if not codigo:
                continue
            # Inscritos sem tempo também entram (com tempo vazio), para o operador já ver o
            # nome; a rota /buscar só grava no cache quem tem tempo.
            atletas[codigo] = {
                "nome": _formatar_nome_atleta(r.get("nm")),
                "tempo": formatar_tempo_hhmmss(tempo_bruto) if tempo_bruto not in sem_tempo else "",
                "trecho": (
                    f"RaceTag - {evento.get('name', '')}\n"
                    f"Número: {codigo}\n"
                    f"Nome: {r.get('nm', '')}\n"
                    f"Tempo líquido: {liquido}\n"
                    f"Tempo bruto: {bruto}\n"
                    f"Status: {r.get('s', '') or '-'}"
                ),
            }

        com_tempo = sum(1 for a in atletas.values() if a["tempo"])
        if com_tempo:
            mensagem = f"{com_tempo} atletas com tempo no resultado ({len(resultados)} inscritos)."
        else:
            mensagem = f"O site ainda não publicou tempos dessa prova ({len(resultados)} inscritos, nenhum com tempo)."
        if not cfg["link"]:  # o link não dizia a prova: o operador precisa ver qual foi escolhida
            mensagem = f'Prova escolhida no RaceTag: "{evento.get("name", "")}", de {evento.get("startDate", "")}. {mensagem}'
        # "prova": qual prova foi lida. Se ela mudar sem o link mudar, o que estava guardado era de outra corrida.
        return {"ok": True, "mensagem": mensagem, "atletas": atletas, "prova": str(evento["id"])}
    except urllib.error.URLError as e:
        return {"ok": False, "mensagem": f"Erro ao acessar o site de resultados: {e}", "atletas": {}}
    except Exception as e:
        return {"ok": False, "mensagem": f"Erro na busca automática: {e}", "atletas": {}}


# ---------------------------------------------------------------- agregadores (copiam do cronometrista)

def _baixar_texto(url: str) -> Tuple[int, str, str]:
    """(código HTTP, corpo, endereço final). Erro HTTP não vira exceção: volta com o código.
    O "Mozilla/5.0" é obrigatório: com o nome padrão do Python, o Cloudflare desses sites responde 403."""
    req = urllib.request.Request(url, headers={"Accept": "application/json, text/html", "User-Agent": "Mozilla/5.0"})
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            return resp.status, resp.read().decode("utf-8", "replace"), resp.geturl()
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode("utf-8", "replace"), url


OPENRESULTS_URL_RE = re.compile(r"https?://(?:www\.)?openresults\.run/evento/(?P<slug>[\w-]+)", re.IGNORECASE)
_OPENRESULTS_MEMO: Dict[str, Tuple[float, Dict[str, Any]]] = {}  # a prova inteira custa umas 15 páginas: vale por 20 segundos


def _openresults_config() -> Optional[Dict[str, str]]:
    m = OPENRESULTS_URL_RE.search(RESULTADO_URL)
    return {"slug": m.group("slug"), "url": f"https://openresults.run/evento/{m.group('slug')}/"} if m else None


def _openresults_linhas(pedaco: str) -> List[Dict[str, str]]:
    """Linhas <tr> que o Open Results devolve dentro do JSON. Com modalidade e categoria são 10 colunas
    (modalidade, col. na categoria, col. geral, categoria, número, nome, equipe, pace, tempo, gap); sem elas, 8."""
    linhas = []
    for tr in re.findall(r"(?s)<tr\b.*?</tr>", pedaco or ""):
        cs = []
        for c in re.findall(r"(?s)<td\b[^>]*>(.*?)</td>", tr):
            c = re.sub(r"(?s)<button.*?</button>", "", c)  # o botão "Salvar" fica dentro da célula do nome
            cs.append(limpar_linha(html.unescape(re.sub(r"<[^>]+>", " ", c))))
        if len(cs) == 10:
            mod, _, geral, cat, peito, nome, equipe, pace, tempo, _ = cs
        elif len(cs) == 8:
            mod = ""
            geral, cat, peito, nome, equipe, pace, tempo, _ = cs
        else:
            continue
        if re.fullmatch(r"\d+", peito) and nome:
            linhas.append({"modalidade": mod, "geral": geral, "categoria": cat, "peito": peito, "nome": nome,
                           "equipe": equipe, "pace": pace, "tempo": tempo})
    return linhas


def baixar_todos_atletas_openresults(cfg: Dict[str, str]) -> Dict[str, Any]:
    """Open Results (openresults.run): copia o resultado do cronometrista, às vezes no mesmo dia, às
    vezes dias depois. A página da prova só ganha a tabela quando o resultado entra; as linhas vêm
    de /ajax_resultados_evento.cfm, 100 por vez, uma lista por modalidade e por sexo."""
    memo = _OPENRESULTS_MEMO.get(cfg["url"])
    if memo and time.time() - memo[0] < 20:
        return memo[1]
    try:
        status, corpo, final = _baixar_texto(cfg["url"])
        if "/busca/" in final or status in (301, 302, 404):
            return {"ok": False, "atletas": {}, "mensagem": "Essa página não existe no Open Results (o endereço da prova pode ter mudado). Abra a prova no site e copie o link de novo."}
        if status != 200:
            return {"ok": False, "atletas": {}, "mensagem": f"O Open Results respondeu com erro {status}."}
        m = re.search(r'data-remote-url="([^"]+)"', corpo)
        if not m:
            aviso = "O Open Results ainda não publicou o resultado dessa prova. Ele copia do cronometrista e pode demorar. Busque de novo mais tarde."
            return {"ok": True, "mensagem": aviso, "sem_resultado": aviso, "atletas": {}}
        consulta = urllib.parse.parse_qs(urllib.parse.urlsplit(html.unescape(m.group(1))).query, keep_blank_values=True)
        id_evento = (consulta.get("id_evento") or [""])[0]
        # A modalidade tem de ir escrita igual à da página ("7k" e "7km" são diferentes para o site).
        modalidades: List[str] = []
        for achada in [urllib.parse.unquote(x) for x in re.findall(r'href="/evento/[^"?]+/\?modalidade=([^"&]+)"', corpo)] + consulta.get("modalidade", []):
            achada = html.unescape(achada)  # sem trocar "+" por espaço: "KIDS 6+" tem de ir como está
            if achada and achada not in modalidades:
                modalidades.append(achada)
        if not id_evento or not modalidades:
            return {"ok": False, "atletas": {}, "mensagem": "Não entendi a página do Open Results (o site mudou). Digite nome e tempo na mão."}

        atletas: Dict[str, Dict[str, str]] = {}
        for modalidade in modalidades:
            for sexo in ("M", "F"):
                inicio = 0
                for _ in range(80):  # 8000 atletas por lista: mais que isso é o site respondendo em círculo
                    q = urllib.parse.urlencode({"id_evento": id_evento, "modalidade": modalidade, "genero": sexo, "show_modalidade": 1,
                                                "show_categoria": 1, "offset": inicio, "limit": 100, "busca": ""})
                    status, corpo, _ = _baixar_texto(f"https://openresults.run/ajax_resultados_evento.cfm?{q}")
                    if status != 200:
                        return {"ok": False, "atletas": {}, "mensagem": f"O Open Results respondeu com erro {status} no meio da lista."}
                    d = {str(k).lower(): v for k, v in json.loads(corpo).items()}
                    if not d.get("ok"):
                        return {"ok": False, "atletas": {}, "mensagem": f"O Open Results recusou a busca: {d.get('error') or 'sem explicação'}."}
                    linhas = _openresults_linhas(str(d.get("html") or ""))
                    for l in linhas:
                        # O mesmo número pode estar em mais de uma modalidade: fica a primeira (a principal da página).
                        atletas.setdefault(l["peito"], {
                            "nome": _formatar_nome_atleta(l["nome"]),
                            "tempo": formatar_tempo_hhmmss(l["tempo"]),
                            "trecho": (f"Open Results - {l['modalidade'] or modalidade}\nNúmero: {l['peito']}\nNome: {l['nome']}\n"
                                       f"Tempo: {l['tempo']}\nPace: {l['pace']}\nColocação geral: {l['geral']}\n"
                                       f"Categoria: {l['categoria']}\nEquipe: {l['equipe'] or '-'}"),
                        })
                    if not d.get("hasmore") or not linhas:
                        break
                    inicio = int(float(d.get("nextoffset") or inicio + len(linhas)))
                    time.sleep(0.15)
        mensagem = (f"{len(atletas)} atletas encontrados no resultado (Open Results)." if atletas
                    else "O Open Results tem a página da prova, mas ainda sem nenhum atleta.")
        resultado = {"ok": True, "mensagem": mensagem, "atletas": atletas}
        _OPENRESULTS_MEMO.clear()
        _OPENRESULTS_MEMO[cfg["url"]] = (time.time(), resultado)
        return resultado
    except urllib.error.URLError as e:
        return {"ok": False, "mensagem": f"Erro ao acessar o site de resultados: {e}", "atletas": {}}
    except Exception as e:
        return {"ok": False, "mensagem": f"Erro na busca automática: {e}", "atletas": {}}


GOTRILHA_URL_RE = re.compile(r"https?://(?:www\.)?gotrilha\.com\.br/resultados/(?P<slug>[\w-]+)", re.IGNORECASE)
_GOTRILHA_MEMO: Dict[str, Tuple[float, Dict[str, Any]]] = {}  # dados da página da prova (315 KB): vale por 1 minuto


def _gotrilha_config() -> Optional[Dict[str, str]]:
    m = GOTRILHA_URL_RE.search(RESULTADO_URL)
    return {"slug": m.group("slug").lower(), "url": f"https://www.gotrilha.com.br/resultados/{m.group('slug')}"} if m else None


def _gotrilha_pagina(cfg: Dict[str, str]) -> Dict[str, Any]:
    """Dados que a página da prova traz embutidos: se o resultado já saiu, o código da prova
    ("tenant") e os primeiros colocados. Devolve {} se a página não tiver esses dados."""
    memo = _GOTRILHA_MEMO.get(cfg["url"])
    if memo and time.time() - memo[0] < 60:
        return memo[1]
    status, corpo, _ = _baixar_texto(cfg["url"])
    if status != 200:
        raise urllib.error.URLError(f"o GoTrilha respondeu com erro {status}")
    texto = ""
    for pedaco in re.findall(r'self\.__next_f\.push\(\[1,("(?:[^"\\]|\\.)*")\]\)', corpo):
        try:
            texto += json.loads(pedaco)
        except ValueError:
            pass
    dados: Dict[str, Any] = {}
    onde = texto.find('{"race":{')
    if onde >= 0:
        try:
            dados = json.JSONDecoder().raw_decode(texto[onde:])[0]
        except ValueError:
            dados = {}
    _GOTRILHA_MEMO.clear()
    _GOTRILHA_MEMO[cfg["url"]] = (time.time(), dados)
    return dados


def _gotrilha_tenant(cfg: Dict[str, str], dados: Dict[str, Any]) -> str:
    prova = dados.get("race") if isinstance(dados.get("race"), dict) else {}
    ano = str(dados.get("initialYear") or time.strftime("%Y"))
    por_ano = prova.get("tenantsByYear") if isinstance(prova.get("tenantsByYear"), dict) else {}
    # Sem o código na página (prova ainda em apuração), vale a mesma conta que o site faz com o endereço.
    return str(por_ano.get(ano) or prova.get("tenant") or re.sub(r"[^a-z0-9]", "_", cfg["slug"])[:42] + "_" + ano)


def baixar_gotrilha(cfg: Dict[str, str], codigo: str = "") -> Dict[str, Any]:
    """GoTrilha (gotrilha.com.br): copia o resultado do cronometrista depois da prova e não tem a
    lista inteira, só a busca de um número por vez. Com código, busca esse atleta; sem código
    (teste do link), diz se o resultado já saiu e traz os primeiros colocados que a página mostra."""
    try:
        dados = _gotrilha_pagina(cfg)
        prova = dados.get("race") if isinstance(dados.get("race"), dict) else {}
        estat = dados.get("raceStats") if isinstance(dados.get("raceStats"), dict) else {}
        publicado = bool(prova.get("hasOfficialResults") or estat)
        em_apuracao = ("O GoTrilha ainda não publicou o resultado dessa prova (está em apuração). Ele copia do "
                       "cronometrista e pode demorar horas. Busque de novo mais tarde ou digite na mão.")
        atletas: Dict[str, Dict[str, str]] = {}
        codigo = str(codigo or "").strip()
        if codigo:
            if not re.fullmatch(r"[\w-]{1,12}", codigo):
                return {"ok": True, "mensagem": "Número de peito inválido.", "atletas": {}}
            url = f"https://www.gotrilha.com.br/api/resultados/runner/{urllib.parse.quote(codigo)}?tenant={urllib.parse.quote(_gotrilha_tenant(cfg, dados))}"
            status, corpo, _ = _baixar_texto(url)
            if status == 429:
                return {"ok": False, "mensagem": "O GoTrilha pediu para esperar (muitas buscas seguidas). Tente de novo em um minuto.", "atletas": {}}
            if status not in (200, 404):
                return {"ok": False, "mensagem": f"O GoTrilha respondeu com erro {status}.", "atletas": {}}
            info = (json.loads(corpo).get("info") if status == 200 else None) or {}
            if str(info.get("bib") or "").strip() == codigo and info.get("fullname"):
                # "00:00:00" e "--:--:--" são o jeito de o site dizer "sem tempo": vale o primeiro tempo de verdade.
                tempo = next((x for x in (str(info.get(k) or "").strip() for k in ("netTime", "raceTime", "grossTime")) if re.search(r"[1-9]", x)), "")
                atletas[codigo] = {
                    "nome": _formatar_nome_atleta(info.get("fullname")),
                    "tempo": formatar_tempo_hhmmss(tempo) if tempo and info.get("isFinisher", True) else "",
                    "trecho": (f"GoTrilha - {info.get('raceName', '')}\nNúmero: {codigo}\nNome: {info.get('fullname', '')}\n"
                               f"Tempo líquido: {info.get('netTime', '')}\nTempo bruto: {info.get('grossTime', '')}\n"
                               f"Pace: {info.get('pace', '')}\nColocação geral: {info.get('rankScratch', '')}\n"
                               f"Categoria: {info.get('category', '')}\nSituação: {info.get('statusLabel', '') or '-'}"),
                }
                return {"ok": True, "mensagem": "Atleta encontrado no GoTrilha.", "atletas": atletas}
            if not publicado:
                return {"ok": True, "mensagem": em_apuracao, "sem_resultado": em_apuracao, "atletas": {}}
            return {"ok": True, "mensagem": "Esse número não está no resultado do GoTrilha.", "atletas": {}}
        if not publicado:
            return {"ok": True, "mensagem": em_apuracao, "sem_resultado": em_apuracao, "atletas": {}}
        # Teste do link: os primeiros colocados que a própria página traz provam que o resultado está lá.
        podios = estat.get("podiums") if isinstance(estat.get("podiums"), dict) else {}
        for distancia in podios.values():
            for sexo in ("male", "female"):
                for a in (distancia.get(sexo) or []) if isinstance(distancia, dict) else []:
                    if a.get("bib") and a.get("name"):
                        atletas[str(a["bib"])] = {"nome": _formatar_nome_atleta(a["name"]), "tempo": formatar_tempo_hhmmss(str(a.get("time") or "")),
                                                  "trecho": f"GoTrilha - {distancia.get('name', '')}\nNúmero: {a['bib']}\nNome: {a['name']}\nTempo: {a.get('time', '')}"}
        total = (estat.get("overall") or {}).get("totalFinishers") if isinstance(estat.get("overall"), dict) else None
        return {"ok": True, "atletas": atletas,
                "mensagem": f"O GoTrilha já tem o resultado{f' ({total} concluintes)' if total else ''}. A busca nele é número por número."}
    except urllib.error.URLError as e:
        return {"ok": False, "mensagem": f"Erro ao acessar o site de resultados: {e}", "atletas": {}}
    except Exception as e:
        return {"ok": False, "mensagem": f"Erro na busca automática: {e}", "atletas": {}}


def baixar_para(codigo: str, de_novo: bool = False) -> Dict[str, Any]:
    """O que a busca por número de peito chama. Site que só responde um número por vez (GoTrilha)
    busca só esse atleta; os outros baixam a prova inteira, como sempre.
    de_novo (botão "Atualizar tempo no site"): não aproveita nada baixado há pouco."""
    if de_novo:
        _OPENRESULTS_MEMO.clear()
        _GOTRILHA_MEMO.clear()
    cfg = _gotrilha_config()
    if cfg:
        return baixar_gotrilha(cfg, codigo)
    return baixar_todos_atletas()


def baixar_todos_atletas() -> Dict[str, Any]:
    """
    Carrega a página de resultados sem aplicar nenhum filtro de busca, para exibir a
    tabela completa (inscritos e, depois que a corrida acontecer, os tempos também).
    Atletas que ainda não tiverem tempo divulgado simplesmente ficam sem tempo no cache.
    """
    if not RESULTADO_URL:
        return {
            "ok": False,
            "mensagem": "Ainda não tem link de resultado. Coloque o link no topo da tela ou digite nome e tempo na mão.",
            "atletas": {}
        }

    chiptiming_cfg = _chiptiming_config()
    if chiptiming_cfg:
        return baixar_todos_atletas_chiptiming(chiptiming_cfg)

    racetag_cfg = _racetag_config()
    if racetag_cfg:
        return baixar_todos_atletas_racetag(racetag_cfg)

    openresults_cfg = _openresults_config()
    if openresults_cfg:
        return baixar_todos_atletas_openresults(openresults_cfg)

    gotrilha_cfg = _gotrilha_config()
    if gotrilha_cfg:
        return baixar_gotrilha(gotrilha_cfg)

    # Sites fora do ChipTiming (ex.: apuracaodetempos, g-live): mantém a raspagem
    # genérica por navegador que já usávamos antes.
    try:
        from playwright.sync_api import sync_playwright
    except Exception:
        return {
            "ok": False,
            "mensagem": "Playwright não instalado. Rode: pip install playwright && python -m playwright install chromium",
            "atletas": {}
        }

    try:
        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            # Viewport maior ajuda sites que renderizam tabela/colunas conforme a largura da tela.
            page = browser.new_page(viewport={"width": 1920, "height": 1080})
            page.goto(RESULTADO_URL, wait_until="networkidle", timeout=45000)
            page.wait_for_timeout(800)

            linhas_dom = page.evaluate(r"""
                () => {
                    const limpar = (s) => (s || '').replace(/\s+/g, ' ').trim();
                    const candidatos = [];
                    const seletoresLinha = [
                        'table tr',
                        '[role="row"]',
                        '.tabulator-row',
                        '.MuiDataGrid-row',
                        '.ag-row',
                        'tr'
                    ];

                    for (const sel of seletoresLinha) {
                        document.querySelectorAll(sel).forEach(row => {
                            let celulas = Array.from(row.querySelectorAll('th,td,[role="cell"],.tabulator-cell,.MuiDataGrid-cell,.ag-cell'))
                                .map(c => limpar(c.innerText))
                                .filter(Boolean);

                            if (celulas.length <= 1) {
                                celulas = row.innerText
                                    .split(/\n+|\t+/)
                                    .map(limpar)
                                    .filter(Boolean);
                            }

                            if (celulas.length) candidatos.push(celulas);
                        });
                    }

                    const vistos = new Set();
                    return candidatos.filter(c => {
                        const chave = c.join('|');
                        if (vistos.has(chave)) return false;
                        vistos.add(chave);
                        return true;
                    }).slice(0, 10000);
                }
            """)

            browser.close()

        atletas = extrair_atletas_de_linhas(linhas_dom)
        return {
            "ok": True,
            "mensagem": f"{len(atletas)} atletas encontrados no resultado.",
            "atletas": atletas
        }
    except Exception as e:
        return {
            "ok": False,
            "mensagem": f"Erro na busca automática: {e}",
            "atletas": {}
        }
