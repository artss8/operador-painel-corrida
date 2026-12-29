"""Busca de atletas nos sites de resultado (RaceTag, ChipTiming ou, nos outros, pelo navegador).

Este arquivo é a busca que já rodou nas corridas anteriores, sem mudança de comportamento.
O app.py coloca em RESULTADO_URL o link da corrida em uso antes de chamar baixar_todos_atletas().
"""
import json
import re
import time
import urllib.error
import urllib.parse
import urllib.request
from typing import Dict, Any, Optional

RESULTADO_URL = ""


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
    r"https?://(?P<host>resultados\.racetag\.com\.br)/(?P<org>[\w-]+)/?#/(?P<link>[\w-]+)",
    re.IGNORECASE,
)


def _racetag_config() -> Optional[Dict[str, str]]:
    """Se RESULTADO_URL for uma página do RaceTag (ex.: .../clutchesportes/#/nome-da-prova),
    extrai organizador e link da prova. O site do RaceTag lê arquivos JSON estáticos em
    /<org>/data/..., então dá pra baixar direto sem navegador."""
    m = RACETAG_URL_RE.search(RESULTADO_URL)
    if not m:
        return None
    return {"base": f"https://{m.group('host')}/{m.group('org')}/data", "link": m.group("link")}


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
        evento = next((e for e in eventos if str(e.get("link", "")).lower() == cfg["link"].lower()), None)
        if not evento:
            return {"ok": False, "mensagem": f"Prova '{cfg['link']}' não encontrada no RaceTag.", "atletas": {}}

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
        return {"ok": True, "mensagem": mensagem, "atletas": atletas}
    except urllib.error.URLError as e:
        return {"ok": False, "mensagem": f"Erro ao acessar o site de resultados: {e}", "atletas": {}}
    except Exception as e:
        return {"ok": False, "mensagem": f"Erro na busca automática: {e}", "atletas": {}}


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
