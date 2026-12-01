"""
Motor de captura de dados do Power BI (sem exibir navegador).

Como funciona
-------------
1. Abre o relatório com Playwright (Edge/Chrome) em modo headless usando um
   perfil persistente (pasta ``perfil_navegador``) que guarda o login Microsoft.
2. Escuta as respostas de rede do próprio Power BI:
     * ``modelsAndExploration`` -> definição completa do relatório (todas as
       páginas, visuais, títulos e campos usados);
     * ``querydata``            -> os dados que cada visual exibe.
3. Decodifica o formato compacto "DSR" do Power BI em tabelas (lista de dicts).

Filtros de período são aplicados pelo parâmetro de URL ``filter=`` que o
Power BI aceita oficialmente (https://learn.microsoft.com/power-bi/collaborate-share/service-url-filters).
"""
from __future__ import annotations

import json
import re
import time
import urllib.parse
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from playwright.sync_api import BrowserContext, Page, sync_playwright

BASE = Path(__file__).resolve().parent
PERFIL = BASE / "perfil_navegador_chromium"

LOGIN_HOSTS = ("login.microsoftonline.com", "login.live.com", "login.windows.net")


class SemAcesso(Exception):
    """Usuário não tem acesso ao relatório (ou não está logado)."""


# ----------------------------------------------------------------------------
# Navegador
# ----------------------------------------------------------------------------
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/131.0.0.0 Safari/537.36 Edg/131.0.0.0")


def abrir_contexto(pw, headless: bool = True) -> BrowserContext:
    """Usa o Chromium próprio do Playwright (não o Edge do Windows).

    O Edge tenta autenticar pela conta "Conectado ao Windows" (WAM), o que
    falha de forma intermitente em modo oculto. O Chromium guarda a sessão por
    cookie ("Continuar conectado"), estável em segundo plano.
    """
    PERFIL.mkdir(exist_ok=True)
    return pw.chromium.launch_persistent_context(
        str(PERFIL), headless=headless,
        viewport={"width": 1920, "height": 1080}, locale="pt-BR",
        user_agent=UA,
        args=["--disable-blink-features=AutomationControlled"],
    )


# ----------------------------------------------------------------------------
# Filtros de URL
# ----------------------------------------------------------------------------
def _esc(nome: str) -> str:
    """Escapa nomes de tabela/coluna conforme regra do Power BI (_xHHHH_)."""
    out = []
    for ch in nome:
        if ch.isalnum() and ord(ch) < 128 or ch == "_":
            out.append(ch)
        else:
            out.append("_x%04X_" % ord(ch))
    return "".join(out)


def filtro_periodo(tabela: str, coluna: str, ini: datetime, fim: datetime) -> str:
    t, c = _esc(tabela), _esc(coluna)
    return (f"{t}/{c} ge {ini:%Y-%m-%dT%H:%M:%S} and "
            f"{t}/{c} le {fim:%Y-%m-%dT%H:%M:%S}")


def filtro_in(tabela: str, coluna: str, valores: list[str]) -> str:
    vals = ",".join("'" + v.replace("'", "''") + "'" for v in valores)
    return f"{_esc(tabela)}/{_esc(coluna)} in ({vals})"


def montar_url(url: str, pagina: str | None = None, filtros: list[str] | None = None) -> str:
    p = urllib.parse.urlsplit(url)
    path = p.path
    if pagina:
        path = re.sub(r"/reports/([0-9a-f-]{36})(/[^/?]*)?", rf"/reports/\1/{pagina}", path)
    q = urllib.parse.parse_qsl(p.query, keep_blank_values=True)
    q = [(k, v) for k, v in q if k not in ("filter", "bookmarkGuid") or not filtros]
    if filtros:
        q.append(("filter", " and ".join(f"({f})" if " and " in f else f for f in filtros)))
    return urllib.parse.urlunsplit((p.scheme, p.netloc, path, urllib.parse.urlencode(q, quote_via=urllib.parse.quote), ""))


# ----------------------------------------------------------------------------
# Decodificador DSR (formato de resposta do querydata)
# ----------------------------------------------------------------------------
def decodificar_dsr(resp: dict) -> list[dict]:
    """Converte uma resposta querydata em lista de tabelas:
    [{"colunas": [...], "linhas": [[...], ...]}]"""
    tabelas = []
    for i_job, job in enumerate(resp.get("results", [])):
        data = job.get("result", {}).get("data", {})
        desc = data.get("descriptor", {})
        sel = desc.get("Select", [])
        nomes = {s.get("Value"): (s.get("Name") or s.get("Value")) for s in sel}
        dsr = data.get("dsr", {})
        for ds in dsr.get("DS", []):
            dicts = ds.get("ValueDicts", {})
            for ph in ds.get("PH", []):
                for key, linhas in ph.items():
                    if not key.startswith("DM"):
                        continue
                    t = _decodificar_dm(linhas, nomes, dicts)
                    t["job"] = i_job      # índice da consulta no pedido (-> visual de origem)
                    tabelas.append(t)
    return tabelas


def visuais_da_consulta(req: dict) -> list[str | None]:
    """VisualId de cada consulta de um pedido querydata (mesma ordem das respostas)."""
    out = []
    for q in req.get("queries", []) or []:
        fontes = (q.get("ApplicationContext") or {}).get("Sources") or [{}]
        out.append((fontes[0] or {}).get("VisualId"))
    return out


def _decodificar_dm(linhas: list, nomes: dict, dicts: dict) -> dict:
    schema: list[dict] = []
    anterior: list = []
    saida = []
    for ln in linhas:
        if "S" in ln:
            schema = ln["S"]
            anterior = [None] * len(schema)
        if not schema:
            continue
        rep = ln.get("R", 0)       # bitmask: repete valor da linha anterior
        nul = ln.get("Ø", 0)       # bitmask: valor nulo
        vals = list(ln.get("C", []))
        atual = []
        for i, col in enumerate(schema):
            if rep & (1 << i):
                v = anterior[i]
            elif nul & (1 << i):
                v = None
            else:
                v = vals.pop(0) if vals else None
                dn = col.get("DN")
                if dn and isinstance(v, int) and dn in dicts:
                    v = dicts[dn][v]
                if col.get("T") == 7 and isinstance(v, (int, float)):  # datetime (ms epoch)
                    v = datetime.utcfromtimestamp(v / 1000).isoformat()
                elif col.get("T") in (3, 4) and isinstance(v, str):    # decimal/double como texto
                    try:
                        v = float(v)
                    except ValueError:
                        pass
            atual.append(v)
        anterior = atual
        saida.append(atual)
        # Linhas aninhadas (matriz/hierarquia)
        for k, sub in ln.items():
            if k.startswith("M") and isinstance(sub, list):
                for bloco in sub:
                    for kk, vv in bloco.items():
                        if kk.startswith("DM"):
                            t = _decodificar_dm(vv, nomes, dicts)
                            for r in t["linhas"]:
                                saida.append(atual + r)
    cols = [nomes.get(c.get("N"), c.get("N")) for c in schema]
    return {"colunas": cols, "linhas": saida}


# ----------------------------------------------------------------------------
# Definição do relatório (páginas e visuais)
# ----------------------------------------------------------------------------
def _visuais_pbir(exp: dict) -> dict:
    """Formato novo (PBIR): explorationContent.explorationDocument é um JSON com as partes
    'visuals/<id>/visual.json' -> {id: {tipo, titulo, campos}}."""
    out: dict = {}
    doc = (exp.get("explorationContent") or {}).get("explorationDocument")
    if not doc:
        return out
    try:
        doc = json.loads(doc) if isinstance(doc, str) else doc
    except Exception:  # noqa: BLE001
        return out

    def literal(props, chave="text"):
        try:
            v = props[chave]["expr"]["Literal"]["Value"]
            return v.strip("'") if isinstance(v, str) else None
        except (KeyError, TypeError):
            return None

    def andar(o):
        if isinstance(o, dict):
            fp, ct = o.get("filePath"), o.get("content")
            if isinstance(fp, str) and fp.endswith("visual.json") and isinstance(ct, dict) and ct.get("name"):
                vis = ct.get("visual") or {}
                titulo = None
                for grupo in (vis.get("visualContainerObjects") or {}, vis.get("objects") or {}):
                    for item in grupo.get("title") or []:
                        titulo = titulo or literal(item.get("properties") or {})
                campos = []
                for papel in ((vis.get("query") or {}).get("queryState") or {}).values():
                    for pj in (papel or {}).get("projections", []):
                        campos.append(pj.get("nativeQueryRef") or pj.get("queryRef"))
                out[ct["name"]] = {"tipo": vis.get("visualType"), "titulo": titulo, "campos": campos}
            for v in o.values():
                andar(v)
        elif isinstance(o, list):
            for v in o:
                andar(v)
    andar(doc)
    return out


def extrair_paginas(models_exploration: dict) -> list[dict]:
    exp = models_exploration.get("exploration", {})
    pbir = _visuais_pbir(exp)
    paginas = []
    for sec in exp.get("sections", []):
        visuais = []
        for vc in sec.get("visualContainers", []):
            try:
                cfg = json.loads(vc.get("config", "{}"))
            except Exception:
                cfg = {}
            sv = cfg.get("singleVisual", {})
            titulo = None
            for o in (sv.get("vcObjects", {}).get("title") or []):
                t = o.get("properties", {}).get("text", {}).get("expr", {}).get("Literal", {}).get("Value")
                if t:
                    titulo = t.strip("'")
            campos = []
            pq = sv.get("prototypeQuery", {})
            for s in pq.get("Select", []):
                campos.append(s.get("Name"))
            nome = cfg.get("name") or vc.get("objectName")
            if not sv and nome in pbir:          # formato PBIR: config fora do visualContainer
                p = pbir[nome]
                visuais.append({"nome": nome, "tipo": p["tipo"], "titulo": p["titulo"], "campos": p["campos"]})
                continue
            visuais.append({"nome": nome, "tipo": sv.get("visualType"),
                            "titulo": titulo, "campos": campos})
        paginas.append({"secao": sec.get("objectName") or sec.get("name"), "nome": sec.get("displayName"),
                        "visuais": visuais})
    return paginas


# ----------------------------------------------------------------------------
# Captura
# ----------------------------------------------------------------------------
def _conta_preferida() -> str:
    """Domínio/e-mail da conta a escolher (config.json -> "conta_microsoft")."""
    try:
        return json.loads((BASE / "config.json").read_text(encoding="utf8")).get("conta_microsoft") or "@klabin.com.br"
    except Exception:
        return "@klabin.com.br"


def _escolher_conta(page: Page) -> None:
    try:
        alvo = _conta_preferida()
        # Clica no texto do e-mail da conta corporativa (qualquer layout da tela)
        tile = page.get_by_text(re.compile(re.escape(alvo), re.I))
        if tile.count() > 0 and tile.first.is_visible():
            tile.first.click(timeout=5000)
            page.wait_for_timeout(4000)
            return
        # Tela "Continuar conectado?" -> Sim
        btn = page.locator("#idSIButton9")
        if btn.count() > 0 and btn.is_visible():
            btn.click(timeout=3000)
            page.wait_for_timeout(2000)
    except Exception:
        pass


@dataclass
class Captura:
    url: str
    paginas: list[dict] = field(default_factory=list)
    consultas: list[dict] = field(default_factory=list)   # {campos, tabelas}
    esquema: dict = field(default_factory=dict)            # {tabela: {colunas:[], medidas:[]}}
    erro: str | None = None


def extrair_esquema(cs: dict) -> dict:
    out = {}
    for sch in cs.get("schemas", []):
        for ent in sch.get("schema", {}).get("Entities", []):
            cols, meds, datas = [], [], []
            for p in ent.get("Properties", []):
                nome = p.get("Name")
                if "Measure" in p:
                    meds.append(nome)
                else:
                    cols.append(nome)
                    tipo = (p.get("Column") or {}).get("DataType")
                    if tipo in (7, 519, 2055) or "data" in nome.lower() or "date" in nome.lower():
                        datas.append(nome)
            out[ent.get("Name")] = {"colunas": cols, "medidas": meds, "datas": datas,
                                   "oculta": bool(ent.get("Hidden"))}
    return out


# ----------------------------------------------------------------------------
# Reescrita do período nas consultas enviadas pelo relatório
# ----------------------------------------------------------------------------
_DT = "datetime'%Y-%m-%dT%H:%M:%S'"


def _eh_col_data(expr: dict, colunas_data: list[str]) -> bool:
    col = (expr or {}).get("Column") or {}
    prop = col.get("Property", "")
    if not prop:
        return False
    if colunas_data:
        return any(prop.lower() == c.split(".")[-1].lower() for c in colunas_data)
    return bool(re.fullmatch(r"(data|date|dt_.*|.*data.*)", prop, re.I))


def _eh_data_dinamica(expr: dict) -> bool:
    """Literal datetime'...' ou expressão relativa (Now/DateAdd/DateSpan)."""
    if not isinstance(expr, dict):
        return False
    lit = expr.get("Literal", {}).get("Value", "")
    if isinstance(lit, str) and lit.startswith("datetime'"):
        return True
    s = json.dumps(expr)
    return any(k in s for k in ('"Now"', '"DateAdd"', '"DateSpan"'))


def _reescrever_cond(cond: Any, ini: datetime, fim_excl: datetime, cols: list[str], cont: list) -> None:
    if isinstance(cond, dict):
        # Between (inclusive) com limites fixos ou relativos ("últimos N meses")
        btw = cond.get("Between")
        if btw and _eh_col_data(btw.get("Expression"), cols) and \
                (_eh_data_dinamica(btw.get("LowerBound")) or _eh_data_dinamica(btw.get("UpperBound"))):
            from datetime import timedelta
            btw["LowerBound"] = {"Literal": {"Value": ini.strftime(_DT)}}
            btw["UpperBound"] = {"Literal": {"Value": (fim_excl - timedelta(seconds=1)).strftime(_DT)}}
            cont[0] += 1
            return
        cmp_ = cond.get("Comparison")
        if cmp_ and _eh_col_data(cmp_.get("Left"), cols):
            # data relativa (ex.: >= hoje - 30 dias) vira literal
            if cmp_.get("ComparisonKind") in (1, 2, 3, 4) and _eh_data_dinamica(cmp_.get("Right")) \
                    and "Literal" not in (cmp_.get("Right") or {}):
                cmp_["Right"] = {"Literal": {"Value": "datetime'1900-01-01T00:00:00'"}}
            lit = (cmp_.get("Right") or {}).get("Literal", {}).get("Value", "")
            if isinstance(lit, str) and lit.startswith("datetime'"):
                k = cmp_.get("ComparisonKind")
                if k in (1, 2):           # >  / >=
                    cmp_["ComparisonKind"] = 2
                    cmp_["Right"] = {"Literal": {"Value": ini.strftime(_DT)}}
                    cont[0] += 1
                elif k in (3, 4):         # <  / <=
                    cmp_["ComparisonKind"] = 3
                    cmp_["Right"] = {"Literal": {"Value": fim_excl.strftime(_DT)}}
                    cont[0] += 1
        for v in cond.values():
            _reescrever_cond(v, ini, fim_excl, cols, cont)
    elif isinstance(cond, list):
        for v in cond:
            _reescrever_cond(v, ini, fim_excl, cols, cont)


def reescrever_periodo(body: dict, ini: datetime, fim: datetime, colunas_data: list[str] | None = None,
                       forcar: str | None = None) -> int:
    """Troca os limites de data existentes nas cláusulas Where pelo período
    desejado. Se ``forcar`` ("Tabela.Coluna") for informado e a consulta não
    tiver filtro de data, adiciona um. Retorna a quantidade de alterações."""
    from datetime import timedelta
    fim_excl = (fim + timedelta(seconds=1)).replace(microsecond=0)
    cols = list(colunas_data or [])
    if forcar:
        cols.append(forcar)
    total = 0
    for q in body.get("queries", []):
        for c in q.get("Query", {}).get("Commands", []):
            sq = c.get("SemanticQueryDataShapeCommand", {}).get("Query")
            if not sq:
                continue
            cont = [0]
            _reescrever_cond(sq.get("Where", []), ini, fim_excl, cols, cont)
            if cont[0] == 0 and forcar:
                tab, col = forcar.split(".", 1)
                src = next((f["Name"] for f in sq.get("From", []) if f.get("Entity") == tab), None)
                if not src:
                    src = "zz"
                    sq.setdefault("From", []).append({"Name": src, "Entity": tab, "Type": 0})
                ref = {"Column": {"Expression": {"SourceRef": {"Source": src}}, "Property": col}}
                sq.setdefault("Where", []).append({"Condition": {"And": {
                    "Left": {"Comparison": {"ComparisonKind": 2, "Left": ref, "Right": {"Literal": {"Value": ini.strftime(_DT)}}}},
                    "Right": {"Comparison": {"ComparisonKind": 3, "Left": ref, "Right": {"Literal": {"Value": fim_excl.strftime(_DT)}}}}}}})
                cont[0] += 1
            total += cont[0]
            # evita resposta em cache do serviço
            c.get("SemanticQueryDataShapeCommand", {}).pop("ExecutionMetricsKind", None)
    for q in body.get("queries", []):
        q.pop("CacheKey", None)
    return total


def substituir_filtros(body: dict, mapa: dict) -> int:
    """Troca os valores de filtros "In" de colunas pelo nome (ex.: {"MesAtual": ["11L"]}).
    Usado em relatórios com seletor de mês fixo em vez de intervalo de datas."""
    cont = [0]

    def andar(no):
        if isinstance(no, dict):
            cond_in = no.get("In")
            if cond_in and len(cond_in.get("Expressions", [])) == 1:
                prop = (cond_in["Expressions"][0].get("Column") or {}).get("Property")
                if prop in mapa:
                    cond_in["Values"] = [[{"Literal": {"Value": v}}] for v in mapa[prop]]
                    cont[0] += 1
            for v in no.values():
                andar(v)
        elif isinstance(no, list):
            for v in no:
                andar(v)

    for q in body.get("queries", []):
        for c in q.get("Query", {}).get("Commands", []):
            sq = c.get("SemanticQueryDataShapeCommand", {}).get("Query")
            if sq:
                andar(sq.get("Where", []))
    if cont[0]:
        for q in body.get("queries", []):
            q.pop("CacheKey", None)
    return cont[0]


def capturar(ctx: BrowserContext, url: str, espera_s: float = 25, ocioso_s: float = 6,
             periodo: tuple[datetime, datetime] | None = None,
             colunas_data: list[str] | None = None, forcar_data: str | None = None,
             substituir: dict | None = None) -> Captura:
    """Abre ``url`` e coleta definição + todas as respostas de dados.

    Se ``periodo`` for informado, as consultas de dados enviadas pelo relatório
    têm o intervalo de datas reescrito para (início, fim)."""
    cap = Captura(url=url)
    # Reaproveita SEMPRE a mesma aba: o Power BI guarda os tokens de acesso no
    # sessionStorage da aba; abrir abas novas força novo login a cada relatório.
    page: Page = getattr(ctx, "_aba_pbi", None)
    if page is None or page.is_closed():
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        ctx._aba_pbi = page
    ultimo = [time.time()]
    padrao_q = re.compile(r".*(QueryExecutionService|querydata).*", re.I)
    _route = None

    if periodo or substituir:
        def _route(route, request):
            try:
                if request.method == "POST" and request.post_data:
                    body = json.loads(request.post_data)
                    n = reescrever_periodo(body, periodo[0], periodo[1], colunas_data, forcar_data) if periodo else 0
                    n += substituir_filtros(body, substituir) if substituir else 0
                    if n:
                        return route.continue_(post_data=json.dumps(body))
            except Exception:
                pass
            return route.continue_()
        page.route(padrao_q, _route)

    def on_resp(r):
        u = r.url
        try:
            if ("modelsAndExploration" in u or re.search(r"/explore/reports/[^/]+/exploration", u)) and r.ok:
                j = r.json()
                pgs = extrair_paginas(j if "exploration" in j else {"exploration": j})
                # O Power BI manda a exploração 2x: uma completa (com a config dos visuais) e um
                # resumo só com ids. Fica a que tem mais visuais descritos.
                desc = lambda ps: sum(1 for p in ps for v in p["visuais"] if v.get("tipo"))
                if not cap.paginas or desc(pgs) >= desc(cap.paginas):
                    cap.paginas = pgs
                ultimo[0] = time.time()
            elif "conceptualschema" in u and r.ok:
                cap.esquema = extrair_esquema(r.json())
            elif ("querydata" in u or "QueryExecutionService" in u) and r.request.method == "POST" and r.ok:
                req = r.request.post_data_json or {}
                campos = []
                for q in req.get("queries", []):
                    for c in q.get("Query", {}).get("Commands", []):
                        sq = c.get("SemanticQueryDataShapeCommand", {}).get("Query", {})
                        campos += [s.get("Name") for s in sq.get("Select", [])]
                cap.consultas.append({"campos": campos, "tabelas": decodificar_dsr(r.json()),
                                      "consulta": req, "visuais": visuais_da_consulta(req)})
                ultimo[0] = time.time()
        except Exception as e:  # noqa: BLE001
            cap.consultas.append({"erro": str(e)})

    page.on("response", on_resp)
    try:
        page.goto(url, wait_until="domcontentloaded", timeout=90_000)
        inicio = time.time()
        recarregou = False
        while time.time() - inicio < espera_s + 60:
            page.wait_for_timeout(1000)
            host = urllib.parse.urlsplit(page.url).netloc
            if any(h in host for h in LOGIN_HOSTS):
                # O SSO costuma passar pelo login.microsoftonline.com e voltar
                # sozinho. Se aparecer "Escolha uma conta", seleciona a conta
                # corporativa já conectada ao Windows (nenhuma senha é digitada).
                _escolher_conta(page)
                # "Não foi possível conectá-lo no momento" -> tenta de novo uma vez
                if not recarregou and page.get_by_text(re.compile(r"possível conectá|couldn't sign you in", re.I)).count():
                    recarregou = True
                    page.wait_for_timeout(3000)
                    page.goto(url, wait_until="domcontentloaded", timeout=90_000)
                    continue
                if time.time() - inicio > 60:
                    try:
                        page.screenshot(path=str(BASE / "ultimo_login.png"))
                    except Exception:
                        pass
                    raise SemAcesso("Sessão não autenticada - execute LOGIN.bat uma vez.")
                continue
            txt = ""
            try:
                txt = page.locator("body").inner_text(timeout=2000)[:3000]
            except Exception:
                pass
            # Nunca clica em "Enviar acesso"/"Request access": só registra.
            if re.search(r"(não tem permissão|don't have (access|permission)|Solicitar acesso|Request access|"
                         r"O conteúdo não está disponível|Content isn't available|obter permissão para exibir|"
                         r"get (you )?permission to view|Enviar acesso)", txt, re.I):
                raise SemAcesso("Sem permissão para este relatório.")
            if cap.consultas and time.time() - ultimo[0] > ocioso_s and time.time() - inicio > 8:
                break
            if time.time() - inicio > espera_s and not cap.consultas:
                if time.time() - inicio > espera_s + 30:
                    try:
                        rid = re.search(r"/reports/([0-9a-f-]{8})", url)
                        (BASE / "prints").mkdir(exist_ok=True)
                        page.screenshot(path=str(BASE / "prints" / f"sem_dados_{rid.group(1) if rid else 'x'}.png"))
                    except Exception:
                        pass
                    raise SemAcesso("Relatório não retornou dados (tempo esgotado) - ver pasta prints.")
    except SemAcesso as e:
        cap.erro = str(e)
    except Exception as e:  # noqa: BLE001
        cap.erro = f"Falha ao abrir: {e}"
    finally:
        # mantém a aba (e os tokens) para o próximo relatório
        try:
            page.remove_listener("response", on_resp)
            if _route:
                page.unroute(padrao_q, _route)
        except Exception:
            pass
    return cap


SELETORES_CANVAS = ("exploration-container .displayArea", ".displayArea", "exploration-container",
                    "#pvExplorationHost", "report-embed", ".reportContainer")


def print_relatorio(ctx: BrowserContext, largura: int = 1600) -> bytes | None:
    """Print (JPEG) só da área do relatório na aba usada por ``capturar``.

    Usado quando o Power BI não deixa embutir o relatório (apps): o painel mostra
    a imagem atualizada a cada execução."""
    page: Page = getattr(ctx, "_aba_pbi", None)
    if page is None or page.is_closed():
        return None
    try:
        page.wait_for_timeout(2500)          # visuais terminam de desenhar
        for sel in SELETORES_CANVAS:
            loc = page.locator(sel).first
            try:
                if loc.count() and loc.is_visible():
                    bb = loc.bounding_box()
                    if bb and bb["width"] > 400 and bb["height"] > 250:
                        return loc.screenshot(type="jpeg", quality=82)
            except Exception:  # noqa: BLE001
                continue
        return page.screenshot(type="jpeg", quality=82)
    except Exception:  # noqa: BLE001
        return None


def print_pagina(ctx: BrowserContext, url: str, espera_s: float = 25) -> bytes | None:
    """Print (JPEG 1600x900) de uma página web qualquer, com o login do perfil da automação."""
    page = ctx.new_page()
    try:
        page.set_viewport_size({"width": 1600, "height": 900})
        page.goto(url, wait_until="domcontentloaded", timeout=60_000)
        try:
            page.wait_for_load_state("networkidle", timeout=espera_s * 1000)
        except Exception:  # noqa: BLE001
            pass
        page.wait_for_timeout(2000)
        return page.screenshot(type="jpeg", quality=80)
    except Exception:  # noqa: BLE001
        return None
    finally:
        page.close()


def com_navegador(fn, headless: bool = True):
    with sync_playwright() as pw:
        ctx = abrir_contexto(pw, headless=headless)
        try:
            return fn(ctx)
        finally:
            ctx.close()
