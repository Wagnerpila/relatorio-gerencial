"""Regras que geram LISTAS de texto (além de números) para a planilha.

1. Ocorrências de Disponibilidade (relatório Disponibilidade, tabela de apontamentos)
   -> uma linha por apontamento do mês, no bloco "DESTAQUES ..." da aba da máquina:
      "12/11 - Mecânica - Parada devido rolo de retorno quebrado - 890min (002000133086)"
2. Acidentes (relatório Segurança, filtro de mês trocado para o mês do período)
   -> contagem ASA/PS/ACA por área (MFIP/MREC/MUPQ/TURN) x Próprios/Terceiros
   -> uma linha por acidente no bloco "ACIDENTES GMA ..." da aba Acidentes.

Saída no TSV: tipo LST  ->  aba | âncora | mês | ano | texto | OK | chave
A planilha só acrescenta linhas cuja chave ainda não exista no mês (não duplica e
não apaga o que foi escrito à mão).
"""
from __future__ import annotations

import re
import unicodedata
from datetime import datetime

MESES = ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN", "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"]
SEM_ACIDENTE = "Não foram registrados acidentes de trabalho no período analisado."


def sem_acento(s: str) -> str:
    s = unicodedata.normalize("NFKD", str(s or ""))
    return re.sub(r"\s+", " ", "".join(c for c in s if not unicodedata.combining(c))).strip().lower()


def _col(colunas: list[str], nome: str) -> int:
    alvo = nome.lower()
    for i, c in enumerate(colunas):
        c2 = c.lower()
        if c2 == alvo or c2.endswith("." + alvo) or c2.endswith("." + alvo + ")") or c2.endswith(alvo + ")"):
            return i
    raise KeyError(nome)


def achar_tabela(consultas: list[dict], campos: list[str]):
    for c in consultas:
        for t in c.get("tabelas") or []:
            try:
                [_col(t["colunas"], x) for x in campos]
                return t
            except KeyError:
                continue
    # visual consultado, mas sem linhas no período (ex.: mês sem acidentes) -> tabela vazia
    for c in consultas:
        try:
            [_col([x or "" for x in c.get("campos") or []], x) for x in campos]
            return {"colunas": c["campos"], "linhas": []}
        except KeyError:
            continue
    return None


# --------------------------------------------------------------------------- máquinas -> abas
# Regras padrão (nome da máquina no Power BI, sem acento e minúsculo -> aba). O config.json
# pode acrescentar/alterar em "maquinas_disponibilidade": {"nome no power bi": "ABA"}.
_PADRAO = [
    (r"preparo de madeira - l(\d)$", r"PMAD L\1"),
    (r"preparo de madeira - comum", "PMAD COMUM"),
    (r"^digestor (fc|hw|euca)", "DIG. HW"),
    (r"^digestor (fl|sw|pinus)", "DIG. SW"),
    (r"^branqueamento (fc|hw|euca)", "BRANQ. HW"),
    (r"^branqueamento (fl|sw|pinus)", "BRANQ. SW"),
    (r"^bctmp", "BCTMP"),
    (r"^digestor 3", "DIG. KRAFT1"),
    (r"^digestor 4", "DIG. KRAFT2"),
    (r"linha de fibras kraft 1", "L KRAFT1"),
    (r"linha de fibras kraft 2", "L KRAFT2 "),
    (r"^evaporacao (\d)", r"EVAP. \1"),
    (r"^caldeira de recuperacao (\d)", r"CDR \1"),
    (r"^caustificacao (\d)", r"CAUST. \1"),
    (r"^forno de cal (\d)", r"FORNO CAL \1"),
    (r"^caldeira de forca (\d)", r"CDF \1"),
    (r"^turbo ?gerador (\d)", r"TG \1"),
    (r"^(eta|tratamento de agua)", "ETA"),
    (r"^(ete|tratamento de efluentes)", "ETE"),
    (r"^dioxido", "Dióxido de Cloro"),
    (r"^gaseifica", "Gaseificação"),
    (r"^acido sulfurico", "Ácido Sulfúrico"),
    (r"^sulfato", "Sulfato de Potássio"),
    (r"^tall ?oil", "Tall Oil"),
]


def aba_da_maquina(nome: str, extra: dict, abas: set | None = None) -> str | None:
    n = sem_acento(nome)
    for k, v in (extra or {}).items():
        if sem_acento(k) == n:
            return v or None          # "" no config = ignorar a máquina
    for pad, aba in _PADRAO:
        m = re.search(pad, n)
        if m:
            destino = m.expand(aba)
            if abas is None or destino in abas:
                return destino
    return None


def _limpar(txt: str) -> str:
    t = re.sub(r"\s+", " ", str(txt or "")).strip()
    return t.rstrip(" .;-")


def _origem(s: str) -> str:
    s = str(s or "").strip()
    return "PPM" if sem_acento(s).startswith("parada programada") else s


def linhas_disponibilidade(consultas, mes: str, ano: int, cfg: dict):
    """Retorna (linhas LST, máquinas sem aba)."""
    t = achar_tabela(consultas, ["DS_MAQUI", "DT_APONT_INICI", "DS_COMEN", "DS_ORIGE"])
    if t is None:
        return None, set()
    c = t["colunas"]
    i_maq, i_ini, i_com, i_ori = (_col(c, x) for x in ("DS_MAQUI", "DT_APONT_INICI", "DS_COMEN", "DS_ORIGE"))
    i_nota = _col(c, "CD_NOTA_MANUT")
    i_dur = next(i for i, x in enumerate(c) if "duracao" in sem_acento(x))
    i_cls = _col(c, "DS_CLASS")
    extra = cfg.get("maquinas_disponibilidade", {})
    ignorar_cls = {sem_acento(x) for x in cfg.get("disponibilidade_ignorar_classes", [])}
    out, sem_aba = [], set()
    linhas = sorted(t["linhas"], key=lambda r: str(r[i_ini] or ""))
    for r in linhas:
        if sem_acento(r[i_cls]) in ignorar_cls:
            continue
        aba = aba_da_maquina(r[i_maq], extra)
        if not aba:
            sem_aba.add(str(r[i_maq]))
            continue
        dt = datetime.fromisoformat(str(r[i_ini])[:19])
        if MESES[dt.month - 1] != mes or dt.year != ano:
            continue
        dur = int(round(float(r[i_dur] or 0)))
        ori = _origem(r[i_ori])
        if ori == "PPM":
            texto = f"{dt:%d/%m} - PPM - Parada Programada de Manutenção - {dur}min"
        else:
            nota = str(r[i_nota] or "").strip()
            texto = f"{dt:%d/%m} - {ori} - {_limpar(r[i_com])} - {dur}min" + (f" ({nota})" if nota else "")
        out.append(["LST", aba, "DESTAQUES", mes, ano, texto, "OK", f"{dt:%d/%m}|{dur}min"])
    return out, sem_aba


# --------------------------------------------------------------------------- acidentes
def area_acidente(comentario: str, areas: dict) -> str | None:
    n = sem_acento(comentario)
    prefixo = sem_acento(re.split(r"\s[-–]\s|-\s|\s-", str(comentario or ""), maxsplit=1)[0])
    for area, chaves in areas.items():
        for k in chaves:
            k2 = sem_acento(k)
            if prefixo.startswith(k2) or re.search(r"\b" + re.escape(k2) + r"\b", prefixo):
                return area
    for area, chaves in areas.items():   # 2ª tentativa: palavra-chave em qualquer parte do texto
        for k in chaves:
            if re.search(r"\b" + re.escape(sem_acento(k)) + r"\b", n):
                return area
    return None


def acidentes(consultas, mes: str, ano: int, cfg_ac: dict):
    """Retorna (linhas MES/LST/LOG) ou None se a tabela não veio."""
    t = achar_tabela(consultas, ["Data da ocorrência", "Colaborador Próprio", "Tipo_VISUAL", "Comentário"])
    if t is None:
        return None
    c = t["colunas"]
    i_dt, i_col, i_tp, i_com = (_col(c, x) for x in ("Data da ocorrência", "Colaborador Próprio", "Tipo_VISUAL", "Comentário"))
    tipos = [x.upper() for x in cfg_ac.get("tipos", ["ASA", "PS", "ACA"])]
    areas = cfg_ac["areas"]
    linhas_dest = cfg_ac["linhas"]                       # {"MFIP": [7, 8], ...}  (Próprios, Terceiros)
    cont = {(a, k): 0 for a in linhas_dest for k in (0, 1)}
    out, lst = [], []
    for r in sorted(t["linhas"], key=lambda r: str(r[i_dt] or "")):
        tipo = str(r[i_tp] or "").strip().upper()
        if tipo not in tipos:
            continue
        dt = datetime.fromisoformat(str(r[i_dt])[:19])
        if MESES[dt.month - 1] != mes or dt.year != ano:
            continue
        area = area_acidente(r[i_com], areas)
        if area is None:
            out.append(["LOG", "Acidentes", "", mes, "", "", "VERIFICAR",
                        f"{dt:%d/%m} {tipo} sem área GMA identificada (não contado): {_limpar(r[i_com])[:90]}"])
            continue
        k = 0 if sem_acento(r[i_col]).startswith("propri") else 1
        cont[(area, k)] += 1
        lst.append(["LST", "Acidentes", "ACIDENTES GMA", mes, ano,
                    f"{dt:%d/%m/%Y} - {tipo} - {area} - {_limpar(r[i_com])}", "OK",
                    f"{dt:%d/%m/%Y}|{tipo}|{sem_acento(_limpar(r[i_com]))[:25]}"])
    for (area, k), n in cont.items():
        out.append(["MES", "Acidentes", linhas_dest[area][k], mes, ano, n, "OK", "acidentes"])
    if not lst:
        lst.append(["LST", "Acidentes", "ACIDENTES GMA", mes, ano, SEM_ACIDENTE, "OK", "VAZIO"])
    return out + lst


# --------------------------------------------------------------------------- RI
def semana_pbi(d) -> int:
    """Semana do ano como no Power BI (WEEKNUM tipo 1: semana começa no domingo; semana 1 contém 1º/jan)."""
    jan1 = d.replace(month=1, day=1)
    dom0 = (jan1.weekday() + 1) % 7          # domingo = 0
    return (d.timetuple().tm_yday - 1 + dom0) // 7 + 1


def ri_semanal(cons_ri: list[dict], cons_ev: list[dict]):
    """RI do mês = média das semanas; semana = 1 - (encerradas sem retorno de informação / encerradas),
    arredondada a 2 casas como no gráfico do Power BI. Retorna (valor, {semana: (enc, sem_ri, pct)}) ou None."""
    ev = None
    for c in cons_ev:
        for t in c.get("tabelas") or []:
            cols = t["colunas"]
            if any("Semana" in x for x in cols) and any(x.endswith("Enc") for x in cols) and not any("ÁREA" in x for x in cols):
                ev = t
                break
        if ev:
            break
    if ev is None:
        return None
    i_s = next(i for i, x in enumerate(ev["colunas"]) if "Semana" in x)
    i_e = next(i for i, x in enumerate(ev["colunas"]) if x.endswith("Enc"))
    enc = {int(r[i_s]): r[i_e] for r in ev["linhas"] if r[i_s] not in (None, "None") and r[i_e]}
    t = achar_tabela(cons_ri, ["Objeto_fluxo_retornoinfo", "Data de encerramento da nota"])
    sem = {}
    if t is not None:
        i_d = _col(t["colunas"], "Data de encerramento da nota")
        for r in t["linhas"]:
            try:
                d = datetime.fromisoformat(str(r[i_d])[:10])
            except ValueError:
                continue
            w = semana_pbi(d)
            sem[w] = sem.get(w, 0) + 1
    det = {}
    for w, e in sorted(enc.items()):
        s = sem.get(w, 0)
        det[w] = (e, s, round(max(0.0, 1 - s / e), 2))
    if not det:
        return None
    return round(sum(x[2] for x in det.values()) / len(det), 4), det


# --------------------------------------------------------------------------- extras p/ painel
TIPOS_VISUAL = {
    "card": "Cartão", "multiRowCard": "Cartão", "cardVisual": "Cartão", "kpi": "KPI", "gauge": "Medidor",
    "tableEx": "Tabela", "pivotTable": "Matriz", "clusteredColumnChart": "Colunas", "columnChart": "Colunas",
    "stackedColumnChart": "Colunas empilhadas", "clusteredBarChart": "Barras", "barChart": "Barras",
    "stackedBarChart": "Barras empilhadas", "lineChart": "Linha", "areaChart": "Área",
    "lineClusteredColumnComboChart": "Colunas + linha", "lineStackedColumnComboChart": "Colunas + linha",
    "pieChart": "Pizza", "donutChart": "Rosca", "slicer": "Segmentação", "map": "Mapa", "treemap": "Mapa de árvore",
    "funnel": "Funil", "waterfallChart": "Cascata", "scatterChart": "Dispersão",
}


def tabelas_para_painel(consultas: list[dict], max_linhas: int = 300, paginas: list[dict] | None = None) -> list[dict]:
    """Resume as tabelas capturadas de um relatório para uso no painel (só as que têm dados).

    Cada tabela leva o título/tipo do visual de origem (quando o relatório informa), para
    o usuário escolher no painel pelo nome que vê no Power BI. A ordem é mantida estável
    (blocos já configurados guardam o índice da tabela)."""
    vis = {}
    for pg in paginas or []:
        for v in pg.get("visuais", []):
            if v.get("nome"):
                vis[v["nome"]] = dict(v, pagina=pg.get("nome"))
    out, vistos = [], set()
    for c in consultas:
        ids = c.get("visuais") or []
        for t in c.get("tabelas") or []:
            j = t.get("job", 0)
            v = vis.get(ids[j] if j < len(ids) else None) or {}
            info = {"titulo": v.get("titulo") or "", "tipo_visual": TIPOS_VISUAL.get(v.get("tipo"), v.get("tipo") or ""),
                    "pagina_visual": v.get("pagina") or ""}
            linhas = [r for r in t["linhas"] if any(x not in (None, "None", "") for x in r)]
            if not linhas:
                continue
            cols = [re.sub(r"^(Sum|Count|CountNonNull|Min|Max|Avg)\((.*)\)$", r"\2", x or "").split(".")[-1] for x in t["colunas"]]
            chave = "|".join(cols)
            if chave in vistos:
                continue
            vistos.add(chave)
            out.append({"colunas": cols, "linhas": linhas[:max_linhas], "total_linhas": len(linhas), **info})
    return out
