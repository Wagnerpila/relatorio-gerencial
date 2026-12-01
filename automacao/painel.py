"""Gera o PAINEL GMA (HTML único, com os dados embutidos) a partir da planilha.

Uso:
  python painel.py                      -> lê a planilha principal (cópia sincronizada / local.json)
  python painel.py <planilha.xlsx>      -> lê este arquivo
  python painel.py <planilha.xlsx> <saida.html>

Saída padrão: "Painel GMA <ano>.html" na MESMA pasta da planilha (no OneDrive sincronizado ela
sobe para o SharePoint) e uma cópia em automacao/painel/.
O layout fica em painel_modelo.html (marcador /*__DADOS__*/).
"""
from __future__ import annotations

import json
import os
import re
import sys
import unicodedata
from datetime import datetime
from pathlib import Path
from urllib.parse import quote

import openpyxl

BASE = Path(__file__).resolve().parent
MODELO = BASE / "painel_modelo.html"
MESES = ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN", "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"]
MESES_LONGOS = ["JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO", "JULHO", "AGOSTO",
                "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"]

# Abas de tabela (área x tipo x mês) que entram no painel
TABELAS = ["Acidentes", "Custos Distr GMA", "Horas Extras", "Gestão Notas ", "Backlog",
           "Notas Pendentes", "Treinamentos", "RI", "Ações no Plak", "Desvio de ponto"]

# Grupo (linha 2 das abas de máquina) -> área GMA
GRUPO_AREA = {"MPDM": "MFIP", "MFIB": "MFIP", "MREC": "MREC", "MUPQ": "MUPQ"}


def sem_acento(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or ""))
    return "".join(c for c in s if not unicodedata.combining(c)).upper().strip()


def num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip().replace(" ", "")
    if not t:
        return None
    if re.fullmatch(r"-?\d+(\.\d+)?", t):
        return float(t)
    if re.fullmatch(r"-?[\d.]*,\d+", t):
        return float(t.replace(".", "").replace(",", "."))
    return None


def area_norm(a: str) -> str:
    a = sem_acento(a)
    return "TURNO" if a == "TURN" else a


def mes_rotulo(txt) -> int | None:
    """'NOVEMBRO:' -> 10"""
    t = sem_acento(txt).rstrip(":").strip()
    for i, m in enumerate(MESES_LONGOS):
        if t == sem_acento(m):
            return i
    return None


def achar_cabecalho(ws):
    for r in range(1, min(ws.max_row, 15) + 1):
        for c in range(1, min(ws.max_column, 30) + 1):
            if sem_acento(ws.cell(r, c).value) == "JAN":
                return r, c
    return None, None


def destaques(ws, r0: int) -> dict:
    """Blocos de texto 'MÊS:' + texto (col. B) e linhas seguintes com A vazia."""
    out: dict[int, list[str]] = {}
    atual = None
    for r in range(r0, ws.max_row + 1):
        a, b = ws.cell(r, 1).value, ws.cell(r, 2).value
        m = mes_rotulo(a) if isinstance(a, str) else None
        if m is not None:
            atual = m
        elif a not in (None, "") and str(a).strip():
            atual = None          # outro título (ex.: 'DESTAQUES ...', 'Notas')
            continue
        if atual is not None and isinstance(b, str) and b.strip():
            out.setdefault(atual, []).append(re.sub(r"\s+", " ", b).strip())
    return {MESES[k]: v for k, v in sorted(out.items())}


def ler_maquina(ws) -> dict | None:
    hr, jc = achar_cabecalho(ws)
    if not hr or sem_acento(ws.cell(hr, 1).value) != "TIPO":
        return None
    hist = {}
    for c in range(2, jc):
        h = str(ws.cell(hr, c).value or "").strip()
        if re.fullmatch(r"\d{4}", h):
            hist[h] = c
    meta = real = None
    fim = hr + 1
    for r in range(hr + 1, hr + 10):
        t = sem_acento(ws.cell(r, 1).value)
        if t == "META":
            meta = r
        elif t == "REAL":
            real = r
            fim = r
            break
    if real is None:
        return None
    mv = lambda r: [num(ws.cell(r, jc + i).value) if r else None for i in range(12)]  # noqa: E731
    grupo = str(ws["A2"].value or "").split("-")[0].strip()
    titulo = re.sub(r"\s*-\s*\d{4}\s*$", "", str(ws.cell(4, 1).value or ws.title)).strip()
    return {
        "aba": ws.title.strip(), "titulo": titulo or ws.title.strip(), "grupo": grupo,
        "grupo_nome": str(ws["A2"].value or "").strip(), "area": GRUPO_AREA.get(grupo, grupo),
        "geral": "GERAL" in sem_acento(ws.title),
        "meta": mv(meta), "real": mv(real),
        "hist": {k: {"meta": num(ws.cell(meta, c).value) if meta else None, "real": num(ws.cell(real, c).value)}
                 for k, c in hist.items()},
        "destaques": destaques(ws, fim + 1),
    }


def ler_tabela(ws) -> dict | None:
    hr, jc = achar_cabecalho(ws)
    if not hr:
        return None
    cab = [str(ws.cell(hr, c).value or "").strip() for c in range(1, ws.max_column + 1)]
    hist_cols = {cab[c - 1]: c for c in range(1, jc) if re.fullmatch(r"\d{4}", cab[c - 1])}
    rot_cols = [c for c in range(1, jc) if c not in hist_cols.values()]
    tot_col = next((c for c in range(jc + 12, min(len(cab), jc + 15) + 1)
                    if sem_acento(cab[c - 1]).startswith("TOTAL")), None)
    linhas, carry = [], [""] * len(rot_cols)
    ultima = hr
    for r in range(hr + 1, ws.max_row + 1):
        rot = [str(ws.cell(r, c).value or "").strip() for c in rot_cols]
        vals = [num(ws.cell(r, jc + i).value) for i in range(12)]
        if not any(v is not None for v in vals):
            if any(rot) and linhas:
                if mes_rotulo(rot[0]) is not None or sem_acento(rot[0]).startswith("DESTAQ"):
                    break
            continue
        for i, t in enumerate(rot):
            if t:
                carry[i] = t
                for j in range(i + 1, len(rot)):      # nível novo zera os de baixo
                    if not rot[j]:
                        carry[j] = ""
        niveis = [x for x in carry if x]
        if not niveis:
            continue
        linhas.append({
            "area": area_norm(niveis[0]),
            "grupo": niveis[1] if len(niveis) > 2 else "",
            "tipo": niveis[-1] if len(niveis) > 1 else "Total",
            "v": vals,
            "total": num(ws.cell(r, tot_col).value) if tot_col else None,
            "hist": {k: num(ws.cell(r, c).value) for k, c in hist_cols.items()},
        })
        ultima = r
    return {
        "aba": ws.title.strip(),
        "titulo": re.sub(r"\s+", " ", str(ws["A3"].value or ws.title)).strip(),
        "linhas": linhas,
        "destaques": destaques(ws, ultima + 1),
    }


def extrair(caminho: str | Path) -> dict:
    wb = openpyxl.load_workbook(caminho, data_only=True, read_only=False)
    ref = None
    capa = wb["Capa"] if "Capa" in wb.sheetnames else None
    txt_ref = str(capa["A24"].value or "") if capa else ""
    m = re.match(r"\s*(\w+)\s+(\d{4})", txt_ref)
    if m:
        i = mes_rotulo(m.group(1))
        if i is not None:
            ref = {"mes": i, "ano": int(m.group(2))}
    if ref is None:
        hoje = datetime.now()
        ref = {"mes": hoje.month - 1, "ano": hoje.year}

    maquinas, tabelas = [], {}
    for ws in wb.worksheets:
        if ws.sheet_state != "visible" and ws.title not in TABELAS:
            continue
        if ws.title in TABELAS:
            t = ler_tabela(ws)
            if t and t["linhas"]:
                tabelas[ws.title.strip()] = t
            continue
        mq = ler_maquina(ws)
        if mq:
            maquinas.append(mq)
    ctrl = {}
    if "Automação" in wb.sheetnames:
        a = wb["Automação"]
        ctrl = {"origem": str(a["B3"].value or ""), "ultima": str(a["B6"].value or ""),
                "periodo": str(a["B7"].value or "")}
    wb.close()
    return {"gerado": datetime.now().strftime("%d/%m/%Y %H:%M"), "ref": ref,
            "planilha": Path(caminho).name, "automacao": ctrl,
            "maquinas": maquinas, "tabelas": tabelas}


NOME_LAYOUT = "painel_layout.json"


def pastas_layout() -> list[Path]:
    """Onde procurar o layout salvo pelo painel: pasta do painel no OneDrive e automacao/."""
    out = []
    try:
        import planilha as P
        sinc = P.caminho_sincronizado(P.ler_local().get("planilha_url", ""))
        if sinc:
            out.append(sinc.parent)
    except Exception:  # noqa: BLE001
        pass
    out += [BASE / "painel", BASE]
    return out


def achar_layout() -> dict:
    """Layout mais recente (slides personalizados, títulos, comentários, metas) salvo pelo painel."""
    melhor, ts = {}, ""
    for pasta in pastas_layout():
        f = pasta / NOME_LAYOUT
        if f.exists():
            try:
                d = json.loads(f.read_text(encoding="utf8"))
            except Exception:  # noqa: BLE001
                continue
            if str(d.get("__salvo", "")) >= ts:
                melhor, ts = d, str(d.get("__salvo", ""))
    return melhor


def links_pbi_layout() -> list[dict]:
    """Links do Power BI colados em blocos do painel -> capturados na próxima atualização."""
    out, vistos = [], set()
    for sl in achar_layout().get("__custom", []) or []:
        for b in sl.get("blocos", []) or []:
            u = (b.get("url") or "").strip()
            if b.get("tipo") == "powerbi" and "powerbi.com" in u and u not in vistos:
                vistos.add(u)
                out.append({"id": id_extra(u), "url": u, "nome": b.get("titulo") or ""})
            elif (b.get("tipo") == "web" and b.get("modo") == "cartao" and not b.get("capa")
                  and u.startswith("http") and u not in vistos):
                vistos.add(u)
                out.append({"id": id_web(u), "url": u, "nome": b.get("titulo") or u, "tipo": "web"})
    return out


def id_web(url: str) -> str:
    """Mesmo hash djb2 do painel (idWeb em painel_modelo.html)."""
    h = 5381
    for ch in url.strip():
        h = (h * 33 + ord(ch)) & 0xFFFFFFFF
    return "web_" + format(h, "x")


# ---- blocos "HTML do OneDrive": cópia do arquivo sincronizado embutida no painel ----
LIMITE_HTML = 30 * 1024 * 1024


def nome_html(ref: str) -> str:
    """Nome do arquivo a partir de caminho, link do SharePoint ou nome (igual a nomeHtml no painel)."""
    from urllib.parse import unquote
    s = str(ref or "").strip()
    m = re.search(r"[?&]file=([^&#]+)", s)
    if m:
        return unquote(m.group(1)).strip()
    s = unquote(s)
    s = re.split(r"[?#]", s)[0]
    return re.split(r"[/\\]", s)[-1].strip()


def id_html(nome: str) -> str:
    h = 5381
    for ch in nome.strip().lower():
        h = (h * 33 + ord(ch)) & 0xFFFFFFFF
    return "html_" + format(h, "x")


def raizes_onedrive() -> list[Path]:
    casa = Path.home()
    rz = [p for p in casa.glob("OneDrive*") if p.is_dir()]
    rz += [p for p in (casa / "Klabin", casa / "Klabin S.A") if p.is_dir()]
    return rz


def achar_html(ref: str, nome: str) -> Path | None:
    p = Path(str(ref or "").strip().strip('"'))
    if p.suffix.lower() in (".html", ".htm") and p.is_file():
        return p
    alvo, achados = nome.lower(), []
    for raiz in raizes_onedrive():
        for dirpath, dirs, files in os.walk(raiz):
            dirs[:] = [d for d in dirs if not d.startswith(".")]
            achados += [Path(dirpath) / f for f in files if f.lower() == alvo]
    # várias cópias com o mesmo nome: usa a mais recente
    return max(achados, key=lambda x: x.stat().st_mtime) if achados else None


def htmls_layout(layout: dict) -> dict:
    """Arquivos HTML dos blocos 'html' -> {id: {nome, caminho, mod, gz(base64)}}."""
    import base64
    import gzip
    out = {}
    for sl in layout.get("__custom", []) or []:
        for b in sl.get("blocos", []) or []:
            if b.get("tipo") != "html":
                continue
            nome = (b.get("arquivo") or nome_html(b.get("caminho") or "")).strip()
            if not nome or id_html(nome) in out:
                continue
            arq = achar_html(b.get("caminho") or "", nome)
            if not arq or arq.stat().st_size > LIMITE_HTML:
                continue
            dado = arq.read_bytes()
            out[id_html(nome)] = {"nome": arq.name, "caminho": str(arq),
                                  "mod": datetime.fromtimestamp(arq.stat().st_mtime).strftime("%d/%m/%Y %H:%M"),
                                  "gz": base64.b64encode(gzip.compress(dado, 6)).decode()}
    return out


def id_extra(url: str) -> str:
    m = re.search(r"/reports/([0-9a-f-]{36})(?:/([^/?#]+))?", url)
    return ("pbi_" + m.group(1)[:8] + "_" + (m.group(2) or "inicial")) if m else "pbi_" + str(abs(hash(url)))


def nome_painel(ano: int) -> str:
    return f"Painel GMA {ano}.html"


def gerar(planilha: str | Path, saida: str | Path | None = None, fonte: str | None = None) -> list[Path]:
    dados = extrair(planilha)
    if fonte:
        dados["planilha"] = fonte
    try:
        dados["extras"] = json.loads((BASE / "painel_extras.json").read_text(encoding="utf8"))
    except Exception:  # noqa: BLE001
        dados["extras"] = {}
    layout = achar_layout()
    html = MODELO.read_text(encoding="utf8")
    js = json.dumps(dados, ensure_ascii=False).replace("</", "<\\/")
    html = html.replace("/*__DADOS__*/null", js)
    if layout:
        html = html.replace('<script id="edicoes" type="application/json">{}</script>',
                            '<script id="edicoes" type="application/json">'
                            + json.dumps(layout, ensure_ascii=False).replace("</", "<\\/") + "</script>")
    try:
        hs = htmls_layout(layout) if layout else {}
    except Exception:  # noqa: BLE001
        hs = {}
    if hs:
        html = html.replace('<script id="htmls" type="application/json">{}</script>',
                            '<script id="htmls" type="application/json">' + json.dumps(hs) + "</script>")
    destinos = [Path(saida)] if saida else [
        BASE / "painel" / nome_painel(dados["ref"]["ano"])]
    feitos = []
    for d in destinos:
        d.parent.mkdir(parents=True, exist_ok=True)
        d.write_text(html, encoding="utf8")
        feitos.append(d)
    return feitos


def url_painel(url_planilha: str, ano: int) -> str:
    """Link do painel no SharePoint: mesma pasta da planilha."""
    pasta = url_planilha.rsplit("/", 1)[0]
    return pasta + "/" + quote(nome_painel(ano))


if __name__ == "__main__":
    import planilha as P
    if len(sys.argv) > 1:
        src = sys.argv[1]
    else:
        src = P.caminho_sincronizado(P.ler_local().get("planilha_url", "")) or P.ler_local().get("planilha_local")
    out = sys.argv[2] if len(sys.argv) > 2 else None
    for f in gerar(src, out):
        print("Painel gerado:", f)
