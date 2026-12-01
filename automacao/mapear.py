"""Mapeador automático: cruza os valores já preenchidos na planilha (coluna do
mês de referência) com todos os dados capturados na descoberta e sugere, para
cada linha da planilha, de qual relatório / visual / medida / categoria o
valor vem.

Uso: python mapear.py "planilha.xlsx" NOV
Gera: descoberta/mapeamento_sugerido.json e descoberta/mapeamento.txt
"""
from __future__ import annotations

import json
import re
import sys
import unicodedata
from pathlib import Path

import openpyxl

BASE = Path(__file__).resolve().parent
DESC = BASE / "descoberta"
MESES = ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN", "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"]


def norm(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "", s.lower())


def alvos_planilha(caminho: str, mes: str):
    wf = openpyxl.load_workbook(caminho)                 # fórmulas
    wv = openpyxl.load_workbook(caminho, data_only=True)  # valores
    out = []
    for ws in wf.worksheets:
        if ws.sheet_state != "visible":
            continue
        col = hdr = None
        for r in range(1, 12):
            for c in range(1, 22):
                if str(ws.cell(r, c).value).strip().upper() == mes:
                    col, hdr = c, r
                    break
            if col:
                break
        if not col:
            continue
        area = ""
        for r in range(hdr + 1, ws.max_row + 1):
            a = ws.cell(r, 1).value
            if isinstance(a, str) and a.strip():
                if a.strip().isupper() and len(a.strip()) <= 6:
                    area = a.strip()
                elif re.match(r"^(DESTAQUES|AÇÕES|ACIDENTES|PLAK|JANEIRO)", a.strip(), re.I):
                    break
            f = ws.cell(r, col).value
            v = wv[ws.title].cell(r, col).value
            if isinstance(f, str) and f.startswith("="):
                continue
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                rot = " ".join(str(ws.cell(r, k).value) for k in (1, 2, 3) if ws.cell(r, k).value and k < col)
                out.append({"aba": ws.title, "linha": r, "area": area, "rotulo": rot.strip(), "valor": v})
    return out


def iterar_dados():
    for arq in DESC.glob("*.json"):
        if arq.name.startswith("mapeamento"):
            continue
        d = json.loads(arq.read_text(encoding="utf8"))
        for pagina, consultas in (d.get("dados_por_pagina") or {}).items():
            if not isinstance(consultas, list):
                continue
            for q in consultas:
                for t in q.get("tabelas", []):
                    yield arq.stem, d["url"], pagina, t


def bate(a: float, b: float) -> bool:
    if a == b:
        return True
    if abs(b) < 2 and abs(a) < 2:                       # percentuais
        return abs(round(a, 4) - b) < 1e-9 or abs(a - b) < 5e-5
    return abs(a - b) <= max(0.51, abs(b) * 1e-4)         # contagens / valores


def main():
    planilha, mes = sys.argv[1], (sys.argv[2] if len(sys.argv) > 2 else "NOV").upper()
    alvos = alvos_planilha(planilha, mes)
    dados = list(iterar_dados())
    resultado = []
    for a in alvos:
        if a["valor"] == 0:
            resultado.append({**a, "candidatos": [], "obs": "valor zero - não usado para casar"})
            continue
        cands = []
        for rid, url, pagina, t in dados:
            cols = t["colunas"]
            for ln in t["linhas"]:
                textos = [str(x) for x in ln if isinstance(x, str)]
                for i, v in enumerate(ln):
                    if isinstance(v, (int, float)) and not isinstance(v, bool) and bate(v, a["valor"]):
                        score = 0
                        nt = [norm(x) for x in textos]
                        if a["area"] and any(norm(a["area"]) in x or x in norm(a["area"]) for x in nt if x):
                            score += 2
                        if any(norm(a["aba"]).replace("pmad", "pmad") in x for x in nt if x):
                            score += 2
                        cands.append({"score": score, "relatorio": rid, "pagina": pagina,
                                      "colunas": cols, "coluna_valor": cols[i] if i < len(cols) else i,
                                      "categorias": textos[:4]})
        cands.sort(key=lambda c: -c["score"])
        resultado.append({**a, "candidatos": cands[:5]})
    (DESC / "mapeamento_sugerido.json").write_text(json.dumps(resultado, ensure_ascii=False, indent=1), encoding="utf8")
    linhas = []
    for r in resultado:
        c = r["candidatos"][0] if r["candidatos"] else None
        desc = f"{c['relatorio'][:8]} | {c['pagina'][:28]} | {c['coluna_valor']} | {c['categorias']} (score {c['score']}, {len(r['candidatos'])} cand.)" if c else "-- sem correspondência --"
        linhas.append(f"{r['aba'][:22]:22} L{r['linha']:<3} {r['area']:5} {r['rotulo'][:38]:38} {r['valor']!s:>10} -> {desc}")
    (DESC / "mapeamento.txt").write_text("\n".join(linhas), encoding="utf8")
    print("\n".join(linhas))


if __name__ == "__main__":
    main()
