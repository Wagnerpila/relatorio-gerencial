"""Vasculha os relatórios Power BI ligados à planilha.

Para cada link (lido direto das abas da planilha), abre o relatório em
segundo plano, cataloga todas as páginas/visuais e captura os dados de cada
página. Gera ``descoberta/<relatorio>.json`` e ``descoberta/resumo.txt``.

Uso:  python descobrir.py "caminho\\planilha.xlsx" [--todas-paginas]
"""
from __future__ import annotations

import json
import re
import sys
from pathlib import Path

import openpyxl

from pbi_engine import BASE, capturar, com_navegador, montar_url

SAIDA = BASE / "descoberta"


def links_da_planilha(caminho: str) -> dict[str, dict]:
    wb = openpyxl.load_workbook(caminho, read_only=False)
    links: dict[str, dict] = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                url = c.hyperlink.target if c.hyperlink else None
                if not url and isinstance(c.value, str) and c.value.startswith("http"):
                    url = c.value
                if url and ("powerbi.com" in url or "powerapps.com" in url):
                    m = re.search(r"/reports/([0-9a-f-]{36})", url)
                    chave = m.group(1) if m else url
                    d = links.setdefault(chave, {"url": url, "abas": []})
                    d["abas"].append(f"{ws.title}!{c.coordinate}")
    return links


def main():
    from datetime import datetime
    planilha = sys.argv[1]
    todas = "--todas-paginas" in sys.argv
    periodo = None
    if "--periodo" in sys.argv:   # --periodo 2026-11-01 2026-11-22
        i = sys.argv.index("--periodo")
        periodo = (datetime.strptime(sys.argv[i + 1], "%Y-%m-%d"),
                   datetime.strptime(sys.argv[i + 2], "%Y-%m-%d").replace(hour=23, minute=59, second=59))
    so = None
    if "--so" in sys.argv:        # --so <id_relatorio>
        so = sys.argv[sys.argv.index("--so") + 1]
    SAIDA.mkdir(exist_ok=True)
    links = links_da_planilha(planilha)
    resumo = []

    def rodar(ctx):
        for rid, info in links.items():
            url = info["url"]
            if so and so != rid:
                continue
            arq = SAIDA / f"{rid}.json"
            if "--pular-ok" in sys.argv and arq.exists():
                antigo = json.loads(arq.read_text(encoding="utf8"))
                if not antigo.get("erro") and all(not isinstance(v, str) for v in antigo.get("dados_por_pagina", {}).values()):
                    print(f"[OK] {rid} (já descoberto, pulando)", flush=True)
                    continue
            if "powerapps.com" in url:
                resumo.append(f"[PowerApps - sem API de dados] {info['abas']} {url}")
                continue
            cap = capturar(ctx, url, periodo=periodo)
            dados = {"url": url, "abas": info["abas"], "erro": cap.erro,
                     "paginas": cap.paginas, "esquema": cap.esquema, "dados_por_pagina": {}}
            if not cap.erro:
                dados["dados_por_pagina"]["(inicial)"] = cap.consultas
                if todas:
                    for pg in cap.paginas:
                        if not pg.get("secao"):
                            continue
                        c2 = capturar(ctx, montar_url(url, pg["secao"]), periodo=periodo)
                        print(f"   pagina {pg['nome']}: {len(c2.consultas)} consultas {c2.erro or ''}", flush=True)
                        dados["dados_por_pagina"][pg["nome"]] = c2.consultas if not c2.erro else c2.erro
            (SAIDA / f"{rid}.json").write_text(json.dumps(dados, ensure_ascii=False, indent=1, default=str), encoding="utf8")
            st = "OK" if not cap.erro else f"ERRO: {cap.erro}"
            resumo.append(f"[{st}] {rid} paginas={len(cap.paginas)} consultas={len(cap.consultas)} abas={info['abas']}")
            print(resumo[-1], flush=True)

    com_navegador(rodar)
    (SAIDA / "resumo.txt").write_text("\n".join(resumo), encoding="utf8")
    print("\n".join(resumo))


if __name__ == "__main__":
    main()
