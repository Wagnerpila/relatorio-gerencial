"""Executa a captura semanal e gera um arquivo TSV que a macro do Excel lê.

Uso:
  python atualizar.py --inicio 2026-11-23 --fim 2026-11-29 --saida resultado.tsv

Se --inicio/--fim forem omitidos usa a semana corrente (segunda 00:00 até
domingo 23:59:59).

Formato da saída (TSV, UTF-8), uma linha por valor:
  tipo  aba  linha  mes  celula  valor  status  mensagem
  tipo = MES   -> grava ``valor`` na linha ``linha`` na coluna do mês ``mes``
                  (a macro localiza a coluna pelo cabeçalho JAN..DEZ).
  tipo = CEL   -> grava ``valor`` na célula ``celula``.
  tipo = LOG   -> apenas registro (status OK / SEM_ACESSO / PENDENTE / ERRO).

Regras ficam em config.json (veja comentários lá).
"""
from __future__ import annotations

import argparse
import json
import re
import sys
import traceback
from datetime import datetime, timedelta
from pathlib import Path

import regras_especiais as RE
from pbi_engine import BASE, SemAcesso, capturar, com_navegador, filtro_in, filtro_periodo, montar_url, print_pagina, print_relatorio

MESES = ["JAN", "FEV", "MAR", "ABR", "MAI", "JUN", "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"]


def semana_corrente(agora: datetime | None = None):
    """Período conforme o dia do clique:
    - terça a domingo: segunda-feira desta semana 00:00 até agora;
    - segunda-feira : fecha a semana anterior (segunda 00:00 a domingo 23:59:59)."""
    agora = (agora or datetime.now()).replace(microsecond=0)
    seg = (agora - timedelta(days=agora.weekday())).replace(hour=0, minute=0, second=0)
    if agora.weekday() == 0:
        return seg - timedelta(days=7), seg - timedelta(seconds=1)
    return seg, agora


def MESES_NOME_CURTO(mes: str) -> str:
    """'NOV' -> 'Novembro'."""
    return ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto",
            "Setembro", "Outubro", "Novembro", "Dezembro"][MESES.index(mes)]


def dividir_por_mes(ini: datetime, fim: datetime):
    """[(inicio, fim, 'NOV'), (inicio, fim, 'DEZ')] quando o período cruza meses."""
    partes = []
    atual = ini
    while atual <= fim:
        prox_mes = (atual.replace(day=28) + timedelta(days=4)).replace(day=1, hour=0, minute=0, second=0)
        fim_parte = min(fim, prox_mes - timedelta(seconds=1))
        partes.append((atual, fim_parte, MESES[atual.month - 1]))
        atual = prox_mes
    return partes


def periodo_da_regra(tipo: str, ini: datetime, fim: datetime):
    if tipo == "semana":
        return ini, fim
    if tipo == "mes_ate_fim_semana":       # acumulado do mês até o domingo
        return fim.replace(day=1, hour=0, minute=0, second=0), fim
    return None


def _norm(s) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def _campo_bate(nome_coluna: str, alvo: str) -> bool:
    """'Sum(Notas.Qtd)' / 'Notas.Qtd' / 'Qtd' casam com alvo 'Qtd' ou 'Notas.Qtd'."""
    n, a = _norm(nome_coluna), _norm(alvo)
    return n == a or n.endswith("." + a) or n.endswith("." + a + ")") or a in n


def escolher_tabela(consultas: list[dict], visual: dict) -> dict | None:
    """Escolhe a tabela de dados cujos campos contêm todos os ``campos_contem``."""
    alvo = visual.get("campos_contem", [])
    for c in consultas:
        for t in c.get("tabelas", []):
            cols = t["colunas"]
            if all(any(_campo_bate(col, a) for col in cols) for a in alvo):
                return t
    # Visual consultado mas sem linhas no período -> tabela vazia (= zeros)
    for c in consultas:
        campos = c.get("campos") or []
        if campos and all(any(_campo_bate(col, a) for col in campos) for a in alvo):
            if not any(t["linhas"] for t in c.get("tabelas", [])):
                return {"colunas": campos, "linhas": []}
    return None


def extrair_valores(tabela: dict, ext: dict) -> dict:
    """Retorna {chave_categoria: valor} ou {"__total__": valor}."""
    cols = tabela["colunas"]
    if ext.get("modo") == "contar":
        # Conta linhas agrupando por uma ou mais colunas -> chave "A|B"
        idxs = [next(i for i, c in enumerate(cols) if _campo_bate(c, g)) for g in ext["agrupar"]]
        out: dict = {}
        for r in tabela["linhas"]:
            k = "|".join(_norm(r[i]) if i < len(r) else "" for i in idxs)
            out[k] = out.get(k, 0) + 1
        return out
    idx_val = next(i for i, c in enumerate(cols) if _campo_bate(c, ext["valor"]))
    if not ext.get("categoria"):
        tot = sum((r[idx_val] or 0) for r in tabela["linhas"] if isinstance(r[idx_val], (int, float)))
        return {"__total__": tot}
    idx_cat = next(i for i, c in enumerate(cols) if _campo_bate(c, ext["categoria"]))
    out: dict = {}
    for r in tabela["linhas"]:
        k, v = r[idx_cat], r[idx_val]
        if isinstance(v, (int, float)):
            out[_norm(k)] = out.get(_norm(k), 0) + v
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--inicio")
    ap.add_argument("--fim")
    ap.add_argument("--saida", default=str(BASE / "resultado.tsv"))
    ap.add_argument("--config", default=str(BASE / "config.json"))
    ap.add_argument("--visivel", action="store_true", help="mostra o navegador (depuração)")
    ap.add_argument("--regras", help="só as regras cujo id começa com estes prefixos (separados por vírgula)")
    ap.add_argument("--progresso", help="arquivo JSON onde o andamento é gravado (barra de progresso na planilha)")
    a = ap.parse_args()

    ini, fim = semana_corrente()
    if a.inicio:
        ini = datetime.strptime(a.inicio, "%Y-%m-%d")
    if a.fim:
        f = datetime.strptime(a.fim, "%Y-%m-%d")
        # fim = hoje -> até agora; data passada -> até 23:59:59 daquele dia
        fim = datetime.now().replace(microsecond=0) if f.date() >= datetime.now().date() \
            else f.replace(hour=23, minute=59, second=59)
    partes = dividir_por_mes(ini, fim)   # semana que cruza meses -> uma parte por mês
    mes = MESES[fim.month - 1]
    print("Semana de referência:", " | ".join(f"{p[2]}: {p[0]:%d/%m %H:%M} a {p[1]:%d/%m %H:%M}" for p in partes), flush=True)
    print("Período gravado (acumulado do mês):",
          " | ".join(f"{p[2]}: 01/{p[1]:%m} 00:00 a {p[1]:%d/%m %H:%M}" for p in partes), flush=True)

    cfg = json.loads(Path(a.config).read_text(encoding="utf8"))
    relatorios = cfg["relatorios"]
    linhas: list[list] = []

    def log(aba, status, msg, mes_log=mes):
        linhas.append(["LOG", aba, "", mes_log, "", "", status, msg])
        print(f"[{status}] {aba} ({mes_log}): {msg}", flush=True)

    # ---- andamento: uma etapa por regra×mês e por relatório extra do painel ----
    def _filtrada(regra) -> bool:
        return bool(a.regras) and not any(regra.get("id", "").startswith(x) for x in a.regras.split(","))

    def _fontes_extras() -> list[dict]:
        if a.regras and not any("extra".startswith(x) or x.startswith("extra") for x in a.regras.split(",")):
            return []
        try:
            import painel as PN
            return list(cfg.get("extras_painel", [])) + PN.links_pbi_layout()
        except Exception:  # noqa: BLE001
            return []

    fontes_extras = _fontes_extras()
    prog = {"feito": 0, "total": max(1, sum(len(partes) for r in cfg["regras"]
                                             if not r.get("pendente") and not _filtrada(r)) + len(fontes_extras))}

    def avancar(texto: str, passo: int = 1) -> None:
        prog["feito"] = min(prog["total"], prog["feito"] + passo)
        if not a.progresso:
            return
        try:
            Path(a.progresso).write_text(json.dumps({"feito": prog["feito"], "total": prog["total"], "etapa": texto},
                                                    ensure_ascii=False), encoding="utf8")
        except OSError:
            pass

    avancar("Abrindo o Power BI…", 0)

    def rodar(ctx):
        cache: dict[tuple, object] = {}
        for regra in cfg["regras"]:
            if _filtrada(regra):
                continue
            aba = regra["aba"]
            if regra.get("pendente"):
                log(aba, "PENDENTE", regra.get("obs", "Regra ainda não mapeada (sem acesso ao relatório nesta máquina)."))
                continue
            for p_ini, p_fim, p_mes in partes:
                avancar(f"Capturando {aba.strip()} ({p_mes})")
                try:
                    rel = relatorios[regra["relatorio"]]
                    # Padrão: acumulado do mês (01/mês 00:00 até o fim do período do clique)
                    per = periodo_da_regra(regra.get("periodo", "mes_ate_fim_semana"), p_ini, p_fim)
                    filtros = []
                    for f in regra.get("filtros", []) + rel.get("filtros_fixos", []):
                        t, c = f["coluna"].split(".", 1)
                        filtros.append(filtro_in(t, c, f["valores"]))
                    url = montar_url(rel["url"], regra.get("pagina") or rel.get("pagina"), filtros)
                    subst = None
                    if regra.get("substituir_mes"):   # relatório com seletor de mês (ex.: Acidentes)
                        subst = {regra["substituir_mes"]: [f"{MESES.index(p_mes) + 1}L"]}
                        per = None
                    chave_cache = (url, per, json.dumps(subst))
                    if chave_cache not in cache:
                        cache[chave_cache] = capturar(
                            ctx, url, periodo=per, substituir=subst,
                            colunas_data=rel.get("colunas_data"), forcar_data=rel.get("coluna_data"))
                    cap = cache[chave_cache]
                    if cap.erro:
                        st = "SEM_ACESSO" if any(k in cap.erro.lower() for k in ("permiss", "autentic")) else "ERRO"
                        log(aba, st, cap.erro, p_mes)
                        break
                    if regra.get("tipo") == "ocorrencias_disponibilidade":
                        lst, sem_aba = RE.linhas_disponibilidade(cap.consultas, p_mes, p_fim.year, cfg)
                        if lst is None:
                            log(aba, "ERRO", "Tabela de apontamentos não encontrada no relatório.", p_mes)
                            continue
                        linhas.extend(lst)
                        log("Ocorrências disponibilidade", "OK",
                            f"{len(lst)} ocorrência(s) em {len({l[1] for l in lst})} aba(s)"
                            + (f"; sem aba na planilha: {', '.join(sorted(sem_aba))}" if sem_aba else ""), p_mes)
                        continue
                    if regra.get("tipo") == "ri":
                        # % de retorno de informação por área: 2 capturas por área (lista sem RI + encerradas/semana)
                        for ar in regra["areas"]:
                            fa = [filtro_in("CTM", "ÁREA", ar["valores"])]
                            k1 = (montar_url(rel["url"], regra["pagina"], fa), per)
                            k2 = (montar_url(rel["url"], rel.get("pagina_evolucao"), fa), per)
                            for k in (k1, k2):
                                if k not in cache:
                                    cache[k] = capturar(ctx, k[0], periodo=per, colunas_data=rel.get("colunas_data"))
                            res = RE.ri_semanal(cache[k1].consultas, cache[k2].consultas)
                            if res is None:
                                log(aba, "ERRO", f"RI {ar['nome']}: dados semanais não encontrados", p_mes)
                                continue
                            v, det = res
                            linhas.append(["MES", aba, ar["linha"], p_mes, p_ini.year, v, "OK", f"ri_{ar['nome']}"])
                            log(aba, "OK", f"RI {ar['nome']} = {v:.2%} (semanas: " +
                                ", ".join(f"S{w}: {e - s}/{e}={pc:.0%}" for w, (e, s, pc) in det.items()) + ")", p_mes)
                        continue
                    if regra.get("tipo") == "acidentes":
                        cfg_ac = dict(cfg.get("acidentes", {}), linhas=regra["linhas"])
                        res = RE.acidentes(cap.consultas, p_mes, p_fim.year, cfg_ac)
                        if res is None:
                            log(aba, "ERRO", "Tabela de ocorrências de segurança não encontrada.", p_mes)
                            continue
                        for l in res:
                            if l[0] == "LOG":
                                log(l[1], l[6], l[7], p_mes)
                            else:
                                linhas.append(l)
                        n = sum(int(l[5]) for l in res if l[0] == "MES")
                        log(aba, "OK", f"{n} acidente(s) ASA/PS/ACA nas áreas GMA", p_mes)
                        continue
                    tab = escolher_tabela(cap.consultas, regra["visual"])
                    if not tab:
                        log(aba, "ERRO", f"Visual com campos {regra['visual']} não encontrado no relatório.", p_mes)
                        continue
                    vals = extrair_valores(tab, regra["extrair"])
                    escala = regra["extrair"].get("multiplicar", 1)
                    for chave, linha in regra["destino"].items():
                        # "MFIP+PMAD" soma várias categorias numa mesma linha
                        if chave == "__total__":
                            v = vals.get("__total__")
                        elif regra["extrair"].get("prefixo"):   # "5.+6." soma categorias que começam assim
                            v = sum(val or 0 for k, val in vals.items()
                                    if any(k.startswith(_norm(pf)) for pf in chave.split("+")))
                        else:
                            v = sum(vals.get("|".join(_norm(p) for p in k.split("|")), 0) or 0 for k in chave.split("+"))
                        if v is None:
                            continue
                        # coluna "celula" leva o ANO, para a macro não gravar
                        # dados de outro ano na planilha anual errada
                        linhas.append(["MES", aba, linha, p_mes, p_ini.year, round(v * escala, 6), "OK", regra.get("id", "")])
                    if regra.get("carimbo_celula"):
                        linhas.append(["CEL", aba, "", p_mes, regra["carimbo_celula"],
                                       f"Dados atualizados {fim:%d/%m/%y} - período {ini:%d/%m} a {fim:%d/%m}", "OK", ""])
                    log(aba, "OK", f"{regra.get('id','')} -> {len(regra['destino'])} valor(es)", p_mes)
                except Exception as e:  # noqa: BLE001
                    log(aba, "ERRO", f"{e} | {traceback.format_exc(limit=1).strip()}", p_mes)

    def rodar_extras(ctx):
        """Relatórios extras para o painel (config 'extras_painel' + links colados no painel)."""
        fontes = fontes_extras
        if not fontes:
            return
        arq = BASE / "painel_extras.json"
        try:
            extras = json.loads(arq.read_text(encoding="utf8"))
        except Exception:  # noqa: BLE001
            extras = {}
        for f in fontes:
            avancar(f"Painel: {(f.get('nome') or f['url'])[:50]}")
            if f.get("tipo") == "web":
                img = print_pagina(ctx, f["url"])
                if img:
                    import base64
                    extras[f["id"]] = {"nome": f.get("nome") or f["url"], "url": f["url"], "pagina": None, "tabelas": [],
                                       "capturado": datetime.now().strftime("%d/%m/%Y %H:%M"),
                                       "print": "data:image/jpeg;base64," + base64.b64encode(img).decode()}
                    log("Painel", "OK", f"print da página web {f['url'][:60]}")
                else:
                    log("Painel", "ERRO", f"print da página web {f['url'][:60]}")
                continue
            try:
                cap = capturar(ctx, f["url"], espera_s=35)
                if cap.erro:
                    log("Painel", "ERRO", f"{f.get('nome') or f['url'][:60]}: {cap.erro}")
                    continue
                pag = next((pg.get("nome") for pg in cap.paginas if pg.get("secao") and pg["secao"] in f["url"]), None)
                extras[f["id"]] = {"nome": f.get("nome") or pag or "Power BI", "url": f["url"], "pagina": pag,
                                   "capturado": datetime.now().strftime("%d/%m/%Y %H:%M"),
                                   "tabelas": RE.tabelas_para_painel(cap.consultas, paginas=cap.paginas),
                                   "paginas": [{"nome": pg.get("nome"), "secao": pg.get("secao")}
                                               for pg in cap.paginas if pg.get("nome")]}
                img = print_relatorio(ctx)
                if img:
                    import base64
                    extras[f["id"]]["print"] = "data:image/jpeg;base64," + base64.b64encode(img).decode()
                log("Painel", "OK", f"extra '{extras[f['id']]['nome']}': {len(extras[f['id']]['tabelas'])} tabela(s)"
                                    + (", print ok" if img else ""))
            except Exception as e:  # noqa: BLE001
                log("Painel", "ERRO", f"extra {f.get('url','')[:60]}: {e}")
        arq.write_text(json.dumps(extras, ensure_ascii=False, default=str), encoding="utf8")

    def rodar_tudo(ctx):
        rodar(ctx)
        rodar_extras(ctx)

    try:
        com_navegador(rodar_tudo, headless=not a.visivel)
    except SemAcesso as e:
        log("GERAL", "SEM_ACESSO", str(e))
    except Exception as e:  # noqa: BLE001
        log("GERAL", "ERRO", f"Falha ao iniciar navegador: {e}")

    with open(a.saida, "w", encoding="utf8", newline="") as fh:
        fh.write("tipo\taba\tlinha\tmes\tcelula\tvalor\tstatus\tmensagem\n")
        fh.write(f"PERIODO\t\t\t{mes}\t\t{ini:%d/%m/%Y %H:%M} a {fim:%d/%m/%Y %H:%M}\tOK\t\n")
        for l in linhas:
            fh.write("\t".join(str(x).replace("\t", " ").replace("\n", " ") for x in l) + "\n")
    print(f"Saída: {a.saida}")


if __name__ == "__main__":
    sys.exit(main())
