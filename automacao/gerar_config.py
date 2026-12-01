"""Gera config.json a partir da planilha (descobre as linhas de cada aba).
Uso: python gerar_config.py "planilha.xlsx"
"""
import json
import sys
from pathlib import Path

import openpyxl

BASE = Path(__file__).resolve().parent
CTID = "ctid=a2fda012-a924-4452-b67d-be71576f6506&experience=power-bi"

RELATORIOS = {
    "disponibilidade": {"url": f"https://app.powerbi.com/groups/me/apps/70be47bb-97e1-40ef-a1fe-36456ff6e56a/reports/de8aff30-9710-471e-b114-114d345afd12/ReportSectionc6e8192c5ba94e05e602?{CTID}",
                        "colunas_data": ["Tabela Calendario.Data"]},
    "notas": {"url": f"https://app.powerbi.com/groups/me/apps/70be47bb-97e1-40ef-a1fe-36456ff6e56a/reports/1d993a2c-bcfc-40a8-a963-f0d1ce4fbb41/ReportSection?{CTID}",
              "colunas_data": ["Calendario.Data"]},
    "pendentes_mii": {"url": f"https://app.powerbi.com/groups/me/apps/70be47bb-97e1-40ef-a1fe-36456ff6e56a/reports/c0020a3b-a4aa-4610-ac60-6d3388a91699/ReportSection85c70b13202035b161d0?{CTID}",
                      "colunas_data": ["V_PM_NOTA.DT_UPDATE"]},
    "acidentes": {"url": f"https://app.powerbi.com/groups/me/apps/effb76ae-9cfa-41ae-9f65-eccf37678b7a/reports/cdd0a06b-ea9d-4ea3-a572-e3501d4f8754/b37d2df06c0332bb0287?{CTID}"},
    "plak": {"url": f"https://app.powerbi.com/groups/me/apps/222c6824-0a8d-4be7-9664-b90094551f30/reports/745360c7-6c38-4c6e-b0df-77f1fd402b26/2061b6b4c20c2b249da9?{CTID}"},
    "desvio_ponto": {"url": f"https://app.powerbi.com/groups/me/apps/72a82398-1277-4cc8-b5d4-7d33c9ea6d7f/reports/db382e1c-b204-48c7-a354-6600e68244b2/b630e13004d242cedba5?{CTID}"},
    "treinamentos": {"url": f"https://app.powerbi.com/groups/me/apps/dc48c730-9946-4f43-8afe-78db75033b55/reports/f127b85d-77e6-423a-a549-6942c5f44651/6ce67e35b0758000b6c0?{CTID}"},
    "historico_equip": {"url": f"https://app.powerbi.com/groups/me/apps/70be47bb-97e1-40ef-a1fe-36456ff6e56a/reports/0c36eef5-1d4d-4d81-a4c9-d3ecdfcf2d96/ReportSection?{CTID}"},
}

# Aba da planilha -> nome da máquina no Power BI (Meta.Maquina Abrev)
MAQUINAS = {
    "PMAD COMUM": "PMAD Comum", "PMAD L1": "PMAD L1", "PMAD L2": "PMAD L2", "PMAD L3": "PMAD L3",
    "PMAD L4": "PMAD L4", "PMAD L5": "PMAD L5", "PMAD L6": "PMAD L6", "PMAD L7": "PMAD L7",
    "DIG. HW": "Dig. Euca", "DIG. SW": "Dig. Pinus", "BRANQ. HW": "Branq. Euca", "BRANQ. SW": "Branq. Pinus",
    "BCTMP": "BCTMP", "DIG. KRAFT1": "Dig 3", "L KRAFT1": "L Kraft 1", "DIG. KRAFT2": "Dig 4",
    "L KRAFT2 ": "L Kraft 2", "EVAP. 1": "Evap. 1", "EVAP. 2": "Evap. 2", "CDR 1": "CDR1", "CDR 2": "CDR 2",
    "CAUST. 1": "Caust. 1", "CAUST. 2": "Caust. 2", "FORNO CAL 1": "Forno Cal 1", "FORNO CAL 2": "Forno Cal 2",
    "FORNO CAL 3": "Forno Cal 3", "CDF 1": "CDF1", "CDF 2": "CDF 2", "TG 1": "TG1", "TG 2": "TG2", "TG 3": "TG3",
    "ETA": "ETA", "ETE": "ETE", "Dióxido de Cloro": "Dioxido Cloro", "Gaseificação": "Gaseificação",
    "Ácido Sulfúrico": "Ac. Sulfurico", "Sulfato de Potássio": "Sulfato", "Tall Oil": "Tall Oil",
}

# Na planilha a linha MFIP agrega MFIP + PMAD (validado com Notas e Pendentes MII)
AREAS = {"MFIP": "MFIP+PMAD", "MREC": "MREC", "MUPQ": "MUPQ", "TURN": "TURN", "TURNO": "TURN"}


def linha(ws, col, texto, inicio=1, fim=60):
    for r in range(inicio, fim):
        v = ws.cell(r, col).value
        if isinstance(v, str) and v.strip().upper() == texto.upper():
            return r
    return None


def blocos_area(ws):
    """{'MFIP': linha_inicio, ...} pela coluna A."""
    out = {}
    for r in range(6, 60):
        v = ws.cell(r, 1).value
        if isinstance(v, str) and v.strip().upper() in AREAS:
            out[v.strip().upper()] = r
    return out


def main():
    wb = openpyxl.load_workbook(sys.argv[1])
    regras = []

    # 1) Disponibilidade
    for aba, maq in MAQUINAS.items():
        if aba not in wb.sheetnames:
            continue
        r = linha(wb[aba], 1, "REAL")
        regras.append({"id": f"disp_{maq}", "aba": aba, "relatorio": "disponibilidade",
                       "visual": {"campos_contem": ["Maquina Abrev", "Disponibilidade1"]},
                       "extrair": {"categoria": "Maquina Abrev", "valor": "Disponibilidade1"},
                       "destino": {maq: r}})

    # 2) Gestão de Notas: emitidas / encerradas por área
    ws = wb["Gestão Notas "]
    dest_em, dest_enc = {}, {}
    for area, r in blocos_area(ws).items():
        dest_em[AREAS[area]] = r
        dest_enc[AREAS[area]] = r + 1
    regras.append({"id": "notas_emitidas", "aba": "Gestão Notas ", "relatorio": "notas",
                   "visual": {"campos_contem": ["CTM.ÁREA", "_Medida.Emitidas"]},
                   "extrair": {"categoria": "CTM.ÁREA", "valor": "_Medida.Emitidas"}, "destino": dest_em})
    regras.append({"id": "notas_encerradas", "aba": "Gestão Notas ", "relatorio": "notas",
                   "visual": {"campos_contem": ["CTM.ÁREA", "_Medida.Enc"]},
                   "extrair": {"categoria": "CTM.ÁREA", "valor": "_Medida.Enc"}, "destino": dest_enc})

    # 3) Notas pendentes no MII: contagem por área (CTM.Coordenação) x aprovador
    ws = wb["Notas Pendentes"]
    aprov = ["Coordenação Manutenção", "Coordenação Solicitante", "Planejador"]
    dest = {}
    for area, r in blocos_area(ws).items():
        for i, ap in enumerate(aprov):
            dest["+".join(f"{a}|{ap}" for a in AREAS[area].split("+"))] = r + i
    regras.append({"id": "pendentes_mii", "aba": "Notas Pendentes", "relatorio": "pendentes_mii",
                   "visual": {"campos_contem": ["CTM.Coordenação", "DS_APROVADOR"]},
                   "extrair": {"modo": "contar", "agrupar": ["CTM.Coordenação", "DS_APROVADOR"]},
                   "destino": dest})

    # 4) Ocorrências de disponibilidade (lista no bloco DESTAQUES de cada aba de máquina)
    regras.append({"id": "ocorrencias_disp", "tipo": "ocorrencias_disponibilidade", "aba": "(abas de máquinas)",
                   "relatorio": "disponibilidade"})

    # 5) Acidentes ASA/PS/ACA do mês: contagem por área x Próprios/Terceiros + lista
    ws = wb["Acidentes"]
    lin = {("TURN" if a == "TURNO" else a): [r, r + 1] for a, r in blocos_area(ws).items() if a != "GMA"}
    regras.append({"id": "acidentes", "tipo": "acidentes", "aba": "Acidentes", "relatorio": "acidentes",
                   "substituir_mes": "MesAtual", "linhas": lin})

    # 6) Backlog: notas pendentes por faixa de dias (página Pendentes) filtrado por área
    ws = wb["Backlog"]
    # faixas do Power BI: "1. Até 30" ... "5. De 366 até 545", "6. ..." -> acima de 365 soma na linha 5
    faixas = ["1.", "2.", "3.", "4.", "5.+6.+7.+8.+9."]
    for area, r in blocos_area(ws).items():
        if area == "GMA":
            continue
        regras.append({"id": f"backlog_{area}", "aba": "Backlog", "relatorio": "notas",
                       "pagina": "ReportSection254c0bee86bacb0c93e3", "periodo": "nenhum",
                       "filtros": [{"coluna": "CTM.ÁREA", "valores": AREAS[area].split("+")}],
                       "visual": {"campos_contem": ["Aging (Dias)", "Pendentes"]},
                       "extrair": {"categoria": "Aging (Dias)", "valor": "Pendentes", "prefixo": True},
                       "destino": {f: r + i for i, f in enumerate(faixas)}})

    # 7) RI: % retorno de informação por área (média das semanas, como no Power BI)
    ws = wb["RI"]
    areas_ri = []
    for r in range(6, 20):
        a = str(ws.cell(r, 1).value or "").strip().upper()
        chave = "TURN" if a in ("TURNO", "TURN") else a
        if chave in AREAS:
            areas_ri.append({"nome": chave, "valores": AREAS[chave].split("+"), "linha": r})
    regras.append({"id": "ri", "tipo": "ri", "aba": "RI", "relatorio": "notas",
                   "pagina": "ReportSection1f5172003d0c10050d71", "areas": areas_ri})

    # 8) Abas ainda sem regra automática (precisam de regra de negócio / acesso)
    pend = {
        "Horas Extras": "Não há dados de HE no Power BI de Notas nem nos demais relatórios mapeados. Informar a fonte (SAP/RH).",
        "Custos Distr GMA": "O Power BI de Notas não tem valores de custo. Informar o relatório de custos (Controladoria, contas 999).",
        "Card's": "Link é Power Apps (sem API de dados).",
        "Ações no Plak": "Relatório 'plak' acessível (fGenuPlak: status, responsável, unidade). Falta a regra responsável -> área GMA.",
        "Desvio de ponto": "Sem acesso nesta máquina (relatório Acompanhamento HEs PUMA). No PC do colaborador: rodar DESCOBRIR.bat e mapear.py.",
        "Treinamentos": "Relatório 'treinamentos' acessível (FluxoMatriz: tipo, unidade org., GAP). Falta a regra unidade org. -> área GMA e a contagem de pendentes.",
        "Histórico de equipamentos": "Relatório 'historico_equip' acessível. Falta definir quais indicadores entram na aba.",
    }
    for aba, obs in pend.items():
        regras.append({"id": f"pend_{aba}", "aba": aba, "pendente": True, "obs": obs})

    cfg = {"_leia": "Gerado por gerar_config.py. periodo por regra: 'mes_ate_fim_semana' (padrão: 01/mês até o fim do período do clique) | 'semana' (só a semana) | 'nenhum'.",
           "conta_microsoft": "@klabin.com.br", "relatorios": RELATORIOS, "regras": regras,
           "maquinas_disponibilidade": {"_obs": "nome da máquina no Power BI -> aba (\"\" = ignorar). Vazio usa as regras padrão."},
           "disponibilidade_ignorar_classes": [],
           "extras_painel": [
               {"id": "qualidade_registro_turno", "nome": "Qualidade do registro de notas – Turno (MRC)",
                "url": "https://app.powerbi.com/groups/me/apps/70be47bb-97e1-40ef-a1fe-36456ff6e56a/reports/18c3f44f-62dd-4b79-8200-e0f0ec23141a/07b389d212f995918476?" + CTID},
               {"id": "ri_notas_sem_retorno", "nome": "Retorno de Informação – notas sem RI",
                "url": "https://app.powerbi.com/groups/me/apps/70be47bb-97e1-40ef-a1fe-36456ff6e56a/reports/1d993a2c-bcfc-40a8-a963-f0d1ce4fbb41/ReportSection1f5172003d0c10050d71?" + CTID},
               {"id": "pbi_f127b85d_34707ecf024364a20c19", "nome": "Matriz de Conhecimento – Status geral",
                "url": "https://app.powerbi.com/groups/me/apps/dc48c730-9946-4f43-8afe-78db75033b55/reports/f127b85d-77e6-423a-a549-6942c5f44651/34707ecf024364a20c19?" + CTID}],
           "acidentes": {"tipos": ["ASA", "PS", "ACA"],
                         "_obs": "Área pelo início do comentário (ex.: 'CDR I - ...'). Sem área = não conta e aparece como VERIFICAR.",
                         "areas": {"MFIP": ["linha de fibras", "fibras", "digestor", "branqueamento", "bctmp",
                                            "preparo de madeira", "patio de madeira", "pmad", "picador"],
                                   "MREC": ["recuperacao", "cdr", "caldeira de recuperacao", "evaporacao",
                                            "caustificacao", "forno de cal"],
                                   "MUPQ": ["utilidades", "eta", "ete", "caldeira de forca", "cdf", "turbo gerador", "tg",
                                            "dioxido", "acido sulfurico", "gaseificacao", "tall oil", "sulfato",
                                            "produtos quimicos"],
                                   "TURN": ["turno"]}}}
    (BASE / "config.json").write_text(json.dumps(cfg, ensure_ascii=False, indent=1), encoding="utf8")
    print(f"config.json: {len([r for r in regras if not r.get('pendente')])} regras automáticas, "
          f"{len([r for r in regras if r.get('pendente')])} pendentes")


if __name__ == "__main__":
    main()
