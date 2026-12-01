"""Ação do botão "ATUALIZAR DADOS POWER BI" da planilha no SharePoint.

O botão é um hyperlink ``gma-atualizar:executar``; o Windows (protocolo registrado
pelo INSTALAR.bat) chama ``pythonw executar.py gma-atualizar:executar``.

Fluxo: lê datas manuais da aba Automação -> confirma o período -> captura no
Power BI (atualizar.py, navegador oculto) -> backup -> grava na planilha -> salva
(o OneDrive/AutoSave envia ao SharePoint) -> mensagem final.

Também pode ser rodado à mão:  python executar.py  [--sem-confirmar]
"""
from __future__ import annotations

import ctypes
import json
import os
import socket
import subprocess
import sys
import time
import traceback
from datetime import datetime, timedelta
from pathlib import Path

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE))
os.chdir(BASE)

import planilha as P  # noqa: E402

LOG = BASE / "ultimo_log.txt"
TITULO = "Atualização Power BI - Relatório GMA"
MB_OK, MB_YESNO, MB_ICONINFO, MB_ICONWARN, MB_ICONERR, MB_ICONQ = 0, 4, 0x40, 0x30, 0x10, 0x20
MB_TOPMOST, MB_SETFOREGROUND, IDYES = 0x40000, 0x10000, 6


def msg(texto: str, flags: int = MB_OK | MB_ICONINFO) -> int:
    return ctypes.windll.user32.MessageBoxW(None, texto, TITULO, flags | MB_TOPMOST | MB_SETFOREGROUND)


def escrever_log(texto: str) -> None:
    with open(LOG, "a", encoding="utf8") as fh:
        fh.write(f"[{datetime.now():%d/%m/%Y %H:%M:%S}] {texto}\n")


def periodo_padrao(hoje: datetime):
    """Terça a domingo: segunda desta semana até hoje. Segunda: fecha a semana anterior."""
    d = hoje.replace(hour=0, minute=0, second=0, microsecond=0)
    seg = d - timedelta(days=d.weekday())
    if d.weekday() == 0:
        return seg - timedelta(days=7), seg - timedelta(days=1)
    return seg, d


def python_console() -> str:
    exe = Path(sys.executable)
    if exe.name.lower() == "pythonw.exe" and (exe.parent / "python.exe").exists():
        return str(exe.parent / "python.exe")
    return str(exe)


class Progresso:
    """Barra de progresso na Capa da planilha aberta pelo usuário (Excel desktop).

    Se a planilha não estiver aberta neste PC, não mostra nada (a automação segue normal)."""

    def __init__(self):
        self.wb = None
        self.ultimo = None
        try:
            import pythoncom
            pythoncom.CoInitialize()
            # a planilha em que o botão foi clicado: a do mês mais recente ou outra mensal aberta
            urls = [P.ler_local().get("planilha_url", "")] + list(reversed(P.mapa_planilhas().values()))
            for u in dict.fromkeys(u for u in urls if u):
                achou = P.Planilha(url=u)._procurar_aberta()
                if achou:
                    self.wb = achou[1]
                    break
        except Exception:  # noqa: BLE001
            self.wb = None

    def __call__(self, frac: float | None, etapa: str, erro: bool = False) -> None:
        if self.wb is None or (frac, etapa) == self.ultimo:
            return
        self.ultimo = (frac, etapa)
        try:
            P.tentar(P.mostrar_progresso, self.wb, frac, etapa, erro, vezes=3)
        except Exception:  # noqa: BLE001
            pass   # Excel ocupado/fechado: tenta de novo na próxima etapa


def rodar_captura(cmd: list[str], arq_prog: Path, prog: "Progresso", ini: float, fim: float) -> None:
    """Roda atualizar.py e transforma o andamento dele (arquivo JSON) na barra da planilha."""
    with open(LOG, "a", encoding="utf8") as fh:
        proc = subprocess.Popen(cmd + ["--progresso", str(arq_prog)], cwd=BASE, stdout=fh, stderr=subprocess.STDOUT,
                                env={**os.environ, "PYTHONIOENCODING": "utf-8"},
                                creationflags=0x08000000)  # CREATE_NO_WINDOW
        while proc.poll() is None:
            time.sleep(2)
            try:
                d = json.loads(arq_prog.read_text(encoding="utf8"))
                frac = ini + (fim - ini) * d["feito"] / max(1, d["total"])
                prog(frac, f"{d['etapa']}  ({d['feito']}/{d['total']})")
            except (OSError, ValueError, KeyError):
                pass
    arq_prog.unlink(missing_ok=True)


def atualizar_painel(pl) -> bool:
    """Gera o painel HTML com os dados recém-gravados e garante o link na Capa. Falha aqui não
    impede a gravação da planilha."""
    try:
        import painel as PN
        tmp = Path(os.environ.get("TEMP", str(BASE))) / f"painel_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        pl.wb.SaveCopyAs(str(tmp))
        dados_ano = PN.extrair(tmp)["ref"]["ano"]
        nome = PN.nome_painel(dados_ano)
        destinos = [BASE / "painel" / nome]
        sinc = P.caminho_sincronizado(pl.url) if pl.url else None
        if sinc:
            destinos.insert(0, sinc.parent / nome)   # OneDrive envia ao SharePoint
        for d in destinos:
            PN.gerar(tmp, d, fonte=str(pl.wb.Name))
            escrever_log(f"Painel: {d}")
        if pl.url:
            P.criar_link_painel(pl.wb, PN.url_painel(pl.url, dados_ano))
        tmp.unlink(missing_ok=True)
        return True
    except Exception:  # noqa: BLE001
        escrever_log("Painel não gerado: " + traceback.format_exc())
        return False


def abrir_painel() -> int:
    """Botão ABRIR PAINEL da Capa: abre o painel HTML (cópia sincronizada do OneDrive) no navegador padrão."""
    try:
        import painel as PN
        achados = []
        for pasta in PN.pastas_layout():
            achados += [f for f in pasta.glob("Painel GMA *.html") if f.is_file()]
        if not achados:
            msg("Painel ainda não foi gerado. Clique em ATUALIZAR DADOS POWER BI.", MB_ICONWARN)
            return 1
        # o do OneDrive (primeira pasta) tem preferência; entre iguais, o mais novo
        alvo = max(achados, key=lambda f: (f.parent == PN.pastas_layout()[0], f.stat().st_mtime))
        os.startfile(str(alvo))
        return 0
    except Exception as e:  # noqa: BLE001
        msg(f"Não consegui abrir o painel.\n\n{e}", MB_ICONERR)
        return 1


def ler_pbi_painel() -> int:
    """Botão 'Ler relatório agora' do painel: lê só os Power BI colados nos slides (sem gravar
    indicadores na planilha) e regenera o painel. Leva 1–2 min por relatório."""
    mutex = ctypes.windll.kernel32.CreateMutexW(None, False, "Global\\AutomacaoGMA_PowerBI")
    if ctypes.windll.kernel32.GetLastError() == 183:
        msg("Já existe uma atualização em andamento neste computador.\nAguarde a mensagem de conclusão.", MB_ICONWARN)
        return 1
    LOG.write_text("", encoding="utf8")
    escrever_log("Leitura dos Power BI do painel")
    prog = Progresso()
    prog(0.02, "Lendo os Power BI dos slides do painel…")
    saida = Path(os.environ.get("TEMP", str(BASE))) / f"extras_gma_{datetime.now():%Y%m%d_%H%M%S}.tsv"
    cmd = [python_console(), str(BASE / "atualizar.py"), "--regras", "extra", "--saida", str(saida)]
    rodar_captura(cmd, saida.with_suffix(".prog.json"), prog, 0.03, 0.85)
    saida.unlink(missing_ok=True)
    try:
        prog(0.9, "Gerando o painel…")
        pl = P.Planilha().abrir(somente_leitura=True)
        ok = atualizar_painel(pl)
        pl.fechar(salvar=False)
    except Exception as e:  # noqa: BLE001
        escrever_log(traceback.format_exc())
        ok = False
    prog(1.0 if ok else None, (f"✔ Power BI do painel lidos em {datetime.now():%d/%m %H:%M}" if ok
                               else "✖ Falha ao gerar o painel. Veja ultimo_log.txt"), erro=not ok)
    msg("Relatórios do Power BI lidos.\n\nRecarregue o painel no navegador (F5) e escolha os dados no bloco (⚙)."
        if ok else f"Não consegui gerar o painel.\nVeja {LOG}", MB_ICONINFO if ok else MB_ICONERR)
    del mutex
    return 0 if ok else 1


def main() -> int:
    args = sys.argv[1:]
    if any(a.lower().rstrip("/").endswith(":ping") for a in args):
        (BASE / "ping.txt").write_text(f"protocolo OK {datetime.now():%d/%m/%Y %H:%M:%S}\n", encoding="utf8")
        return 0
    if any(a.lower().rstrip("/").endswith(":painel") for a in args):
        return abrir_painel()
    if any(a.lower().rstrip("/").endswith(":lerpbi") for a in args):
        return ler_pbi_painel()
    confirmar = "--sem-confirmar" not in args

    # Uma execução por vez (evita duplo clique)
    mutex = ctypes.windll.kernel32.CreateMutexW(None, False, "Global\\AutomacaoGMA_PowerBI")
    if ctypes.windll.kernel32.GetLastError() == 183:  # ERROR_ALREADY_EXISTS
        msg("Já existe uma atualização em andamento neste computador.\nAguarde a mensagem de conclusão.", MB_ICONWARN)
        return 1

    LOG.write_text("", encoding="utf8")
    escrever_log("Início pelo botão" if confirmar else "Início manual")

    # 1) Datas manuais (aba Automação B4/B5)
    try:
        pl = P.Planilha().abrir(somente_leitura=True)
        ini_m, fim_m = P.ler_datas_manuais(pl.wb)
        escrever_log(f"Planilha: {pl.origem}")
        pl.fechar(salvar=False)
    except Exception as e:  # noqa: BLE001
        escrever_log(traceback.format_exc())
        msg(f"Não consegui abrir a planilha principal.\n\n{e}\n\nVeja {LOG}", MB_ICONERR)
        return 1

    ini, fim = periodo_padrao(datetime.now())
    ini, fim = ini_m or ini, fim_m or fim
    ate_agora = fim.date() >= datetime.now().date()
    fim_txt = f"agora ({datetime.now():%d/%m/%Y %H:%M})" if ate_agora else f"{fim:%d/%m/%Y} 23:59"
    periodo_txt = f"{ini:%d/%m/%Y} 00:00 a " + (f"{datetime.now():%d/%m/%Y %H:%M}" if ate_agora else f"{fim:%d/%m/%Y} 23:59")

    # Semana que cruza a virada do mês: cada mês recebe só os seus dias (acumulado próprio)
    meses_txt = ""
    if (ini.year, ini.month) != (fim.year, fim.month):
        from atualizar import MESES_NOME_CURTO as _nm, dividir_por_mes
        fim_real = datetime.now().replace(microsecond=0) if ate_agora else fim.replace(hour=23, minute=59, second=59)
        meses_txt = "A semana cruza a virada do mês. Gravação separada:\n" + "\n".join(
            f"   • {_nm(m)}: 01/{p_fim:%m} 00:00 a {p_fim:%d/%m} "
            + ("agora" if p_fim == fim_real and ate_agora else f"{p_fim:%H:%M}")
            for p_ini, p_fim, m in dividir_por_mes(ini, fim_real)) + "\n\n"

    if confirmar and msg(
            "Atualizar os dados do Power BI (acumulado do mês) na planilha do SharePoint?\n\n"
            f"Semana de referência: {ini:%d/%m/%Y} 00:00  até  {fim_txt}\n\n"
            + meses_txt +
            "A captura roda em segundo plano e leva alguns minutos.\n"
            "Você será avisado ao final. Pode continuar usando o Excel.",
            MB_YESNO | MB_ICONQ) != IDYES:
        escrever_log("Cancelado pelo usuário")
        return 0

    # 2) Captura no Power BI (0–85% da barra de progresso na Capa)
    prog = Progresso()
    prog(0.02, f"Iniciando a atualização ({datetime.now():%d/%m %H:%M})…")
    saida = Path(os.environ.get("TEMP", str(BASE))) / f"resultado_gma_{datetime.now():%Y%m%d_%H%M%S}.tsv"
    cmd = [python_console(), str(BASE / "atualizar.py"), "--inicio", f"{ini:%Y-%m-%d}",
           "--fim", f"{fim:%Y-%m-%d}", "--saida", str(saida)]
    escrever_log("Captura: " + " ".join(cmd))
    rodar_captura(cmd, saida.with_suffix(".prog.json"), prog, 0.03, 0.85)
    if not saida.exists():
        prog(None, f"✖ A captura falhou ({datetime.now():%d/%m %H:%M}). Veja ultimo_log.txt", erro=True)
        msg(f"A captura não gerou resultado.\nVeja {LOG}", MB_ICONERR)
        return 1
    texto = saida.read_text(encoding="utf8")
    sessao_expirada = "GERAL\t\t\t" in texto and "SEM_ACESSO" in texto

    # 3) Gravar: uma planilha por mês. Os dados do mês M vão para a planilha de M e para as
    #    planilhas dos meses seguintes do mesmo ano (que guardam o histórico do ano todo).
    criadas = []
    try:
        from atualizar import dividir_por_mes
        fim_real = datetime.now().replace(microsecond=0) if ate_agora else fim.replace(hour=23, minute=59, second=59)
        partes = [(P.chave_mes(a.year, a.month), m, a, b) for a, b, m in dividir_por_mes(ini, fim_real)]
        prog(0.86, "Conferindo a planilha do mês…")
        for k, m, a, b in partes:
            _, nova = P.garantir_planilha_mes(a.year, a.month, log=escrever_log)
            if nova:
                criadas.append(f"{P.MESES_TITULO[a.month - 1]}/{a.year}")
        mapa = P.mapa_planilhas()
        ultima = max(mapa)
        cab, *corpo = texto.splitlines()
        sigla_chave = {m: k for k, m, _, _ in partes}
        alvos = [k for k in mapa if k >= partes[0][0] and k[:4] == partes[0][0][:4]]  # mesmo ano
        cont = {"ok": 0, "pend": 0, "erro": 0}
        confirmados = []
        for i, alvo in enumerate(alvos):
            # linhas dos meses <= alvo; linhas sem mês reconhecido (ex.: GERAL) vão para a última planilha
            sel = [ln for ln in corpo
                   if (sigla_chave.get(ln.split("\t")[3] if ln.count("\t") >= 3 else "") or ultima) <= alvo]
            arq = saida.with_name(f"{saida.stem}_{alvo}.tsv")
            arq.write_text("\n".join([cab] + sel) + "\n", encoding="utf8")
            parte = max((p for p in partes if p[0] <= alvo), key=lambda p: p[0])
            per_txt = periodo_txt if parte is partes[-1] else \
                f"{parte[2]:%d/%m/%Y %H:%M} a {parte[3]:%d/%m/%Y %H:%M}"
            prog(0.87 + 0.08 * i / len(alvos), f"Gravando na planilha de {alvo}…")
            pl = P.Planilha(url=mapa[alvo]).abrir()
            escrever_log(f"Gravando ({alvo}) em: {pl.origem} ({pl.wb.FullName})")
            escrever_log(f"Backup: {pl.backup()}")
            c = P.aplicar_resultado(pl.wb, str(arq), per_txt, socket.gethostname())
            if alvo == ultima:
                cont = c   # contagem exibida = planilha do mês mais recente
                prog(0.95, "Gerando o painel de apresentação…")
                atualizar_painel(pl)
            P.tentar(P.mostrar_progresso, pl.wb, 1.0,
                     f"✔ Atualizado em {datetime.now():%d/%m/%Y %H:%M} · {c['ok']} valores · "
                     f"{c['pend']} pendentes · {c['erro']} erros", bool(c["erro"]), vezes=10)
            pl.fechar(salvar=True)
            confirmados.append(pl.confirmado)
            arq.unlink(missing_ok=True)
            escrever_log(f"Concluído ({alvo}): {c} | envio ao SharePoint confirmado: {pl.confirmado}")
        pl.confirmado = False if False in confirmados else pl.confirmado
    except Exception as e:  # noqa: BLE001
        escrever_log(traceback.format_exc())
        prog(None, f"✖ Falhou ao gravar ({datetime.now():%d/%m %H:%M}). Veja ultimo_log.txt", erro=True)
        msg(f"A captura terminou, mas falhou ao gravar na planilha.\n\n{e}\n\nVeja {LOG}", MB_ICONERR)
        return 1

    if pl.confirmado is False:
        msg("Os dados foram gravados na planilha aberta no Excel, mas o envio ao SharePoint NÃO foi confirmado.\n\n"
            "O Excel deste computador não está salvando na nuvem. Entre com a conta Klabin em\n"
            "Arquivo > Conta > Entrar, ligue o Salvamento Automático e salve (Ctrl+B).\n"
            "Outra opção: feche a planilha no Excel desktop e use o botão pelo Excel na web.", MB_ICONWARN)
        return 0
    extra = "\n\nA sessão Microsoft expirou: execute LOGIN.bat e clique de novo." if sessao_expirada else ""
    if criadas:
        extra += ("\n\nNova planilha criada para " + ", ".join(criadas) + " na pasta do OneDrive "
                  "(Relatório Gerencial Manutenção). A partir de agora use o botão nela.")
    msg("Atualização concluída e salva na planilha do SharePoint.\n\n"
        f"Valores gravados: {cont['ok']}\n"
        f"Abas pendentes/sem acesso: {cont['pend']}\n"
        f"Erros: {cont['erro']}\n\n"
        f"Detalhes na aba '{P.ABA_CTRL}'." + extra,
        (MB_ICONWARN if (cont["erro"] or sessao_expirada) else MB_ICONINFO))
    del mutex
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception:  # noqa: BLE001
        escrever_log(traceback.format_exc())
        msg(f"Erro inesperado. Veja {LOG}", MB_ICONERR)
        sys.exit(1)
