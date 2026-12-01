"""Instala a automação neste computador e (opcionalmente) cria o botão na planilha do SharePoint.

Uso:
  python instalar_botao.py "<link da planilha no SharePoint>"            -> registra + cria o botão
  python instalar_botao.py "<link da planilha no SharePoint>" --sem-botao -> só registra (2º PC:
                                                                          o botão já está na planilha)

O que faz:
1. Grava ``local.json`` com o link da planilha (cada PC tem o seu).
2. Registra o protocolo ``gma-atualizar:`` para o usuário atual (HKCU, sem admin): o clique
   no botão da planilha chama ``pythonw executar.py`` deste PC.
3. Cria/atualiza na planilha (via Excel, com backup antes) a aba "Automação" e o botão
   "ATUALIZAR DADOS POWER BI" na Capa. A planilha continua .xlsx (sem macros).
"""
import sys
import winreg
from pathlib import Path

import planilha as P

BASE = Path(__file__).resolve().parent


def registrar_protocolo() -> str:
    exe = Path(sys.executable)
    pyw = exe.with_name("pythonw.exe") if exe.with_name("pythonw.exe").exists() else exe
    comando = f'"{pyw}" "{BASE / "executar.py"}" "%1"'
    raiz = rf"Software\Classes\{P.PROTOCOLO}"
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, raiz) as k:
        winreg.SetValueEx(k, "", 0, winreg.REG_SZ, "URL:Automação Power BI GMA")
        winreg.SetValueEx(k, "URL Protocol", 0, winreg.REG_SZ, "")
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, raiz + r"\shell\open\command") as k:
        winreg.SetValueEx(k, "", 0, winreg.REG_SZ, comando)
    return comando


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 1
    url = P.normalizar_url(sys.argv[1])
    sem_botao = "--sem-botao" in sys.argv[2:]
    loc = P.ler_local()
    loc["planilha_url"] = url
    loc.setdefault("planilha_local", "")
    P.gravar_local(loc)
    print("Planilha:", url)
    sinc = P.caminho_sincronizado(url)
    print("Cópia sincronizada pelo OneDrive:", sinc or "não encontrada (usará o link direto ou planilha_local)")
    print("Protocolo registrado:", registrar_protocolo())

    if sem_botao:
        return 0
    pl = P.Planilha(url).abrir()
    try:
        print("Aberta via:", pl.origem, "->", pl.wb.FullName)
        print("Backup:", pl.backup())
        P.garantir_aba_controle(pl.wb)
        P.criar_botao(pl.wb)
        P.tentar(pl.wb.Worksheets("Capa").Activate)
        pl.fechar(salvar=True)
        print("Botão criado na aba Capa e planilha salva (o OneDrive envia ao SharePoint).")
    except Exception:
        pl.fechar(salvar=False)
        raise
    return 0


if __name__ == "__main__":
    sys.exit(main())
