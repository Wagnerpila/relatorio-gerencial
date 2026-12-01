@echo off
chcp 65001 >nul
REM =====================================================================
REM  Instalação da automação Power BI -> Relatório Gerencial GMA (SharePoint)
REM  Rode uma vez em cada computador que vai executar a automação.
REM =====================================================================
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
where python >nul 2>&1 || (echo Python nao encontrado. Instale o Python 3.10+ marcando "Add to PATH". & pause & exit /b 1)

echo [1/4] Instalando bibliotecas...
python -m pip install --user --upgrade playwright openpyxl pywin32

echo [2/4] Baixando o navegador da automacao (Chromium)...
python -m playwright install chromium

echo [3/4] Login UNICO na conta Klabin (responda SIM em "Continuar conectado?")...
python login.py

echo.
echo [4/4] Cole o LINK da planilha no SharePoint e tecle Enter.
echo       (Enter vazio = usar o link ja configurado neste PC)
set "LINK="
set /p LINK=Link:
echo.
set /p BOTAO=Criar/recriar o botao na planilha? (S = primeiro PC / N = o botao ja existe) [S/N]:
if /i "%BOTAO%"=="N" (set OPC=--sem-botao) else (set OPC=)
if "%LINK%"=="" (
  python -c "import planilha as P,subprocess,sys; u=P.ler_local().get('planilha_url'); sys.exit(subprocess.call([sys.executable,'instalar_botao.py',u]+sys.argv[1:]) if u else (print('Nenhum link configurado.') or 1))" %OPC%
) else (
  python instalar_botao.py "%LINK%" %OPC%
)
echo.
echo Instalacao concluida. Abra a planilha no Excel e clique em "ATUALIZAR DADOS POWER BI" na aba Capa.
pause
