@echo off
chcp 65001 >nul
REM Vasculha todos os relatorios Power BI da planilha e gera a pasta "descoberta".
REM Uso: arraste a planilha sobre este arquivo, ou informe o caminho.
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
set PLAN=%~1
if "%PLAN%"=="" set /p PLAN=Caminho da planilha (.xlsx/.xlsm):
python descobrir.py "%PLAN%" --todas-paginas
pause
