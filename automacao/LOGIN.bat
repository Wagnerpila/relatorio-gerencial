@echo off
chcp 65001 >nul
REM Login unico (ou quando a sessao expirar). Abre o navegador visivel.
cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
python login.py
