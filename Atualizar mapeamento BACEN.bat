@echo off
chcp 65001 >nul
cd /d "%~dp0"
echo Atualizando mapeamento BACEN...
python atualizar_mapeamento_bacen.py
echo.
pause
