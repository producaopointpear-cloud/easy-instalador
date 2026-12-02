@echo off
rem Liga este PC (sem GitHub, ex. PRINT) ao Controlador de atualizacoes do EASY PRINT. Corre-se uma vez.
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0ligar-controlador.ps1"
echo.
pause
