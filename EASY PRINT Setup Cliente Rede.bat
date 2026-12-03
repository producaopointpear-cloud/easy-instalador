@echo off
title EASY PRINT Setup Cliente Rede
rem ==========================================================================
rem  EASY PRINT Setup Cliente Rede
rem  PC na rede da empresa (a mesma da PRODUCAO). So recebe as atualizacoes.
rem  Basta este ficheiro (email, pen, zip): vai buscar sempre a versao mais
rem  recente do EASY ao GitHub e instala tudo. Pode correr-se outra vez.
rem ==========================================================================
set "ENG=%~dp0EASY PRINT Setup.ps1"
if exist "%ENG%" goto correr
echo A descarregar a versao mais recente do EASY PRINT (GitHub)...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; [Net.ServicePointManager]::SecurityProtocol='Tls12'; $t=Join-Path $env:TEMP 'easy-setup'; $z=$t+'.zip'; Invoke-WebRequest 'https://github.com/producaopointpear-cloud/easy-instalador/archive/refs/heads/main.zip' -OutFile $z -UseBasicParsing; if (Test-Path $t) { Remove-Item $t -Recurse -Force }; Expand-Archive -LiteralPath $z -DestinationPath $t -Force; Remove-Item $z -Force; Get-ChildItem $t -Recurse -File | Unblock-File"
set "ENG=%TEMP%\easy-setup\easy-instalador-main\EASY PRINT Setup.ps1"
if exist "%ENG%" goto correr
echo.
echo *** Nao consegui descarregar o EASY PRINT. Verifique a ligacao a internet e tente outra vez. ***
pause
exit /b 1
:correr
powershell -NoProfile -ExecutionPolicy Bypass -File "%ENG%" -Modo ClienteRede
echo.
pause
