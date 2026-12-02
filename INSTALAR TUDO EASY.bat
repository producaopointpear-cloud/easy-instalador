@echo off
chcp 65001 >nul
title INSTALAR TUDO EASY - PC novo
rem ============================================================================================
rem  INSTALAR TUDO EASY - prepara um PC novo de uma so vez (pode ir sozinho por email, pen ou zip):
rem   1) GitHub: instala o Git (se faltar), copia o repositorio para C:\EASY\GitHub e corre o
rem      arrumar-em-C-EASY.ps1 -> pastas C:\EASY, sincronizacao automatica de 5 em 5 min, Controlador
rem      de atualizacoes, atalho "Sincronizar EASY" e instala o EASY no CorelDRAW (se estiver fechado).
rem   2) EasyPrint Painel (fichas de servico): corre o "EasyPrint Install.bat" (pede administrador)
rem      ou, se ja estiver instalado, so repoe os atalhos EasyPrint e EasyPrint Painel.
rem  Se o GitHub falhar: instala o EASY pelo instalador publico e, se correr da pasta partilhada,
rem  liga o PC ao Controlador pela partilha (ligar-controlador.ps1).
rem ============================================================================================
setlocal
set "REPO=https://github.com/producaopointpear-cloud/plugin-servicos-coreldraw.git"
set "PASTA=C:\EASY\GitHub"
set "AQUI=%~dp0"
set "GITOK=0"
echo ====  INSTALAR TUDO EASY  ====
echo Se puder, feche o CorelDRAW antes (assim o EASY fica logo instalado no Corel).
echo.
echo ---- 1/2  GitHub, sincronizacao, Controlador e EASY no Corel ----
where git >nul 2>&1
if not errorlevel 1 goto temgit
if exist "%ProgramFiles%\Git\cmd\git.exe" goto pathgit
echo A instalar o Git (1 a 2 minutos, precisa de internet)...
winget install --id Git.Git -e --source winget --accept-package-agreements --accept-source-agreements
:pathgit
set "PATH=%ProgramFiles%\Git\cmd;%PATH%"
where git >nul 2>&1
if errorlevel 1 goto semgithub
:temgit
if exist "%PASTA%\.git" goto temrepo
if not exist "C:\EASY" mkdir "C:\EASY"
echo A copiar o repositorio do GitHub para %PASTA% ...
echo Se aparecer uma janela do GitHub, entre com a conta producaopointpear-cloud.
git clone "%REPO%" "%PASTA%"
if errorlevel 1 goto semgithub
:temrepo
powershell -NoProfile -ExecutionPolicy Bypass -File "%PASTA%\ferramentas\arrumar-em-C-EASY.ps1"
if not errorlevel 1 goto gitok
echo *** A parte do GitHub falhou acima. Tire uma fotografia a esta janela e mostre ao Claude. ***
goto painel
:gitok
set "GITOK=1"
echo GitHub: PRONTO. Este PC sincroniza de 5 em 5 minutos e aparece no Controlador daqui a 5 a 10 minutos.
goto painel

:semgithub
echo.
echo *** Nao consegui ligar ao GitHub. Instalo o EASY pelo instalador publico. ***
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; $t=Join-Path $env:TEMP 'easy-instalador'; $z=$t+'.zip'; Invoke-WebRequest -Uri 'https://github.com/producaopointpear-cloud/easy-instalador/archive/refs/heads/main.zip' -OutFile $z -UseBasicParsing; if (Test-Path $t) { Remove-Item $t -Recurse -Force }; Expand-Archive -LiteralPath $z -DestinationPath $t -Force; Remove-Item $z -Force; $s=Join-Path $t 'easy-instalador-main'; Get-ChildItem -LiteralPath $s -File | Unblock-File; & (Join-Path $s 'AtualizarDoGitHub.ps1') -Instalar -De $s"
if exist "%AQUI%ligar-controlador.ps1" powershell -NoProfile -ExecutionPolicy Bypass -File "%AQUI%ligar-controlador.ps1"

:painel
echo.
echo ---- 2/2  EasyPrint Painel (fichas de servico) ----
set "EPI="
if exist "%AQUI%EasyPrint Install.bat" set "EPI=%AQUI%EasyPrint Install.bat"
if not defined EPI for /d %%D in ("C:\EASY\Instalador Servi*os") do if exist "%%~fD\EasyPrint Install.bat" set "EPI=%%~fD\EasyPrint Install.bat"
if not defined EPI if exist "%PASTA%\instalador-easy\EasyPrint Install.bat" set "EPI=%PASTA%\instalador-easy\EasyPrint Install.bat"
if not exist "C:\EasyPrint\server.js" goto instalarpainel
echo O EasyPrint ja esta instalado: so reponho os atalhos.
powershell -NoProfile -ExecutionPolicy Bypass -Command "$w=New-Object -ComObject WScript.Shell; $d=[Environment]::GetFolderPath('Desktop'); $s=$w.CreateShortcut($d+'\EasyPrint.lnk'); $s.TargetPath='C:\EasyPrint\abrir-easyprint.bat'; $s.WorkingDirectory='C:\EasyPrint'; $s.WindowStyle=7; $s.IconLocation=$env:SystemRoot+'\System32\shell32.dll,13'; $s.Save(); $p=$w.CreateShortcut($d+'\EasyPrint Painel.lnk'); $p.TargetPath='C:\EasyPrint\abrir-painel.bat'; $p.WorkingDirectory='C:\EasyPrint'; $p.WindowStyle=7; $p.IconLocation=$env:SystemRoot+'\System32\shell32.dll,15'; $p.Save()"
goto fim
:instalarpainel
if defined EPI goto temepi
echo *** Nao encontrei o "EasyPrint Install.bat". O Painel fica por instalar. ***
goto fim
:temepi
echo Vai abrir uma janela a pedir autorizacao de administrador: carregue em Sim.
call "%EPI%"

:fim
echo.
echo ====  FIM  ====
if "%GITOK%"=="1" echo GitHub + Controlador + EASY: OK
if not "%GITOK%"=="1" echo GitHub: NAO ficou ligado - veja acima.
echo.
pause
