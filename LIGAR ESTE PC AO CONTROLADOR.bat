@echo off
chcp 65001 >nul
title EASY PRINT - ligar este PC ao GitHub e ao Controlador
rem Corre-se UMA vez num PC novo (ex. PRINT da empresa), a partir de \\PRODUCAO\Instalador Servicos.
rem Instala o Git (se faltar), copia o repositorio do GitHub para C:\EASY\GitHub e corre o arrumar-em-C-EASY.ps1:
rem pastas C:\EASY, sincronizacao automatica de 5 em 5 min (com o Controlador), atalho, e instala o EASY no Corel.
rem Se nao conseguir ligar ao GitHub, liga so ao Controlador pela pasta partilhada (ligar-controlador.ps1).
setlocal
set "REPO=https://github.com/producaopointpear-cloud/plugin-servicos-coreldraw.git"
set "PASTA=C:\EASY\GitHub"
echo ====  LIGAR ESTE PC AO GITHUB E AO CONTROLADOR  ====
echo Se puder, feche o CorelDRAW antes (assim tambem instala o EASY no Corel).
echo.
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
if errorlevel 1 (
  echo.
  echo *** Algo falhou acima. Tire uma fotografia a esta janela e mostre ao Claude. ***
  goto fim
)
echo.
echo PRONTO. Este PC sincroniza com o GitHub de 5 em 5 minutos e aparece no Controlador daqui a 5 a 10 minutos.
goto fim
:semgithub
echo.
echo *** Nao consegui ligar ao GitHub. Para ja, ligo so ao Controlador pela pasta partilhada. ***
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0ligar-controlador.ps1"
:fim
echo.
pause
