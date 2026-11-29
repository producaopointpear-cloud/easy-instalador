@echo off
rem ======================================================================
rem  INSTALAR EASY  - instala o EASY PRINT a partir do GitHub.
rem  Basta este ficheiro (email, pen, Ambiente de Trabalho): nao precisa
rem  de pasta de rede, permissoes nem palavras-passe. So precisa de internet.
rem  Depois de instalado, o EASY vai buscar as versoes novas ao GitHub
rem  sempre que o Windows arranca.
rem ======================================================================
chcp 65001 >nul
title INSTALAR EASY (GitHub)
echo ====  INSTALAR EASY  ====
echo A descarregar a versao mais recente do GitHub...
powershell -NoProfile -ExecutionPolicy Bypass -Command "iex ((Get-Content -LiteralPath '%~f0' -Raw -Encoding UTF8) -split '#INICIO-PS#')[2]"
if errorlevel 1 (
  echo.
  echo *** A INSTALACAO FALHOU. Veja a mensagem acima. ***
  echo.
  pause
)
exit /b

#INICIO-PS#
$ErrorActionPreference = 'Stop'
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $tmp = Join-Path $env:TEMP 'easy-instalador'
    $zip = "$tmp.zip"
    Invoke-WebRequest -Uri 'https://github.com/producaopointpear-cloud/easy-instalador/archive/refs/heads/main.zip' -OutFile $zip -UseBasicParsing
    if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force }
    Expand-Archive -LiteralPath $zip -DestinationPath $tmp -Force
    Remove-Item $zip -Force -ErrorAction SilentlyContinue
    $src = Join-Path $tmp 'easy-instalador-main'
    Get-ChildItem -LiteralPath $src -File | Unblock-File -ErrorAction SilentlyContinue
    Write-Host 'Descarregado. A instalar...'
    & (Join-Path $src 'AtualizarDoGitHub.ps1') -Instalar -De $src
    exit $LASTEXITCODE
} catch {
    Write-Host ''
    Write-Host ('Erro: ' + $_.Exception.Message) -ForegroundColor Yellow
    Write-Host 'Verifique a ligacao a internet e tente outra vez.' -ForegroundColor Yellow
    exit 1
}
