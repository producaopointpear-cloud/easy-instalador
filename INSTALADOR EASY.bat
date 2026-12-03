@echo off
chcp 65001 >nul
title INSTALADOR EASY
rem Instala o EASY no CorelDRAW sem cliques. Funciona tambem a partir de uma pasta de rede (\\PC\...).
pushd "%~dp0"
echo ====  INSTALADOR EASY  ====
echo A instalar a partir de: %CD%
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0InstalarAuto.ps1" %*
if errorlevel 1 (
  echo.
  echo *** A INSTALAÇÃO FALHOU. Veja a mensagem acima. ***
) else (
  echo.
  echo === Concluído. Abra o CorelDRAW: o botão EASY está na barra. ===
)
popd
echo.
echo Carregue numa tecla para fechar esta janela.
pause >nul