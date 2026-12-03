@echo off
title Repor atalhos EasyPrint
echo.
echo  ===== Repor atalhos EasyPrint e EasyPrint Painel =====
echo.
if not exist "C:\EasyPrint\server.js" goto instalar
powershell -NoProfile -ExecutionPolicy Bypass -Command "$w=New-Object -ComObject WScript.Shell; $d=[Environment]::GetFolderPath('Desktop'); $s=$w.CreateShortcut($d+'\EasyPrint.lnk'); $s.TargetPath='C:\EasyPrint\abrir-easyprint.bat'; $s.WorkingDirectory='C:\EasyPrint'; $s.WindowStyle=7; $s.IconLocation=$env:SystemRoot+'\System32\shell32.dll,13'; $s.Save(); $p=$w.CreateShortcut($d+'\EasyPrint Painel.lnk'); $p.TargetPath='C:\EasyPrint\abrir-painel.bat'; $p.WorkingDirectory='C:\EasyPrint'; $p.WindowStyle=7; $p.IconLocation=$env:SystemRoot+'\System32\shell32.dll,15'; $p.Save(); Write-Host ('  Atalhos criados em: '+$d)"
if not exist "C:\EasyPrint\abrir-painel.bat" echo  AVISO: falta C:\EasyPrint\abrir-painel.bat - o atalho do Painel nao vai abrir.
echo.
echo  Feito. O EasyPrint ja instalado em C:\EasyPrint nao foi mexido.
goto fim
:instalar
echo  O EasyPrint nao esta instalado neste PC (falta C:\EasyPrint\server.js).
echo  Vou correr o instalador completo (EasyPrint Install.bat)...
echo.
call "%~dp0EasyPrint Install.bat"
:fim
echo.
pause
