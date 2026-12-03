@echo off
rem ======================================================================
rem  1 - PARTILHAR INSTALADOR  (correr UMA VEZ no PC que partilha a pasta:
rem      GRAPHICPRODUCER e/ou PRODUCAO)
rem  - partilha a pasta "Instalador Servicos" na rede (so leitura)
rem  - da permissao de leitura/execucao a todos os PCs da rede
rem  - desbloqueia os ficheiros e liga a partilha de ficheiros na firewall
rem  Pede administrador sozinho.
rem ======================================================================
net session >nul 2>&1
if not errorlevel 1 goto admin
echo A pedir permissao de administrador...
powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
exit /b
:admin
title Partilhar instalador EASY na rede
powershell -NoProfile -ExecutionPolicy Bypass -Command "iex ((Get-Content -LiteralPath '%~f0' -Raw -Encoding UTF8) -split '#INICIO-PS#')[2]"
echo.
echo Carregue numa tecla para fechar.
pause >nul
exit /b

#INICIO-PS#
$ErrorActionPreference = 'Continue'
$nome  = 'Instalador Servi' + [char]0x00E7 + 'os'
$pasta = 'C:\EASY\' + $nome
function Passo($t) { Write-Host ('  OK  ' + $t) -ForegroundColor Green }
function Aviso($t) { Write-Host ('  !!  ' + $t) -ForegroundColor Yellow }

Write-Host ''
Write-Host '====  PARTILHAR INSTALADOR EASY NA REDE  ====' -ForegroundColor Cyan
Write-Host ''

# 1) pasta: usa a partilha que ja existir com este nome; senao C:\EASY\Instalador Servicos
$share = Get-SmbShare -Name $nome -ErrorAction SilentlyContinue
if ($share) { $pasta = $share.Path }
if (-not (Test-Path -LiteralPath $pasta)) {
    $pasta = Read-Host 'Nao encontrei a pasta do instalador. Escreva o caminho completo (ex: C:\EASY\Instalador Servicos)'
    if (-not (Test-Path -LiteralPath $pasta)) { Aviso "A pasta '$pasta' nao existe. Nada foi alterado."; return }
}
Passo "Pasta do instalador: $pasta"

# nomes dos grupos no idioma deste Windows (Todos / Everyone, Utilizadores autenticados ...)
$todos = (New-Object Security.Principal.SecurityIdentifier 'S-1-1-0').Translate([Security.Principal.NTAccount]).Value
$auten = (New-Object Security.Principal.SecurityIdentifier 'S-1-5-11').Translate([Security.Principal.NTAccount]).Value

# 2) partilha de rede (so leitura para todos)
try {
    if (-not $share) {
        New-SmbShare -Name $nome -Path $pasta -ReadAccess $todos -ErrorAction Stop | Out-Null
        Passo "Partilha criada: \\$env:COMPUTERNAME\$nome"
    } else {
        $tem = Get-SmbShareAccess -Name $nome | Where-Object { $_.AccountName -eq $todos -and $_.AccessControlType -eq 'Allow' }
        if (-not $tem) { Grant-SmbShareAccess -Name $nome -AccountName $todos -AccessRight Read -Force -ErrorAction Stop | Out-Null; Passo "Partilha ja existia; leitura dada a '$todos'" }
        else { Passo ("Partilha ja existia; '$todos' ja tem acesso (" + $tem[0].AccessRight + "), nao mexi") }
    }
} catch { Aviso ('Partilha: ' + $_.Exception.Message) }

# 3) permissoes da pasta e de todos os ficheiros (ler e executar) - e isto que da o erro "Nao tem permissao"
& icacls.exe "$pasta" /grant '*S-1-1-0:(OI)(CI)RX' '*S-1-5-11:(OI)(CI)RX' /T /C /Q | Out-Null
if ($LASTEXITCODE -eq 0) { Passo "Permissao de ler/executar dada a '$todos' e '$auten' (pasta e ficheiros)" }
else { Aviso "icacls terminou com codigo $LASTEXITCODE (alguns ficheiros podem estar abertos; volte a correr mais tarde)" }

# 4) tira o bloqueio "ficheiro vindo da Internet" dos ficheiros
Get-ChildItem -LiteralPath $pasta -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue
Passo 'Ficheiros desbloqueados'

# 4b) pasta no OneDrive: ficheiros so na nuvem dao "Nao tem permissao" a quem entra pela rede.
#     'Manter sempre neste dispositivo' (attrib +P -U) obriga o OneDrive a descarregar e guardar tudo no PC.
if ($pasta -match 'OneDrive') {
    & attrib.exe +P -U "$pasta" | Out-Null
    & attrib.exe +P -U "$pasta\*" /S /D | Out-Null
    Passo 'OneDrive: pasta marcada como "Manter sempre neste dispositivo" (os ficheiros vao ser descarregados)'
    Aviso 'Espere que o OneDrive acabe de descarregar (icone com visto verde cheio) antes de instalar nos outros PCs'
}

# 5) firewall: Partilha de Ficheiros e Impressoras + Detecao de rede (nomes independentes do idioma)
& netsh.exe advfirewall firewall set rule group="@FirewallAPI.dll,-28502" new enable=Yes | Out-Null
& netsh.exe advfirewall firewall set rule group="@FirewallAPI.dll,-32752" new enable=Yes | Out-Null
Passo 'Partilha de ficheiros e detecao de rede ligadas na firewall'

# 6) rede publica bloqueia partilhas: passa a rede atual para Privada
$pub = Get-NetConnectionProfile -ErrorAction SilentlyContinue | Where-Object { $_.NetworkCategory -eq 'Public' }
foreach ($p in $pub) {
    try { Set-NetConnectionProfile -InterfaceIndex $p.InterfaceIndex -NetworkCategory Private -ErrorAction Stop; Passo ("Rede '" + $p.Name + "' passou de Publica para Privada") }
    catch { Aviso ("Nao consegui passar a rede '" + $p.Name + "' para Privada: " + $_.Exception.Message) }
}

Write-Host ''
Write-Host 'FEITO. Nos outros PCs o instalador fica em:' -ForegroundColor Cyan
Write-Host ("   \\$env:COMPUTERNAME\$nome\INSTALADOR EASY.bat") -ForegroundColor White
Write-Host '   (os outros PCs entram com um utilizador e palavra-passe DESTE PC)'
