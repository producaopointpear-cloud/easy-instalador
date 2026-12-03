# Instala / atualiza o EASY a partir do GitHub (repositorio publico producaopointpear-cloud/easy-instalador).
#  - descarrega a versao mais recente e poe-na em C:\EASY\Instalador Servicos
#  - o EASY do Corel ve a versao nova nessa pasta e atualiza-se sozinho ao abrir o Corel
#  -Instalar : alem disso cria o arranque automatico (ao entrar no Windows) e corre o INSTALADOR EASY
#  -De <pasta>: usa uma copia ja descarregada (o INSTALAR EASY.bat passa-a) em vez de descarregar outra vez
# Nos PCs que tem o "Sincronizar EASY" (C:\EASY\GitHub) nao mexe na pasta: quem a atualiza e a sincronizacao.
#  So a GRAPHICPRODUCER e a PRODUCAO enviam alteracoes; o HP e os outros so recebem.
param([switch]$Instalar, [string]$De = "")
$ErrorActionPreference = 'Stop'
$url     = 'https://github.com/producaopointpear-cloud/easy-instalador/archive/refs/heads/main.zip'
$nome    = 'Instalador Servi' + [char]0x00E7 + 'os'
$destino = "C:\EASY\$nome"
$logDir  = 'C:\EASY\Dados'
New-Item -ItemType Directory -Force $logDir | Out-Null
$log = Join-Path $logDir 'atualizar-github.log'
function Passo($t) {
    $l = (Get-Date -f 'yyyy-MM-dd HH:mm:ss') + ' | ' + $t
    Add-Content -LiteralPath $log -Value $l -Encoding UTF8
    if ($Instalar) { Write-Host ('[' + (Get-Date -f 'HH:mm:ss') + '] ' + $t) }
}
$sincronizado = Test-Path 'C:\EASY\GitHub\.git'

try {
    if ($sincronizado) {
        Passo 'Este PC sincroniza pelo GitHub (Sincronizar EASY): a pasta do instalador ja e atualizada por ai'
    } else {
        $src = $De
        if (-not $src) {
            [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
            $tmp = Join-Path $env:TEMP 'easy-instalador'
            $zip = "$tmp.zip"
            Invoke-WebRequest -Uri $url -OutFile $zip -UseBasicParsing
            if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force }
            Expand-Archive -LiteralPath $zip -DestinationPath $tmp -Force
            Remove-Item $zip -Force -ErrorAction SilentlyContinue
            $src = Join-Path $tmp 'easy-instalador-main'
        }
        if (-not (Test-Path (Join-Path $src 'InstaladorMUTOH.bas'))) { throw "O que veio do GitHub nao tem o instalador ($src)" }
        New-Item -ItemType Directory -Force $destino | Out-Null
        $n = 0
        foreach ($f in Get-ChildItem -LiteralPath $src -File) {
            if ($f.Name -eq 'README.md') { continue }
            $d = Join-Path $destino $f.Name
            if ((Test-Path -LiteralPath $d) -and ((Get-FileHash -LiteralPath $f.FullName).Hash -eq (Get-FileHash -LiteralPath $d).Hash)) { continue }
            Copy-Item -LiteralPath $f.FullName -Destination $d -Force
            $n++
        }
        Get-ChildItem -LiteralPath $destino -File | Unblock-File -ErrorAction SilentlyContinue
        $v = ''; try { $v = (Get-Content -LiteralPath (Join-Path $destino 'versao.txt') -TotalCount 1) } catch { }
        # layout das janelas (feito no editor da GRAPHICPRODUCER/PRODUCAO): poe-no ja onde o plugin o le
        $li = Join-Path $destino 'layout.ini'; $ld = Join-Path $logDir 'layout.ini'
        if ((Test-Path -LiteralPath $li) -and (-not (Test-Path -LiteralPath $ld) -or (Get-FileHash -LiteralPath $li).Hash -ne (Get-FileHash -LiteralPath $ld).Hash)) {
            Copy-Item -LiteralPath $li -Destination $ld -Force; Passo 'Layout das janelas atualizado'
        }
        if ($n -gt 0) { Passo "Atualizado do GitHub: $n ficheiro(s) novos em $destino (versao $v)" }
        else { Passo "Sem novidades no GitHub (versao $v)" }
    }

    if ($Instalar) {
        if (-not $sincronizado) {
            # ao entrar no Windows: vai buscar a versao mais recente ao GitHub (escondido, sem janelas)
            $st = [Environment]::GetFolderPath('Startup')
            $w = New-Object -ComObject WScript.Shell
            $s = $w.CreateShortcut((Join-Path $st 'EASY atualizar do GitHub.lnk'))
            $s.TargetPath = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
            $s.Arguments = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + (Join-Path $destino 'AtualizarDoGitHub.ps1') + '"'
            $s.WorkingDirectory = $destino; $s.WindowStyle = 7; $s.Save()
            Passo 'Arranque do Windows: o EASY vai buscar sempre a versao mais recente ao GitHub'
        }
        Passo 'A correr o INSTALADOR EASY...'
        & cmd.exe /c ('"' + (Join-Path $destino 'INSTALADOR EASY.bat') + '"')
    }
} catch {
    Passo ('ERRO: ' + $_.Exception.Message)
    if ($Instalar) { Write-Host ''; Write-Host '*** Nao consegui atualizar do GitHub. Verifique a ligacao a internet. ***' -ForegroundColor Yellow; exit 1 }
    exit 1
}
