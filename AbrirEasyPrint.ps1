# Abre o EasyPrint (ou o Painel) como janela propria, no servidor de fichas que responder primeiro.
# Mesma ordem do plugin do Corel: PRODUCAO na rede do escritorio, PRODUCAO pelo Tailscale (casa), GRAPHICPRODUCER, este PC.
param([switch]$Painel, [switch]$Arranque)   # -Arranque: no arranque do Windows espera ate ~2 min pela rede
# 02/12: a PRODUCAO mudou de IP (192.168.1.8 -> 192.168.1.5). Primeiro o endereco de C:\EASY\Dados\easyprint.txt (se existir).
# 12/12: o 192.168.1.8 (endereco antigo) saiu: respondia la um painel antigo. A PRODUCAO tem agora o 192.168.1.5 fixo.
$servidores = @('http://192.168.1.5:3000', 'http://100.69.173.78:3000', 'http://GRAPHICPRODUCER:3000', 'http://localhost:3000')
try { $ep = (Get-Content -LiteralPath 'C:\EASY\Dados\easyprint.txt' -TotalCount 1 -ErrorAction Stop).Trim().TrimEnd('/'); if ($ep -match '^https?://' -and $ep -notmatch '192\.168\.1\.8') { $servidores = @($ep) + ($servidores | Where-Object { $_ -ne $ep }) } } catch { }

function Responde($u) {
    try {
        $x = [Uri]$u
        $c = New-Object Net.Sockets.TcpClient
        $a = $c.BeginConnect($x.Host, $x.Port, $null, $null)
        $ok = $a.AsyncWaitHandle.WaitOne(1200)
        if ($ok) { $c.EndConnect($a) }
        $c.Close()
        return $ok
    } catch { return $false }
}

$base = $null
$voltas = 1; if ($Arranque) { $voltas = 40 }
for ($v = 0; $v -lt $voltas -and -not $base; $v++) {
    foreach ($u in $servidores) { if (Responde $u) { $base = $u; break } }
    if (-not $base -and $v -lt $voltas - 1) { Start-Sleep 3 }
}
if (-not $base -and (Test-Path 'C:\EasyPrint\servidor-escondido.vbs')) {
    Start-Process wscript.exe 'C:\EasyPrint\servidor-escondido.vbs'     # servidor local deste PC, se existir
    Start-Sleep 3
    if (Responde 'http://localhost:3000') { $base = 'http://localhost:3000' }
}
if (-not $base) {
    if ($Arranque) { exit 1 }
    # 03/12 (Pedro): janela com o design do EASY (MensagemEasy.ps1), nunca a do Windows
    $ms = @((Join-Path $PSScriptRoot 'MensagemEasy.ps1'), ('C:\EASY\Instalador Servi' + [char]0x00E7 + 'os\MensagemEasy.ps1')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if ($ms) { & $ms -Titulo 'EasyPrint' -Texto 'Não consegui ligar ao servidor EasyPrint (PRODUÇÃO).||Verifique a rede ou o Tailscale.' }
    else { Add-Type -AssemblyName PresentationFramework; [Windows.MessageBox]::Show("Nao consegui ligar ao servidor EasyPrint (PRODUCAO).`nVerifique a rede ou o Tailscale.", 'EasyPrint') | Out-Null }
    exit 1
}
if ($Painel) { $url = $base + '/painel.html'; $tam = '1400,850' } else { $url = $base; $tam = '1500,900' }
$nav = @("$env:ProgramFiles\Google\Chrome\Application\chrome.exe", "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe",
         "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe", "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe") |
       Where-Object { Test-Path $_ } | Select-Object -First 1
if ($nav) { Start-Process $nav -ArgumentList "--app=$url", "--window-size=$tam" } else { Start-Process $url }
