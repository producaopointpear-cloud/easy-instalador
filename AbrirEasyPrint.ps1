# Abre o EasyPrint (ou o Painel) como janela propria, no servidor de fichas que responder primeiro.
# Mesma ordem do plugin do Corel: PRODUCAO na rede do escritorio, PRODUCAO pelo Tailscale (casa), GRAPHICPRODUCER, este PC.
param([switch]$Painel, [switch]$Arranque)   # -Arranque: no arranque do Windows espera ate ~2 min pela rede
$servidores = 'http://192.168.1.8:3000', 'http://100.69.173.78:3000', 'http://GRAPHICPRODUCER:3000', 'http://localhost:3000'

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
    Add-Type -AssemblyName PresentationFramework
    [Windows.MessageBox]::Show("Nao consegui ligar ao servidor EasyPrint (PRODUCAO).`nVerifique a rede ou o Tailscale.", 'EasyPrint') | Out-Null
    exit 1
}
if ($Painel) { $url = $base + '/painel.html'; $tam = '1400,850' } else { $url = $base; $tam = '1500,900' }
$nav = @("$env:ProgramFiles\Google\Chrome\Application\chrome.exe", "$env:LOCALAPPDATA\Google\Chrome\Application\chrome.exe",
         "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe", "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe") |
       Where-Object { Test-Path $_ } | Select-Object -First 1
if ($nav) { Start-Process $nav -ArgumentList "--app=$url", "--window-size=$tam" } else { Start-Process $url }
