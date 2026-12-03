# Avisos do Windows do EasyPrint: mostra uma notificacao sempre que uma ficha e alterada (por outra pessoa).
# Arranca com o Windows (atalho na pasta Arranque). Usa o servidor que responder (PRODUCAO, Tailscale, GRAPHICPRODUCER)
# e volta a procurar se a ligacao cair (ex.: portatil que vai do escritorio para casa).
param([string]$Utilizador = $env:USERNAME, [string]$Pin = "")
$ErrorActionPreference = "SilentlyContinue"
# 02/12: a PRODUCAO mudou de IP (192.168.1.8 -> 192.168.1.5). Primeiro o endereco de C:\EASY\Dados\easyprint.txt (se existir).
$servidores = @('http://192.168.1.8:3000', 'http://192.168.1.5:3000', 'http://100.69.173.78:3000', 'http://GRAPHICPRODUCER:3000', 'http://localhost:3000')
try { $ep = (Get-Content -LiteralPath 'C:\EASY\Dados\easyprint.txt' -TotalCount 1 -ErrorAction Stop).Trim().TrimEnd('/'); if ($ep -match '^https?://') { $servidores = @($ep) + ($servidores | Where-Object { $_ -ne $ep }) } } catch { }
# uma so copia a correr
$m = New-Object System.Threading.Mutex($false, 'EasyPrintAvisos')
if (-not $m.WaitOne(0)) { exit }
[Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] > $null
$appId = '{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe'
function Toast($titulo, $texto) {
  $t = [Windows.UI.Notifications.ToastNotificationManager]::GetTemplateContent([Windows.UI.Notifications.ToastTemplateType]::ToastText02)
  $x = $t.GetElementsByTagName('text')
  $x.Item(0).AppendChild($t.CreateTextNode($titulo)) > $null
  $x.Item(1).AppendChild($t.CreateTextNode($texto)) > $null
  [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($appId).Show([Windows.UI.Notifications.ToastNotification]::new($t))
}
function Ler($srv, $caminho) {
  $w = New-Object System.Net.WebClient; $w.Encoding = [System.Text.Encoding]::UTF8
  if ($Pin) { $w.Headers.Add("X-Pin", $Pin) }
  $w.DownloadString($srv + $caminho)
}
$srv = $null; $ultimo = -1
while ($true) {
  if (-not $srv) {
    foreach ($u in $servidores) { $r = $null; $r = Ler $u "/api/changes.txt?since=-1"; if ($r) { $srv = $u; break } }
    if (-not $srv) { Start-Sleep -Seconds 10; continue }
  }
  $r = $null
  try { $r = Ler $srv "/api/changes.txt?since=$ultimo" } catch { $r = $null }
  if ($r -eq $null) { $srv = $null; Start-Sleep -Seconds 5; continue }    # ligacao caiu: procura outro servidor
  $linhas = $r -split "`n" | Where-Object { $_ }
  foreach ($l in $linhas) {
    $p = $l -split '\|', 6
    if ($p[0] -eq 'LAST') { if ($ultimo -lt 0) { $ultimo = [int]$p[1] } ; continue }
    $ultimo = [int]$p[0]
    # nao avisar das minhas proprias alteracoes FEITAS NESTE PC (o Corel deste PC escreveu no servico.log ha menos de 3 min).
    # A mesma pessoa noutro PC (ex.: ficha feita no HP) continua a receber o aviso.
    if ($p[2] -eq $Utilizador) {
      $logLocal = @('C:\EASY\Dados\servico.log', (Join-Path $env:USERPROFILE 'OneDrive\Claude Point Pear\servico.log')) | Where-Object { Test-Path $_ } | Select-Object -First 1
      if ($logLocal -and ((Get-Date) - (Get-Item $logLocal).LastWriteTime).TotalSeconds -lt 180) { continue }
    }
    $corpo = ($p[5] -replace '\\n', "`n")
    $corpo = ($corpo -split "`n" | Select-Object -Skip 1) -join "`n"
    Toast $p[4] $corpo
    Start-Sleep -Milliseconds 800
  }
  Start-Sleep -Seconds 3
}
