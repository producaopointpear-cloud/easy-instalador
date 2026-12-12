# Avisos do Windows do EasyPrint: mostra uma notificacao sempre que uma ficha e alterada (por outra pessoa).
# Arranca com o Windows (atalho na pasta Arranque). Usa o servidor que responder (PRODUCAO, Tailscale, GRAPHICPRODUCER)
# e volta a procurar se a ligacao cair (ex.: portatil que vai do escritorio para casa).
param([string]$Utilizador = $env:USERNAME, [string]$Pin = "")
$ErrorActionPreference = "SilentlyContinue"
# 02/12: a PRODUCAO mudou de IP (192.168.1.8 -> 192.168.1.5). Primeiro o endereco de C:\EASY\Dados\easyprint.txt (se existir).
# 12/12: o 192.168.1.8 (endereco antigo) saiu: respondia la um painel antigo. A PRODUCAO tem agora o 192.168.1.5 fixo.
$servidores = @('http://192.168.1.5:3000', 'http://100.69.173.78:3000', 'http://GRAPHICPRODUCER:3000', 'http://localhost:3000')
try { $ep = (Get-Content -LiteralPath 'C:\EASY\Dados\easyprint.txt' -TotalCount 1 -ErrorAction Stop).Trim().TrimEnd('/'); if ($ep -match '^https?://' -and $ep -notmatch '192\.168\.1\.8') { $servidores = @($ep) + ($servidores | Where-Object { $_ -ne $ep }) } } catch { }
# 05/12 18:05: uma versao nova fecha a copia antiga que esteja a correr (antes ficava a antiga ate reiniciar o PC)
$eu = $MyInvocation.MyCommand.Path
# 05/12 18:25: registo para se ver se os avisos estao a correr (avisos.log ao lado deste ficheiro)
$logAv = Join-Path (Split-Path -Parent $eu) 'avisos.log'
function RegAv($t) { try { if ((Test-Path $logAv) -and (Get-Item $logAv).Length -gt 200KB) { Remove-Item $logAv }; Add-Content -LiteralPath $logAv -Value ((Get-Date -Format 'yyyy-MM-dd HH:mm:ss') + ' ' + $t) -Encoding UTF8 } catch { } }
RegAv ("arranque (PID $PID, utilizador $env:USERNAME, sessao " + [Diagnostics.Process]::GetCurrentProcess().SessionId + ")")
try {
  Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.ProcessId -ne $PID -and $_.CommandLine -like '*AvisosEasyPrint.ps1*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
} catch { }
Start-Sleep -Milliseconds 500
# uma so copia a correr
$m = New-Object System.Threading.Mutex($false, 'EasyPrintAvisos')
$tenho = $false; try { $tenho = $m.WaitOne(5000) } catch { $tenho = $true }   # (copia antiga fechada a forca = mutex abandonado: fica nosso)
if (-not $tenho) { RegAv 'ja ha outra copia a correr: saio'; exit }
$euData = $null; try { $euData = (Get-Item -LiteralPath $eu).LastWriteTime } catch { }
[Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] > $null
$appId = '{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe'
function Toast($titulo, $texto) {
  RegAv ("aviso: " + $titulo)
  $t = [Windows.UI.Notifications.ToastNotificationManager]::GetTemplateContent([Windows.UI.Notifications.ToastTemplateType]::ToastText02)
  $x = $t.GetElementsByTagName('text')
  $x.Item(0).AppendChild($t.CreateTextNode($titulo)) > $null
  $x.Item(1).AppendChild($t.CreateTextNode($texto)) > $null
  try { [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($appId).Show([Windows.UI.Notifications.ToastNotification]::new($t)) } catch { RegAv ('notificacao do Windows falhou: ' + $_.Exception.Message) }
}
function Ler($srv, $caminho) {
  $w = New-Object System.Net.WebClient; $w.Encoding = [System.Text.Encoding]::UTF8
  if ($Pin) { $w.Headers.Add("X-Pin", $Pin) }
  $w.DownloadString($srv + $caminho)
}
# 05/12 18:05 (Pedro): aviso tambem quando chega um PEDIDO do telemovel (pastas P-xxx / T-xxx em PRODUCAO\PEDIDOS)
$pastasPed = @('C:\PRODUCAO\PEDIDOS', '\\PRODUCAO\PRODUCAO\PEDIDOS', '\\192.168.1.5\PRODUCAO\PEDIDOS', '\\100.69.173.78\PRODUCAO\PEDIDOS')
$pedVistos = $null; $pedEnviados = @{}; $pedRaiz = $null; $pedHora = [datetime]::MinValue
# 18:27 (Pedro: "nao recebi nenhuma notificacao"): a notificacao do Windows pode estar escondida (definicoes de
# notificacoes / nao incomodar). Para os pedidos aparece TAMBEM uma janelinha do EASY no canto de baixo, ao pe do
# relogio (MensagemEasy.ps1 -Canto, design do EASY), que fecha sozinha ao fim de 20 s.
function JanelaCanto($titulo, $texto) {
  try {
    $me = @((Join-Path (Split-Path -Parent $eu) 'MensagemEasy.ps1'), ('C:\EASY\Instalador Servi' + [char]0x00E7 + 'os\MensagemEasy.ps1')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if (-not ([string]$texto).Trim()) { $texto = 'Pedido do telemovel (sem cliente)' }
    if (-not $me) { RegAv 'MensagemEasy.ps1 nao encontrado: so a notificacao do Windows'; return }
    $l = { param($s) ([string]$s -replace '["\r\n]', ' ').Trim() }
    Start-Process "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -WindowStyle Hidden -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $me + '" -Titulo "' + (& $l $titulo) + '" -Texto "' + ((& $l ($texto -replace "`n", '|'))) + '" -Segundos 20 -Botao "OK" -Canto')
    RegAv ('janela do canto: ' + $titulo)
  } catch { RegAv ('janela do canto falhou: ' + $_.Exception.Message) }
}
function CampoPedido($txt, $campo) {
  foreach ($l in ($txt -split "`r?`n")) { if ($l -match ('^' + [regex]::Escape($campo) + '\s*=(.*)$')) { return $Matches[1].Trim() } }
  return ''
}
function VerPedidos {
  if (-not $script:pedRaiz -or -not (Test-Path -LiteralPath $script:pedRaiz)) {
    $script:pedRaiz = $null
    foreach ($p in $pastasPed) { if (Test-Path -LiteralPath $p) { $script:pedRaiz = $p; break } }
    if (-not $script:pedRaiz) { return }
    RegAv ("pasta dos pedidos: " + $script:pedRaiz)
  }
  $dirs = @(Get-ChildItem -LiteralPath $script:pedRaiz -Directory -ErrorAction SilentlyContinue | Where-Object { $_.Name -match '^[TP]-?\d+' })
  $primeira = ($script:pedVistos -eq $null)
  if ($primeira) { $script:pedVistos = @{}; RegAv ("pedidos que ja existiam: " + $dirs.Count) }
  foreach ($d in $dirs) {
    $id = ($d.Name -split ' - ')[0].Trim()
    $txt = ''; try { $txt = [IO.File]::ReadAllText((Join-Path $d.FullName 'pedido.txt'), [Text.Encoding]::UTF8) } catch { }
    $cli = CampoPedido $txt 'cliente'; if (-not $cli -and $d.Name -match ' - (.+)$') { $cli = $Matches[1] }
    $trab = CampoPedido $txt 'trabalho'; $quem = CampoPedido $txt 'quem'
    $env2 = (CampoPedido $txt 'enviado') -match '^(sim|true|1)$'
    if (-not $script:pedVistos.ContainsKey($id)) {
      $script:pedVistos[$id] = 1
      if ($env2) { $script:pedEnviados[$id] = 1 }
      if (-not $primeira) {
        $l2 = (@($cli, $trab) | Where-Object { $_ }) -join ' - '
        if ($quem) { $l2 = $l2 + "`npor " + $quem }
        Toast ("EASY PRINT - Pedido novo " + $id) $l2
        JanelaCanto ("PEDIDO NOVO  " + $id) $l2
        Start-Sleep -Milliseconds 800
      }
    } elseif ($env2 -and -not $script:pedEnviados.ContainsKey($id)) {
      $script:pedEnviados[$id] = 1
      Toast ("EASY PRINT - Pedido " + $id + " enviado para a producao") ((@($cli, $trab) | Where-Object { $_ }) -join ' - ')
      JanelaCanto ("PEDIDO " + $id + " ENVIADO") ((@($cli, $trab) | Where-Object { $_ }) -join ' - ')
      Start-Sleep -Milliseconds 800
    }
  }
}

$srv = $null; $ultimo = -1
while ($true) {
  # pedidos do telemovel: de 10 em 10 segundos (mesmo sem servidor)
  if (((Get-Date) - $pedHora).TotalSeconds -ge 10) { $pedHora = Get-Date; try { VerPedidos } catch { RegAv ('erro nos pedidos: ' + $_.Exception.Message) } }
  # versao nova deste ficheiro (atualizacao do EASY): arranca a nova e sai
  try { if ($euData -and (Get-Item -LiteralPath $eu).LastWriteTime -ne $euData) { $m.ReleaseMutex(); Start-Process "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -WindowStyle Hidden -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $eu + '"'); exit } } catch { }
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
