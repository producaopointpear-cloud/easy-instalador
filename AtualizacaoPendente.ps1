# EASY PRINT - "Há uma atualização" (02/12/2026, pedido do Pedro).
# O controlador abre esta janela quando ha uma versao nova do EASY por instalar e o CorelDRAW esta aberto.
# O EASY NUNCA se instala dentro de um Corel aberto (prendia o Corel). Aqui a pessoa escolhe:
#   [Atualizar agora]  -> fecha o CorelDRAW como se carregasse no X (o Corel pergunta se quer gravar o que estiver por
#                         gravar), instala com o InstalarAuto.ps1 (1 a 2 min) e volta a abrir o CorelDRAW.
#   [Daqui a 1 hora]   -> volta a perguntar daqui a uma hora.
param([string]$Local = '', [string]$Dados = 'C:\EASY\Dados', [string]$Versao = '')
$ErrorActionPreference = 'SilentlyContinue'
$m = New-Object System.Threading.Mutex($false, 'EasyPrintAtualizacaoPendente')
if (-not $m.WaitOne(0)) { exit }
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()
if ($Versao -match '^(\d{4})(\d\d)(\d\d)(\d\d)(\d\d)$') { $Versao = $Matches[1] + '.' + $Matches[2] + '.' + $Matches[3] + '-' + $Matches[4] + $Matches[5] }
$vTxt = if ($Versao) { " (v$Versao)" } else { '' }
$logI = Join-Path $Dados 'instalar-agora.log'
function Reg($t) { try { Add-Content -LiteralPath (Join-Path $Dados 'atualizacao-pendente.log') -Value ((Get-Date -f 'yyyy-MM-dd HH:mm:ss') + ' | ' + $t) } catch { } }

$f = New-Object Windows.Forms.Form
$f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $true; $f.TopMost = $true; $f.StartPosition = 'Manual'
$f.Text = 'EASY PRINT - atualizacao'
$f.Size = New-Object Drawing.Size(380, 150); $f.BackColor = [Drawing.Color]::White
$wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$f.Location = New-Object Drawing.Point(($wa.Right - 400), ($wa.Bottom - 170))
$barra = New-Object Windows.Forms.Panel; $barra.Dock = 'Top'; $barra.Height = 30; $barra.BackColor = [Drawing.Color]::FromArgb(255, 212, 0)
$tit = New-Object Windows.Forms.Label; $tit.Text = 'EASY PRINT'; $tit.Font = New-Object Drawing.Font('Segoe UI', 10, [Drawing.FontStyle]::Bold)
$tit.AutoSize = $true; $tit.Location = New-Object Drawing.Point(10, 6); $barra.Controls.Add($tit)
$txt = New-Object Windows.Forms.Label; $txt.Font = New-Object Drawing.Font('Segoe UI', 9.5); $txt.AutoSize = $false
$txt.Size = New-Object Drawing.Size(360, 54); $txt.Location = New-Object Drawing.Point(10, 36)
$txt.Text = "Há uma atualização do EASY PRINT$vTxt.`nPara a instalar, o CorelDRAW fecha e volta a abrir (1 a 2 minutos). Grave o seu trabalho antes."
$pb = New-Object Windows.Forms.ProgressBar; $pb.Location = New-Object Drawing.Point(10, 96); $pb.Size = New-Object Drawing.Size(360, 14); $pb.Style = 'Marquee'; $pb.Visible = $false
$bOk = New-Object Windows.Forms.Button; $bOk.Text = 'Atualizar agora'; $bOk.Size = New-Object Drawing.Size(150, 30); $bOk.Location = New-Object Drawing.Point(10, 108)
$bOk.BackColor = [Drawing.Color]::Black; $bOk.ForeColor = [Drawing.Color]::FromArgb(255, 212, 0); $bOk.FlatStyle = 'Flat'; $bOk.Font = New-Object Drawing.Font('Segoe UI', 9, [Drawing.FontStyle]::Bold)
$bDepois = New-Object Windows.Forms.Button; $bDepois.Text = 'Daqui a 1 hora'; $bDepois.Size = New-Object Drawing.Size(130, 30); $bDepois.Location = New-Object Drawing.Point(170, 108); $bDepois.FlatStyle = 'Flat'
$f.Controls.AddRange(@($txt, $pb, $bOk, $bDepois, $barra))

$bDepois.Add_Click({
    try { Set-Content -LiteralPath (Join-Path $Dados 'adiar-atualizacao.txt') -Value ((Get-Date).AddHours(1).ToString('yyyyMMddHHmm')) -Encoding ASCII } catch { }
    Reg 'adiada 1 hora'
    $f.Close()
})

$estado = 'inicio'; $exe = $null; $t0 = $null; $proc = $null
$tm = New-Object Windows.Forms.Timer; $tm.Interval = 1000
$tm.Add_Tick({
    switch ($script:estado) {
        'fechar' {
            $vivos = @(Get-Process CorelDRW -ErrorAction SilentlyContinue)
            if ($vivos.Count -eq 0) {
                $script:estado = 'instalar'
                $txt.Text = "A instalar o EASY PRINT$vTxt.`nAguarde 1 a 2 minutos, sem abrir o CorelDRAW."
                Reg 'Corel fechado: a instalar'
                $scr = Join-Path $Local 'InstalarAuto.ps1'
                $cmd = "& '" + $scr + "' *>&1 | Out-File -LiteralPath '" + $logI + "' -Encoding UTF8"
                $script:proc = Start-Process powershell.exe -WindowStyle Hidden -PassThru -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', $cmd
            } elseif (((Get-Date) - $script:t0).TotalMinutes -gt 10) {
                $script:estado = 'parado'; $pb.Visible = $false
                $txt.Text = "O CorelDRAW não fechou.`nGrave o trabalho, feche o CorelDRAW e carregue outra vez em Atualizar agora."
                $bOk.Visible = $true; $bDepois.Visible = $true
                Reg 'o Corel nao fechou em 10 min'
            }
        }
        'instalar' {
            if ($script:proc.HasExited) {
                $script:estado = 'fim'; $pb.Visible = $false
                $ok = (Get-Content -LiteralPath $logI -ErrorAction SilentlyContinue | Select-String 'EASY instalado') -ne $null
                if ($script:exe -and -not (Get-Process CorelDRW -ErrorAction SilentlyContinue)) { Start-Process $script:exe }
                if ($ok) { $txt.Text = "EASY PRINT atualizado$vTxt.`nO CorelDRAW está a abrir."; Reg 'instalado' }
                else { $txt.Text = "A atualização não acabou bem.`nO CorelDRAW está a abrir com a versao anterior."; Reg 'falhou (ver instalar-agora.log)' }
                $script:t0 = Get-Date
            }
        }
        'fim' { if (((Get-Date) - $script:t0).TotalSeconds -gt 10) { $tm.Stop(); $f.Close() } }
    }
})
$bOk.Add_Click({
    $p = @(Get-Process CorelDRW -ErrorAction SilentlyContinue)
    if ($p.Count -gt 0 -and $p[0].Path) { $script:exe = $p[0].Path }
    $bOk.Visible = $false; $bDepois.Visible = $false; $pb.Visible = $true
    $txt.Text = "A fechar o CorelDRAW...`nSe o CorelDRAW perguntar, grave o seu trabalho."
    Reg 'Atualizar agora'
    foreach ($x in $p) { [void]$x.CloseMainWindow() }
    $script:t0 = Get-Date; $script:estado = 'fechar'
    $tm.Start()
})
[Windows.Forms.Application]::Run($f)
