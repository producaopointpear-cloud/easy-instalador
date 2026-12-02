# Janela "EASY PRINT - a atualizar" (02/12/2026, pedido do Pedro).
# O EASY corre-a (sem esperar por ela) quando se instala uma versao nova com o Corel aberto. Fica num canto do ecra,
# por cima das outras janelas mas sem tirar o foco ao Corel, e a barra avanca com os passos que o EASY escreve em
# instalacao_passos.log. No fim diz "atualizado" e fecha-se sozinha. Nunca prende o Corel: e um programa a parte.
param([string]$Pasta = 'C:\EASY\Dados', [string]$Versao = '')
$ErrorActionPreference = 'SilentlyContinue'
$m = New-Object System.Threading.Mutex($false, 'EasyPrintAtualizando')
if (-not $m.WaitOne(0)) { exit }
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()
$log = Join-Path $Pasta 'instalacao_passos.log'
$inicio = if (Test-Path $log) { @(Get-Content $log).Count } else { 0 }
if ($Versao -match '^(\d{4})(\d\d)(\d\d)(\d\d)(\d\d)$') { $Versao = $Matches[1] + '.' + $Matches[2] + '.' + $Matches[3] + '-' + $Matches[4] + $Matches[5] }

$f = New-Object Windows.Forms.Form
$f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.TopMost = $true; $f.StartPosition = 'Manual'
$f.Size = New-Object Drawing.Size(340, 112); $f.BackColor = [Drawing.Color]::White
$wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$f.Location = New-Object Drawing.Point(($wa.Right - 360), ($wa.Bottom - 132))
$barra = New-Object Windows.Forms.Panel; $barra.Dock = 'Top'; $barra.Height = 30; $barra.BackColor = [Drawing.Color]::FromArgb(255, 212, 0)
$tit = New-Object Windows.Forms.Label; $tit.Text = 'EASY PRINT'; $tit.Font = New-Object Drawing.Font('Segoe UI', 10, [Drawing.FontStyle]::Bold)
$tit.ForeColor = [Drawing.Color]::Black; $tit.AutoSize = $true; $tit.Location = New-Object Drawing.Point(10, 6); $barra.Controls.Add($tit)
$txt = New-Object Windows.Forms.Label; $txt.Font = New-Object Drawing.Font('Segoe UI', 9.5); $txt.AutoSize = $false
$txt.Size = New-Object Drawing.Size(320, 36); $txt.Location = New-Object Drawing.Point(10, 36)
$txt.Text = 'A atualizar o EASY PRINT' + $(if ($Versao) { " (v$Versao)" } else { '' }) + '.' + "`n" + 'Aguarde uns segundos, sem mexer no CorelDRAW.'
$pb = New-Object Windows.Forms.ProgressBar; $pb.Location = New-Object Drawing.Point(10, 80); $pb.Size = New-Object Drawing.Size(320, 18)
$pb.Minimum = 0; $pb.Maximum = 20; $pb.Style = 'Continuous'
$f.Controls.AddRange(@($txt, $pb, $barra))
$f.Add_Shown({ $f.TopMost = $true })

$t0 = Get-Date; $fim = $null
$tm = New-Object Windows.Forms.Timer; $tm.Interval = 400
$tm.Add_Tick({
    $linhas = if (Test-Path $log) { @(Get-Content $log | Select-Object -Skip $inicio) } else { @() }
    $pb.Value = [Math]::Min($pb.Maximum, [Math]::Max($pb.Value, $linhas.Count))
    $acabou = $linhas | Where-Object { $_ -match 'fim \(instalado\)|NAO FICOU|Erro' } | Select-Object -Last 1
    if (-not $script:fim -and $acabou) {
        $script:fim = Get-Date
        $pb.Value = $pb.Maximum
        if ($acabou -match 'fim \(instalado\)') { $txt.Text = 'EASY PRINT atualizado' + $(if ($Versao) { " (v$Versao)" } else { '' }) + '.' + "`n" + 'Carregue outra vez em SERVIÇO para continuar.' }
        else { $txt.Text = 'A atualização do EASY PRINT não acabou bem.' + "`n" + 'Feche e volte a abrir o CorelDRAW.' }
    }
    if ($script:fim -and ((Get-Date) - $script:fim).TotalSeconds -gt 6) { $tm.Stop(); $f.Close() }
    if (((Get-Date) - $t0).TotalSeconds -gt 240) { $tm.Stop(); $f.Close() }
})
$f.Add_Load({ $tm.Start() })
[Windows.Forms.Application]::Run($f)
