# Janela "EASY PRINT - a atualizar" (02/12/2026), com o design do EASY (JanelaEasy.ps1).
# Programa à parte (não prende o Corel). A barra avança com os passos que o EASY escreve em instalacao_passos.log;
# no fim diz "atualizado" e fecha-se sozinha.
param([string]$Pasta = 'C:\EASY\Dados', [string]$Versao = '')
$ErrorActionPreference = 'SilentlyContinue'
$m = New-Object System.Threading.Mutex($false, 'EasyPrintAtualizando')
if (-not $m.WaitOne(0)) { exit }
$je = @((Join-Path $PSScriptRoot 'JanelaEasy.ps1'), ('C:\EASY\Instalador Servi' + [char]0x00E7 + 'os\JanelaEasy.ps1')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
. $je
$log = Join-Path $Pasta 'instalacao_passos.log'
$inicio = if (Test-Path $log) { @(Get-Content $log).Count } else { 0 }
if ($Versao -match '^(\d{4})(\d\d)(\d\d)(\d\d)(\d\d)$') { $Versao = $Matches[1] + '.' + $Matches[2] + '.' + $Matches[3] + '-' + $Matches[4] + $Matches[5] }
$vTxt = if ($Versao) { " (v$Versao)" } else { '' }

$j = NovaJanelaEasy -Titulo 'EASY PRINT' -Largura 360 -Altura 190 -Canto -SemFechar
$f = $j.Form; $txt = $j.Texto
$txt.Text = "A atualizar o EASY PRINT$vTxt.`n`nAguarde uns segundos, sem mexer no CorelDRAW."
# barra de progresso amarela sobre cinzento, na faixa de baixo
$fundoPb = New-Object Windows.Forms.Panel; $fundoPb.BackColor = $EASY_BORDA; $fundoPb.Location = New-Object Drawing.Point(12, ($f.Height - 34)); $fundoPb.Size = New-Object Drawing.Size(($f.Width - 24), 12)
$pb = New-Object Windows.Forms.Panel; $pb.BackColor = $EASY_AMARELO; $pb.Location = New-Object Drawing.Point(0, 0); $pb.Size = New-Object Drawing.Size(0, 12)
$fundoPb.Controls.Add($pb); $f.Controls.Add($fundoPb)
$total = 20

$t0 = Get-Date; $fim = $null
$tm = New-Object Windows.Forms.Timer; $tm.Interval = 400
$tm.Add_Tick({
    $linhas = if (Test-Path $log) { @(Get-Content $log | Select-Object -Skip $inicio) } else { @() }
    $pb.Width = [int]([Math]::Min(1, $linhas.Count / $total) * $fundoPb.Width)
    $acabou = $linhas | Where-Object { $_ -match 'fim \(instalado\)|NAO FICOU|Erro' } | Select-Object -Last 1
    if (-not $script:fim -and $acabou) {
        $script:fim = Get-Date
        $pb.Width = $fundoPb.Width
        if ($acabou -match 'fim \(instalado\)') { $txt.Text = "EASY PRINT atualizado$vTxt.`n`nCarregue outra vez em SERVIÇO para continuar." }
        else { $txt.Text = "A atualização do EASY PRINT não acabou bem.`n`nFeche e volte a abrir o CorelDRAW." }
    }
    if ($script:fim -and ((Get-Date) - $script:fim).TotalSeconds -gt 6) { $tm.Stop(); $f.Close() }
    if (((Get-Date) - $t0).TotalSeconds -gt 240) { $tm.Stop(); $f.Close() }
})
$f.Add_Load({ $tm.Start() })
[Windows.Forms.Application]::Run($f)
