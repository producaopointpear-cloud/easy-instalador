# EASY PRINT - mensagem simples com o design do EASY (JanelaEasy.ps1), em vez da janela normal do Windows (MessageBox).
# Regra do Pedro (02/12/2026): nenhuma janela do EASY usa o aspeto normal do Windows.
# Uso: powershell -File MensagemEasy.ps1 -Texto "linha 1||linha 3" [-Titulo "EASY PRINT"] [-Segundos 0] [-Botao "OK"] [-Canto]
#   -Segundos N  fecha sozinha ao fim de N segundos (0 = so fecha com o botao ou o X)
param([string]$Texto = '', [string]$Titulo = 'EASY PRINT', [int]$Segundos = 0, [string]$Botao = 'OK', [switch]$Canto)
$ErrorActionPreference = 'SilentlyContinue'
$je = @((Join-Path $PSScriptRoot 'JanelaEasy.ps1'), ('C:\EASY\Instalador Servi' + [char]0x00E7 + 'os\JanelaEasy.ps1')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
. $je
$j = NovaJanelaEasy -Titulo $Titulo -Largura 400 -Altura 210 -Canto:$Canto
$j.Texto.Text = $Texto -replace '\|', "`n"   # | no texto = mudar de linha (mais seguro de passar pela linha de comandos)
$b = BotaoEasy $j $Botao 130 140
$b.Add_Click({ $j.Form.Close() })
$j.Form.AcceptButton = $b
if ($Segundos -gt 0) {
    $tm = New-Object Windows.Forms.Timer; $tm.Interval = $Segundos * 1000
    $tm.Add_Tick({ $tm.Stop(); $j.Form.Close() })
    $j.Form.Add_Shown({ $tm.Start() })
}
$j.Form.Add_Shown({ $this.Activate() })
[Windows.Forms.Application]::Run($j.Form)
