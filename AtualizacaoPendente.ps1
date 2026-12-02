# EASY PRINT - "Há uma atualização" (02/12/2026, pedido do Pedro). Janela com o design do EASY (JanelaEasy.ps1).
# O controlador abre-a quando há uma versão nova do EASY por instalar e o CorelDRAW está aberto.
# O EASY NUNCA se instala dentro de um Corel aberto (prendia o Corel). Aqui a pessoa escolhe:
#   [Atualizar agora]  -> fecha o CorelDRAW como se carregasse no X (o Corel pergunta se quer gravar), instala com o
#                         InstalarAuto.ps1 (1 a 2 min) e volta a abrir o CorelDRAW.
#   [Daqui a 1 hora]   -> volta a perguntar daqui a uma hora (o X da barra faz o mesmo).
param([string]$Local = '', [string]$Dados = 'C:\EASY\Dados', [string]$Versao = '')
$ErrorActionPreference = 'SilentlyContinue'
$m = New-Object System.Threading.Mutex($false, 'EasyPrintAtualizacaoPendente')
if (-not $m.WaitOne(0)) { exit }
$je = @((Join-Path $PSScriptRoot 'JanelaEasy.ps1'), ('C:\EASY\Instalador Servi' + [char]0x00E7 + 'os\JanelaEasy.ps1')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
. $je
if ($Versao -match '^(\d{4})(\d\d)(\d\d)(\d\d)(\d\d)$') { $Versao = $Matches[1] + '.' + $Matches[2] + '.' + $Matches[3] + '-' + $Matches[4] + $Matches[5] }
$vTxt = if ($Versao) { " (v$Versao)" } else { '' }
$logI = Join-Path $Dados 'instalar-agora.log'
function Reg($t) { try { Add-Content -LiteralPath (Join-Path $Dados 'atualizacao-pendente.log') -Value ((Get-Date -f 'yyyy-MM-dd HH:mm:ss') + ' | ' + $t) } catch { } }
function Adiar { try { Set-Content -LiteralPath (Join-Path $Dados 'adiar-atualizacao.txt') -Value ((Get-Date).AddHours(1).ToString('yyyyMMddHHmm')) -Encoding ASCII } catch { } }

$j = NovaJanelaEasy -Titulo 'EASY PRINT' -Largura 380 -Altura 200 -Canto
$f = $j.Form; $txt = $j.Texto
$txt.Text = "Há uma atualização do EASY PRINT$vTxt.`n`nPara a instalar, o CorelDRAW fecha e volta a abrir (1 a 2 minutos). Grave o seu trabalho antes."
$bOk = BotaoEasy $j 'Atualizar agora' 12 172
$bDepois = BotaoEasy $j 'Daqui a 1 hora' 196 172
$f.Add_FormClosing({ if ($script:estado -eq 'inicio') { Adiar; Reg 'fechada sem escolher: adiada 1 hora' } })

$bDepois.Add_Click({ Adiar; Reg 'adiada 1 hora'; $script:estado = 'adiada'; $f.Close() })

$estado = 'inicio'; $exe = $null; $t0 = $null; $proc = $null
$tm = New-Object Windows.Forms.Timer; $tm.Interval = 1000
$tm.Add_Tick({
    switch ($script:estado) {
        'fechar' {
            if (@(Get-Process CorelDRW -ErrorAction SilentlyContinue).Count -eq 0) {
                $script:estado = 'instalar'
                $txt.Text = "A instalar o EASY PRINT$vTxt.`n`nAguarde 1 a 2 minutos, sem abrir o CorelDRAW."
                Reg 'Corel fechado: a instalar'
                Remove-Item -LiteralPath $logI -Force -ErrorAction SilentlyContinue   # o registo antigo dizia "EASY instalado" e enganava
                $script:inicioInst = Get-Date
                $scr = Join-Path $Local 'InstalarAuto.ps1'
                $script:proc = Start-Process powershell.exe -NoNewWindow -PassThru -RedirectStandardOutput $logI -RedirectStandardError ($logI + '.erros') -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"' + $scr + '"')
                if (-not $script:proc) { Reg ('nao consegui correr ' + $scr) }
            } elseif (((Get-Date) - $script:t0).TotalMinutes -gt 10) {
                $script:estado = 'inicio'
                $txt.Text = "O CorelDRAW não fechou.`n`nGrave o trabalho, feche o CorelDRAW e carregue outra vez em Atualizar agora."
                $bOk.Visible = $true; $bDepois.Visible = $true
                Reg 'o Corel nao fechou em 10 min'
            }
        }
        'instalar' {
            if (-not $script:proc -or $script:proc.HasExited) {
                $script:estado = 'fim'
                if ($script:proc) { Reg ('InstalarAuto terminou (codigo ' + $script:proc.ExitCode + ')') }
                $ok = (Test-Path -LiteralPath $logI) -and ((Get-Item -LiteralPath $logI).LastWriteTime -ge $script:inicioInst) -and ((Get-Content -LiteralPath $logI -ErrorAction SilentlyContinue | Select-String 'EASY instalado') -ne $null)
                if ($script:exe -and -not (Get-Process CorelDRW -ErrorAction SilentlyContinue)) { Start-Process $script:exe }
                if ($ok) { $txt.Text = "EASY PRINT atualizado$vTxt.`n`nO CorelDRAW está a abrir."; Reg 'instalado' }
                else { $txt.Text = "A atualização não acabou bem.`n`nO CorelDRAW está a abrir com a versão anterior."; Reg 'falhou (ver instalar-agora.log)' }
                $script:t0 = Get-Date
            }
        }
        'fim' { if (((Get-Date) - $script:t0).TotalSeconds -gt 10) { $tm.Stop(); $f.Close() } }
    }
})
$bOk.Add_Click({
    $p = @(Get-Process CorelDRW -ErrorAction SilentlyContinue)
    if ($p.Count -gt 0 -and $p[0].Path) { $script:exe = $p[0].Path }
    $bOk.Visible = $false; $bDepois.Visible = $false
    $txt.Text = "A fechar o CorelDRAW...`n`nSe o CorelDRAW perguntar, grave o seu trabalho."
    Reg 'Atualizar agora'
    foreach ($x in $p) { [void]$x.CloseMainWindow() }
    $script:t0 = Get-Date; $script:estado = 'fechar'
    $tm.Start()
})
[Windows.Forms.Application]::Run($f)
