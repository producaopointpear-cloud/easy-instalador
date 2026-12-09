# EASY PRINT - "Há uma atualização" (02/12/2026, pedido do Pedro). Janela com o design do EASY (JanelaEasy.ps1).
# O controlador abre-a quando há uma versão nova do EASY por instalar e o CorelDRAW está aberto.
# O EASY NUNCA se instala dentro de um Corel aberto (prendia o Corel). Aqui a pessoa escolhe:
#   [Atualizar agora]  -> fecha o CorelDRAW como se carregasse no X (o Corel pergunta se quer gravar), instala com o
#                         InstalarAuto.ps1 (1 a 2 min) e volta a abrir o CorelDRAW.
#   [Daqui a 1 hora]   -> volta a perguntar daqui a uma hora (o X da barra faz o mesmo).
#   Depois de [Atualizar agora] aparece o aviso para gravar, com [Gravar tudo] (grava sozinho todos os desenhos do
#   CorelDRAW que ja tem nome; os novos o Corel pergunta), [Ja gravei] e [Voltar]  (pedido do Pedro 02/12 23:55).
param([string]$Local = '', [string]$Dados = 'C:\EASY\Dados', [string]$Versao = '')
$ErrorActionPreference = 'SilentlyContinue'
$m = New-Object System.Threading.Mutex($false, 'EasyPrintAtualizacaoPendente')
if (-not $m.WaitOne(0)) { try { Add-Content -LiteralPath (Join-Path $Dados 'atualizacao-pendente.log') -Value ((Get-Date -f 'yyyy-MM-dd HH:mm:ss') + ' | ja havia uma janela aberta') } catch { }; exit }
try { Add-Content -LiteralPath (Join-Path $Dados 'atualizacao-pendente.log') -Value ((Get-Date -f 'yyyy-MM-dd HH:mm:ss') + ' | janela aberta (' + $Versao + ')') } catch { }
trap { try { Add-Content -LiteralPath (Join-Path $Dados 'atualizacao-pendente.log') -Value ((Get-Date -f 'yyyy-MM-dd HH:mm:ss') + ' | ERRO: ' + $_.Exception.Message) } catch { }; continue }
$je = @((Join-Path $PSScriptRoot 'JanelaEasy.ps1'), ('C:\EASY\Instalador Servi' + [char]0x00E7 + 'os\JanelaEasy.ps1')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
. $je
if ($Versao -match '^(\d{4})(\d\d)(\d\d)(\d\d)(\d\d)$') { $Versao = $Matches[1] + '.' + $Matches[2] + '.' + $Matches[3] + '-' + $Matches[4] + $Matches[5] }
$vTxt = if ($Versao -match '^\d+\.\d+[A-Da-d]?$') { " (V$($Versao.ToLower()))" } elseif ($Versao) { " (v$Versao)" } else { '' }
# 05/12 18:16 (Pedro): mostrar a versao que se esta a instalar (1.a linha do versao.txt do instalador, ex.: 3.6D)
$vNova = ''
# 06/12 03:15 (Pedro: a janela dizia 3.14A, mas "a instalar"/"instalado" diziam uma versao antiga): o versao.txt da pasta
# do instalador pode estar atrasado. Usa sempre a versao MAIS ALTA de todos os versao.txt (e a que o controlador passou).
function VersaoMaisAlta([string[]]$lista) {
    $melhor = ''; $mk = -1
    foreach ($s in $lista) {
        if (-not $s) { continue }
        $s = ([string]$s).Trim()
        if ($s -match '^[vV]?(\d+)\.(\d+)([A-Za-z]?)') {
            $k = [int64]$Matches[1] * 100000 + [int64]$Matches[2] * 100 + $(if ($Matches[3]) { [int][char]($Matches[3].ToUpper()) - 64 } else { 0 })
            if ($k -gt $mk) { $mk = $k; $melhor = $s.TrimStart('v','V') }
        }
    }
    return $melhor
}
function LerVersao([string]$f) { try { if (Test-Path -LiteralPath $f) { return ([string](Get-Content -LiteralPath $f -TotalCount 1 -ErrorAction Stop)).Trim() } } catch { }; return '' }
$vNova = VersaoMaisAlta @((LerVersao (Join-Path $Local 'versao.txt')), (LerVersao 'C:\EASY\GitHub\instalador-easy\versao.txt'), (LerVersao (Join-Path $Dados 'versao.txt')), $Versao)
$logI = Join-Path $Dados 'instalar-agora.log'
function Reg($t) { try { Add-Content -LiteralPath (Join-Path $Dados 'atualizacao-pendente.log') -Value ((Get-Date -f 'yyyy-MM-dd HH:mm:ss') + ' | ' + $t) } catch { } }
function Adiar { try { Set-Content -LiteralPath (Join-Path $Dados 'adiar-atualizacao.txt') -Value ((Get-Date).AddHours(1).ToString('yyyyMMddHHmm')) -Encoding ASCII } catch { } }

# 03/12 00:36 (Pedro): janela pequena, 2/3 do tamanho anterior (480x250 -> 320x170), textos curtos
$j = NovaJanelaEasy -Titulo 'EASY PRINT' -Largura 320 -Altura 170 -Canto
$f = $j.Form; $txt = $j.Texto
$TXT_INICIO = "Nova versão do EASY PRINT$vTxt.`nQuer atualizar agora?`nO CorelDRAW fecha 1 a 2 minutos."
# 03/12 (Pedro): pergunta tambem com o Corel fechado (o EASY abre-o 1 a 2 minutos e o PC pode ficar mais lento)
function CorelAberto { @(Get-Process CorelDRW -ErrorAction SilentlyContinue).Count -gt 0 }
# 05/12 20:40 (Pedro: o Corel prendia ao atualizar): so conta o Corel que se ve (com janela). Um CorelDRW sem janela e um
# Corel fantasma (ficou preso a fechar): nao tem trabalho nenhum e fecha-se a forca, senao a espera nunca acabava.
function CorelComJanela { @(Get-Process CorelDRW -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 }).Count -gt 0 }
function FecharFantasmas { Get-Process CorelDRW -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -eq 0 } | Stop-Process -Force -ErrorAction SilentlyContinue }
if (-not (CorelAberto)) { $TXT_INICIO = "Nova versão do EASY PRINT$vTxt.`nQuer atualizar agora?`nDemora 1 a 2 minutos." }
$txt.Text = $TXT_INICIO
$bOk = BotaoEasy $j 'Atualizar agora' 12 144
$bDepois = BotaoEasy $j 'Daqui a 1 hora' 164 144
$f.Add_FormClosing({ if ($script:estado -eq 'inicio') { Adiar; Reg 'fechada sem escolher: adiada 1 hora' } })

$bDepois.Add_Click({ Adiar; Reg 'adiada 1 hora'; $script:estado = 'adiada'; $f.Close() })

$estado = 'inicio'; $exe = $null; $t0 = $null; $proc = $null; $tentativa = 1
$tm = New-Object Windows.Forms.Timer; $tm.Interval = 1000
$tm.Add_Tick({
    switch ($script:estado) {
        'fechar' {
            # sem nenhum Corel visivel ha 30 s (da tempo ao Corel de gravar as macros ao fechar): os que restam (sem janela) sao fantasmas -> fecham-se a forca
            if (CorelComJanela) { $script:semJanela = $null } elseif (CorelAberto) {
                if (-not $script:semJanela) { $script:semJanela = Get-Date }
                elseif (((Get-Date) - $script:semJanela).TotalSeconds -gt 30) { Reg 'Corel sem janela ha 30 s (fantasma): fechado a forca'; FecharFantasmas; Start-Sleep 2 }
            }
            # 1 min sem fechar e sem "Ja gravei": quase sempre e uma janela aberta no Corel (menu/ficha do EASY, Gravar...)
            if (-not $script:avisouJanela -and -not $script:forcar -and (CorelComJanela) -and ((Get-Date) - $script:t0).TotalSeconds -gt 60) {
                $script:avisouJanela = $true
                Reg 'o Corel nao fechou em 1 min (janela aberta no Corel?)'
                $txt.Text = "O CorelDRAW ainda não fechou.`nFeche as janelas abertas no Corel`nou grave e carregue em Já gravei."
                $bSim.Visible = $true; $bVoltar.Visible = $true
            }
            if (@(Get-Process CorelDRW -ErrorAction SilentlyContinue).Count -eq 0) {
                $script:estado = 'instalar'
                $txt.Text = if ($script:exe) { "A atualizar o EASY PRINT$vTxt.`nNão abra o CorelDRAW:`nvolta a abrir sozinho (1 a 2 min)." } else { "A atualizar o EASY PRINT$vTxt.`nDemora 1 a 2 minutos." }
                Reg 'Corel fechado: a instalar'
                Remove-Item -LiteralPath $logI -Force -ErrorAction SilentlyContinue   # o registo antigo dizia "EASY instalado" e enganava
                $script:inicioInst = Get-Date
                $scr = Join-Path $Local 'InstalarAuto.ps1'
                $script:proc = Start-Process powershell.exe -NoNewWindow -PassThru -RedirectStandardOutput $logI -RedirectStandardError ($logI + '.erros') -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"' + $scr + '"')
                if (-not $script:proc) { Reg ('nao consegui correr ' + $scr) }
            } elseif ($script:forcar -and (CorelComJanela) -and ((Get-Date) - $script:t0).TotalSeconds -gt 40) {
                # 05/12 20:20 (Pedro: "ja gravei, demora muito, nao comeca"): o Corel ignorava o "fechar" (ficava a
                # espera 10 min). Se a pessoa disse que ja gravou (ou o Gravar tudo gravou tudo), fecha-se a forca aos 40 s.
                $script:forcar = $false
                Reg 'o Corel nao fechou em 40 s: a fechar a forca (ja gravado)'
                $txt.Text = "O CorelDRAW não fechava.`nA fechar e a atualizar..."
                Get-Process CorelDRW -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
            } elseif (((Get-Date) - $script:t0).TotalMinutes -gt 10) {
                $script:estado = 'inicio'
                $txt.Text = "O CorelDRAW não fechou.`nGrave, feche-o e carregue em Já gravei."
                $bGravar.Visible = $true; $bSim.Visible = $true; $bVoltar.Visible = $true
                Reg 'o Corel nao fechou em 10 min'
            }
        }
        'instalar' {
            if (-not $script:proc -or $script:proc.HasExited) {
                if ($script:proc) { Reg ('InstalarAuto terminou (codigo ' + $script:proc.ExitCode + ')') }
                $ok = (Test-Path -LiteralPath $logI) -and ((Get-Item -LiteralPath $logI).LastWriteTime -ge $script:inicioInst) -and ((Get-Content -LiteralPath $logI -ErrorAction SilentlyContinue | Select-String 'EASY instalado') -ne $null)
                # 09/12 22:53 (Pedro: "quando der erro que nao instalou, envias outra vez"): se falhou, fecha o Corel que o
                # instalador abriu (no HP ficou preso: Error 4 / VBA sem projetos) e volta a instalar, ate 3 vezes seguidas.
                # Se as 3 falharem fica C:\EASY\Dados\instalacao-falhou.txt e o controlador volta a mandar a janela (5 em 5 min).
                if (-not $ok -and $script:tentativa -lt 3) {
                    $script:tentativa++
                    Reg ('falhou: a instalar outra vez (' + $script:tentativa + ' de 3)')
                    try { Copy-Item -LiteralPath $logI -Destination ($logI + '.tentativa' + ($script:tentativa - 1)) -Force -ErrorAction SilentlyContinue } catch { }
                    $txt.Text = "Não instalou à primeira.`nA instalar outra vez (" + $script:tentativa + " de 3).`nNão abra o CorelDRAW."
                    Get-Process CorelDRW -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
                    Start-Sleep 5
                    Remove-Item -LiteralPath $logI -Force -ErrorAction SilentlyContinue
                    $script:inicioInst = Get-Date
                    $scr = Join-Path $Local 'InstalarAuto.ps1'
                    $script:proc = Start-Process powershell.exe -NoNewWindow -PassThru -RedirectStandardOutput $logI -RedirectStandardError ($logI + '.erros') -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ('"' + $scr + '"')
                    if (-not $script:proc) { Reg ('nao consegui correr ' + $scr) }
                    return
                }
                $script:estado = 'fim'
                $fFalhou = Join-Path $Dados 'instalacao-falhou.txt'
                if ($ok) { Remove-Item -LiteralPath $fFalhou -Force -ErrorAction SilentlyContinue }
                else { try { Set-Content -LiteralPath $fFalhou -Value ($vNova + '|' + (Get-Date -f 'yyyyMMddHHmm')) -Encoding ASCII } catch { } }
                if ($script:exe -and -not (CorelComJanela)) { FecharFantasmas; Start-Sleep 2; Start-Process $script:exe }   # 05/12: um fantasma ja nao impede de reabrir
                $abre = if ($script:exe) { 'O CorelDRAW está a abrir.' } else { '' }
                if ($ok) { $txt.Text = "EASY PRINT atualizado$vTxt.`n$abre"; Reg 'instalado' }
                else { $txt.Text = "A atualização não acabou bem.`nFica a versão anterior.`n$abre"; Reg 'falhou (ver instalar-agora.log)' }
                $script:t0 = Get-Date
                # 03/12 01:10 (Pedro): o Controlador EASY fica logo a saber (envia ja o estado deste PC, sem esperar 5 minutos)
                try {
                    $ctl = 'C:\EASY\GitHub\ferramentas\controlador.ps1'
                    if (Test-Path -LiteralPath $ctl) {
                        $arg = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', ('"' + $ctl + '"'), '-Repo', 'C:\EASY\GitHub')
                        $editor = (@('GRAPHICPRODUCER', 'PRODUCAO') -contains $env:COMPUTERNAME.ToUpper()) -or (Test-Path -LiteralPath 'C:\EASY\Dados\administrador.txt')
                        if (-not $editor -and (Test-Path -LiteralPath 'C:\EASY\easy-instalador\InstaladorMUTOH.bas')) { $arg += @('-PastaCodigo', 'C:\EASY\easy-instalador') }
                        Start-Process powershell.exe -WindowStyle Hidden -ArgumentList $arg
                    }
                } catch { }
            }
        }
        'fim' { if (((Get-Date) - $script:t0).TotalSeconds -gt 5) { $tm.Stop(); $f.Close() } }   # 06/12 (Pedro): "atualizado" metade do tempo (10 -> 5 s)
    }
})
# 1.o clique: AVISO antes de fechar o Corel (a pessoa pode estar a meio de um trabalho) -> confirmar ou voltar
$bGravar = BotaoEasy $j 'Gravar tudo' 10 108; $bGravar.Visible = $false
$bSim = BotaoEasy $j 'Já gravei' 124 100; $bSim.Visible = $false
$bVoltar = BotaoEasy $j 'Voltar' 230 80; $bVoltar.Visible = $false
$bOk.Add_Click({
    if (-not (CorelAberto)) { $bOk.Visible = $false; $bDepois.Visible = $false; & $fecharEAtualizar; return }   # Corel fechado: nada para gravar
    $bOk.Visible = $false; $bDepois.Visible = $false; $bGravar.Visible = $true; $bSim.Visible = $true; $bVoltar.Visible = $true
    $txt.Text = "ATENÇÃO: o CorelDRAW vai FECHAR.`nGrave o trabalho ou carregue em`nGravar tudo (grava sozinho)."
})
$bVoltar.Add_Click({
    $bGravar.Visible = $false; $bSim.Visible = $false; $bVoltar.Visible = $false; $bOk.Visible = $true; $bDepois.Visible = $true
    $txt.Text = $TXT_INICIO
})
# grava todos os desenhos abertos no CorelDRAW que ja tem nome (os que nunca foram gravados, o Corel pergunta ao fechar)
function GravarTudo {
    $app = $null
    foreach ($id in @('CorelDRAW.Application') + @(30..20 | ForEach-Object { 'CorelDRAW.Application.' + $_ })) {
        if (-not $app) { try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject($id) } catch { $app = $null } }
    }
    # 03/12 01:15: no HP (Corel 2027) o GetActiveObject falhou; o Corel so tem uma copia aberta, por isso o New-Object
    # liga-se ao Corel que ja esta aberto (como faz o InstalarAuto.ps1)
    if (-not $app) {
        $maj = ''; try { $maj = (Get-Process CorelDRW -ErrorAction Stop | Select-Object -First 1).MainModule.FileVersionInfo.FileMajorPart } catch { }
        foreach ($id in @(('CorelDRAW.Application.' + $maj), 'CorelDRAW.Application')) {
            if (-not $app -and $id -notlike '*.') { try { $app = New-Object -ComObject $id } catch { $app = $null } }
        }
    }
    if (-not $app) { Reg 'Gravar e atualizar: nao consegui ligar ao Corel'; return 'nao consegui' }
    $gravados = 0; $semNome = 0; $falhas = 0
    try { $n = [int]$app.Documents.Count } catch { $n = 0 }
    for ($i = 1; $i -le $n; $i++) {
        try {
            $d = $app.Documents.Item($i)
            if (-not $d.Dirty) { continue }
            if ([string]$d.FilePath) { $d.Save(); $gravados++ } else { $semNome++ }
        } catch { $falhas++ }
    }
    Reg ("Gravar e atualizar: $gravados gravado(s), $semNome sem nome, $falhas falha(s)")
    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) } catch { }
    if ($falhas -or $semNome) { return 'em parte' }
    return 'ok'
}
$bGravar.Add_Click({
    $bGravar.Visible = $false; $bSim.Visible = $false; $bVoltar.Visible = $false
    $txt.Text = "A gravar os desenhos do CorelDRAW..."
    [Windows.Forms.Application]::DoEvents()
    $script:gravou = GravarTudo
    if ($script:gravou -eq 'ok') { $script:forcar = $true }
    & $fecharEAtualizar
})
$script:gravou = ''
$script:forcar = $false
$script:semJanela = $null; $script:avisouJanela = $false
$fecharEAtualizar = {
    $p = @(Get-Process CorelDRW -ErrorAction SilentlyContinue)
    $pj = @($p | Where-Object { $_.MainWindowHandle -ne 0 -and $_.Path })
    if ($pj.Count -gt 0) { $script:exe = $pj[0].Path } elseif ($p.Count -gt 0 -and $p[0].Path) { $script:exe = $p[0].Path }
    $bGravar.Visible = $false; $bSim.Visible = $false; $bVoltar.Visible = $false
    $txt.Text = "A fechar o CorelDRAW...`nSe perguntar se quer gravar, responda." + $(if ($vNova) { "`nVersão a instalar: $vNova" } else { '' })
    Reg 'Atualizar agora (confirmado)'
    foreach ($x in $p) { [void]$x.CloseMainWindow() }
    $script:t0 = Get-Date; $script:estado = 'fechar'
    $tm.Start()
}
$bSim.Add_Click({ $script:forcar = $true; & $fecharEAtualizar })   # tambem serve durante a espera: volta a pedir para fechar e fecha a forca aos 40 s
[Windows.Forms.Application]::Run($f)
