# CONTROLADOR DE ATUALIZACOES do EASY PRINT
# Corre no fim de cada sincronizacao automatica (de 5 em 5 minutos), em TODOS os PCs.
#  1) Corrige sozinho o que se sabe corrigir:
#     - Corel "Nao responde" ha 10 minutos ou mais -> fecha-o (fica escrito no registo)
#     - bloqueios do git esquecidos (index.lock com mais de 10 minutos) -> apaga-os
#  2) Escreve o estado deste PC em estado\<PC>.txt no GitHub: versao que tem, se o Corel ja a instalou,
#     se o Corel esta preso, erros e as ultimas linhas dos registos. Assim, da GRAPHICPRODUCER (e o Claude)
#     ve-se se o HP, a PRODUCAO e o PRINT estao atualizados e porque param, sem ir la.
#  Nunca faz parar a sincronizacao: qualquer erro aqui so fica escrito em C:\EASY\Dados\controlador.log
param([string]$Repo, [string]$ErroSinc = '', [switch]$SoVer, [string]$PastaEstado = '', [string]$PastaCodigo = '')
# -PastaEstado / -PastaCodigo (PCs SEM GitHub, ex. PRINT da empresa): o controlador corre a partir da pasta partilhada
#         \\PRODUCAO\Instalador Servicos (tarefa criada por "LIGAR ESTE PC AO CONTROLADOR.bat"), escreve o estado em
#         <PastaEstado>\<PC>.txt e nao usa o git. A PRODUCAO leva esses ficheiros para o GitHub (passo 3b).
# -SoVer (usado pelo "Controlador EASY.bat"): so le o estado deste PC agora e escreve-o em estado\<PC>.txt;
#         nao fecha o Corel, nao apaga nada e nao envia nada para o GitHub.
$ErrorActionPreference = 'Continue'
$semGit = [bool]$PastaEstado
if (-not $Repo) { $Repo = if ($semGit) { $PSScriptRoot } else { Split-Path -Parent $PSScriptRoot } }
$pc = $env:COMPUTERNAME.ToUpper()
$dados = if (Test-Path 'C:\EASY\Dados') { 'C:\EASY\Dados' } else { Join-Path $env:LOCALAPPDATA 'EASY PRINT' }
New-Item -ItemType Directory -Force $dados | Out-Null
$logC = Join-Path $dados 'controlador.log'
if ((Test-Path $logC) -and (Get-Item $logC).Length -gt 512KB) { Remove-Item $logC -Force }
function Reg($m) { try { Add-Content -LiteralPath $logC -Value ((Get-Date -f 'dd/MM HH:mm:ss') + ' ' + $m) -Encoding UTF8 } catch { } }
$correcoes = New-Object Collections.ArrayList
$problemas = New-Object Collections.ArrayList

try {
    # ---------- 1) COREL PRESO ----------
    $fx = Join-Path $dados 'controlador-corel.txt'
    $estadoCorel = 'fechado'
    $cor = @(Get-Process CorelDRW -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 })
    if ($cor.Count -gt 0) {
        # 3 olhadelas em 6 segundos: so conta como preso se nao responder em nenhuma
        $preso = $true
        for ($i = 0; $i -lt 3; $i++) {
            foreach ($p in $cor) { $p.Refresh(); if ($p.Responding) { $preso = $false } }
            if (-not $preso) { break }
            Start-Sleep 3
        }
        if ($preso) {
            $desde = $null
            if (Test-Path $fx) { try { $desde = [datetime]::ParseExact((Get-Content $fx -TotalCount 1).Trim(), 'yyyy-MM-dd HH:mm:ss', $null) } catch { } }
            if (-not $desde -and $SoVer) { $desde = Get-Date }
            if (-not $desde) { $desde = Get-Date; Set-Content -LiteralPath $fx -Value ($desde.ToString('yyyy-MM-dd HH:mm:ss')) }
            $min = [int]((Get-Date) - $desde).TotalMinutes
            if ($min -ge 10 -and -not $SoVer) {
                $cor | Stop-Process -Force -ErrorAction SilentlyContinue
                Remove-Item $fx -Force -ErrorAction SilentlyContinue
                [void]$correcoes.Add("Corel preso (Nao responde) desde " + $desde.ToString('HH:mm') + ": fechado as " + (Get-Date -f 'HH:mm'))
                Reg "Corel preso desde $($desde.ToString('HH:mm')) ($min min): FECHADO"
                $estadoCorel = 'FECHADO pelo controlador (estava preso ' + $min + ' min)'
            } else {
                $estadoCorel = 'aberto, NAO RESPONDE desde ' + $desde.ToString('HH:mm') + ' (fecha sozinho aos 10 min)'
                [void]$problemas.Add('Corel nao responde desde ' + $desde.ToString('HH:mm'))
                Reg "Corel nao responde desde $($desde.ToString('HH:mm'))"
            }
        } else {
            if (-not $SoVer) { Remove-Item $fx -Force -ErrorAction SilentlyContinue }
            $estadoCorel = 'aberto, responde'
        }
    } elseif (-not $SoVer) { Remove-Item $fx -Force -ErrorAction SilentlyContinue }

    # ---------- 1b) BLOQUEIOS DO GIT ESQUECIDOS ----------
    if (-not $SoVer -and -not $semGit -and -not (Get-Process git -ErrorAction SilentlyContinue)) {
        foreach ($r in @($Repo, (Join-Path (Split-Path -Parent $Repo) 'easy-instalador'))) {
            $lk = Join-Path $r '.git\index.lock'
            if ((Test-Path -LiteralPath $lk) -and ((Get-Date) - (Get-Item -LiteralPath $lk).LastWriteTime).TotalMinutes -gt 10) {
                Remove-Item -LiteralPath $lk -Force -ErrorAction SilentlyContinue
                [void]$correcoes.Add("Bloqueio do git esquecido apagado: $lk"); Reg "apagado $lk"
            }
        }
    }

    # ---------- 1c) ATALHO NO AMBIENTE DE TRABALHO (pedido do Pedro 01/12) ----------
    try {
        $ambiente = [Environment]::GetFolderPath('Desktop')
        $lnk = Join-Path $ambiente 'Controlador EASY.lnk'
        $bat = Join-Path $Repo 'Controlador EASY.bat'
        if (-not $semGit -and $ambiente -and (Test-Path -LiteralPath $bat) -and -not (Test-Path -LiteralPath $lnk)) {
            $w = New-Object -ComObject WScript.Shell
            $s = $w.CreateShortcut($lnk)
            $s.TargetPath = $bat
            $s.WorkingDirectory = $Repo
            $s.WindowStyle = 7
            $ico = Join-Path $Repo 'instalador-easy\easy_icone.ico'
            if (Test-Path -LiteralPath $ico) { $s.IconLocation = $ico }
            $s.Description = 'EASY PRINT - estado das atualizacoes em todos os PCs'
            $s.Save()
            Reg "atalho criado: $lnk"
        }
    } catch { Reg ('nao criei o atalho: ' + $_.Exception.Message) }

    # ---------- 2) VERSOES ----------
    $inst = if ($PastaCodigo) { $PastaCodigo } else { Join-Path $Repo 'instalador-easy' }
    $nomeInst = 'Instalador Servi' + [char]0x00E7 + 'os'
    $local = @("C:\EASY\$nomeInst", (Join-Path $env:USERPROFILE "OneDrive\$nomeInst"),
               (Join-Path $env:USERPROFILE "OneDrive\Claude Point Pear\$nomeInst"), (Join-Path $env:USERPROFILE "Desktop\$nomeInst")) |
             Where-Object { Test-Path (Join-Path $_ 'InstaladorMUTOH.bas') } | Select-Object -First 1
    # "versao" = resumo do conteudo dos ficheiros de codigo do plugin (igual em todos os PCs se estiverem iguais)
    $codigo = @(Get-ChildItem -LiteralPath $inst -File | Where-Object { '.bas', '.cls', '.frm' -contains $_.Extension.ToLower() } | Sort-Object Name)
    function Versao($pasta) {
        if (-not $pasta) { return 'sem pasta' }
        $falta = @(); $sb = New-Object Text.StringBuilder
        foreach ($f in $codigo) {
            $c = Join-Path $pasta $f.Name
            if (Test-Path -LiteralPath $c) { [void]$sb.Append($f.Name + ':' + (Get-FileHash -LiteralPath $c -Algorithm MD5).Hash + ';') }
            else { $falta += $f.Name; [void]$sb.Append($f.Name + ':FALTA;') }
        }
        $h = [BitConverter]::ToString((New-Object Security.Cryptography.SHA1Managed).ComputeHash([Text.Encoding]::UTF8.GetBytes($sb.ToString()))).Replace('-', '').Substring(0, 8)
        return $h
    }
    function Diferentes($pasta) {
        if (-not $pasta) { return @() }
        @($codigo | Where-Object { $c = Join-Path $pasta $_.Name; -not (Test-Path -LiteralPath $c) -or ((Get-FileHash -LiteralPath $c -Algorithm MD5).Hash -ne (Get-FileHash -LiteralPath $_.FullName -Algorithm MD5).Hash) } | ForEach-Object { $_.Name })
    }
    $vGit = Versao $inst
    $vPasta = Versao $local
    $vCorel = Versao $dados
    $difPasta = Diferentes $local
    $difCorel = Diferentes $dados
    # 09/12 22:53 (Pedro: "quando der erro que nao instalou, envias outra vez"): o InstalarAuto copia os ficheiros para o Dados
    # ANTES de instalar no Corel, por isso, quando falhava, isto dizia "o Corel tem a versao do GitHub" e nunca mais tentava.
    # A janela de atualizar deixa C:\EASY\Dados\instalacao-falhou.txt quando falha: volta a mandar a atualizacao.
    # (tambem pela ultima linha do atualizacao-pendente.log: "falhou", para os PCs que ainda tem a janela antiga)
    $ultAP = ''; try { $ultAP = [string](Get-Content -LiteralPath (Join-Path $dados 'atualizacao-pendente.log') -Tail 1 -ErrorAction Stop) } catch { }
    $falhouInst = (Test-Path -LiteralPath (Join-Path $dados 'instalacao-falhou.txt')) -or ($ultAP -match '\| falhou')
    if ($falhouInst -and @($difCorel).Count -eq 0) {
        $difCorel = @('a ultima instalacao no Corel falhou')
        [void]$problemas.Add('A ultima instalacao no Corel falhou: volta a pedir para atualizar')
    }
    if ($local -and $difPasta.Count -gt 0) { [void]$problemas.Add('Pasta do instalador diferente do GitHub: ' + ($difPasta -join ', ')) }
    $porInstalar = if ($difCorel.Count -gt 0) { 'sim: ' + ($difCorel -join ', ') + ' (pergunta para atualizar; ou instala-se sozinha com o Corel fechado)' } else { 'nao (o Corel tem a versao do GitHub)' }

    # ---------- 2b0) O EASY NUNCA SE INSTALA DENTRO DE UM COREL ABERTO (02/12 22:50, Pedro: "o Corel nao pode parar") ----------
    # O EASY que ja esta no Corel (versoes antigas incluidas) nao instala nada enquanto existir %TEMP%\easy_instalador.lock
    # com menos de 15 min ("instalador a correr: nao verifico agora"). O controlador mantem esse ficheiro fresco (de 5 em 5
    # min); quem instala e so o passo 2c (InstalarAuto.ps1, com o Corel fechado e o PC parado). Para desligar num PC:
    # C:\EASY\Dados\instalar-com-corel-aberto.txt
    if (-not $SoVer -and -not (Test-Path -LiteralPath (Join-Path $dados 'instalar-com-corel-aberto.txt'))) {
        try {
            $lk = Join-Path $env:TEMP 'easy_instalador.lock'
            $dono = if (Test-Path -LiteralPath $lk) { [string](Get-Content -LiteralPath $lk -TotalCount 1) } else { '' }
            $real = $dono -and ($dono -notlike 'BLOQUEIO-CONTROLADOR*') -and (((Get-Date) - (Get-Item -LiteralPath $lk).LastWriteTime).TotalMinutes -lt 15)
            if (-not $real) { [IO.File]::WriteAllText($lk, 'BLOQUEIO-CONTROLADOR ' + (Get-Date -f s)) }
        } catch { }
    }

    # ---------- 2c) INSTALAR COM O COREL FECHADO (02/12, pedido do Pedro) ----------
    # Instalar o EASY por cima de si proprio com o Corel aberto deixava o Corel parado (era preciso fecha-lo no
    # Gestor de Tarefas e abrir outra vez). Agora, quando ha versao nova e o Corel esta FECHADO, instala-a aqui com o
    # InstalarAuto.ps1 (abre o Corel, instala e volta a fecha-lo). So uma tentativa por versao (auto-instalar.txt).
    # 02/12 22:40: so quando ninguem mexe no PC ha 15 min (as 22:30 abriu o Corel na GRAPHICPRODUCER com o Pedro a trabalhar,
    # fechou-o a forca e baralhou o Corel que ele estava a abrir). GetLastInputInfo = ultimo toque no rato/teclado.
    $paradoMin = 0
    try {
        if (-not ('EasyInativo' -as [type])) { Add-Type 'using System; using System.Runtime.InteropServices; public static class EasyInativo { [StructLayout(LayoutKind.Sequential)] struct LII { public uint cb; public uint t; } [DllImport("user32.dll")] static extern bool GetLastInputInfo(ref LII p); public static uint Ms() { LII l = new LII(); l.cb = 8; GetLastInputInfo(ref l); return (uint)Environment.TickCount - l.t; } }' }
        $paradoMin = [EasyInativo]::Ms() / 60000
    } catch { $paradoMin = 0 }
    # 03/12 00:20 (Pedro): "cada vez que e para atualizar aparece sempre a janela, tendo o Corel ligado ou nao" -> esta
    # instalacao sozinha fica DESLIGADA; quem instala e a janela do 2d. So volta a funcionar num PC com C:\EASY\Dados\instalar-sozinho.txt
    if (-not $SoVer -and (Test-Path -LiteralPath (Join-Path $dados 'instalar-sozinho.txt')) -and $difCorel.Count -gt 0 -and $local -and $vPasta -eq $vGit -and $paradoMin -ge 15 -and -not (Get-Process CorelDRW -ErrorAction SilentlyContinue)) {
        $fa = Join-Path $dados 'auto-instalar.txt'
        $tentada = if (Test-Path -LiteralPath $fa) { [string](Get-Content -LiteralPath $fa -TotalCount 1) } else { '' }
        $lockI = Join-Path $env:TEMP 'easy_instalador.lock'
        $lockVivo = (Test-Path -LiteralPath $lockI) -and (((Get-Date) - (Get-Item -LiteralPath $lockI).LastWriteTime).TotalMinutes -lt 15) -and -not ([string](Get-Content -LiteralPath $lockI -TotalCount 1) -like 'BLOQUEIO-CONTROLADOR*')
        $scrI = Join-Path $local 'InstalarAuto.ps1'
        # uma tentativa por versao; se nao ficou instalada, volta a tentar ao fim de 2 horas
        $tv = ($tentada.Trim() -split '\|'); $quandoT = $null; if ($tv.Count -gt 1) { try { $quandoT = [datetime]::ParseExact($tv[1], 'yyyyMMddHHmm', $null) } catch { } }
        $podeTentar = ($tv[0] -ne $vGit) -or (-not $quandoT) -or (((Get-Date) - $quandoT).TotalHours -ge 2)
        if ($podeTentar -and -not $lockVivo -and (Test-Path -LiteralPath $scrI)) {
            Set-Content -LiteralPath $fa -Value ($vGit + '|' + (Get-Date -f 'yyyyMMddHHmm')) -Encoding ASCII
            $logI = Join-Path $dados 'instalar-agora.log'
            $cmdI = "& '" + $scrI + "' *>&1 | Out-File -LiteralPath '" + $logI + "' -Encoding UTF8"
            Start-Process powershell.exe -WindowStyle Hidden -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', $cmdI
            [void]$correcoes.Add('Versao nova a instalar no Corel com o Corel fechado (' + $vGit + ')')
            Reg "instalacao automatica com o Corel fechado: $vGit"
        }
    }

    # ---------- 2d) VERSAO NOVA COM O COREL ABERTO (02/12 23:00, Pedro: "quero que atualize logo") ----------
    # Pergunta numa janela do EASY: [Atualizar agora] fecha o Corel (pergunta se quer gravar), instala e volta a abri-lo;
    # [Daqui a 1 hora] volta a perguntar depois (C:\EASY\Dados\adiar-atualizacao.txt). So uma janela de cada vez.
    # 03/12 00:20 (Pedro): a janela aparece SEMPRE que ha uma versao por instalar no Corel, com o Corel aberto ou fechado
    # (com o Corel fechado o EASY tem de o abrir 1 a 2 minutos e o PC pode ficar mais lento). Nao abre se ja ha um instalador a correr.
    $aInstalar = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue | Where-Object { $_.CommandLine -like '*InstalarAuto.ps1*' }).Count
    if (-not $SoVer -and $difCorel.Count -gt 0 -and $local -and $vPasta -eq $vGit -and -not $aInstalar) {
        $fad = Join-Path $dados 'adiar-atualizacao.txt'
        $adiado = $false
        if (Test-Path -LiteralPath $fad) { try { $adiado = [datetime]::ParseExact(([string](Get-Content -LiteralPath $fad -TotalCount 1)).Trim(), 'yyyyMMddHHmm', $null) -gt (Get-Date) } catch { } }
        $scrP = Join-Path $local 'AtualizacaoPendente.ps1'
        if (-not $adiado -and (Test-Path -LiteralPath $scrP)) {
            $nvP = ''; try { $nvP = ([string](Get-Content -LiteralPath (Join-Path $inst 'versao.txt') -TotalCount 1)).Trim() } catch { }
            try {
                $pj = Start-Process powershell.exe -PassThru -WindowStyle Hidden -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', ('"' + $scrP + '"'), '-Local', ('"' + $local + '"'), '-Dados', ('"' + $dados + '"'), '-Versao', $nvP
                Reg ("janela 'Ha uma atualizacao' lancada (V" + $nvP + ', processo ' + $pj.Id + ')')
            } catch { Reg ('nao consegui abrir a janela de atualizar: ' + $_.Exception.Message) }
        } elseif ($adiado) { Reg 'versao por instalar no Corel: adiada pela pessoa (Daqui a 1 hora)'
        }
    }

    function Ultimas($f, [int]$n) { if (Test-Path -LiteralPath $f) { @(Get-Content -LiteralPath $f -Tail $n -ErrorAction SilentlyContinue) } else { @() } }
    $versaoCorel = ''
    foreach ($l in (Ultimas (Join-Path $dados 'verificacao.log') 10)) { if ($l -match '(CorelDRAW Version [0-9.]+)') { $versaoCorel = $Matches[1] } }

    # ultima instalacao no Corel: correu bem?
    $passos = Ultimas (Join-Path $dados 'instalacao_passos.log') 60
    $iniUlt = -1; for ($i = $passos.Count - 1; $i -ge 0; $i--) { if ($passos[$i] -like '*| inicio *') { $iniUlt = $i; break } }
    $ultInst = 'nenhuma registada'
    if ($iniUlt -ge 0) {
        $bloco = @($passos[$iniUlt..($passos.Count - 1)])
        $quando = ($bloco[0] -split ' \| ')[0]
        $fim = @($bloco | Where-Object { $_ -like '*| fim*' })
        # ("o GlobalMacros nao gravou" aparece em todas as instalacoes de todos os PCs e o arranque seguinte confirma que ficou
    #  instalado - nao conta como problema, so fica nos registos)
    $avisos = @($bloco | Where-Object { ($_ -cmatch 'AVISO|ERRO' -or $_ -match 'falhou') -and $_ -notmatch 'nao gravou|sem gravar' })
        if (-not $fim) { $ultInst = "$quando NAO CHEGOU AO FIM (ultimo passo: " + (($bloco[-1] -split ' \| ', 2)[-1]) + ')'; [void]$problemas.Add('Ultima instalacao no Corel parou a meio: ' + (($bloco[-1] -split ' \| ', 2)[-1])) }
        elseif ($avisos) { $ultInst = "$quando acabou com avisos"; foreach ($a in ($avisos | Select-Object -Unique)) { [void]$problemas.Add('Instalacao no Corel: ' + (($a -split ' \| ', 2)[-1])) } }
        else { $ultInst = "$quando OK" }
    }

    # erros da sincronizacao
    # 12/12: o erro desta volta tambem fica no sincronizar.log; conta em baixo com a regra das 2 voltas
    $sinc = @(Ultimas (Join-Path $dados 'sincronizar.log') 6)
    # 11/12 (Pedro: "GRAPHICPRODUCER vermelho"): so conta o que veio DEPOIS da ultima volta que correu bem
    # (antes um PAROU ja resolvido ficava 30 min a vermelho)
    for ($i = $sinc.Count - 1; $i -ge 0; $i--) {
        if ($sinc[$i] -match 'Enviado para o GitHub|Recebido do GitHub|GitHub atualizado|Ja estava igual') {
            if ($i -ge $sinc.Count - 1) { $sinc = @() } else { $sinc = @($sinc[($i + 1)..($sinc.Count - 1)]) }
            break
        }
    }
    # (sem a hora, para o mesmo aviso repetido de 5 em 5 min nao contar como novidade)
    # 02/12: \bAviso\b (palavra inteira) - "Avisos do EasyPrint atualizados e reiniciados" nao e problema
    # 12/12 (Pedro: "nao houve alteracao e esta vermelho"): uma falha so (internet que caiu um minuto, outro PC a enviar
    # no mesmo instante) ja nao poe vermelho; so conta se falhou pelo menos 2 vezes seguidas (~5 min) sem uma volta boa.
    $errSinc = @($sinc | Where-Object { $_ -match 'ERRO|PAROU|\bAviso\b|Sem ligacao' } | ForEach-Object { $_ -replace '^\[[^\]]*\]\s*', '' })
    if ($errSinc.Count -ge 2) { foreach ($l in ($errSinc | Select-Object -Unique)) { [void]$problemas.Add('Sincronizacao: ' + $l) } }

    # ---------- 2b) COREL QUE ABORTOU (registo de erros do Windows, ultimas 24 h) ----------
    $quedas = @()
    try {
        $ev = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application'; Id = 1000, 1002; StartTime = (Get-Date).AddHours(-24) } -MaxEvents 200 -ErrorAction Stop |
                Where-Object { $_.Message -match 'CorelDRW' } | Select-Object -First 5)
        foreach ($e in $ev) {
            $m = ($e.Message -replace '\s+', ' ')
            $mod = if ($m -match '(?:Faulting module name|Nome do m.dulo com falha|Nome do modulo com falha)\s*:\s*([^,]+)') { $Matches[1].Trim() } else { '' }
            $cod = if ($m -match '(?:Exception code|C.digo de exce..o)\s*:\s*(0x[0-9a-fA-F]+)') { $Matches[1] } else { '' }
            $tipo = if ($e.Id -eq 1002) { 'Corel deixou de responder e foi fechado' } else { 'Corel ABORTOU' }
            $quedas += ($e.TimeCreated.ToString('dd/MM HH:mm') + " $tipo" + $(if ($mod) { " - modulo com falha: $mod" } else { '' }) + $(if ($cod) { " ($cod)" } else { '' }))
        }
    } catch { }
    # 02/12 (Pedro): uma queda so conta como problema enquanto o Corel nao voltou a ser usado depois dela (um Corel aberto
    # que arrancou depois da queda, ou o EASY escreveu nos seus registos depois dela). A queda fica na lista QUEDAS DO COREL.
    $voltou = @(Get-Process CorelDRW -ErrorAction SilentlyContinue | Where-Object { $_.Responding } | ForEach-Object { try { $_.StartTime } catch { } } | Where-Object { $_ })
    # (o Corel tambem pode ter voltado e ja estar fechado outra vez: o EASY escreveu nos registos depois da queda)
    foreach ($lg in 'servico.log', 'verificacao.log', 'instalacao_passos.log') { $fl = Join-Path $dados $lg; if (Test-Path -LiteralPath $fl) { $voltou += (Get-Item -LiteralPath $fl).LastWriteTime } }
    foreach ($q in $quedas) { if ($q -match '^(\d\d/\d\d \d\d:\d\d)') { $quando = [datetime]::ParseExact((Get-Date -f 'yyyy') + '/' + $Matches[1], 'yyyy/dd/MM HH:mm', $null); if (((Get-Date) - $quando).TotalHours -lt 3 -and -not $voltou.Where({ $_ -gt $quando.AddMinutes(1) }).Count) { [void]$problemas.Add($q) } } }

    # ---------- 3) ESCREVER O ESTADO ----------
    $commit = if ($semGit) { 'sem GitHub (estado enviado pela pasta partilhada ' + $inst + ')' } else { (& git -C $Repo log -1 --format='%h %ci %s' 2>$null) | Select-Object -First 1 }
    $t = New-Object Collections.ArrayList
    [void]$t.Add("PC: $pc")
    [void]$t.Add('VISTO: ' + (Get-Date -f 'yyyy-MM-dd HH:mm'))
    [void]$t.Add('ESTADO: ' + $(if ($problemas.Count) { 'PROBLEMAS' } else { 'OK' }))
    [void]$t.Add("GITHUB: $commit")
    [void]$t.Add("VERSAO_GITHUB: $vGit")
    $numV = ''; try { $numV = [string](Get-Content -LiteralPath (Join-Path $inst 'versao.txt') -TotalCount 1 -ErrorAction Stop) } catch { }
    [void]$t.Add("VERSAO_EASY: " + $numV.Trim())
    $dataV = ''; try { $dataV = ([string]@(Get-Content -LiteralPath (Join-Path $inst 'versao.txt') -TotalCount 2 -ErrorAction Stop)[1]).Trim() } catch { }
    if ($dataV -match '^\d{4}-\d\d-\d\d \d\d:\d\d$') { [void]$t.Add("VERSAO_EASY_DATA: $dataV") }
    # 02/12 23:45: versao de teste (editores) e versao dos clientes (GitHub publico easy-instalador, so muda com "Enviar atualizacoes")
    $canal = if ((@('GRAPHICPRODUCER', 'PRODUCAO') -contains $pc) -or (Test-Path -LiteralPath 'C:\EASY\Dados\administrador.txt')) { 'teste' } else { 'clientes' }
    [void]$t.Add("CANAL: $canal")
    $vCli = ''; $quandoCli = ''
    try {
        $pubC = Join-Path (Split-Path -Parent $Repo) 'easy-instalador'
        $vCli = ([string](Get-Content -LiteralPath (Join-Path $pubC 'versao.txt') -TotalCount 1 -ErrorAction Stop)).Trim()
        $quandoCli = (& git -C $pubC log -1 --format=%ci 2>$null) | Select-Object -First 1
    } catch { }
    [void]$t.Add("VERSAO_CLIENTES: $vCli")
    [void]$t.Add("VERSAO_CLIENTES_ENVIADA: " + ([string]$quandoCli).Trim())
    if ($canal -eq 'teste') { [void]$t.Add("PEDIDO_ENVIAR: " + $(if (Test-Path -LiteralPath 'C:\EASY\Dados\enviar-para-clientes.txt') { 'sim' } else { 'nao' })) }
    [void]$t.Add("VERSAO_PASTA: $vPasta")
    [void]$t.Add("VERSAO_COREL: $vCorel")
    [void]$t.Add("POR_INSTALAR_NO_COREL: $porInstalar")
    [void]$t.Add("ULTIMA_INSTALACAO: $ultInst")
    [void]$t.Add("COREL: $estadoCorel")
    [void]$t.Add("COREL_VERSAO: $versaoCorel")
    [void]$t.Add('')
    [void]$t.Add('PROBLEMAS:'); if ($problemas.Count) { $problemas | Select-Object -Unique | ForEach-Object { [void]$t.Add("- $_") } } else { [void]$t.Add('- nenhum') }
    [void]$t.Add('CORRECOES FEITAS AGORA:'); if ($correcoes.Count) { $correcoes | ForEach-Object { [void]$t.Add("- $_") } } else { [void]$t.Add('- nenhuma') }
    $hist = Ultimas $logC 8
    [void]$t.Add('QUEDAS DO COREL (24 h, registo do Windows):'); if ($quedas.Count) { $quedas | ForEach-Object { [void]$t.Add("- $_") } } else { [void]$t.Add('- nenhuma') }
    [void]$t.Add('CONTROLADOR (ultimas linhas):'); $hist | ForEach-Object { [void]$t.Add("  $_") }
    [void]$t.Add('')
    foreach ($par in @(@('sincronizar.log', 12), @('verificacao.log', 8), @('instalacao_passos.log', 25), @('instalar-agora.log', 10), @('atualizacao-pendente.log', 8), @('atualizar-github.log', 6), @('servico.log', 25))) {
        $ls = Ultimas (Join-Path $dados $par[0]) $par[1]
        if ($ls.Count) { [void]$t.Add('== ' + $par[0] + ' =='); $ls | ForEach-Object { [void]$t.Add("  $_") } }
    }

    if ($semGit) {
        New-Item -ItemType Directory -Force $PastaEstado -ErrorAction SilentlyContinue | Out-Null
        try { [IO.File]::WriteAllText((Join-Path $PastaEstado "$pc.txt"), (($t -join "`r`n") + "`r`n"), (New-Object Text.UTF8Encoding $false)) }
        catch { Reg ('nao consegui escrever o estado em ' + $PastaEstado + ': ' + $_.Exception.Message) }
        return
    }
    $dirE = Join-Path $Repo 'estado'
    New-Item -ItemType Directory -Force $dirE | Out-Null
    $fe = Join-Path $dirE "$pc.txt"
    $novo = ($t -join "`r`n") + "`r`n"
    $antigo = if (Test-Path -LiteralPath $fe) { [IO.File]::ReadAllText($fe) } else { '' }
    $semVisto = { param($s) (($s -split "`r?`n") | Where-Object { $_ -notlike 'VISTO:*' -and $_ -notlike '  *' }) -join "`n" }
    $vistoAnt = $null
    if ($antigo -match 'VISTO: (\d{4}-\d\d-\d\d \d\d:\d\d)') { try { $vistoAnt = [datetime]::ParseExact($Matches[1], 'yyyy-MM-dd HH:mm', $null) } catch { } }
    $mudou = (& $semVisto $novo) -ne (& $semVisto $antigo)
    $velho = (-not $vistoAnt) -or (((Get-Date) - $vistoAnt).TotalMinutes -ge 30)
    if ($SoVer) { [IO.File]::WriteAllText($fe, $novo, (New-Object Text.UTF8Encoding $false)); return }
    # 3b) PCs sem GitHub (ex. PRINT) deixam o estado em <pasta do instalador>\estado: este PC leva-o para o GitHub
    $levados = @()
    if ($local -and (Test-Path -LiteralPath (Join-Path $local 'estado'))) {
        foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $local 'estado') -Filter '*.txt' -File -ErrorAction SilentlyContinue)) {
            if ($f.BaseName -eq $pc) { continue }
            $txtF = [IO.File]::ReadAllText($f.FullName)
            $dest = Join-Path $dirE $f.Name
            $antF = if (Test-Path -LiteralPath $dest) { [IO.File]::ReadAllText($dest) } else { '' }
            $vA = $null; if ($antF -match 'VISTO: (\d{4}-\d\d-\d\d \d\d:\d\d)') { try { $vA = [datetime]::ParseExact($Matches[1], 'yyyy-MM-dd HH:mm', $null) } catch { } }
            if (((& $semVisto $txtF) -ne (& $semVisto $antF)) -or (-not $vA) -or (((Get-Date) - $vA).TotalMinutes -ge 30)) {
                [IO.File]::WriteAllText($dest, $txtF, (New-Object Text.UTF8Encoding $false)); $levados += "estado/" + $f.Name
            }
        }
    }
    if ($mudou -or $velho -or $levados.Count) {
        [IO.File]::WriteAllText($fe, $novo, (New-Object Text.UTF8Encoding $false))
        $rel = @("estado/$pc.txt") + $levados
        & git -C $Repo add -- $rel 2>&1 | Out-Null
        & git -C $Repo commit -q -m ("Estado do PC $pc" + $(if ($levados.Count) { ' (+ ' + (($levados | ForEach-Object { [IO.Path]::GetFileNameWithoutExtension($_) }) -join ', ') + ')' } else { '' })) -- $rel 2>&1 | Out-Null
        # 02/12: os PCs enviam todos a mesma hora e o push era recusado ("fetch first"): tenta ate 4 vezes, com uma pausa ao acaso
        $o = $null
        for ($t = 1; $t -le 4; $t++) {
            & git -C $Repo pull -q --rebase --autostash 2>&1 | Out-Null
            $o = & git -C $Repo push -q 2>&1
            if ($LASTEXITCODE -eq 0) { break }
            Start-Sleep -Seconds (Get-Random -Minimum 5 -Maximum 25)
        }
        if ($LASTEXITCODE -ne 0) { Reg ('nao enviei o estado: ' + (($o | ForEach-Object { "$_" }) -join ' / ')) }
    }
} catch { Reg ('ERRO no controlador: ' + $_.Exception.Message) }
