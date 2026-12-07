# Instalador automatico do SERVICO (sem cliques no Corel)  -  VERSAO 2 (tempos de espera maiores + pasta de rede mestre)
# 1) copia os ficheiros da pasta de rede do PC mestre (PRODUCAO) para OneDrive\Claude Point Pear
# 2) abre o CorelDRAW normalmente (se nao estiver aberto) e ESPERA ate ele estar pronto (ate 5 min)
# 3) importa o InstaladorMUTOH no GlobalMacros (se faltar) e corre InstalarDe (espera ate 3 min pelo VBA)
# 4) fecha o Corel (so se fomos nos a abri-lo e nao ha trabalho por gravar) para o botao ficar gravado
# Nota: o Corel tem de ser aberto da forma normal; aberto "por COM" o VBA nao carrega ou o Corel fecha sozinho.
#
param([int]$Versao = 0, [switch]$SemAviso)   # opcional: -Versao 23 instala no CorelDRAW v23 (o .bat passa os argumentos); -SemAviso: quem chamou ja mostra o resultado (AtualizacaoPendente.ps1)
# PC onde se desenvolve o plugin (usa a pasta local, que o OneDrive sincroniza com o PRODUCAO nos dois sentidos):
$PcDesenvolvimento = 'GRAPHICPRODUCER'
# PASTA DE REDE DO PC MESTRE (e daqui que os outros PCs vao buscar os ficheiros e as atualizacoes):
$RedeMestre = '\\PRODUCAO\Instalador Servi' + [char]0x00E7 + 'os'
# a mesma pasta pelo Tailscale (PCs fora do escritorio, ex.: o HP de casa; e o mesmo endereco dos PDFs \\100.69.173.78\PRODUCAO)
$RedeMestreTS = '\\100.69.173.78\Instalador Servi' + [char]0x00E7 + 'os'
# TEMPOS DE ESPERA (em segundos) - aumentar aqui se o Corel for lento a arrancar:
$EsperaCorelSeg = 300     # ate o Corel responder e carregar as macros
$EsperaVbaSeg   = 180     # ate o editor VBA / GlobalMacros ficar disponivel
$EsperaRedeSeg  = 60      # ate a pasta de rede responder

$ErrorActionPreference = 'Stop'
function Passo($m) { Write-Host ("[" + (Get-Date -f HH:mm:ss) + "] " + $m) }
# 05/12 20:40 (Pedro: o Corel prendia ao atualizar): ao abrir, o EASY liga um temporizador (redesenho do botao, ~36 s).
# Trocar modulos com ele ligado deixava o Corel preso. Antes de mexer no codigo espera que o Corel tenha 45 s de aberto.
function EsperarArranqueCorel {
    $ini = $null
    try { $ini = (@(Get-Process CorelDRW -ErrorAction Stop | Where-Object { $_.MainWindowHandle -ne 0 }) | Sort-Object StartTime -Descending | Select-Object -First 1).StartTime } catch { }
    if (-not $ini) { return }
    $falta = 45 - ((Get-Date) - $ini).TotalSeconds
    if ($falta -gt 0) { Passo ("A esperar que o Corel acabe de arrancar (" + [int][math]::Ceiling($falta) + " s)"); Start-Sleep -Seconds ([int][math]::Ceiling($falta)) }
}
# 05/12 20:40: fechar o Corel e CONFIRMAR que fechou; o que ficar (preso / escondido) fecha-se a forca, para nao ficar um
# Corel fantasma que depois impede a janela 'Atualizar agora' de continuar (esperava 10 min).
function FecharCorel {
    try { $script:app.Quit() } catch { }
    # 05/12 20:55: largar TODAS as ligacoes a este Corel. Enquanto o instalador segurava a ligacao ($app), o Corel fechava a
    # janela mas o processo ficava vivo (40 s e fechado a forca). No 'modulo substituido' (que larga tudo) fechava em 5 s.
    foreach ($n in 'cm', 'inst', 'comps', 'proj', 'app') {
        $o = Get-Variable -Name $n -Scope Script -ValueOnly -ErrorAction SilentlyContinue
        if ($null -ne $o) { try { if ([Runtime.InteropServices.Marshal]::IsComObject($o)) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($o) } } catch { } }
        Set-Variable -Name $n -Scope Script -Value $null -ErrorAction SilentlyContinue
    }
    $o = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
    for ($k = 0; $k -lt 40 -and (Get-Process CorelDRW -ErrorAction SilentlyContinue); $k++) { Start-Sleep 1 }
    if (Get-Process CorelDRW -ErrorAction SilentlyContinue) {
        Passo "Aviso: o Corel nao fechou em 40 s; a fechar a forca"
        Get-Process CorelDRW -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
        Start-Sleep 3
    } else { Passo "Corel fechado" }
}

# --- pasta de origem: a pasta deste script; se nao tiver os ficheiros (copia local), usa a rede do mestre
$pasta = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not (Test-Path (Join-Path $pasta 'InstaladorMUTOH.bas'))) {
    Passo "A procurar os ficheiros na rede: $RedeMestre"
    $ok = $false
    for ($i = 0; $i -lt $EsperaRedeSeg; $i++) {
        if (Test-Path (Join-Path $RedeMestre 'InstaladorMUTOH.bas')) { $ok = $true; break }
        if (Test-Path (Join-Path $RedeMestreTS 'InstaladorMUTOH.bas')) { $RedeMestre = $RedeMestreTS; $ok = $true; break }   # fora do escritorio (Tailscale)
        Start-Sleep 1
    }
    if (-not $ok) { throw "Nao consegui aceder a $RedeMestre . Verifique a rede / o PC PRODUCAO ligado." }
    $pasta = $RedeMestre
}

$dest = if (Test-Path 'C:\EASY\Dados') { 'C:\EASY\Dados' } else { Join-Path $env:USERPROFILE 'OneDrive\Claude Point Pear' }   # arrumacao C:\EASY
if (-not (Test-Path $dest)) {   # OneDrive com outro nome neste PC (ex.: 'OneDrive - Empresa')
    $cands = @($env:OneDrive, $env:OneDriveConsumer, $env:OneDriveCommercial) + @(Get-ChildItem -Path $env:USERPROFILE -Directory -Filter 'OneDrive*' -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
    $alt = $cands | Where-Object { $_ } | ForEach-Object { Join-Path $_ 'Claude Point Pear' } | Where-Object { Test-Path $_ } | Select-Object -First 1
    if ($alt) { $dest = $alt }
}
if (-not (Test-Path $dest)) { New-Item -ItemType Directory -Path $dest -Force | Out-Null }   # PC sem OneDrive (so rede): cria a pasta
$nm = 'EASY PRINT'   # nome visivel do plugin
$ficheiros = 'SangriaMiras.bas', 'frmSangria.frm', 'frmMateriais.frm', 'frmObra.frm', 'frmBoasVindas.frm', 'InstaladorMUTOH.bas', 'EditorLayout.bas', 'CEdit.cls', 'Lancador.bas'

# 1) copiar (so copia o que mudou: tamanho ou data diferentes)
function Copiar($de, $para) {
    if ((Test-Path $para) -and ((Resolve-Path $de).ProviderPath -eq (Resolve-Path $para).ProviderPath)) { return }   # origem e destino iguais
    if (Test-Path $para) {
        $a = Get-Item $de; $b = Get-Item $para
        if ($a.Length -eq $b.Length -and $a.LastWriteTimeUtc -eq $b.LastWriteTimeUtc) { return }
    }
    Copy-Item $de $para -Force -ErrorAction Stop
}
New-Item -ItemType Directory -Force $dest | Out-Null
foreach ($f in $ficheiros) {
    if (-not (Test-Path (Join-Path $pasta $f))) { throw "Falta o ficheiro $f em $pasta" }
    Copiar (Join-Path $pasta $f) (Join-Path $dest $f)
}
foreach ($f in 'MirasRoland.bas', 'TraceContorno.bas', 'frmTrace.frm', 'frmAviso.frm', 'CutContour.xml', 'CutContourHelper.ps1', 'CutContourHelper.exe', 'BleedBorda.exe', 'CorteReal.exe', 'layout.ini', 'logo.png', 'logo_janela.jpg', 'mutoh_icone.png', 'easy_icone.png', 'easy_print_icone.png', 'easy_icone_v6.png', 'logo_easy_menu.bmp', 'logo_easy_canto.jpg', 'MutohPdfForm.ps1', 'MUTOH_CutContour.xml', 'AbrirEasyPrint.ps1', 'AvisosEasyPrint.ps1', 'AvisoAtualizado.ps1', 'aviso_easy_print.png', 'easy_print_icone2.png', 'easy_icone.ico', 'AguardeEasy.ps1') {
    if (Test-Path (Join-Path $pasta $f)) {
        try { Copiar (Join-Path $pasta $f) (Join-Path $dest $f) } catch { Write-Host ("Aviso: nao copiei $f (em uso pelo Corel; fica o que ja la esta)") }
    }
}
# areas do menu (cada area no seu ficheiro: Bot*, Uv*, Dtf*, Cnc*, Las*, Cut*, Xrx*, Edt*): entram sozinhas, sem listas
foreach ($pr in 'Bot', 'Uv', 'Dtf', 'Cnc', 'Las', 'Cut', 'Xrx', 'Edt') {
    foreach ($fa in @(Get-ChildItem -LiteralPath $pasta -File -Filter "$pr*" -ErrorAction SilentlyContinue | Where-Object { @('.bas', '.cls', '.frm', '.frx') -contains $_.Extension.ToLower() })) {
        try { Copiar $fa.FullName (Join-Path $dest $fa.Name) } catch { Write-Host ("Aviso: nao copiei " + $fa.Name) }
    }
}
Passo "Ficheiros copiados para $dest"

# atalhos EasyPrint e EasyPrint Painel no Ambiente de Trabalho: abrem o servidor de fichas (PRODUCAO / Tailscale / GRAPHICPRODUCER).
# Nao instala um servidor neste PC (as fichas sao so as do servidor do PRODUCAO).
try {
    $w = New-Object -ComObject WScript.Shell
    $ab = Join-Path $dest 'AbrirEasyPrint.ps1'
    $ic = Join-Path $dest 'easy_icone.ico'
    foreach ($a in @(@('EasyPrint', ''), @('EasyPrint Painel', ' -Painel'))) {
        $s = $w.CreateShortcut((Join-Path ([Environment]::GetFolderPath('Desktop')) ($a[0] + '.lnk')))
        $s.TargetPath = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
        $s.Arguments = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $ab + '"' + $a[1]
        $s.WorkingDirectory = $dest
        $s.WindowStyle = 7
        if ((Test-Path $ic) -and $a[1] -eq '') { $s.IconLocation = $ic } else { $s.IconLocation = "$env:SystemRoot\System32\shell32.dll," + $(if ($a[1]) { 15 } else { 13 }) }
        $s.Save()
    }
    Passo "Atalhos EasyPrint e EasyPrint Painel no Ambiente de Trabalho"
    # arranque do Windows: o EasyPrint ja NAO abre sozinho (fica so o atalho no Ambiente de Trabalho);
    # apaga o atalho de arranque antigo, se existir. Os avisos (notificacoes) continuam a arrancar com o Windows.
    $st = [Environment]::GetFolderPath('Startup')
    Remove-Item (Join-Path $st 'EasyPrint.lnk') -ErrorAction SilentlyContinue
    $s = $w.CreateShortcut((Join-Path $st 'EasyPrint avisos.lnk'))
    $s.TargetPath = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
    $s.Arguments = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + (Join-Path $dest 'AvisosEasyPrint.ps1') + '"'
    $s.WorkingDirectory = $dest; $s.WindowStyle = 7; $s.Save()
    Start-Process "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe" -WindowStyle Hidden -ArgumentList ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + (Join-Path $dest 'AvisosEasyPrint.ps1') + '"')   # liga ja os avisos (so fica uma copia a correr)
    Passo "Avisos a arrancar com o Windows (o EasyPrint abre so pelo atalho)"
} catch { Write-Host ("Aviso: nao criei os atalhos EasyPrint: " + $_.Exception.Message) }

# grava SEMPRE a pasta de rede do PC mestre como origem das atualizacoes automaticas deste PC
$pastaEasy = 'C:\EASY\Instalador Servi' + [char]0x00E7 + 'os'   # PCs arrumados em C:\EASY (GRAPHICPRODUCER, HP, PRODUCAO): a pasta local e sincronizada pelo GitHub
if ($env:COMPUTERNAME -eq $PcDesenvolvimento -or ($pasta.TrimEnd('\') -eq $pastaEasy)) {
    # neste PC as atualizacoes vem da propria pasta (sincronizada pelo OneDrive com o PRODUCAO nos dois sentidos)
    try {
        [IO.File]::WriteAllText((Join-Path $dest 'origem.txt'), $pasta.TrimEnd('\') + "`r`n", [Text.Encoding]::GetEncoding(1252))
        Passo "PC $($env:COMPUTERNAME): atualizacoes a partir da pasta local: $pasta"
    } catch { }
} else { try {
    # varias origens, uma por linha (o plugin usa a primeira que responder): a pasta de onde este instalador foi corrido
    # (so se for uma pasta de REDE, ex.: \\GRAPHICPRODUCER\... quando se instala a partir de casa) e a pasta de rede do PRODUCAO
    $origens = @()
    if ($pasta -and $pasta.StartsWith('\\') -and ($pasta.TrimEnd('\') -ne $RedeMestre.TrimEnd('\')) -and ($pasta.TrimEnd('\') -ne $dest.TrimEnd('\'))) { $origens += $pasta.TrimEnd('\') }
    $origens += $RedeMestre.TrimEnd('\')
    $origens += $RedeMestreTS.TrimEnd('\')
    [IO.File]::WriteAllText((Join-Path $dest 'origem.txt'), (($origens -join "`r`n") + "`r`n"), [Text.Encoding]::GetEncoding(1252))
    Passo ("Atualizacoes automaticas a partir de: " + ($origens -join '  ou  '))
} catch { } }

# 2) Corel
# usa o CorelDRAW mais recente instalado
# (rapido: caminho direto; so varre as pastas todas se nao encontrar)
$exe = Get-ChildItem 'C:\Program Files\Corel\CorelDRAW Graphics Suite*\Programs64\CorelDRW.exe', 'C:\Program Files (x86)\Corel\CorelDRAW Graphics Suite*\Programs\CorelDRW.exe' -ErrorAction SilentlyContinue |
       Sort-Object { [version]$_.VersionInfo.ProductVersion } -Descending | Select-Object -First 1
if ($Versao -gt 0) { $exe = $exe | Where-Object { ([version]$_.VersionInfo.ProductVersion).Major -eq $Versao } | Select-Object -First 1 }
$aberto = Get-Process CorelDRW -ErrorAction SilentlyContinue | Select-Object -First 1
if ($aberto -and $Versao -eq 0) { try { $exe = Get-Item $aberto.Path } catch { } }   # usa o Corel que ja esta aberto
if (-not $exe) {
    $exe = Get-ChildItem 'C:\Program Files\Corel', 'C:\Program Files (x86)\Corel' -Recurse -Filter 'CorelDRW.exe' -ErrorAction SilentlyContinue |
           Sort-Object { [version]$_.VersionInfo.ProductVersion } -Descending | Select-Object -First 1
}
if (-not $exe) { throw "Nao encontrei o CorelDRW.exe" }
$jaAberto = [bool](Get-Process CorelDRW -ErrorAction SilentlyContinue)
# Corel "fantasma": processos CorelDRW sem nenhuma janela visivel (restos de uma tentativa anterior). Nao ha trabalho nenhum neles: fecha-os e abre um Corel normal.
if ($jaAberto) {
    $visiveis = @(Get-Process CorelDRW -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle })
    if ($visiveis.Count -eq 0) {
        Passo "Encontrei CorelDRAW sem janela (processo escondido de uma tentativa anterior): vou fecha-lo e abrir um novo"
        Get-Process CorelDRW -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
        Start-Sleep 4
        $jaAberto = $false
    }
}

# marca ja esta versao como "instalada" para a atualizacao automatica do arranque do Corel
# nao correr ao mesmo tempo que este instalador (mesma conta que InstaladorMUTOH.VersaoDe)
try {
    if (-not ('MutohHash' -as [type])) {
        Add-Type -TypeDefinition 'public static class MutohHash { public static double Soma(byte[] b) { double h = 0; for (int i = 0; i < b.Length; i++) { h += (double)b[i] * ((i % 251) + 1); } return h; } }'
    }
    $v = ''
    foreach ($fn in 'SangriaMiras.bas', 'frmSangria.frm', 'frmMateriais.frm', 'frmObra.frm') {
        $b = [IO.File]::ReadAllBytes((Join-Path $dest $fn))
        $h = [MutohHash]::Soma($b)
        $v += "$($b.Length)." + $h.ToString('0', [Globalization.CultureInfo]::InvariantCulture) + ';'
    }
    $k = 'HKCU:\Software\VB and VBA Program Settings\MUTOH\Atualizar'
    if (-not (Test-Path $k)) { New-Item -Path $k -Force | Out-Null }
    Set-ItemProperty -Path $k -Name Versao -Value $v
} catch { }
# aviso ao plugin: o instalador esta a correr (a verificacao de atualizacao do arranque do Corel nao faz nada enquanto este
# ficheiro existir; editar o modulo InstaladorMUTOH enquanto ela corre rebentava o Corel: VBE7.DLL c0000005)
$lock = Join-Path $env:TEMP 'easy_instalador.lock'
try { [IO.File]::WriteAllText($lock, "$PID $(Get-Date -f s)") } catch { }
$inicio = Get-Date
if (-not $jaAberto) {
    Passo "A abrir o CorelDRAW ($($exe.FullName))"
    Start-Process $exe.FullName
}
$app = $null
$ultimoErro = ''
$ligado = 0
$souAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if ($jaAberto) { Passo "O Corel ja estava aberto. Este instalador corre como administrador: $souAdmin (tem de ser igual ao do Corel)" }
$tentativas = $EsperaCorelSeg
for ($i = 0; $i -lt $tentativas; $i++) {
    Start-Sleep 1
    $todos = @(Get-Process CorelDRW -ErrorAction SilentlyContinue)
    $p = $todos | Where-Object { $_.MainWindowHandle -ne 0 }
    if ($p) {
        try {
            # liga ao Corel que JA esta aberto (GetActiveObject) em vez de criar outro; refaz a ligacao a cada volta
            $app = $null
            $maj = $exe.VersionInfo.ProductVersion.Split('.')[0]
            foreach ($pid_ in @(('CorelDRAW.Application.' + $maj), 'CorelDRAW.Application')) {
                if (-not $app) { try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject($pid_) } catch { $app = $null } }
            }
            if (-not $app) {
                try { $app = New-Object -ComObject ('CorelDRAW.Application.' + $maj) } catch { $app = $null }
                if (-not $app) { $app = New-Object -ComObject 'CorelDRAW.Application' }
            }
            $ligado++
            $vbaOk = $false
            try { $vbaOk = ($app.VBE.VBProjects.Count -gt 0) } catch { $ultimoErro = 'VBE: ' + $_.Exception.Message }
            if (-not $vbaOk) { try { $vbaOk = ($app.GMSManager.Projects.Count -gt 0) } catch { } }
            if ($vbaOk) { break }
            try { $ultimoErro = 'VBA ainda sem projetos (Corel ' + $app.Version + ', VBE projetos: ' + $app.VBE.VBProjects.Count + ', GMS: ' + $app.GMSManager.Projects.Count + ')' } catch { if (-not $ultimoErro) { $ultimoErro = 'VBA ainda sem projetos' } }
            # o VBA do Corel so carrega quando e "acordado" (o que o Alt+F11 faz): tentar uma vez, 15s depois de ligar
            if ($ligado -eq 15) {
                Passo "A acordar o VBA do Corel (como o Alt+F11)..."
                try { $app.VBE.MainWindow.Visible = $true } catch { }
            }
            if ($ligado -eq 24 -or $ligado -eq 60 -or $ligado -eq 100) {
                try {
                    Add-Type -AssemblyName System.Windows.Forms
                    Add-Type -AssemblyName Microsoft.VisualBasic
                    $pj = @($todos | Where-Object { $_.MainWindowTitle -like 'CorelDRAW*' })[0]   # a janela real do Corel (os outros processos nao tem janela)
                    if (-not $pj) { $pj = $p[0] }
                    [Microsoft.VisualBasic.Interaction]::AppActivate($pj.Id)
                    Start-Sleep -Milliseconds 800
                    [System.Windows.Forms.SendKeys]::SendWait('%{F11}')
                } catch { $ultimoErro = 'SendKeys: ' + $_.Exception.Message }
            }
        } catch { $ultimoErro = $_.Exception.Message; $app = $null }
    }
    if (($i % 30) -eq 29) {
        $tit = ($todos | ForEach-Object { '"' + $_.MainWindowTitle + '"' }) -join ', '
        Passo ("A aguardar o Corel... (" + ($i + 1) + "s de " + $EsperaCorelSeg + "s) | processos Corel: " + $todos.Count + " " + $tit + " | ultimo erro: " + $ultimoErro)
    }
}
if (-not $app) { throw "O CorelDRAW nao respondeu em $EsperaCorelSeg segundos. Abra o Corel, feche as janelas de boas-vindas e tente outra vez." }
Start-Sleep 1
Passo ("Corel pronto: " + $app.Version)
# espera que a verificacao de atualizacao do arranque acabe (escreve uma linha no verificacao.log), ate 90 s.
# As versoes antigas do plugin nao conhecem o easy_instalador.lock: assim tambem nao ha corrida com elas.
if (-not $jaAberto) {
    $logs = @((Join-Path $dest 'verificacao.log'), (Join-Path $env:USERPROFILE 'OneDrive\Claude Point Pear\verificacao.log')) | Select-Object -Unique
    $acabou = $false
    for ($i = 0; $i -lt 90 -and -not $acabou; $i++) {
        $acabou = [bool]($logs | Where-Object { (Test-Path $_) -and (Get-Item $_).LastWriteTime -ge $inicio })
        if (-not $acabou) { Start-Sleep 1 }
    }
    if ($acabou) { Passo "Verificacao de atualizacao do arranque terminada" } else { Passo "Aviso: a verificacao do arranque nao respondeu em 90 s; continuo" }
    Start-Sleep 3
}

EsperarArranqueCorel
# 3) InstaladorMUTOH no GlobalMacros
$proj = $null
$tentativas = $EsperaVbaSeg
for ($i = 0; $i -lt $tentativas -and -not $proj; $i++) {
    try { $proj = $app.VBE.VBProjects.Item('GlobalMacros') } catch { }
    if (-not $proj) {
        Start-Sleep 1
        if (($i % 30) -eq 29) { Passo ("A aguardar o VBA do Corel... (" + ($i + 1) + "s de " + $EsperaVbaSeg + "s)") }
    }
}
if (-not $proj) { throw "O VBA do CorelDRAW ainda nao esta pronto (esperei $EsperaVbaSeg segundos). Abra o Corel, carregue em Alt+F11, feche o editor e tente outra vez." }
$comps = $proj.VBComponents
$inst = $null
for ($i = 1; $i -le $comps.Count; $i++) { if ($comps.Item($i).Name -eq 'InstaladorMUTOH') { $inst = $comps.Item($i) } }
# copias duplicadas (InstaladorMUTOH1, 2...) deixadas por instalacoes que falharam: com elas o Corel nao sabe qual
# InstalarDe correr e o RunMacro rebenta (RPC_E_SERVERFAULT). Apaga-as antes de tudo.
$dups = @(); for ($i = 1; $i -le $comps.Count; $i++) { if ($comps.Item($i).Name -match '^InstaladorMUTOH\d+$') { $dups += $comps.Item($i) } }
foreach ($c in $dups) { try { $n = $c.Name; $comps.Remove($c); Passo "Apagada copia duplicada do modulo de instalacao: $n" } catch { } }
if ($dups.Count -gt 0) { Start-Sleep 1 }
$modMudou = $false
if ($inst) {
    # atualizar o codigo do instalador no sitio, SO se for diferente: substituir o modulo e correr logo o InstalarDe
    # deixava o VBA preso (Corel "Nao responde", 100% CPU) no HP
    $linhas = [IO.File]::ReadAllLines((Join-Path $dest 'InstaladorMUTOH.bas'), [Text.Encoding]::GetEncoding(28591))
    $txt = ($linhas | Where-Object { $_ -notmatch '^Attribute ' }) -join "`r`n"
    $atual = ''
    try { $cm = $inst.CodeModule; if ($cm.CountOfLines -gt 0) { $atual = $cm.Lines(1, $cm.CountOfLines) } } catch { }
    $norm = { param($s) (($s -split "`r?`n") | ForEach-Object { $_.TrimEnd() } | Where-Object { $_ -ne '' }) -join "`n" }
    if ((& $norm $atual) -eq (& $norm $txt)) {
        Passo "Modulo de instalacao ja esta na versao certa (nao mexo nele)"
    } else {
        # trocar o modulo inteiro (remover e importar). Trocar o codigo "no sitio" (DeleteLines/AddFromString)
        # deixava o InstaladorMUTOH estragado no HP: ao correr, o Corel fechava ou ficava preso.
        try {
            $comps.Remove($inst)
            Start-Sleep 1
            [void]$comps.Import((Join-Path $dest 'InstaladorMUTOH.bas'))
            $modMudou = $true
            Passo "Modulo de instalacao substituido (removido e importado)"
        } catch {
            Passo "Aviso: nao consegui substituir o modulo de instalacao: $($_.Exception.Message)"
        }
    }
} else {
    [void]$comps.Import((Join-Path $dest 'InstaladorMUTOH.bas'))
    $modMudou = $true
    Passo "Modulo de instalacao importado"
}
# Modulo novo: NAO o correr logo. No HP, trocar o modulo e chamar o InstalarDe de fora (RunMacro) dava sempre
# RPC_E_SERVERFAULT, e como o Corel nao chegava a gravar, a troca repetia-se em cada tentativa. Dentro do Corel o modulo
# novo corre bem. Por isso: fechar o Corel normalmente (grava o GlobalMacros com o modulo novo), abrir outra vez e so
# depois correr o InstalarDe.
if ($modMudou) {
    Passo "A fechar o Corel para gravar o modulo de instalacao novo..."
    try { $app.Quit() } catch { }
    $app = $null; $proj = $null; $comps = $null; $inst = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    for ($i = 0; $i -lt 40 -and (Get-Process CorelDRW -ErrorAction SilentlyContinue); $i++) { Start-Sleep 1 }
    if (Get-Process CorelDRW -ErrorAction SilentlyContinue) {
        Passo "Aviso: o Corel demorou a fechar; a fechar a forca"
        Get-Process CorelDRW -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
        Start-Sleep 4
    }
    Passo "A abrir o CorelDRAW outra vez"
    Start-Process $exe.FullName
    $maj2 = $exe.VersionInfo.ProductVersion.Split('.')[0]
    for ($i = 0; $i -lt $EsperaCorelSeg -and -not $app; $i++) {
        Start-Sleep 1
        if (-not (Get-Process CorelDRW -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne 0 })) { continue }
        foreach ($pid_ in @(('CorelDRAW.Application.' + $maj2), 'CorelDRAW.Application')) {
            if (-not $app) { try { $app = [Runtime.InteropServices.Marshal]::GetActiveObject($pid_) } catch { $app = $null } }
        }
        # Corel 2022 e outros nem sempre aparecem no GetActiveObject: a partir dos 10 s liga como na 1.a abertura (New-Object)
        if (-not $app -and $i -ge 10) { try { $app = New-Object -ComObject ('CorelDRAW.Application.' + $maj2) } catch { try { $app = New-Object -ComObject 'CorelDRAW.Application' } catch { $app = $null } } }
        if ($app) { $ok = $false; try { $ok = ($app.VBE.VBProjects.Count -gt 0) } catch { }
            if (-not $ok -and ($i % 15 -eq 0)) { try { $app.VBE.MainWindow.Visible = $true } catch { } }   # acordar o VBA (como o Alt+F11)
            if (-not $ok) { $app = $null } }
        if (($i % 30 -eq 0) -and ($i -gt 0)) { Passo ("A aguardar que o Corel volte a abrir... (" + $i + "s de " + $EsperaCorelSeg + "s)") }
    }
    if (-not $app) { throw "O CorelDRAW nao voltou a abrir. Abra o Corel e corra o INSTALADOR EASY outra vez (o modulo novo ja ficou gravado)." }
    $jaAberto = $false
    Passo "Corel aberto outra vez: a instalar"
    Start-Sleep 5
    EsperarArranqueCorel
}
# InstalarDe corre noutro processo (Start-Job) com limite de tempo: se o VBA ficar preso, este instalador nao fica pendurado
$majJ = $exe.VersionInfo.ProductVersion.Split('.')[0]
$job = Start-Job -ArgumentList $majJ, "$dest\" -ScriptBlock {
    param($maj, $d)
    $a = $null
    foreach ($pid_ in @("CorelDRAW.Application.$maj", 'CorelDRAW.Application')) {
        if (-not $a) { try { $a = [Runtime.InteropServices.Marshal]::GetActiveObject($pid_) } catch { $a = $null } }
    }
    if (-not $a) { try { $a = New-Object -ComObject ("CorelDRAW.Application.$maj") } catch { $a = $null } }   # o Corel nem sempre esta no ROT: New-Object liga ao que ja esta aberto
    if (-not $a) { return 'Erro: nao consegui ligar ao Corel para instalar' }
    # 05/12 03:13: o Corel acabado de abrir as vezes ainda nao tem as macros prontas ("null-valued expression"): tenta outra vez
    $res = ''
    for ($t = 1; $t -le 6; $t++) {
        try {
            if ($null -eq $a.GMSManager) { throw 'macros do Corel ainda nao prontas' }
            $res = [string]$a.GMSManager.RunMacro('GlobalMacros', 'InstaladorMUTOH.InstalarDe', $d)
            break
        } catch { $res = 'Erro: ' + $_.Exception.Message; Start-Sleep -Seconds 5 }
    }
    $res
}
if (Wait-Job $job -Timeout 180) {
    $r = [string](Receive-Job $job | Select-Object -Last 1)
} else {
    Stop-Job $job
    $r = 'Erro: o Corel nao acabou a instalacao em 3 minutos (ficou preso). Feche o CorelDRAW no Gestor de Tarefas e corra o INSTALADOR EASY outra vez.'
}
Remove-Job $job -Force -ErrorAction SilentlyContinue
Passo "Resultado:"
Write-Host ($r -replace '^MUTOH instalado', ($nm + ' instalado'))
if (-not $r.Trim()) { $r = 'Erro: o Corel nao devolveu resposta a instalacao (ficou preso a meio)' }   # 05/12 20:20 o resultado veio vazio
if ($r -like 'Erro*') { if (-not $jaAberto) { FecharCorel }; try { Remove-Item $lock -Force -ErrorAction SilentlyContinue } catch { }; exit 2 }

try { $app.VBE.MainWindow.Visible = $false } catch { }

# aviso para o utilizador: o EASY esta atualizado (janela sempre por cima)
function Aviso-Atualizado {
    # 03/12 (Pedro): o aviso do EASY com o simbolo (AvisoAtualizado.ps1), nunca a janela normal do Windows. Corre a parte, para este
    # instalador acabar logo (antes a janela do Windows prendia-o ate alguem carregar em OK).
    if ($SemAviso) { return }
    try {
        # o aviso do EASY de sempre: caixa branca com o simbolo EASY PRINT, Atualizado, versao e hora (AvisoAtualizado.ps1)
        $av = Join-Path $PSScriptRoot 'AvisoAtualizado.ps1'
        if (-not (Test-Path -LiteralPath $av)) { return }
        # 05/12 02:08 (Pedro): o aviso tem de mostrar SEMPRE a versao (ex.: "Versao 3.3A"); antes so aceitava "3.3" e com a letra mostrava a data
        # 06/12 03:15 (Pedro): o "instalado" dizia uma versao antiga -> a mais alta de todos os versao.txt
        $v = ''; $vk = -1
        foreach ($vf in @((Join-Path $PSScriptRoot 'versao.txt'), 'C:\EASY\Dados\versao.txt', 'C:\EASY\GitHub\instalador-easy\versao.txt')) {
            $s = ''; if (Test-Path -LiteralPath $vf) { try { $s = ([string](Get-Content -LiteralPath $vf -TotalCount 1)).Trim() } catch { } }
            if ($s -match '^[vV]?(\d+)\.(\d+)([A-Za-z]?)') {
                $k = [int64]$Matches[1] * 100000 + [int64]$Matches[2] * 100 + $(if ($Matches[3]) { [int][char]($Matches[3].ToUpper()) - 64 } else { 0 })
                if ($k -gt $vk) { $vk = $k; $v = $s.TrimStart('v','V') }
            }
        }
        $linha2 = if ($v) { 'Vers' + [char]0x00E3 + 'o ' + $v.ToUpper() } else { (Get-Date -f 'dd/MM/yyyy') }
        $a = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', ('"' + $av + '"'), '-Texto', 'Atualizado', '-Data', ('"' + $linha2 + '"'), '-Hora', ('"' + (Get-Date -f 'dd/MM/yyyy HH:mm') + '"'), '-Segundos', '4')   # 06/12 02:18 (Pedro): menos tempo no ecra (era 10 s)
        if (-not (Get-Process CorelDRW -ErrorAction SilentlyContinue)) { $a += '-SemCorel' }
        Start-Process powershell.exe -WindowStyle Hidden -ArgumentList $a
    } catch { }
}   # fecha o editor VBA se foi aberto por este instalador

# 4) fechar para gravar o botao (so se fomos nos a abri-lo e nao ha nada por gravar)
$porGravar = $false
for ($i = 1; $i -le $app.Documents.Count; $i++) { if ($app.Documents.Item($i).Dirty) { $porGravar = $true } }
if (-not $jaAberto -and -not $porGravar) {
    Passo "A fechar o Corel para o botao ficar gravado"
    FecharCorel
    Passo ("Pronto. Abra o Corel: o botao " + $nm + " esta na barra.")
} else {
    Passo "Pronto. Feche e volte a abrir o Corel para o botao ficar gravado."
}
try { Remove-Item $lock -Force -ErrorAction SilentlyContinue } catch { }
Aviso-Atualizado
