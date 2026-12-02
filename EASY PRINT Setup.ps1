# ============================================================================================
#  EASY PRINT Setup - prepara um PC de uma so vez ("chave na mao").
#  Corre-se pelos ficheiros "EASY PRINT Setup Cliente Rede.bat", "... Cliente Web.bat" e "... Administrador.bat".
#    -Modo ClienteRede   : PC na rede da empresa (a mesma da PRODUCAO). So recebe as atualizacoes do EASY.
#    -Modo ClienteWeb    : PC fora da empresa (casa, outra empresa). Instala o Tailscale. So recebe.
#    -Modo Administrador : PC onde se altera o EASY: envia as alteracoes para todos (como GRAPHICPRODUCER e PRODUCAO).
#                          Liga-se pela rede da empresa ou, se nao a encontrar, pelo Tailscale.
#  Faz: 1) ligacao a PRODUCAO (servidor EasyPrint + pasta PRODUCAO), 2) GitHub (Git + repositorio),
#       3) pastas C:\EASY + sincronizacao de 5 em 5 min + Controlador + EASY no CorelDRAW,
#       4) EasyPrint e EasyPrint Painel (atalhos) + avisos das fichas, 5) verificacao final.
#  Pode correr-se outra vez sem estragar nada (so acrescenta o que faltar).
#  Feito a 02/12/2026 (Claude) a pedido do Pedro, para substituir INSTALAR EASY / INSTALAR TUDO EASY / LIGAR ESTE PC.
# ============================================================================================
param([ValidateSet('ClienteRede', 'ClienteWeb', 'Administrador')][string]$Modo = 'ClienteRede')
$VERSAO_SETUP = '1.1 (02/12/2026)'   # sobe quando os .bat ou este Setup mudam de forma importante
$ErrorActionPreference = 'Continue'
try { $host.UI.RawUI.WindowTitle = "EASY PRINT Setup - $Modo" } catch { }
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$REPO_URL = 'https://github.com/producaopointpear-cloud/plugin-servicos-coreldraw.git'
$PUB_ZIP = 'https://github.com/producaopointpear-cloud/easy-instalador/archive/refs/heads/main.zip'
$IP_TS = '100.69.173.78'                                  # PRODUCAO pelo Tailscale
$LAN = @('192.168.1.5', '192.168.1.8', 'PRODUCAO')        # PRODUCAO na rede da empresa
$raiz = 'C:\EASY'; $repo = Join-Path $raiz 'GitHub'; $dados = Join-Path $raiz 'Dados'
$nomeInst = 'Instalador Servi' + [char]0x00E7 + 'os'; $trab = Join-Path $raiz $nomeInst
$desk = [Environment]::GetFolderPath('Desktop'); $arranque = [Environment]::GetFolderPath('Startup')
$res = [ordered]@{}

function Titulo($m) { Write-Host ''; Write-Host ('==== ' + $m + ' ====') -ForegroundColor Yellow }
function Passo($m) { Write-Host ('[' + (Get-Date -f HH:mm:ss) + '] ' + $m) }
function Aviso($m) { Write-Host ('  *** ' + $m) -ForegroundColor Red }
function Porta($h, $p, $ms = 1500) {
    try { $c = New-Object Net.Sockets.TcpClient; $a = $c.BeginConnect($h, $p, $null, $null); $ok = $a.AsyncWaitHandle.WaitOne($ms); if ($ok) { $c.EndConnect($a) }; $c.Close(); return $ok } catch { return $false }
}
function NovoPath { $env:Path = [Environment]::GetEnvironmentVariable('Path', 'Machine') + ';' + [Environment]::GetEnvironmentVariable('Path', 'User') }
function Atalho($pasta, $nome, $alvo, $argumentos = '', $icone = '', $estilo = 1) {
    $w = New-Object -ComObject WScript.Shell
    $s = $w.CreateShortcut((Join-Path $pasta ($nome + '.lnk')))
    $s.TargetPath = $alvo; if ($argumentos) { $s.Arguments = $argumentos }
    if ($icone) { $s.IconLocation = $icone }
    $s.WindowStyle = $estilo; $s.Save()
}

Write-Host ''
Write-Host ('  EASY PRINT  -  Setup ' + $VERSAO_SETUP) -ForegroundColor Black -BackgroundColor Yellow
Write-Host ("  Modo: " + @{ ClienteRede = 'CLIENTE - rede da empresa'; ClienteWeb = 'CLIENTE - fora da empresa (Tailscale)'; Administrador = 'ADMINISTRADOR (envia alteracoes)' }[$Modo])
Write-Host ("  PC: " + $env:COMPUTERNAME + "   Utilizador: " + $env:USERNAME)

# ---------- 0) CorelDRAW fechado ----------
if (Get-Process CorelDRW -ErrorAction SilentlyContinue) {
    Aviso 'O CorelDRAW esta aberto. Para o EASY ficar logo instalado no Corel, grave o trabalho e feche o CorelDRAW.'
    Read-Host '  Depois carregue em Enter (ou Enter ja, e o EASY instala-se sozinho quando o Corel estiver fechado)' | Out-Null
}
New-Item -ItemType Directory -Force $raiz, $dados | Out-Null

# ---------- 1) Ligacao a PRODUCAO ----------
Titulo '1/5  Ligacao a PRODUCAO (servidor EasyPrint e pasta PRODUCAO)'
$host_ = $null
if ($Modo -ne 'ClienteWeb') {
    foreach ($h in $LAN) { if (Porta $h 3000) { $host_ = $h; break } }
    if ($host_) { Passo "PRODUCAO encontrada na rede da empresa: $host_" }
    elseif ($Modo -eq 'ClienteRede') { Aviso 'Nao encontrei a PRODUCAO na rede. Confirme que a PRODUCAO esta ligada e na mesma rede (ou use o Setup Cliente Web).' }
}
if (-not $host_ -and $Modo -ne 'ClienteRede') {
    $ts = @("$env:ProgramFiles\Tailscale\tailscale.exe", "${env:ProgramFiles(x86)}\Tailscale\tailscale.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $ts) {
        Passo 'A instalar o Tailscale (1 a 2 minutos)...'
        winget install --id Tailscale.Tailscale -e --source winget --accept-package-agreements --accept-source-agreements
        $ts = @("$env:ProgramFiles\Tailscale\tailscale.exe", "${env:ProgramFiles(x86)}\Tailscale\tailscale.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
    }
    if ($ts) {
        if (-not (Porta $IP_TS 3000)) {
            Passo 'A ligar o Tailscale. Se abrir uma pagina no navegador, entre na conta Tailscale da empresa.'
            Start-Process $ts -ArgumentList 'up' -WindowStyle Hidden
            for ($i = 0; $i -lt 100 -and -not (Porta $IP_TS 3000); $i++) { Start-Sleep 3 }
        }
        if (Porta $IP_TS 3000) { $host_ = $IP_TS; Passo "PRODUCAO encontrada pelo Tailscale: $IP_TS" }
        else { Aviso 'O Tailscale nao chegou a PRODUCAO. Entre na conta Tailscale (icone ao pe do relogio) e corra o Setup outra vez.' }
    } else { Aviso 'Nao consegui instalar o Tailscale. Instale-o em tailscale.com e corra o Setup outra vez.' }
}
if ($host_) {
    $srv = "http://${host_}:3000"
    Set-Content -LiteralPath (Join-Path $dados 'easyprint.txt') -Value $srv -Encoding ASCII
    $res['Servidor EasyPrint'] = "OK ($srv)"
    $pastaP = "\\$host_\PRODUCAO"
    if (Test-Path -LiteralPath $pastaP) {
        Atalho $desk 'PRODUCAO (pasta dos trabalhos)' 'explorer.exe' ('"' + $pastaP + '"') "$env:SystemRoot\System32\imageres.dll,137"
        $res['Pasta PRODUCAO'] = "OK ($pastaP - atalho no Ambiente de Trabalho)"
    } else { $res['Pasta PRODUCAO'] = "FALTA: nao consegui abrir $pastaP (permissoes da partilha?)" }
} else { $res['Servidor EasyPrint'] = 'FALTA: PRODUCAO nao encontrada'; $res['Pasta PRODUCAO'] = 'FALTA' }

# ---------- 2) GitHub ----------
Titulo '2/5  GitHub (copia do EASY e atualizacoes)'
NovoPath
if (-not (Get-Command git -ErrorAction SilentlyContinue)) {
    Passo 'A instalar o Git (1 a 2 minutos)...'
    winget install --id Git.Git -e --source winget --accept-package-agreements --accept-source-agreements
    NovoPath; if (Test-Path "$env:ProgramFiles\Git\cmd\git.exe") { $env:Path = "$env:ProgramFiles\Git\cmd;" + $env:Path }
}
$gitOk = $false
if (Get-Command git -ErrorAction SilentlyContinue) {
    if (-not (Test-Path (Join-Path $repo '.git'))) {
        Passo "A copiar o EASY do GitHub para $repo ..."
        Passo 'Se aparecer uma janela do GitHub, entre com a conta producaopointpear-cloud.'
        & git clone $REPO_URL $repo
    }
    $gitOk = Test-Path (Join-Path $repo '.git')
}
if ($Modo -eq 'Administrador') {
    Set-Content -LiteralPath (Join-Path $dados 'administrador.txt') -Value ("Administrador do EASY desde " + (Get-Date -f 'dd/MM/yyyy HH:mm')) -Encoding ASCII
    $res['Tipo de PC'] = 'ADMINISTRADOR (as alteracoes feitas aqui vao para todos)'
} else {
    if (Test-Path (Join-Path $dados 'administrador.txt')) { Remove-Item (Join-Path $dados 'administrador.txt') -Force }
    $res['Tipo de PC'] = 'CLIENTE (so recebe as atualizacoes)'
}
$res['GitHub'] = if ($gitOk) { 'OK' } else { 'FALTA: sem GitHub (o EASY instala-se pelo instalador publico)' }

# ---------- 3) Pastas, sincronizacao, Controlador e EASY no Corel ----------
Titulo '3/5  Pastas C:\EASY, sincronizacao, Controlador e EASY no CorelDRAW'
if ($gitOk) {
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repo 'ferramentas\arrumar-em-C-EASY.ps1')
    $tarefa = Get-ScheduledTask -TaskName 'EASY PRINT - Sincronizar com o GitHub' -ErrorAction SilentlyContinue
    $res['Sincronizacao (5 em 5 min)'] = if ($tarefa) { 'OK' } else { 'FALTA' }
} else {
    Passo 'Sem GitHub: instalo o EASY pelo instalador publico.'
    try {
        $t = Join-Path $env:TEMP 'easy-setup-pub'; $z = "$t.zip"
        Invoke-WebRequest -Uri $PUB_ZIP -OutFile $z -UseBasicParsing
        if (Test-Path $t) { Remove-Item $t -Recurse -Force }
        Expand-Archive -LiteralPath $z -DestinationPath $t -Force; Remove-Item $z -Force
        $s = Join-Path $t 'easy-instalador-main'; Get-ChildItem -LiteralPath $s -File | Unblock-File
        & (Join-Path $s 'AtualizarDoGitHub.ps1') -Instalar -De $s
    } catch { Aviso ('Falhou: ' + $_.Exception.Message) }
    $res['Sincronizacao (5 em 5 min)'] = 'FALTA (sem GitHub: atualiza ao ligar o Windows)'
}
$ultimo = if (Test-Path (Join-Path $dados 'instalacao_passos.log')) { Get-Content (Join-Path $dados 'instalacao_passos.log') -Tail 1 } else { '' }
$res['EASY no CorelDRAW'] = if ($ultimo -match 'fim \(instalado\)') { 'OK' } elseif (Get-Process CorelDRW -ErrorAction SilentlyContinue) { 'instala-se sozinho quando fechar o CorelDRAW' } else { 'VER: ' + $ultimo }

# ---------- 4) EasyPrint, EasyPrint Painel e avisos ----------
Titulo '4/5  EasyPrint, EasyPrint Painel e avisos das fichas'
$origemPs = @($trab, (Join-Path $repo 'instalador-easy'), $PSScriptRoot) | Where-Object { $_ -and (Test-Path (Join-Path $_ 'AbrirEasyPrint.ps1')) } | Select-Object -First 1
if ($origemPs) {
    foreach ($f in 'AbrirEasyPrint.ps1', 'AvisosEasyPrint.ps1', 'easy_icone.ico') {
        if (Test-Path (Join-Path $origemPs $f)) { Copy-Item (Join-Path $origemPs $f) (Join-Path $dados $f) -Force }
    }
    $ps = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
    $abrir = Join-Path $dados 'AbrirEasyPrint.ps1'; $avisos = Join-Path $dados 'AvisosEasyPrint.ps1'
    Atalho $desk 'EasyPrint' $ps ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $abrir + '"') "$env:SystemRoot\System32\shell32.dll,13" 7
    Atalho $desk 'EasyPrint Painel' $ps ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $abrir + '" -Painel') "$env:SystemRoot\System32\shell32.dll,15" 7
    Atalho $arranque 'EasyPrint avisos' $ps ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $avisos + '"') '' 7
    Atalho $arranque 'EasyPrint Painel' $ps ('-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $abrir + '" -Painel -Arranque') '' 7
    # o servidor EasyPrint so corre na PRODUCAO: noutros PCs um servidor local (de exemplo) baralhava o Painel e os avisos
    if ($env:COMPUTERNAME -ne 'PRODUCAO') {
        $velho = Join-Path $arranque 'EasyPrint Servidor.lnk'
        if (Test-Path $velho) {
            $guarda = Join-Path $dados 'arranque-desligado'; New-Item -ItemType Directory -Force $guarda | Out-Null
            Move-Item $velho (Join-Path $guarda 'EasyPrint Servidor.lnk') -Force
            Passo 'O servidor EasyPrint local deste PC deixou de arrancar com o Windows (o verdadeiro esta na PRODUCAO).'
        }
    }
    Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -like '*AvisosEasyPrint.ps1*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
    Start-Process $ps -WindowStyle Hidden -ArgumentList '-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', $avisos
    $res['EasyPrint e Painel'] = 'OK (atalhos no Ambiente de Trabalho; o Painel e os avisos abrem com o Windows)'
} else { $res['EasyPrint e Painel'] = 'FALTA: nao encontrei o AbrirEasyPrint.ps1' }

# versao do EASY que ficou instalada (numero aaaammddhhnn do versao.txt)
$fv = @((Join-Path $trab 'versao.txt'), (Join-Path $repo 'instalador-easy\versao.txt')) | Where-Object { Test-Path $_ } | Select-Object -First 1
if ($fv) { $nv = [string](Get-Content -LiteralPath $fv -TotalCount 1); if ($nv -match '^(\d{4})(\d\d)(\d\d)(\d\d)(\d\d)$') { $nv = $Matches[1] + '.' + $Matches[2] + '.' + $Matches[3] + '-' + $Matches[4] + $Matches[5] }; $res['Versao do EASY'] = "OK ($nv)" }

# ---------- 5) Verificacao final ----------
Titulo '5/5  Resultado'
$tudo = $true
foreach ($k in $res.Keys) {
    $v = [string]$res[$k]; $bom = $v.StartsWith('OK') -or $v.StartsWith('ADMIN') -or $v.StartsWith('CLIENTE') -or $v.StartsWith('instala')
    if (-not $bom) { $tudo = $false }
    Write-Host ('  ' + $k.PadRight(28) + $v) -ForegroundColor $(if ($bom) { 'Green' } else { 'Red' })
}
Add-Content -LiteralPath (Join-Path $dados 'setup.log') -Value ((Get-Date -f 'yyyy-MM-dd HH:mm') + " | Setup $VERSAO_SETUP | $Modo | " + (($res.Keys | ForEach-Object { "$_=" + $res[$_] }) -join ' ; ')) -Encoding UTF8
Write-Host ''
if ($tudo) { Write-Host '  TUDO PRONTO. Este PC aparece no Controlador EASY daqui a 5 a 10 minutos.' -ForegroundColor Green }
else { Write-Host '  Ficou alguma coisa por fazer (a vermelho). Tire uma fotografia a esta janela e mostre ao Claude.' -ForegroundColor Red }
