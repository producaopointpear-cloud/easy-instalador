# ============================================================================================
#  EASY PRINT Setup - prepara um PC de uma so vez ("chave na mao").
#  Corre-se pelos ficheiros "EASY PRINT Setup Cliente Rede.bat", "... Cliente Web.bat" e "... Administrador.bat".
#    -Modo ClienteRede   : PC na rede da empresa (a mesma da PRODUCAO). So recebe as atualizacoes do EASY.
#    -Modo ClienteWeb    : PC fora da empresa (casa, outra empresa). Instala o Tailscale. So recebe.
#    -Modo Administrador : PC onde se altera o EASY: envia as alteracoes para todos (como GRAPHICPRODUCER e PRODUCAO).
#                          Liga-se pela rede da empresa ou, se nao a encontrar, pelo Tailscale.
#    -Modo Tudo          : "Setup EASY PRINT.bat" (11/12/2026). Janela EASY: "Client" ou "Admin". Client segue como -Modo Client;
#                          Admin segue como -Modo Administrador.
#    -ChaveTs <chave>    : chave do Tailscale da empresa (so vem no .bat da pagina, NUNCA no GitHub). Com ela, o "Via Web"
#                          liga sozinho a PRODUCAO, sem login: o PC entra como tag:easy-cliente (so ve a porta 3000 da PRODUCAO).
#    -Modo Client        : "Setup EASY PRINT Client.bat" (03/12/2026). Janela EASY com 2 opcoes: "Via Rede" ou "Via Web".
#                          Via Rede: se encontrar a PRODUCAO na rede -> ClienteRede (PC da empresa, com GitHub);
#                                    se nao a encontrar (cliente de outra empresa) -> Externo so com o EASY, sem contas.
#                          Via Web : Externo com Tailscale (conta da empresa ou do proprio cliente + partilha da PRODUCAO).
#    -Modo Externo       : PC de um CLIENTE de outra empresa ("EASY PRINT Setup Clientes Externos.bat", 03/12/2026).
#                          Nao pede NENHUMA conta da empresa (nem GitHub nem Tailscale da empresa). Abre uma janela EASY
#                          com 2 opcoes: "So o EASY" (sem ligacao a empresa) ou "EASY + Web" (instala o Tailscale, o cliente
#                          entra com a conta DELE e o Pedro partilha-lhe a PRODUCAO no Tailscale). -Web / -SemWeb saltam a janela.
#                          O EASY vem do GitHub publico e atualiza-se sozinho de hora a hora e ao ligar o Windows.
#  Faz: 1) ligacao a PRODUCAO (servidor EasyPrint + pasta PRODUCAO), 2) GitHub (Git + repositorio),
#       3) pastas C:\EASY + sincronizacao de 5 em 5 min + Controlador + EASY no CorelDRAW,
#       4) EasyPrint e EasyPrint Painel (atalhos) + avisos das fichas, 5) verificacao final.
#  Pode correr-se outra vez sem estragar nada (so acrescenta o que faltar).
#  Feito a 02/12/2026 (Claude) a pedido do Pedro, para substituir INSTALAR EASY / INSTALAR TUDO EASY / LIGAR ESTE PC.
# ============================================================================================
param([ValidateSet('ClienteRede', 'ClienteWeb', 'Administrador', 'Externo', 'Client', 'Tudo')][string]$Modo = 'ClienteRede', [switch]$Web, [switch]$SemWeb, [string]$ChaveTs = '')
$VERSAO_SETUP = '1.8 (12/12/2026)'   # sobe quando os .bat ou este Setup mudam de forma importante
$ErrorActionPreference = 'Continue'
try { $host.UI.RawUI.WindowTitle = "EASY PRINT Setup - $Modo" } catch { }
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$REPO_URL = 'https://github.com/producaopointpear-cloud/plugin-servicos-coreldraw.git'
$PUB_ZIP = 'https://github.com/producaopointpear-cloud/easy-instalador/archive/refs/heads/main.zip'
$IP_TS = '100.69.173.78'                                  # PRODUCAO pelo Tailscale
$IP_PRODUCAO = '192.168.1.5'                              # CAMINHO DEFINITIVO da PRODUCAO (decisao do Pedro 10/12)
$SENHA_ADMIN = '44BED312271F8AE330BE0E049504BDE9546162859D64BE7929295F03CBFBD427'   # impressao (SHA256) da palavra-passe do Admin, nao a palavra-passe
$caminhoFixo = $false                                     # Client "Via Rede": o caminho da PRODUCAO fica sempre configurado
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
Write-Host ("  Modo: " + @{ ClienteRede = 'CLIENTE - rede da empresa'; ClienteWeb = 'CLIENTE - fora da empresa (Tailscale)'; Administrador = 'ADMINISTRADOR (envia alteracoes)'; Client = 'CLIENT (escolher Rede ou Web)'; Tudo = 'escolher Client ou Admin'; Externo = 'CLIENTE EXTERNO (outra empresa)' }[$Modo])
Write-Host ("  PC: " + $env:COMPUTERNAME + "   Utilizador: " + $env:USERNAME)

# ---------- Tudo: escolher "Client" ou "Admin" (janela EASY) ----------
if ($Modo -eq 'Tudo') {
    $script:tipo = ''
    $je = @((Join-Path $PSScriptRoot 'JanelaEasy.ps1'), ('C:\EASY\Instalador Servi' + [char]0x00E7 + 'os\JanelaEasy.ps1')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if ($je) {
        try {
            . $je
            $j = NovaJanelaEasy -Titulo 'Setup EASY PRINT' -Largura 480 -Altura 250
            $j.Texto.Text = "Que instala" + [char]0x00E7 + [char]0x00E3 + "o quer fazer neste PC?`n`nClient: PC que s" + [char]0x00F3 + " recebe o EASY e as atualiza" + [char]0x00E7 + [char]0x00F5 + "es.`n`nAdmin: PC onde se altera o EASY e se envia para todos (precisa da conta GitHub da empresa)."
            $b1 = BotaoEasy $j 'Client' 60 160
            $b2 = BotaoEasy $j 'Admin' 260 160
            $b1.Add_Click({ $script:tipo = 'client'; $this.FindForm().Close() })
            $b2.Add_Click({ $script:tipo = 'admin'; $this.FindForm().Close() })
            [void]$j.Form.ShowDialog()
        } catch { Aviso ('Janela: ' + $_.Exception.Message) }
    } else {
        Write-Host ''
        Write-Host '  1 = Client (so recebe o EASY)'
        Write-Host '  2 = Admin (altera o EASY e envia para todos)'
        $r = Read-Host '  Escreva 1 ou 2 e carregue em Enter'
        $script:tipo = if ($r -eq '2') { 'admin' } elseif ($r -eq '1') { 'client' } else { '' }
    }
    if (-not $script:tipo) { Write-Host '  Instalacao cancelada.' -ForegroundColor Yellow; exit 0 }
    if ($script:tipo -eq 'admin') { $Modo = 'Administrador'; Write-Host '  Escolha: Admin' }
    else { $Modo = 'Client'; Write-Host '  Escolha: Client' }
    try { $host.UI.RawUI.WindowTitle = "EASY PRINT Setup - $Modo" } catch { }
}

# ---------- Client: escolher "Via Rede" ou "Via Web" (janela EASY) ----------
if ($Modo -eq 'Client') {
    $script:via = ''
    $je = @((Join-Path $PSScriptRoot 'JanelaEasy.ps1'), ('C:\EASY\Instalador Servi' + [char]0x00E7 + 'os\JanelaEasy.ps1')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    if ($je) {
        try {
            . $je
            $j = NovaJanelaEasy -Titulo 'Setup EASY PRINT Client' -Largura 480 -Altura 250
            $j.Texto.Text = "Como liga este PC ao EASY PRINT?`n`nVia Rede: liga " + [char]0x00E0 + " PRODUCAO pela rede da empresa (caminho " + $IP_PRODUCAO + " j" + [char]0x00E1 + " configurado).`n`nVia Web: o PC est" + [char]0x00E1 + " fora da empresa e liga pela internet (instala o Tailscale" + $(if ($ChaveTs) { " j" + [char]0x00E1 + " configurado, sem pedir conta)." } else { ")." })
            $b1 = BotaoEasy $j 'Via Rede' 60 160
            $b2 = BotaoEasy $j 'Via Web' 260 160
            $b1.Add_Click({ $script:via = 'rede'; $this.FindForm().Close() })
            $b2.Add_Click({ $script:via = 'web'; $this.FindForm().Close() })
            [void]$j.Form.ShowDialog()
        } catch { Aviso ('Janela: ' + $_.Exception.Message) }
    } else {
        Write-Host ''
        Write-Host '  1 = Via Rede (PC na rede da empresa)'
        Write-Host '  2 = Via Web (PC fora da empresa, pela internet)'
        $r = Read-Host '  Escreva 1 ou 2 e carregue em Enter'
        $script:via = if ($r -eq '2') { 'web' } elseif ($r -eq '1') { 'rede' } else { '' }
    }
    if (-not $script:via) { Write-Host '  Instalacao cancelada.' -ForegroundColor Yellow; exit 0 }
    if ($script:via -ne 'web') { $caminhoFixo = $true }
    if ($script:via -eq 'web' -and $ChaveTs) { $Modo = 'ClienteWeb'; Write-Host '  Escolha: Via Web (cliente completo, como os PCs da empresa)' }
    elseif ($script:via -eq 'web') { $Modo = 'Externo'; $Web = $true; Write-Host '  Escolha: Via Web' }
    else {
        $achou = $false; foreach ($h in @($IP_PRODUCAO) + $LAN) { if (Porta $h 3000) { $achou = $true; break } }
        if ($achou) { $Modo = 'ClienteRede'; Write-Host '  Escolha: Via Rede (PRODUCAO encontrada: PC da empresa)' }
        else { $Modo = 'Externo'; $SemWeb = $true; Write-Host ('  Escolha: Via Rede (a PRODUCAO nao respondeu agora: instala o EASY sem contas e deixa o caminho ' + $IP_PRODUCAO + ' configurado)') }
    }
}

# ---------- Externo: escolher "So o EASY" ou "EASY + Web" (janela EASY) ----------
$externoWeb = $false
if ($Modo -eq 'Externo') {
    if ($Web) { $externoWeb = $true }
    elseif (-not $SemWeb) {
        $script:escolha = ''
        $je = @((Join-Path $PSScriptRoot 'JanelaEasy.ps1'), ('C:\EASY\Instalador Servi' + [char]0x00E7 + 'os\JanelaEasy.ps1')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
        if ($je) {
            try {
                . $je
                $j = NovaJanelaEasy -Titulo 'EASY PRINT - Instalar' -Largura 480 -Altura 260
                $j.Texto.Text = "Como quer instalar o EASY PRINT neste PC?`n`nS" + [char]0x00F3 + " o EASY: instala o EASY no CorelDRAW, sem ligar " + [char]0x00E0 + " nossa empresa.`n`nEASY + Web: tamb" + [char]0x00E9 + "m liga ao EasyPrint da nossa empresa pela internet (instala o Tailscale e pede para entrar ou criar uma conta gr" + [char]0x00E1 + "tis)."
                $b1 = BotaoEasy $j ('S' + [char]0x00F3 + ' o EASY') 60 160
                $b2 = BotaoEasy $j 'EASY + Web' 260 160
                $b1.Add_Click({ $script:escolha = 'so'; $this.FindForm().Close() })
                $b2.Add_Click({ $script:escolha = 'web'; $this.FindForm().Close() })
                [void]$j.Form.ShowDialog()
            } catch { Aviso ('Janela: ' + $_.Exception.Message) }
        }
        if (-not $je -or -not $script:escolha) {
            if (-not $je) {
                Write-Host ''
                Write-Host '  1 = So o EASY (sem ligacao a nossa empresa)'
                Write-Host '  2 = EASY + Web (liga ao EasyPrint da nossa empresa pela internet)'
                $r = Read-Host '  Escreva 1 ou 2 e carregue em Enter'
                $script:escolha = if ($r -eq '2') { 'web' } elseif ($r -eq '1') { 'so' } else { '' }
            }
        }
        if (-not $script:escolha) { Write-Host '  Instalacao cancelada.' -ForegroundColor Yellow; exit 0 }
        $externoWeb = ($script:escolha -eq 'web')
    }
    Write-Host ('  Escolha: ' + $(if ($externoWeb) { 'EASY + Web' } else { 'So o EASY' }))
}

# ---------- Admin: palavra-passe (11/12/2026, pedido do Pedro) ----------
if ($Modo -eq 'Administrador') {
    function ImpressaoSenha([string]$t) { $h = [Security.Cryptography.SHA256]::Create(); (($h.ComputeHash([Text.Encoding]::UTF8.GetBytes($t)) | ForEach-Object { $_.ToString('X2') }) -join '') }
    $okSenha = $false
    $je = @((Join-Path $PSScriptRoot 'JanelaEasy.ps1'), ('C:\EASY\Instalador Servi' + [char]0x00E7 + 'os\JanelaEasy.ps1')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
    for ($tent = 1; $tent -le 3 -and -not $okSenha; $tent++) {
        $script:senhaDada = $null
        if ($je) {
            try {
                . $je
                $j = NovaJanelaEasy -Titulo 'Setup EASY PRINT - Admin' -Largura 420 -Altura 230
                $j.Texto.Dock = 'Top'; $j.Texto.Height = 60
                $j.Texto.Text = $(if ($tent -gt 1) { "Palavra-passe errada. Tente outra vez." } else { "Escreva a palavra-passe de administrador." })
                $cx = New-Object Windows.Forms.TextBox; $cx.UseSystemPasswordChar = $true; $cx.Font = New-Object Drawing.Font('Segoe UI', 11)
                $cx.Width = $j.Caixa.Width - 40; $cx.Location = New-Object Drawing.Point(20, 66); $j.Caixa.Controls.Add($cx); $cx.BringToFront()
                $bo = BotaoEasy $j 'Entrar' 70 130
                $bc = BotaoEasy $j 'Cancelar' 220 130
                $bo.Add_Click({ $script:senhaDada = $cx.Text; $this.FindForm().Close() })
                $bc.Add_Click({ $this.FindForm().Close() })
                $j.Form.AcceptButton = $bo
                $j.Form.Add_Shown({ $cx.Focus() })
                [void]$j.Form.ShowDialog()
            } catch { Aviso ('Janela: ' + $_.Exception.Message) }
        } else {
            $ss = Read-Host '  Palavra-passe de administrador' -AsSecureString
            $script:senhaDada = [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($ss))
        }
        if ($null -eq $script:senhaDada) { break }
        $okSenha = ((ImpressaoSenha $script:senhaDada) -eq $SENHA_ADMIN)
        if (-not $okSenha) { Aviso 'Palavra-passe errada.' }
    }
    if (-not $okSenha) { Write-Host '  Sem a palavra-passe de administrador nao se instala o Admin.' -ForegroundColor Yellow; exit 1 }
    Passo 'Palavra-passe de administrador certa.'
}

# ---------- 0) CorelDRAW fechado ----------
if (Get-Process CorelDRW -ErrorAction SilentlyContinue) {
    Aviso 'O CorelDRAW esta aberto. Para o EASY ficar logo instalado no Corel, grave o trabalho e feche o CorelDRAW.'
    Read-Host '  Depois carregue em Enter (ou Enter ja, e o EASY instala-se sozinho quando o Corel estiver fechado)' | Out-Null
}
New-Item -ItemType Directory -Force $raiz, $dados | Out-Null

# ---------- 1) Ligacao a PRODUCAO ----------
Titulo '1/5  Ligacao a PRODUCAO (servidor EasyPrint e pasta PRODUCAO)'
$host_ = $null
if ($Modo -eq 'Externo' -and -not $externoWeb) { Passo 'So o EASY: sem ligacao a empresa.' }
elseif ($Modo -eq 'Externo') {
    $ts = @("$env:ProgramFiles\Tailscale\tailscale.exe", "${env:ProgramFiles(x86)}\Tailscale\tailscale.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $ts) {
        Passo 'A instalar o Tailscale (1 a 2 minutos)...'
        winget install --id Tailscale.Tailscale -e --source winget --accept-package-agreements --accept-source-agreements
        $ts = @("$env:ProgramFiles\Tailscale\tailscale.exe", "${env:ProgramFiles(x86)}\Tailscale\tailscale.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
    }
    if ($ts) {
        if (-not (Porta $IP_TS 3000) -and $ChaveTs) {
            # chave da empresa: liga sozinho, sem login (PC fica como tag:easy-cliente -> so a porta 3000 da PRODUCAO)
            Passo 'A ligar o Tailscale ja configurado para a PRODUCAO (sem pedir conta)...'
            $k = $ChaveTs.Trim()
            if ($k -like 'tskey-client-*' -and $k -notlike '*`?*') { $k += '?ephemeral=false&preauthorized=true' }
            $nomeTs = 'easy-' + (($env:COMPUTERNAME.ToLower()) -replace '[^a-z0-9-]', '-')
            & $ts up --reset --unattended --auth-key=$k --advertise-tags=tag:easy-cliente --hostname=$nomeTs 2>&1 | ForEach-Object { if ($_ -notmatch 'tskey') { Passo ('  ' + $_) } }
            for ($i = 0; $i -lt 30 -and -not (Porta $IP_TS 3000); $i++) { Start-Sleep 2 }
            if (-not (Porta $IP_TS 3000)) { Aviso 'O Tailscale configurado nao chegou a PRODUCAO (a chave pode estar fora de prazo). Vai pedir login.' }
        }
        if (-not (Porta $IP_TS 3000)) {
            Passo 'A ligar o Tailscale. Vai abrir uma pagina no navegador: entre ou crie uma conta (gratis, com o seu email Google ou Microsoft).'
            Start-Process $ts -ArgumentList 'up' -WindowStyle Hidden
            for ($i = 0; $i -lt 60 -and -not (Porta $IP_TS 3000); $i++) { Start-Sleep 3 }
        }
        if (Porta $IP_TS 3000) { $host_ = $IP_TS; Passo "Ligado ao EasyPrint da empresa: $IP_TS" }
        else {
            $contaTs = ''
            try { $st = (& $ts status --json | Out-String | ConvertFrom-Json); $contaTs = @($st.User.PSObject.Properties)[0].Value.LoginName } catch { }
            Aviso ('Falta a nossa empresa dar acesso a este PC. Envie-nos o email com que entrou no Tailscale' + $(if ($contaTs) { " ($contaTs)" } else { '' }) + '.')
            Aviso 'Depois de darmos acesso, corra este Setup outra vez e escolha EASY + Web.'
        }
    } else { Aviso 'Nao consegui instalar o Tailscale. Instale-o em tailscale.com e corra o Setup outra vez.' }
}
elseif ($Modo -ne 'ClienteWeb') {
    foreach ($h in $LAN) { if (Porta $h 3000) { $host_ = $h; break } }
    if ($host_) { Passo "PRODUCAO encontrada na rede da empresa: $host_" }
    elseif ($Modo -eq 'ClienteRede') { Aviso 'Nao encontrei a PRODUCAO na rede. Confirme que a PRODUCAO esta ligada e na mesma rede (ou use o Setup Cliente Web).' }
}
if (-not $host_ -and $Modo -ne 'ClienteRede' -and $Modo -ne 'Externo') {
    $ts = @("$env:ProgramFiles\Tailscale\tailscale.exe", "${env:ProgramFiles(x86)}\Tailscale\tailscale.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $ts) {
        Passo 'A instalar o Tailscale (1 a 2 minutos)...'
        winget install --id Tailscale.Tailscale -e --source winget --accept-package-agreements --accept-source-agreements
        $ts = @("$env:ProgramFiles\Tailscale\tailscale.exe", "${env:ProgramFiles(x86)}\Tailscale\tailscale.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
    }
    if ($ts) {
        if (-not (Porta $IP_TS 3000) -and $ChaveTs) {
            Passo 'A ligar o Tailscale ja configurado para a PRODUCAO (sem pedir conta)...'
            $k = $ChaveTs.Trim()
            if ($k -like 'tskey-client-*' -and $k -notlike '*`?*') { $k += '?ephemeral=false&preauthorized=true' }
            $nomeTs = 'easy-' + (($env:COMPUTERNAME.ToLower()) -replace '[^a-z0-9-]', '-')
            & $ts up --reset --unattended --auth-key=$k --advertise-tags=tag:easy-cliente --hostname=$nomeTs 2>&1 | ForEach-Object { if ($_ -notmatch 'tskey') { Passo ('  ' + $_) } }
            for ($i = 0; $i -lt 30 -and -not (Porta $IP_TS 3000); $i++) { Start-Sleep 2 }
        }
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
    # 12/12: os clientes pela internet tambem tem a pasta PRODUCAO (ler e escrever), como um cliente normal
    if (Test-Path -LiteralPath $pastaP) {
        Atalho $desk 'PRODUCAO (pasta dos trabalhos)' 'explorer.exe' ('"' + $pastaP + '"') "$env:SystemRoot\System32\imageres.dll,137"
        $res['Pasta PRODUCAO'] = "OK ($pastaP - atalho no Ambiente de Trabalho)"
    } else {
        # cria o atalho na mesma e abre a pasta: se a PRODUCAO pedir utilizador e palavra-passe, o Windows pergunta e lembra-se
        Atalho $desk 'PRODUCAO (pasta dos trabalhos)' 'explorer.exe' ('"' + $pastaP + '"') "$env:SystemRoot\System32\imageres.dll,137"
        Start-Process explorer.exe -ArgumentList ('"' + $pastaP + '"')
        $res['Pasta PRODUCAO'] = "VER: atalho criado para $pastaP - se o Windows pedir, entre com o utilizador da PRODUCAO e marque 'Memorizar'"
    }
} elseif ($caminhoFixo) {
    # Via Rede sem resposta agora: o caminho da PRODUCAO fica configurado e liga sozinho quando o PC estiver na rede da empresa
    $srv = "http://${IP_PRODUCAO}:3000"; $pastaP = "\\$IP_PRODUCAO\PRODUCAO"
    Set-Content -LiteralPath (Join-Path $dados 'easyprint.txt') -Value $srv -Encoding ASCII
    Atalho $desk 'PRODUCAO (pasta dos trabalhos)' 'explorer.exe' ('"' + $pastaP + '"') "$env:SystemRoot\System32\imageres.dll,137"
    $res['Caminho da PRODUCAO'] = "OK (configurado: $IP_PRODUCAO - liga quando o PC estiver na rede da empresa)"
} elseif ($Modo -eq 'Externo' -and -not $externoWeb) { $res['Ligacao a empresa'] = 'OK (sem ligacao: so o EASY)' }
elseif ($Modo -eq 'Externo') { $res['Servidor EasyPrint'] = 'FALTA: a empresa ainda tem de dar acesso (enviar o email do Tailscale)' }
else { $res['Servidor EasyPrint'] = 'FALTA: PRODUCAO nao encontrada'; $res['Pasta PRODUCAO'] = 'FALTA' }

# ---------- 2) GitHub ----------
Titulo '2/5  GitHub (copia do EASY e atualizacoes)'
NovoPath
if ($Modo -ne 'Externo' -and -not (Get-Command git -ErrorAction SilentlyContinue)) {
    Passo 'A instalar o Git (1 a 2 minutos)...'
    winget install --id Git.Git -e --source winget --accept-package-agreements --accept-source-agreements
    NovoPath; if (Test-Path "$env:ProgramFiles\Git\cmd\git.exe") { $env:Path = "$env:ProgramFiles\Git\cmd;" + $env:Path }
}
$gitOk = $false
if ($Modo -eq 'Externo') { Passo 'Cliente externo: sem conta GitHub (o EASY vem do instalador publico).' }
elseif (Get-Command git -ErrorAction SilentlyContinue) {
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
    $res['Tipo de PC'] = if ($Modo -eq 'Externo') { 'CLIENTE EXTERNO (so recebe as atualizacoes)' } else { 'CLIENTE (so recebe as atualizacoes)' }
}
if ($Modo -ne 'Externo') { $res['GitHub'] = if ($gitOk) { 'OK' } else { 'FALTA: sem GitHub (o EASY instala-se pelo instalador publico)' } }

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
    if ($Modo -eq 'Externo') {
        # de hora a hora, escondido (sem janela preta a piscar): tarefa do Windows -> .vbs -> AtualizarDoGitHub.ps1
        $vbs = Join-Path $dados 'atualizar-escondido.vbs'
        $alvo = Join-Path $trab 'AtualizarDoGitHub.ps1'
        Set-Content -LiteralPath $vbs -Encoding Unicode -Value ('CreateObject("WScript.Shell").Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File ""' + $alvo + '""", 0, False')
        & schtasks.exe /Create /F /SC HOURLY /TN 'EASY PRINT - Atualizar do GitHub' /TR ('wscript.exe "' + $vbs + '"') | Out-Null
        $res['Atualizacoes automaticas'] = if ($LASTEXITCODE -eq 0) { 'OK (de hora a hora e ao ligar o Windows)' } else { 'OK so ao ligar o Windows (a tarefa de hora a hora falhou)' }
    } else { $res['Sincronizacao (5 em 5 min)'] = 'FALTA (sem GitHub: atualiza ao ligar o Windows)' }
}
$ultimo = if (Test-Path (Join-Path $dados 'instalacao_passos.log')) { Get-Content (Join-Path $dados 'instalacao_passos.log') -Tail 1 } else { '' }
$res['EASY no CorelDRAW'] = if ($ultimo -match 'fim \(instalado\)') { 'OK' } elseif (Get-Process CorelDRW -ErrorAction SilentlyContinue) { 'instala-se sozinho quando fechar o CorelDRAW' } else { 'VER: ' + $ultimo }

# ---------- 4) EasyPrint, EasyPrint Painel e avisos ----------
Titulo '4/5  EasyPrint, EasyPrint Painel e avisos das fichas'
$origemPs = @($trab, (Join-Path $repo 'instalador-easy'), $PSScriptRoot) | Where-Object { $_ -and (Test-Path (Join-Path $_ 'AbrirEasyPrint.ps1')) } | Select-Object -First 1
if ($Modo -eq 'Externo' -and -not $host_) { Passo 'EasyPrint: so fica instalado quando houver ligacao a empresa (EASY + Web).' }
elseif ($origemPs) {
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
if ($fv) { $nv = [string](Get-Content -LiteralPath $fv -TotalCount 1); if ($nv -match '^(\d{4})(\d\d)(\d\d)(\d\d)(\d\d)$') { $nv = $Matches[1] + '.' + $Matches[2] + '.' + $Matches[3] + '-' + $Matches[4] + $Matches[5] }; $res['Versao do EASY'] = "OK ($($nv.Trim().ToLower()))" }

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
if ($tudo -and $Modo -eq 'Externo') { Write-Host '  TUDO PRONTO. Abra o CorelDRAW: o EASY aparece no menu. As atualizacoes chegam sozinhas.' -ForegroundColor Green }
elseif ($tudo) { Write-Host '  TUDO PRONTO. Este PC aparece no Controlador EASY daqui a 5 a 10 minutos.' -ForegroundColor Green }
elseif ($Modo -eq 'Externo') { Write-Host '  Ficou alguma coisa por fazer (a vermelho). Tire uma fotografia a esta janela e envie-nos.' -ForegroundColor Red }
else { Write-Host '  Ficou alguma coisa por fazer (a vermelho). Tire uma fotografia a esta janela e mostre ao Claude.' -ForegroundColor Red }
