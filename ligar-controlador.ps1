# LIGAR ESTE PC AO CONTROLADOR DE ATUALIZACOES (para PCs SEM GitHub, ex. o PC PRINT da empresa)
# Corre-se UMA vez nesse PC, a partir da pasta partilhada \\PRODUCAO\Instalador Servicos
# (duplo clique em "LIGAR ESTE PC AO CONTROLADOR.bat"). Cria a tarefa do Windows "EASY PRINT - Controlador":
# de 5 em 5 minutos (e ao entrar no Windows), sem janelas, corre o controlador.ps1 DESTA pasta, que escreve o
# estado do PC em <esta pasta>\estado\<PC>.txt. A PRODUCAO leva esse ficheiro para o GitHub e o PC aparece no
# Controlador. Nao precisa de administrador. Para desligar: Programador de Tarefas > apagar a tarefa.
$p = $PSScriptRoot
if (Test-Path 'C:\EASY\GitHub\ferramentas\controlador.ps1') {
    Write-Host 'Este PC ja tem o GitHub: o controlador ja corre sozinho aqui. Nao e preciso fazer nada.'
    return
}
$d = Join-Path $env:LOCALAPPDATA 'EASY PRINT'
New-Item -ItemType Directory -Force $d | Out-Null
New-Item -ItemType Directory -Force (Join-Path $p 'estado') -ErrorAction SilentlyContinue | Out-Null
$vbs = Join-Path $d 'controlador-escondido.vbs'
$cmd = 'powershell.exe -NoProfile -ExecutionPolicy Bypass -File "' + (Join-Path $p 'controlador.ps1') + '" -PastaEstado "' +
       (Join-Path $p 'estado') + '" -PastaCodigo "' + $p + '"'
$vb = 'CreateObject("WScript.Shell").Run "' + $cmd.Replace('"', '""') + '", 0, True'
[IO.File]::WriteAllText($vbs, $vb, [Text.Encoding]::Unicode)

$nome = 'EASY PRINT - Controlador'
$acao = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument ('"' + $vbs + '"')
$t1 = New-ScheduledTaskTrigger -AtLogOn -User "$env:USERDOMAIN\$env:USERNAME"
$t1.Delay = 'PT1M'
$t2 = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 5)
$def = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable `
       -MultipleInstances IgnoreNew -ExecutionTimeLimit (New-TimeSpan -Minutes 5)
$quem = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName $nome -Action $acao -Trigger $t1, $t2 -Settings $def -Principal $quem `
    -Description 'Envia o estado do EASY PRINT deste PC para o Controlador (controlador.ps1 da pasta partilhada).' -Force | Out-Null

# primeira volta ja agora
& (Join-Path $p 'controlador.ps1') -PastaEstado (Join-Path $p 'estado') -PastaCodigo $p
$f = Join-Path $p ('estado\' + $env:COMPUTERNAME.ToUpper() + '.txt')
if (Test-Path -LiteralPath $f) {
    Write-Host ''
    Write-Host ('PRONTO. Este PC (' + $env:COMPUTERNAME + ') ficou ligado ao Controlador.') -ForegroundColor Green
    Write-Host 'Aparece na pagina do Controlador dentro de 5 a 10 minutos.'
} else {
    Write-Host ''
    Write-Host 'A tarefa foi criada, mas NAO consegui escrever na pasta estado da partilha.' -ForegroundColor Red
    Write-Host ('Pasta: ' + (Join-Path $p 'estado') + '  - este PC precisa de autorizacao para escrever nela.')
}
