# DESIGN DAS JANELAS DO EASY PRINT (regra do Pedro, 02/12/2026): TODAS as janelas do EASY usam isto, nunca a janela
# normal do Windows. Igual ao frmAviso do Corel:
#   fundo cinzento clarinho (#E4E4E4), barra de cima AMARELA (#FFC700) com o titulo a PRETO a ESQUERDA, o - e o X,
#   caixa BRANCA com contorno cinzento (#C8C8C8) e cantos redondos com o texto, botoes PRETOS redondos com letras AMARELAS.
# Uso (noutro .ps1 da mesma pasta):  $je = @((Join-Path $PSScriptRoot 'JanelaEasy.ps1'), ('C:\EASY\Instalador Servi' + [char]0x00E7 + 'os\JanelaEasy.ps1')) | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
#        . $je      (03/12 00:58: esta linha estava sem # e fazia o JanelaEasy chamar-se a si proprio sem fim -> a janela nao aparecia)
#   $j = NovaJanelaEasy -Titulo 'EASY PRINT' -Largura 380 -Altura 190 -Canto
#   $j.Texto.Text = '...';  $b = BotaoEasy $j 'Atualizar agora' 10 140 150
#   [Windows.Forms.Application]::Run($j.Form)
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[Windows.Forms.Application]::EnableVisualStyles()
# 04/12 (Pedro): na barra de tarefas aparece o icone do EASY PRINT e nao o do PowerShell.
#   - grupo proprio na barra de tarefas (senao o Windows junta a janela ao PowerShell e mostra o icone dele)
#   - icone easy_icone.ico em todas as janelas do EASY
try { Add-Type -Namespace EasyPrint -Name AppId -MemberDefinition '[DllImport("shell32.dll")] public static extern int SetCurrentProcessExplicitAppUserModelID([MarshalAs(UnmanagedType.LPWStr)] string id);' -ErrorAction Stop } catch { }
try { [void][EasyPrint.AppId]::SetCurrentProcessExplicitAppUserModelID('EasyPrint.Janelas') } catch { }
$EASY_ICONE = $null
foreach ($ic in @((Join-Path $PSScriptRoot 'easy_icone.ico'), 'C:\EASY\Dados\easy_icone.ico', ('C:\EASY\Instalador Servi' + [char]0x00E7 + 'os\easy_icone.ico'))) {
    if (-not $EASY_ICONE -and $ic -and (Test-Path -LiteralPath $ic)) { try { $EASY_ICONE = New-Object Drawing.Icon($ic) } catch { } }
}
$EASY_AMARELO = [Drawing.Color]::FromArgb(255, 199, 0)
$EASY_FUNDO = [Drawing.Color]::FromArgb(228, 228, 228)
$EASY_BORDA = [Drawing.Color]::FromArgb(200, 200, 200)
$EASY_TEXTO = [Drawing.Color]::FromArgb(26, 26, 26)

function CantosRedondos($ctl, [int]$r) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath
    $w = $ctl.Width; $h = $ctl.Height; $d = 2 * $r
    $p.AddArc(0, 0, $d, $d, 180, 90); $p.AddArc($w - $d - 1, 0, $d, $d, 270, 90)
    $p.AddArc($w - $d - 1, $h - $d - 1, $d, $d, 0, 90); $p.AddArc(0, $h - $d - 1, $d, $d, 90, 90); $p.CloseFigure()
    $ctl.Region = New-Object Drawing.Region($p)
}

function NovaJanelaEasy([string]$Titulo = 'EASY PRINT', [int]$Largura = 380, [int]$Altura = 190, [switch]$Canto, [switch]$SemFechar) {
    $f = New-Object Windows.Forms.Form
    $f.FormBorderStyle = 'None'; $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.Text = $Titulo
    if ($EASY_ICONE) { $f.Icon = $EASY_ICONE }
    $f.Size = New-Object Drawing.Size($Largura, $Altura); $f.BackColor = $EASY_FUNDO
    $f.Font = New-Object Drawing.Font('Segoe UI', 9.5)
    $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $f.StartPosition = 'Manual'
    if ($Canto) { $f.Location = New-Object Drawing.Point(($wa.Right - $Largura - 20), ($wa.Bottom - $Altura - 20)) }
    else { $f.Location = New-Object Drawing.Point(($wa.Left + ($wa.Width - $Largura) / 2), ($wa.Top + ($wa.Height - $Altura) / 2)) }
    # barra amarela (arrastar a janela por ela)
    $barra = New-Object Windows.Forms.Panel; $barra.Dock = 'Top'; $barra.Height = 32; $barra.BackColor = $EASY_AMARELO
    $tit = New-Object Windows.Forms.Label; $tit.Text = $Titulo; $tit.ForeColor = $EASY_TEXTO
    $tit.Font = New-Object Drawing.Font('Segoe UI', 10.5, [Drawing.FontStyle]::Bold); $tit.Dock = 'Fill'; $tit.TextAlign = 'MiddleLeft'
    $tit.Padding = New-Object Windows.Forms.Padding(10, 0, 0, 0)
    $barra.Controls.Add($tit)
    if (-not $SemFechar) {
        $x = New-Object Windows.Forms.Label; $x.Text = [char]0x2715; $x.Width = 32; $x.Dock = 'Right'; $x.TextAlign = 'MiddleCenter'
        $x.Font = New-Object Drawing.Font('Segoe UI', 11, [Drawing.FontStyle]::Bold); $x.ForeColor = $EASY_TEXTO; $x.Cursor = 'Hand'
        $x.Add_Click({ $this.FindForm().Close() }); $barra.Controls.Add($x); $x.BringToFront()
    }
    # minimizar (-) sempre, a esquerda do X
    $mn = New-Object Windows.Forms.Label; $mn.Text = [char]0x2013; $mn.Width = 32; $mn.Dock = 'Right'; $mn.TextAlign = 'MiddleCenter'
    $mn.Font = New-Object Drawing.Font('Segoe UI', 11, [Drawing.FontStyle]::Bold); $mn.ForeColor = $EASY_TEXTO; $mn.Cursor = 'Hand'
    $mn.Add_Click({ $this.FindForm().WindowState = 'Minimized' }); $barra.Controls.Add($mn); $mn.BringToFront()
    $arrastar = { param($s, $e) if ($e.Button -eq 'Left') { $script:__ea = $e.Location } }
    $mover = { param($s, $e) if ($e.Button -eq 'Left' -and $script:__ea) { $fm = $s.FindForm(); $fm.Left += $e.X - $script:__ea.X; $fm.Top += $e.Y - $script:__ea.Y } }
    foreach ($c in @($barra, $tit)) { $c.Add_MouseDown($arrastar); $c.Add_MouseMove($mover) }
    # caixa branca com contorno cinzento e cantos redondos
    $borda = New-Object Windows.Forms.Panel; $borda.BackColor = $EASY_BORDA
    $borda.Location = New-Object Drawing.Point(12, 44); $borda.Size = New-Object Drawing.Size(($Largura - 24), ($Altura - 44 - 54))
    $caixa = New-Object Windows.Forms.Panel; $caixa.BackColor = [Drawing.Color]::White
    $caixa.Location = New-Object Drawing.Point(1, 1); $caixa.Size = New-Object Drawing.Size(($borda.Width - 2), ($borda.Height - 2))
    $borda.Controls.Add($caixa)
    $txt = New-Object Windows.Forms.Label; $txt.Dock = 'Fill'; $txt.TextAlign = 'MiddleCenter'; $txt.ForeColor = $EASY_TEXTO
    $txt.Padding = New-Object Windows.Forms.Padding(8, 4, 8, 4); $caixa.Controls.Add($txt)
    $f.Controls.Add($borda); $f.Controls.Add($barra)
    $f.Tag = @{ Borda = $borda; Caixa = $caixa }
    $f.Add_Shown({ CantosRedondos $this.Tag.Borda 12; CantosRedondos $this.Tag.Caixa 11; CantosRedondos $this 10 })
    return [pscustomobject]@{ Form = $f; Texto = $txt; Caixa = $caixa; Borda = $borda; Barra = $barra }
}

# botao preto redondo com letras amarelas (y = 0 -> na faixa de baixo da janela)
function BotaoEasy($j, [string]$Texto, [int]$X, [int]$Largura = 140, [int]$Y = 0) {
    $b = New-Object Windows.Forms.Button
    $b.Text = $Texto; $b.FlatStyle = 'Flat'; $b.FlatAppearance.BorderSize = 0
    $b.BackColor = [Drawing.Color]::FromArgb(17, 17, 17); $b.ForeColor = $EASY_AMARELO; $b.Cursor = 'Hand'
    $b.FlatAppearance.MouseOverBackColor = [Drawing.Color]::FromArgb(51, 51, 51)
    $b.Font = New-Object Drawing.Font('Segoe UI', 9.5, [Drawing.FontStyle]::Bold)
    if ($Y -eq 0) { $Y = $j.Form.Height - 44 }
    $b.Size = New-Object Drawing.Size($Largura, 32); $b.Location = New-Object Drawing.Point($X, $Y)
    $j.Form.Controls.Add($b); $b.BringToFront()
    $b.Add_HandleCreated({ CantosRedondos $this 15 })
    return $b
}
