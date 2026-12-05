# EASY PRINT - janela "Aguarde" (04/12/2026, pedido do Pedro).
# Ao andar para tras / para a frente nas janelas do servico e ao abrir a ficha, ha momentos em que o CorelDRAW parece
# parado. Este programa (a parte, nao prende o Corel) fica a vigiar o Corel enquanto o servico esta aberto:
#   - quando o Corel fica ocupado mais de meio segundo, mostra uma janela do EASY (fundo cinzento, barra amarela,
#     caixa branca, cantos redondos) com uma AMPULHETA a rodar e uma BARRA a andar: "o CorelDRAW nao esta parado";
#   - quando o Corel volta a responder, esconde-a sozinha (nunca tira o foco ao Corel);
#   - fecha-se quando o ficheiro -Sinal (aguarde_ativo.txt, criado pelo EASY no inicio do servico e apagado no fim)
#     desaparece, quando o Corel fecha, ou ao fim de 30 min sem trabalho.
# Lancado pelo SangriaMiras.bas (AguardeLigar / AguardeDesligar).
param([long]$Janela = 0, [string]$Sinal = 'C:\EASY\Dados\aguarde_ativo.txt')
$ErrorActionPreference = 'SilentlyContinue'
# 05/12 18:00: mutex com nome novo (versao 2) e as ampulhetas ANTIGAS que ficaram a correr sao fechadas (ficam a correr
# enquanto o Corel esta aberto e nao conheciam o aguarde_forcar.txt)
$mx = New-Object System.Threading.Mutex($false, 'EasyPrintAguarde2')
if (-not $mx.WaitOne(0)) { exit }
Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.ProcessId -ne $PID -and $_.CommandLine -like '*AguardeEasy.ps1*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }
$Forcar = Join-Path (Split-Path -Parent $Sinal) 'aguarde_forcar.txt'

Add-Type -AssemblyName System.Windows.Forms, System.Drawing
$cs = @'
using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

// Vigia o Corel numa linha propria: pergunta-lhe "estas ai?" (WM_NULL) com 250 ms de limite.
public static class EasyVigia {
    [DllImport("user32.dll")] static extern IntPtr SendMessageTimeout(IntPtr h, uint msg, IntPtr w, IntPtr l, uint flags, uint timeout, out IntPtr res);
    [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    public static volatile bool Ocupado = false;
    static long desde = DateTime.UtcNow.Ticks;
    static IntPtr alvo;
    public static double SegundosNoEstado() { return (DateTime.UtcNow.Ticks - Interlocked.Read(ref desde)) / 10000000.0; }
    public static void Iniciar(IntPtr h) {
        alvo = h;
        Thread t = new Thread(Ciclo); t.IsBackground = true; t.Start();
    }
    static void Ciclo() {
        while (true) {
            IntPtr r;
            bool oc = SendMessageTimeout(alvo, 0, IntPtr.Zero, IntPtr.Zero, 2, 150, out r) == IntPtr.Zero && IsWindow(alvo);
            if (oc != Ocupado) { Ocupado = oc; Interlocked.Exchange(ref desde, DateTime.UtcNow.Ticks); }
            Thread.Sleep(oc ? 40 : 60);
        }
    }
}

// 04/12 22:55 (Pedro): a janela aparecia grande nuns sitios e pequenina noutros. O Windows esticava-a nos ecras com
// letra a 125/150% (programa sem conhecer o DPI). Agora o programa diz ao Windows que trata ele do tamanho:
// fica SEMPRE com 280 x 124 pixeis, igual a quando se edita a ficha.
public static class EasyDpi {
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
}

// Janela que aparece sem roubar o foco (o Enter e o teclado continuam no Corel) e fica por cima de tudo.
public class JanelaAguarde : Form {
    public JanelaAguarde() {
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);
    }
    protected override bool ShowWithoutActivation { get { return true; } }
    protected override CreateParams CreateParams {
        get { CreateParams p = base.CreateParams; p.ExStyle |= 0x08000000 | 0x00000008 | 0x00000080; return p; }   // NOACTIVATE | TOPMOST | TOOLWINDOW
    }
}
'@
Add-Type -TypeDefinition $cs -ReferencedAssemblies System.Windows.Forms, System.Drawing
[void][EasyDpi]::SetProcessDPIAware()     # tamanho fixo em pixeis (nunca esticada pelo Windows)

# --- qual e a janela do Corel a vigiar ---
$hw = [IntPtr]$Janela
if (-not [EasyVigia]::IsWindow($hw)) {
    $pai = (Get-CimInstance Win32_Process -Filter "ProcessId=$PID").ParentProcessId
    $pr = Get-Process -Id $pai
    if (-not $pr -or $pr.MainWindowHandle -eq 0) { $pr = Get-Process CorelDRW | Where-Object { $_.MainWindowHandle -ne 0 } | Select-Object -First 1 }
    if ($pr) { $hw = $pr.MainWindowHandle }
}
if (-not [EasyVigia]::IsWindow($hw)) { exit }
[EasyVigia]::Iniciar($hw)

# --- cores do EASY (iguais ao JanelaEasy.ps1 / frmAviso) ---
$AMARELO = [Drawing.Color]::FromArgb(255, 199, 0)
$FUNDO = [Drawing.Color]::FromArgb(228, 228, 228)
$BORDA = [Drawing.Color]::FromArgb(200, 200, 200)
$TEXTO = [Drawing.Color]::FromArgb(26, 26, 26)
$CINZA = [Drawing.Color]::FromArgb(110, 110, 110)

function CaminhoRedondo([float]$x, [float]$y, [float]$w, [float]$h, [float]$r) {
    $p = New-Object Drawing.Drawing2D.GraphicsPath
    $d = 2 * $r
    $p.AddArc($x, $y, $d, $d, 180, 90); $p.AddArc($x + $w - $d, $y, $d, $d, 270, 90)
    $p.AddArc($x + $w - $d, $y + $h - $d, $d, $d, 0, 90); $p.AddArc($x, $y + $h - $d, $d, $d, 90, 90); $p.CloseFigure()
    return $p
}

$L = 280; $A = 124     # 04/12 22:16 (Pedro): 2/3 do tamanho anterior (420 x 176)
$f = New-Object JanelaAguarde
$f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.Text = 'EASY PRINT - Aguarde'
$f.StartPosition = 'Manual'; $f.Size = New-Object Drawing.Size($L, $A); $f.BackColor = $FUNDO
$f.Region = New-Object Drawing.Region((CaminhoRedondo 0 0 $L $A 9))
# 05/12 18:00 (Pedro): a ampulheta aparece SEMPRE no meio do ecra (o ecra onde esta o CorelDRAW)
function PosicaoNoMeio {
    $area = [Windows.Forms.Screen]::FromHandle($hw).WorkingArea
    return New-Object Drawing.Point(($area.Left + [int](($area.Width - $L) / 2)), ($area.Top + [int](($area.Height - $A) / 2)))
}
$f.Location = PosicaoNoMeio

# letras em PIXEIS (o mesmo tamanho em qualquer ecra; = 8 / 8,5 / 7 pontos num ecra a 100%)
$fTit = New-Object Drawing.Font('Segoe UI', 10.7, [Drawing.FontStyle]::Bold, [Drawing.GraphicsUnit]::Pixel)
$fGrande = New-Object Drawing.Font('Segoe UI', 11.3, [Drawing.FontStyle]::Bold, [Drawing.GraphicsUnit]::Pixel)
$fNormal = New-Object Drawing.Font('Segoe UI', 9.3, [Drawing.FontStyle]::Regular, [Drawing.GraphicsUnit]::Pixel)
$t0 = [Diagnostics.Stopwatch]::StartNew()

$f.Add_Paint({
    param($s, $e)
    $g = $e.Graphics
    $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'ClearTypeGridFit'
    $seg = $t0.Elapsed.TotalSeconds
    # barra amarela com o titulo a preto
    $bAm = New-Object Drawing.SolidBrush($AMARELO); $bTx = New-Object Drawing.SolidBrush($TEXTO)
    $g.FillRectangle($bAm, 0, 0, $L, 22)
    $g.DrawString('EASY PRINT', $fTit, $bTx, 7, 4)
    # caixa branca mais pequena, com mais margem a volta, cantos redondos e SOMBRA no cinzento (04/12 22:16)
    $cx = 20; $cy = 36; $cw = $L - 40; $ch = $A - 36 - 20
    for ($k = 6; $k -ge 1; $k--) {
        $bS = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb((6 + 4 * (7 - $k)), 0, 0, 0))
        $ps = CaminhoRedondo ($cx - $k + 3) ($cy - $k + 4) ($cw + 2 * $k - 2) ($ch + 2 * $k - 2) (8 + $k)
        $g.FillPath($bS, $ps)
    }
    $pc = CaminhoRedondo $cx $cy $cw $ch 8
    $g.FillPath([Drawing.Brushes]::White, $pc)
    $pnB = New-Object Drawing.Pen($BORDA, 1); $g.DrawPath($pnB, $pc)

    # AMPULHETA: a areia cai durante 1,6 s e depois a ampulheta da meia volta (0,4 s)
    $ciclo = 2.0; $fase = ($seg % $ciclo) / $ciclo
    $queda = 0.8
    if ($fase -lt $queda) { $areia = $fase / $queda; $ang = 0 } else { $areia = 1; $ang = 180 * (($fase - $queda) / (1 - $queda)) }
    $hx = $cx + 24; $hy = $cy + $ch / 2
    $est = $g.Save()
    $g.TranslateTransform($hx, $hy); $g.RotateTransform($ang)
    $w2 = 9; $h2 = 14
    $pnP = New-Object Drawing.Pen($TEXTO, 2); $pnP.StartCap = 'Round'; $pnP.EndCap = 'Round'
    $pnV = New-Object Drawing.Pen($TEXTO, 1.4)
    # areia de cima (diminui) e de baixo (aumenta)
    $cima = 1 - $areia
    if ($cima -gt 0.02) {
        $yt = -$h2 + 2 + (($h2 - 4) * (1 - $cima)); $wt = ($w2 - 2) * (($yt) / (-$h2))
        $pts = @((New-Object Drawing.PointF((-$wt), $yt)), (New-Object Drawing.PointF($wt, $yt)), (New-Object Drawing.PointF(0, -2)))
        $g.FillPolygon($bAm, [Drawing.PointF[]]$pts)
    }
    if ($areia -gt 0.02) {
        $yb = $h2 - 2 - (($h2 - 4) * $areia); $wb = ($w2 - 2) * ($yb / $h2)
        $pts = @((New-Object Drawing.PointF((-$w2 + 2), ($h2 - 2))), (New-Object Drawing.PointF(($w2 - 2), ($h2 - 2))), (New-Object Drawing.PointF($wb, $yb)), (New-Object Drawing.PointF((-$wb), $yb)))
        $g.FillPolygon($bAm, [Drawing.PointF[]]$pts)
    }
    if ($fase -lt $queda -and $cima -gt 0.02) { $g.DrawLine((New-Object Drawing.Pen($AMARELO, 1.4)), 0, -1, 0, ($h2 - 3)) }   # fio de areia a cair
    # vidro (dois triangulos) e as tampas
    $g.DrawLines($pnV, [Drawing.PointF[]]@((New-Object Drawing.PointF((-$w2 + 2), (-$h2 + 1))), (New-Object Drawing.PointF(-2, -1)), (New-Object Drawing.PointF(-2, 1)), (New-Object Drawing.PointF((-$w2 + 2), ($h2 - 1)))))
    $g.DrawLines($pnV, [Drawing.PointF[]]@((New-Object Drawing.PointF(($w2 - 2), (-$h2 + 1))), (New-Object Drawing.PointF(2, -1)), (New-Object Drawing.PointF(2, 1)), (New-Object Drawing.PointF(($w2 - 2), ($h2 - 1)))))
    $g.DrawLine($pnP, (-$w2), (-$h2), $w2, (-$h2)); $g.DrawLine($pnP, (-$w2), $h2, $w2, $h2)
    $g.Restore($est)

    # textos
    $tx = $cx + 46
    $g.DrawString('Aguarde um momento' + [char]0x2026, $fGrande, $bTx, $tx, ($cy + 6))
    $bCz = New-Object Drawing.SolidBrush($CINZA)
    $g.DrawString(('O CorelDRAW est' + [char]0x00E1 + ' a trabalhar,' + "`n" + 'n' + [char]0x00E3 + 'o est' + [char]0x00E1 + ' parado.'), $fNormal, $bCz, ($tx + 1), ($cy + 22))

    # BARRA A ANDAR (scroll): bloco amarelo que corre da esquerda para a direita
    $bx = $tx + 2; $by = $cy + $ch - 12; $bw = $cx + $cw - 12 - $bx; $bh = 5
    $pt = CaminhoRedondo $bx $by $bw $bh 2.5
    $bFd = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(232, 232, 232)); $g.FillPath($bFd, $pt)
    $g.SetClip($pt)
    $blk = $bw * 0.32; $pos = (($seg % 1.4) / 1.4) * ($bw + $blk) - $blk
    $pb = CaminhoRedondo ($bx + $pos) $by $blk $bh 2.5
    $g.FillPath($bAm, $pb)
    $g.ResetClip()
})

# --- relogio: anima, mostra / esconde e decide quando sair ---
$mostrada = $false
$ultimoTrabalho = [Diagnostics.Stopwatch]::StartNew()
$ultimaVerif = [Diagnostics.Stopwatch]::StartNew()
$semSinal = [Diagnostics.Stopwatch]::StartNew()
$ativo = $true
$forcar = $false
$tm = New-Object Windows.Forms.Timer; $tm.Interval = 40
$tm.Add_Tick({
    $oc = [EasyVigia]::Ocupado; $s = [EasyVigia]::SegundosNoEstado()
    if ($oc) { $ultimoTrabalho.Restart() }
    # forcada (aguarde_forcar.txt, ex.: PEDIDOS ate a tabela aparecer): aparece logo, mesmo que o Corel responda
    if (-not $script:mostrada -and ($script:forcar -or ($script:ativo -and $oc -and $s -ge 0.3))) {
        $f.Location = PosicaoNoMeio
        $f.Show(); $script:mostrada = $true
    } elseif ($script:mostrada -and -not $script:forcar -and ((-not $oc -and $s -ge 0.2) -or -not $script:ativo)) {
        $f.Hide(); $script:mostrada = $false
    }
    if ($script:mostrada) { $f.Invalidate() }
    if ($ultimaVerif.Elapsed.TotalSeconds -ge 0.2) {
        $ultimaVerif.Restart()
        # 05/12 04:35: fica a correr (pronta) enquanto o Corel estiver aberto; o ficheiro -Sinal so diz se pode aparecer
        $script:ativo = Test-Path -LiteralPath $Sinal
        $fi = Get-Item -LiteralPath $Forcar -ErrorAction SilentlyContinue
        $script:forcar = ($null -ne $fi) -and ($fi.LastWriteTime -gt (Get-Date).AddSeconds(-90))
        if ($script:ativo) { $semSinal.Restart() }
        $sair = (-not [EasyVigia]::IsWindow($hw)) -or ($semSinal.Elapsed.TotalMinutes -ge 120)
        if ($sair) { $tm.Stop(); $f.Close(); [Windows.Forms.Application]::ExitThread() }
    }
})
$tm.Start()
[Windows.Forms.Application]::Run()
