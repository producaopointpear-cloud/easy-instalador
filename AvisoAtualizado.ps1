# AvisoAtualizado.ps1 - aviso "EASY Print atualizado" (logo + Atualizado + data + hora, caixa branca com sombra).
# Corre num processo a parte (lancado pelo InstaladorMUTOH sem esperar): nunca prende o Corel.
# Espera que a janela do Corel esteja visivel, mostra o aviso no meio dela uns segundos e fecha (ou ao clicar).
param(
  [string]$Texto = "Atualizado",
  [string]$Data = "",
  [string]$Hora = "",
  [string]$Logo = "",
  [int]$Segundos = 3,
  [switch]$SemCorel     # 03/12: nao espera pelo Corel (instalacao feita com o Corel fechado): aparece logo no meio do ecra
)
$ErrorActionPreference = 'SilentlyContinue'
if (-not $Logo) { $Logo = Join-Path $PSScriptRoot 'aviso_easy_print.png' }
Add-Type -AssemblyName System.Windows.Forms, System.Drawing

$code = @'
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Runtime.InteropServices;

namespace EasyAviso
{
    public static class Pinta
    {
        static GraphicsPath Redondo(RectangleF r, float raio)
        {
            GraphicsPath p = new GraphicsPath(); float d = raio * 2;
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure(); return p;
        }
        // caixa branca com cantos redondos e sombra suave; logo em cima e, em coluna, Atualizado / data / hora
        public static Bitmap Render(string logo, string texto, string data, string hora, float esc)
        {
            float M = 22 * esc;                    // margem para a sombra
            float BW = 250 * esc;
            Image lg = null;
            try { lg = Image.FromFile(logo); } catch { lg = null; }
            float lw = BW - 40 * esc, lh = lg != null ? lw * lg.Height / lg.Width : 0;
            float BH = 18 * esc + lh + 8 * esc + 36 * esc + (data.Length > 0 ? 28 * esc : 0) + (hora.Length > 0 ? 28 * esc : 0) + 18 * esc;
            int W = (int)Math.Ceiling(BW + 2 * M), H = (int)Math.Ceiling(BH + 2 * M);
            Bitmap bmp = new Bitmap(W, H, PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                g.Clear(Color.Transparent);
                RectangleF box = new RectangleF(M, M - 4 * esc, BW, BH);
                // sombra: varias camadas com pouca opacidade (desfocado), um pouco para baixo
                for (int i = 18; i >= 1; i--)
                {
                    float k = i * esc;
                    RectangleF s = new RectangleF(box.X - k * 0.6f, box.Y - k * 0.6f + 6 * esc, box.Width + k * 1.2f, box.Height + k * 1.2f);
                    using (GraphicsPath sp = Redondo(s, 18 * esc + k * 0.6f))
                    using (SolidBrush sb = new SolidBrush(Color.FromArgb(7, 0, 0, 0)))
                        g.FillPath(sb, sp);
                }
                using (GraphicsPath bp = Redondo(box, 18 * esc))
                {
                    g.FillPath(Brushes.White, bp);
                    using (Pen pe = new Pen(Color.FromArgb(225, 225, 225), 1f)) g.DrawPath(pe, bp);
                }
                float y = box.Y + 18 * esc;
                if (lg != null) { g.DrawImage(lg, box.X + (BW - lw) / 2, y, lw, lh); y += lh + 8 * esc; lg.Dispose(); }
                StringFormat c = new StringFormat(); c.Alignment = StringAlignment.Center;
                using (Font f1 = new Font("Segoe UI", 27 * esc, FontStyle.Bold, GraphicsUnit.Pixel))
                using (Font f2 = new Font("Segoe UI", 21 * esc, FontStyle.Regular, GraphicsUnit.Pixel))
                using (SolidBrush b1 = new SolidBrush(Color.FromArgb(32, 32, 32)))
                using (SolidBrush b2 = new SolidBrush(Color.FromArgb(90, 90, 90)))
                {
                    float x = box.X, w = BW;
                    g.DrawString(texto, f1, b1, new RectangleF(x, y, w, 38 * esc), c); y += 36 * esc;
                    if (data.Length > 0) { g.DrawString(data, f2, b2, new RectangleF(x, y, w, 30 * esc), c); y += 28 * esc; }
                    if (hora.Length > 0) { g.DrawString(hora, f2, b2, new RectangleF(x, y, w, 30 * esc), c); }
                }
            }
            return bmp;
        }
    }

    public class Janela : System.Windows.Forms.Form
    {
        [StructLayout(LayoutKind.Sequential)] struct PT { public int x, y; public PT(int a, int b) { x = a; y = b; } }
        [StructLayout(LayoutKind.Sequential)] struct SZ { public int cx, cy; public SZ(int a, int b) { cx = a; cy = b; } }
        [StructLayout(LayoutKind.Sequential, Pack = 1)] struct BLEND { public byte Op, Flags, Alpha, Format; }
        [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
        [DllImport("user32.dll")] static extern bool UpdateLayeredWindow(IntPtr h, IntPtr dst, ref PT p, ref SZ s, IntPtr src, ref PT sp, int key, ref BLEND b, int f);
        [DllImport("user32.dll")] static extern IntPtr GetDC(IntPtr h);
        [DllImport("user32.dll")] static extern int ReleaseDC(IntPtr h, IntPtr dc);
        [DllImport("gdi32.dll")] static extern IntPtr CreateCompatibleDC(IntPtr dc);
        [DllImport("gdi32.dll")] static extern bool DeleteDC(IntPtr dc);
        [DllImport("gdi32.dll")] static extern IntPtr SelectObject(IntPtr dc, IntPtr o);
        [DllImport("gdi32.dll")] static extern bool DeleteObject(IntPtr o);
        [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll")] public static extern bool IsIconic(IntPtr h);

        Bitmap mBmp; int mX, mY;
        public Janela(Bitmap b, int x, int y)
        {
            mBmp = b; mX = x; mY = y;
            FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
            ShowInTaskbar = false; TopMost = true;
            StartPosition = System.Windows.Forms.FormStartPosition.Manual;
            Location = new Point(x, y); Size = b.Size;
            Click += delegate { Close(); };
        }
        protected override System.Windows.Forms.CreateParams CreateParams
        {
            get
            {
                System.Windows.Forms.CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x80000 | 0x80 | 0x8 | 0x8000000;   // LAYERED | TOOLWINDOW | TOPMOST | NOACTIVATE
                return cp;
            }
        }
        protected override bool ShowWithoutActivation { get { return true; } }
        public void Pintar(byte alpha)
        {
            IntPtr scr = GetDC(IntPtr.Zero), mem = CreateCompatibleDC(scr), hb = mBmp.GetHbitmap(Color.FromArgb(0)), old = SelectObject(mem, hb);
            PT p = new PT(mX, mY), sp = new PT(0, 0); SZ s = new SZ(mBmp.Width, mBmp.Height);
            BLEND bl = new BLEND(); bl.Op = 0; bl.Flags = 0; bl.Alpha = alpha; bl.Format = 1;
            UpdateLayeredWindow(Handle, scr, ref p, ref s, mem, ref sp, 0, ref bl, 2);
            SelectObject(mem, old); DeleteObject(hb); DeleteDC(mem); ReleaseDC(IntPtr.Zero, scr);
        }
    }
}

'@
Add-Type -TypeDefinition $code -ReferencedAssemblies System.Windows.Forms, System.Drawing -Language CSharp

# espera (ate ~90 s) que o Corel esteja aberto e visivel
$hc = [IntPtr]::Zero
for ($i = 0; $i -lt $(if ($SemCorel) { 0 } else { 90 }); $i++) {
  $p = Get-Process CorelDRW -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne [IntPtr]::Zero } | Select-Object -First 1
  if ($p) {
    $hc = $p.MainWindowHandle
    if ([EasyAviso.Janela]::IsWindowVisible($hc) -and -not [EasyAviso.Janela]::IsIconic($hc)) { break }
  }
  Start-Sleep -Seconds 1
}
Start-Sleep -Milliseconds 1500

# escala pelo DPI do ecra (100 % = 1)
$g = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero); $esc = $g.DpiX / 96.0; $g.Dispose()
if ($esc -lt 1) { $esc = 1 }
$esc = $esc * 0.5     # aviso discreto: metade do tamanho
$bmp = [EasyAviso.Pinta]::Render($Logo, $Texto, $Data, $Hora, [single]$esc)

# no meio da janela do Corel (senao no meio do monitor principal)
$area = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
$cx = $area.Left + $area.Width / 2; $cy = $area.Top + $area.Height / 2
if ($hc -ne [IntPtr]::Zero) {
  $r = New-Object EasyAviso.Janela+RECT
  if ([EasyAviso.Janela]::GetWindowRect($hc, [ref]$r) -and ($r.R - $r.L) -gt 300 -and ($r.B - $r.T) -gt 200 -and $r.L -gt -10000) {
    $cx = ($r.L + $r.R) / 2; $cy = ($r.T + $r.B) / 2
  }
}
$x = [int]($cx - $bmp.Width / 2); $y = [int]($cy - $bmp.Height / 2)

$f = New-Object EasyAviso.Janela($bmp, $x, $y)
$f.Show()
for ($a = 0; $a -le 255; $a += 25) { $f.Pintar([byte]$a); [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 15 }
$f.Pintar(255)
$fim = (Get-Date).AddSeconds($Segundos)
while ($f.Visible -and (Get-Date) -lt $fim) { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 50 }
if ($f.Visible) {
  for ($a = 255; $a -ge 0; $a -= 25) { $f.Pintar([byte]$a); [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 15 }
  $f.Close()
}
