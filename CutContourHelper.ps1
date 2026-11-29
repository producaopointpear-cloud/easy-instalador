# CutContourHelper.ps1  -  motor de calculo do contorno (chamado pela macro do CorelDRAW)
# Le um PNG com transparencia, calcula o contorno a uma distancia (offset) por campo de distancia
# euclidiana, extrai a linha com sub-pixel (marching squares) e ajusta curvas Bezier com poucos nos.
# Nao usa PowerTRACE.
# -Cantos vivos (por defeito): os cantos do desenho ficam direitos (em bico) no contorno; -Cantos redondos: comportamento antigo.
param(
  [Parameter(Mandatory=$true)][string]$In,
  [Parameter(Mandatory=$true)][string]$Out,
  [Parameter(Mandatory=$true)][string]$WidthMm,
  [Parameter(Mandatory=$true)][string]$HeightMm,
  [Parameter(Mandatory=$true)][string]$Dists,
  [string]$Round = "2",
  [string]$Tol = "1.5",
  [string]$Thr = "128",
  [string]$Mode = "contour",
  [string]$BleedMm = "0",
  [string]$OutPng = "",
  [string]$Cantos = "vivos"
)
$ErrorActionPreference = 'Stop'

$code = @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace CutContourTool
{
    public struct V
    {
        public double X, Y;
        public V(double x, double y) { X = x; Y = y; }
        public static V operator +(V a, V b) { return new V(a.X + b.X, a.Y + b.Y); }
        public static V operator -(V a, V b) { return new V(a.X - b.X, a.Y - b.Y); }
        public static V operator *(V a, double s) { return new V(a.X * s, a.Y * s); }
        public static double Dot(V a, V b) { return a.X * b.X + a.Y * b.Y; }
        public double Len() { return Math.Sqrt(X * X + Y * Y); }
        public V Norm() { double l = Len(); return l > 1e-12 ? new V(X / l, Y / l) : new V(0, 0); }
    }

    public static class Engine
    {
        const double INF = 1e20;
        static CultureInfo IC = CultureInfo.InvariantCulture;

        static double P(string s) { return double.Parse(s.Replace(',', '.'), NumberStyles.Float, IC); }
        static string F(double d) { return d.ToString("0.####", IC); }

        // ---- BLEED da imagem: prolonga a cor das bordas para fora (distancia B mm), sobre fundo transparente ----
        public static void Bleed(string inPng, string outPng, string outTxt, string wMm, string hMm, string bleedMm, string thr)
        {
            StringBuilder sb = new StringBuilder();
            try
            {
                double widthMm = P(wMm), heightMm = P(hMm), B = P(bleedMm);
                int threshold = (int)P(thr);
                int W0, H0; byte[] raw; int stride;
                using (Bitmap bmp = new Bitmap(inPng))
                {
                    W0 = bmp.Width; H0 = bmp.Height;
                    BitmapData bd = bmp.LockBits(new Rectangle(0, 0, W0, H0), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                    stride = bd.Stride;
                    raw = new byte[stride * H0];
                    Marshal.Copy(bd.Scan0, raw, 0, raw.Length);
                    bmp.UnlockBits(bd);
                }
                bool anyT = false;
                for (int y = 0; y < H0 && !anyT; y++)
                    for (int x = 0; x < W0; x++)
                        if (raw[y * stride + x * 4 + 3] < 250) { anyT = true; break; }
                if (!anyT) throw new Exception("NOTRANSPARENCY");
                double mmppX = widthMm / W0, mmppY = heightMm / H0, mmpp = (mmppX + mmppY) / 2.0;
                int pad = (int)Math.Ceiling(B / mmpp) + 2;
                int W = W0 + 2 * pad, H = H0 + 2 * pad;
                double maxD = B / mmpp + 1.5 + 8, maxD2 = maxD * maxD;
                byte[] o = new byte[W * H * 4];
                int[] src = new int[W * H];
                float[] best = new float[W * H];
                Queue<int> q = new Queue<int>();
                for (int i = 0; i < W * H; i++) { src[i] = -1; best[i] = float.MaxValue; }
                int er = (int)Math.Round(0.5 / mmpp); if (er < 2) er = 2; if (er > 8) er = 8;   // as cores do bleed vem de ~0,5 mm para dentro (sem o rebordo escuro/semitransparente)
                int[] exs = new int[] { er, -er, 0, 0, er, er, -er, -er };
                int[] eys = new int[] { 0, 0, er, -er, er, -er, er, -er };
                for (int y = 0; y < H0; y++)
                    for (int x = 0; x < W0; x++)
                    {
                        int a = raw[y * stride + x * 4 + 3];
                        bool inner = (a >= threshold);
                        if (inner)
                            for (int e = 0; e < 8; e++)
                            {
                                int qx = x + exs[e], qy = y + eys[e];
                                if (qx < 0 || qy < 0 || qx >= W0 || qy >= H0) continue;
                                if (raw[qy * stride + qx * 4 + 3] < threshold) { inner = false; break; }
                            }
                        if (inner)
                        {
                            int p = (y + pad) * W + (x + pad);
                            src[p] = p; best[p] = 0;
                            int k = p * 4, r = y * stride + x * 4;
                            o[k] = raw[r]; o[k + 1] = raw[r + 1]; o[k + 2] = raw[r + 2]; o[k + 3] = 255;
                            q.Enqueue(p);
                        }
                    }
                int[] dx = new int[] { 1, -1, 0, 0, 1, 1, -1, -1 };
                int[] dy = new int[] { 0, 0, 1, -1, 1, -1, 1, -1 };
                while (q.Count > 0)
                {
                    int p = q.Dequeue();
                    int s = src[p]; int sx = s % W, sy = s / W;
                    int px = p % W, py = p / W;
                    for (int n = 0; n < 8; n++)
                    {
                        int nx = px + dx[n], ny = py + dy[n];
                        if (nx < 0 || ny < 0 || nx >= W || ny >= H) continue;
                        int np = ny * W + nx;
                        double ddx = nx - sx, ddy = ny - sy;
                        double d2 = ddx * ddx + ddy * ddy;
                        if (d2 > maxD2 || d2 >= best[np]) continue;
                        best[np] = (float)d2; src[np] = s;
                        int k = np * 4, ks = s * 4;
                        o[k] = o[ks]; o[k + 1] = o[ks + 1]; o[k + 2] = o[ks + 2]; o[k + 3] = 255;
                        q.Enqueue(np);
                    }
                }
                using (Bitmap ob = new Bitmap(W, H, PixelFormat.Format32bppArgb))
                {
                    BitmapData od = ob.LockBits(new Rectangle(0, 0, W, H), ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
                    if (od.Stride == W * 4) Marshal.Copy(o, 0, od.Scan0, o.Length);
                    else for (int y = 0; y < H; y++) Marshal.Copy(o, y * W * 4, new IntPtr(od.Scan0.ToInt64() + (long)y * od.Stride), W * 4);
                    ob.UnlockBits(od);
                    ob.Save(outPng, ImageFormat.Png);
                }
                sb.Append("OK ").Append(pad).Append(' ').Append(W).Append(' ').Append(H).Append(' ').Append(mmppX.ToString("0.########", IC)).Append(" ").Append(mmppY.ToString("0.########", IC)).Append("\r\n");
            }
            catch (Exception ex)
            {
                sb = new StringBuilder();
                sb.Append("ERROR ").Append(ex.Message.Replace("\r", " ").Replace("\n", " ")).Append("\r\n");
            }
            File.WriteAllText(outTxt, sb.ToString(), Encoding.ASCII);
        }

        public static void Run(string inPng, string outTxt, string wMm, string hMm, string dists,
                               string round, string tol, string thr, string cantos)
        {
            StringBuilder sb = new StringBuilder();
            try
            {
                double widthMm = P(wMm), heightMm = P(hMm), R = P(round), tolMm = P(tol);
                // cantos vivos (por defeito): os cantos do desenho ficam direitos no contorno (sem arredondar)
                bool vivos = !string.Equals((cantos ?? "").Trim(), "redondos", StringComparison.OrdinalIgnoreCase);
                if (vivos) R = 0;
                // ate que raio (mm) um canto arredondado da imagem passa a bico: 2,5 mm, ou mais em pecas grandes
                // (raio = distancia + 1,5 mm); curvas maiores sao curvas a serio (pega da mala, bossas)
                double cantoMm = 1.5;
                int threshold = (int)P(thr);
                List<double> dl = new List<double>();
                foreach (string s in dists.Split(new char[] { ';', '|' }, StringSplitOptions.RemoveEmptyEntries))
                    dl.Add(P(s));

                int W0, H0; byte[] alpha;
                using (Bitmap bmp = new Bitmap(inPng))
                {
                    W0 = bmp.Width; H0 = bmp.Height;
                    Rectangle rc = new Rectangle(0, 0, W0, H0);
                    BitmapData bd = bmp.LockBits(rc, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                    byte[] raw = new byte[bd.Stride * H0];
                    Marshal.Copy(bd.Scan0, raw, 0, raw.Length);
                    bmp.UnlockBits(bd);
                    alpha = new byte[W0 * H0];
                    for (int y = 0; y < H0; y++)
                        for (int x = 0; x < W0; x++)
                            alpha[y * W0 + x] = raw[y * bd.Stride + x * 4 + 3];
                }
                bool anyTransp = false;
                for (int i = 0; i < alpha.Length; i++) if (alpha[i] < 250) { anyTransp = true; break; }
                if (!anyTransp) throw new Exception("NOTRANSPARENCY");

                double mmppX = widthMm / W0, mmppY = heightMm / H0;
                double mmpp = (mmppX + mmppY) / 2.0;
                double maxD = 0; foreach (double d in dl) maxD = Math.Max(maxD, d);
                int pad = (int)Math.Ceiling((Math.Max(maxD, 0) + R) / mmpp) + 4;
                int W = W0 + 2 * pad, H = H0 + 2 * pad;
                bool[] mask = new bool[W * H];
                for (int y = 0; y < H0; y++)
                    for (int x = 0; x < W0; x++)
                        mask[(y + pad) * W + (x + pad)] = alpha[y * W0 + x] >= threshold;

                double[] dOut = null; // distance to the image (outside)
                double[] dIn = null;  // distance to the background (inside)
                double minArea = 4.0 / (mmpp * mmpp); // ignore pieces < 4 mm2
                // erro maximo da curva: a tolerancia pedida, mas nunca abaixo de ~1 pixel (abaixo disso so se segue o serrilhado)
                double errPx = Math.Max(tolMm / mmpp, Math.Max(2.0, 0.15 / mmpp));
                MinLinePx = Math.Max(3.0 / mmpp, 12);   // reta: pelo menos 3 mm

                for (int k = 0; k < dl.Count; k++)
                {
                    double D = dl[k] / mmpp, Rp = R / mmpp;
                    double[] field;
                    if (D >= 0)
                    {
                        if (dOut == null) dOut = Edt(mask, W, H, true);
                        bool[] notA = new bool[W * H];
                        for (int i = 0; i < W * H; i++) notA[i] = !(dOut[i] <= D + Rp);
                        double[] d2 = Edt(notA, W, H, true);
                        field = new double[W * H];
                        for (int i = 0; i < W * H; i++) field[i] = d2[i] - Rp;
                    }
                    else
                    {
                        if (dIn == null) dIn = Edt(mask, W, H, false);
                        field = new double[W * H];
                        for (int i = 0; i < W * H; i++) field[i] = dIn[i] - (-D);
                    }
                    List<List<V>> loops = OuterLoops(March(field, W, H), minArea);
                    sb.Append("SHAPE ").Append(k).Append("\r\n");
                    foreach (List<V> lp in loops)
                    {
                        if (vivos)
                        {
                            List<V> rp = Resample(lp, 0.25 / mmpp);
                            if (rp.Count < 4) continue;
                            bool okV;
                            List<V[]> sv = null; okV = false;
                            try { sv = FitSharp(rp, errPx, Math.Abs(D), mmpp, cantoMm, out okV); }
                            catch { okV = false; }           // qualquer problema nos cantos: usa o contorno normal
                            if (okV) { WriteLoopRaw(sb, sv, pad, mmppX, mmppY); continue; }
                        }
                        List<V> pts = Smooth(Resample(lp, 0.25 / mmpp), 2, 2);
                        if (pts.Count < 4) continue;
                        List<V[]> segs = FitClosed(pts, errPx);
                        WriteLoopRaw(sb, segs, pad, mmppX, mmppY);
                    }
                }
                sb.Append("END\r\n");
            }
            catch (Exception ex)
            {
                sb = new StringBuilder();
                sb.Append("ERROR ").Append(ex.Message.Replace("\r", " ").Replace("\n", " ")).Append("\r\n");
            }
            File.WriteAllText(outTxt, sb.ToString(), Encoding.ASCII);
        }

        // ---- output (mm from top-left of the exported image, y down) ----
        static V ToMm(V p, int pad, double sx, double sy)
        {
            return new V((p.X - pad + 0.5) * sx, (p.Y - pad + 0.5) * sy);
        }
        static V Lerp(V a, V b, double t) { return a + (b - a) * t; }
        static void WriteLoop(StringBuilder sb, List<V[]> segs, int pad, double sx, double sy)
        {
            if (segs.Count == 0) return;
            // split the first curve at t=0.03 so the closing segment is tiny
            V[] c = segs[0]; double t = 0.03;
            V p01 = Lerp(c[0], c[1], t), p12 = Lerp(c[1], c[2], t), p23 = Lerp(c[2], c[3], t);
            V q0 = Lerp(p01, p12, t), q1 = Lerp(p12, p23, t), m = Lerp(q0, q1, t);
            V[] first = new V[] { c[0], p01, q0, m };
            V[] second = new V[] { m, q1, p23, c[3] };
            List<V[]> o = new List<V[]>();
            o.Add(second);
            for (int i = 1; i < segs.Count; i++) o.Add(segs[i]);
            o.Add(first);
            sb.Append("LOOP\r\n");
            V s0 = ToMm(o[0][0], pad, sx, sy);
            sb.Append("M ").Append(F(s0.X)).Append(' ').Append(F(s0.Y)).Append("\r\n");
            foreach (V[] b in o)
            {
                V a1 = ToMm(b[1], pad, sx, sy), a2 = ToMm(b[2], pad, sx, sy), a3 = ToMm(b[3], pad, sx, sy);
                sb.Append("C ").Append(F(a1.X)).Append(' ').Append(F(a1.Y)).Append(' ')
                  .Append(F(a2.X)).Append(' ').Append(F(a2.Y)).Append(' ')
                  .Append(F(a3.X)).Append(' ').Append(F(a3.Y)).Append("\r\n");
            }
        }

        static void WriteLoopRaw(StringBuilder sb, List<V[]> o, int pad, double sx, double sy)
        {
            if (o.Count == 0) return;
            sb.Append("LOOP\r\n");
            V s0 = ToMm(o[0][0], pad, sx, sy);
            sb.Append("M ").Append(F(s0.X)).Append(' ').Append(F(s0.Y)).Append("\r\n");
            foreach (V[] b in o)
            {
                if (b.Length == 2)
                {   // reta verdadeira: so o ponto final, sem alavancas
                    V e = ToMm(b[1], pad, sx, sy);
                    sb.Append("L ").Append(F(e.X)).Append(' ').Append(F(e.Y)).Append("\r\n");
                    continue;
                }
                V a1 = ToMm(b[1], pad, sx, sy), a2 = ToMm(b[2], pad, sx, sy), a3 = ToMm(b[3], pad, sx, sy);
                sb.Append("C ").Append(F(a1.X)).Append(' ').Append(F(a1.Y)).Append(' ')
                  .Append(F(a2.X)).Append(' ').Append(F(a2.Y)).Append(' ')
                  .Append(F(a3.X)).Append(' ').Append(F(a3.Y)).Append("\r\n");
            }
        }

        // ---- cantos vivos ----
        // O campo de distancia transforma cada canto vivo do desenho num arco de raio = distancia do contorno.
        // Aqui encontram-se esses arcos (curvatura ~ 1/distancia) e trocam-se pelo canto em bico (intersecao das
        // duas retas que chegam ao canto). As curvas verdadeiras do desenho (raio maior) ficam como estao.
        static double Ang(V a, V b) { return Math.Atan2(a.X * b.Y - a.Y * b.X, a.X * b.X + a.Y * b.Y); }
        static List<V> SmoothOpen(List<V> l, int passes, int win)
        {
            int n = l.Count; List<V> p = l;
            if (n < 3) return l;
            for (int it = 0; it < passes; it++)
            {
                List<V> q = new List<V>(n); q.Add(p[0]);
                for (int i = 1; i < n - 1; i++)
                {
                    int w = Math.Min(win, Math.Min(i, n - 1 - i));
                    double sx = 0, sy = 0;
                    for (int k = -w; k <= w; k++) { sx += p[i + k].X; sy += p[i + k].Y; }
                    q.Add(new V(sx / (2 * w + 1), sy / (2 * w + 1)));
                }
                q.Add(p[n - 1]); p = q;
            }
            return p;
        }
        static bool Intersect(V p, V d, V q, V e, out double t, out double u)
        {
            double den = d.X * e.Y - d.Y * e.X; t = 0; u = 0;
            if (Math.Abs(den) < 1e-9) return false;
            V w = q - p;
            t = (w.X * e.Y - w.Y * e.X) / den;
            u = (w.X * d.Y - w.Y * d.X) / den;
            return true;
        }
        static List<V[]> FitSharp(List<V> P0, double err, double Dpx, double mmpp, double cantoMm, out bool ok)
        {
            ok = false;
            List<V[]> o = new List<V[]>();
            int n = P0.Count;
            if (n < 8) return o;
            List<V> S = Smooth(P0, 1, 1);
            double[] turn = new double[n], kap = new double[n], ks = new double[n];
            // curvatura medida numa base de kb pontos para cada lado (tira o serrilhado dos pixeis)
            int kb = (int)Math.Round((0.25 * Dpx * mmpp + 0.5) / 0.25);
            if (kb < 2) kb = 2; if (kb > 12) kb = 12; if (kb > n / 8) kb = Math.Max(1, n / 8);
            for (int i = 0; i < n; i++)
            {
                V a = S[((i - kb) % n + n) % n], b = S[i], c = S[(i + kb) % n];
                V d1 = b - a, d2 = c - b;
                double L = (d1.Len() + d2.Len()) / 2; if (L < 1e-9) L = 1e-9;
                kap[i] = Ang(d1, d2) / L;
                V e1 = b - S[((i - 1) % n + n) % n], e2 = S[(i + 1) % n] - b;
                turn[i] = Ang(e1, e2);
            }
            for (int i = 0; i < n; i++)
                ks[i] = (kap[((i - 1) % n + n) % n] + kap[i] + kap[(i + 1) % n]) / 3;
            // raio maximo que ainda conta como "canto" (o arco criado pelo offset tem raio = distancia)
            double rMax = Dpx * mmpp >= 1.0 ? Dpx * 1.6 + cantoMm / mmpp : Dpx + cantoMm / mmpp;   // com distancia, o teste do ponto de origem decide
            double kThr = 1.0 / rMax;
            bool[] hot = new bool[n];
            int cold = -1; double kmin = double.MaxValue; bool anyCold = false;
            for (int i = 0; i < n; i++)
            {
                hot[i] = Math.Abs(ks[i]) > kThr;
                if (!hot[i]) anyCold = true;
                if (Math.Abs(ks[i]) < kmin) { kmin = Math.Abs(ks[i]); cold = i; }
            }
            if (!anyCold) return o; // tudo curvo (ex.: circulo pequeno): fica redondo
            // roda a lista para comecar num ponto "frio" (fora de canto)
            List<V> P = new List<V>(n), Q = new List<V>(n); double[] tr = new double[n], kk = new double[n]; bool[] hh = new bool[n];
            for (int i = 0; i < n; i++) { int j = (i + cold) % n; P.Add(P0[j]); Q.Add(S[j]); tr[i] = turn[j]; kk[i] = ks[j]; hh[i] = hot[j]; }
            // zonas de canto: sequencias de pontos quentes com o mesmo sentido de rotacao
            // (sequencias quase juntas, com o mesmo sentido, sao o mesmo canto)
            List<int[]> runs = new List<int[]>();
            int z = 0;
            while (z < n)
            {
                if (!hh[z]) { z++; continue; }
                int a = z, sg = Math.Sign(kk[z]);
                while (z + 1 < n && hh[z + 1] && Math.Sign(kk[z + 1]) == sg) z++;
                int b = z; z++;
                if (runs.Count > 0)
                {
                    int[] pr = runs[runs.Count - 1];
                    if (pr[2] == sg)
                    {
                        // o mesmo canto partido em bocados: junta se o intervalo e curto ou se continua a curvar (sem reta pelo meio)
                        bool curva = true;
                        for (int g = pr[1] + 1; g < a; g++) if (Math.Abs(kk[g]) < 0.2 * kThr || Math.Sign(kk[g]) != sg) { curva = false; break; }
                        if (a - pr[1] <= 3 || curva) { pr[1] = b; continue; }
                    }
                }
                runs.Add(new int[] { a, b, sg });
            }
            // sentido da volta: zonas no mesmo sentido sao cantos para fora (convexos), as outras para dentro (concavos)
            double totTurn = 0; for (int i = 0; i < n; i++) totTurn += tr[i];
            int orient = Math.Sign(totTurn);
            List<int[]> zones = new List<int[]>();
            foreach (int[] r in runs)
            {
                if (r[2] == orient && Dpx * mmpp >= 1.0)
                {
                    // convexo com contorno afastado: o arco de um canto vivo "aponta" todo para o mesmo ponto do desenho
                    // (o canto). Numa bossa redonda os pontos de origem espalham-se pela curva: fica curva.
                    // pontos do arco entre 30 % e 70 % da viragem (sem as retas de cada lado)
                    int za = Math.Max(0, r[0] - kb), zb = Math.Min(n - 1, r[1] + kb), kq = Math.Max(1, kb / 2);
                    double ztot = 0; for (int i = za; i <= zb; i++) ztot += tr[i];
                    double cum = 0, cx = 0, cy = 0; int cnt = 0;
                    List<V> qs = new List<V>();
                    for (int i = za; i <= zb; i++)
                    {
                        cum += tr[i];
                        double f = ztot != 0 ? cum / ztot : 0;
                        if (f < 0.3 || f > 0.7) continue;
                        V t1 = (Q[(i + kq) % n] - Q[((i - kq) % n + n) % n]).Norm();
                        V nn = new V(-t1.Y, t1.X);                   // normal para o lado para onde a linha vira
                        if (ztot < 0) nn = nn * -1;
                        V q = Q[i] + nn * Dpx; qs.Add(q); cx += q.X; cy += q.Y; cnt++;
                    }
                    if (cnt > 2)
                    {
                        V c = new V(cx / cnt, cy / cnt); double sp = 0;
                        foreach (V q in qs) sp = Math.Max(sp, (q - c).Len());
                        // raio do desenho estimado: sp e meia corda de 40 % da viragem; canto se o raio for <= 1,2 mm (pontas redondas, ex.: folhas, ficam redondas)
                        double rEst = sp / Math.Max(0.05, Math.Sin(0.2 * Math.Abs(ztot)));
                        if (rEst * mmpp > 1.2 + 0.1 * Dpx * mmpp) continue;   // curva a serio (bossa, pega)
                    }
                }
                if (r[2] != orient)
                {
                    // concavo: o contorno afastado de um vale redondo tambem e apertado; so e canto se o desenho tiver
                    // mesmo um canto (viragem forte em 3 pontos seguidos)
                    double mx = 0;
                    for (int i = Math.Max(1, r[0] - 2); i <= Math.Min(n - 2, r[1] + 2); i++)
                        mx = Math.Max(mx, Math.Abs(tr[i - 1] + tr[i] + tr[i + 1]));
                    if (mx < 25.0 * Math.PI / 180.0) continue;
                }
                int a2 = Math.Max(0, r[0] - 1), b2 = Math.Min(n - 1, r[1] + 1);
                // alarga ate ao fim do arco (onde a curvatura ja e quase nula)
                for (int g = 0; g < kb + 4 && a2 > 0 && Math.Abs(kk[a2 - 1]) > 0.15 * kThr; g++) a2--;
                for (int g = 0; g < kb + 4 && b2 < n - 1 && Math.Abs(kk[b2 + 1]) > 0.15 * kThr; g++) b2++;
                double tot = 0; for (int i = a2; i <= b2; i++) tot += tr[i];
                if (Math.Abs(tot) < 30.0 * Math.PI / 180.0) continue;   // curva suave: nao e canto
                if (zones.Count > 0 && a2 <= zones[zones.Count - 1][1]) a2 = zones[zones.Count - 1][1] + 1;
                if (a2 > b2) continue;
                zones.Add(new int[] { a2, b2 });
            }
            if (zones.Count == 0) return o;
            // pontos finais: troca cada zona pelo canto em bico
            List<V> L2 = new List<V>(); List<bool> cn = new List<bool>();
            int zi = 0, idx = 0;
            int step = Math.Max(2, (int)Math.Round(1.0 / (0.25)));   // ~1 mm de reta para medir a direcao
            // zona alargada: o arco e um pouco de reta de cada lado (de onde se mede a direcao) passam a ser so o canto
            int nz = zones.Count;
            int[] ea = new int[nz], eb = new int[nz];
            for (int q = 0; q < nz; q++)
            {
                int a = zones[q][0], b = zones[q][1];
                int prevEnd = q > 0 ? zones[q - 1][1] : zones[nz - 1][1] - n;
                int nextStart = q + 1 < nz ? zones[q + 1][0] : zones[0][0] + n;
                int mi = Math.Max(1, Math.Min(step + kb, (a - prevEnd) / 3));
                int mo = Math.Max(1, Math.Min(step + kb, (nextStart - b) / 3));
                ea[q] = Math.Max(0, a - mi); eb[q] = Math.Min(n - 1, b + mo);
                if (q > 0 && ea[q] <= eb[q - 1]) ea[q] = eb[q - 1] + 1;   // nunca por cima da zona anterior
                if (ea[q] > eb[q]) ea[q] = eb[q];
            }
            while (idx < n)
            {
                while (zi < nz && idx > ea[zi]) zi++;           // (zona ja engolida pela anterior)
                if (zi < nz && idx == ea[zi])
                {
                    int a = ea[zi], b = eb[zi];
                    int mi = Math.Max(1, Math.Min(step + kb, a - (zi > 0 ? eb[zi - 1] : eb[nz - 1] - n)));
                    int mo = Math.Max(1, Math.Min(step + kb, (zi + 1 < nz ? ea[zi + 1] : ea[0] + n) - b));
                    V pa = Q[a], pb = Q[b];
                    V din = (pa - Q[((a - mi) % n + n) % n]).Norm();
                    V dout = (Q[(b + mo) % n] - pb).Norm();
                    double t, u;
                    bool miter = Intersect(pa, din, pb, dout, out t, out u);
                    V X = pa + din * t;
                    double lim = 4.0 * Dpx + 2.0 / mmpp;
                    V mid = Q[(zones[zi][0] + zones[zi][1]) / 2];
                    // o canto so e valido se as duas retas rodam o mesmo que a linha roda na zona (senao e uma curva a serio)
                    double tz = 0; for (int g = a; g <= b; g++) tz += tr[g];
                    bool coerente = Math.Abs(Ang(din, dout) - tz) < 35.0 * Math.PI / 180.0;
                    if (!coerente || t < -0.5 || u > 0.5)
                    {
                        for (int g = a; g <= b; g++) { L2.Add(P[g]); cn.Add(false); }   // fica como esta (curva)
                    }
                    else if (miter && (X - mid).Len() <= lim)
                    {
                        L2.Add(X); cn.Add(true);
                    }
                    else if (miter)
                    {
                        for (int g = a; g <= b; g++) { L2.Add(P[g]); cn.Add(false); }   // bico demasiado comprido: fica a curva
                    }
                    else
                    {   // canto muito agudo: corta o bico (chanfro), como o limite de esquadria do Corel
                        L2.Add(pa); cn.Add(true); L2.Add(pb); cn.Add(true);
                    }
                    idx = b + 1; zi++;
                }
                else { L2.Add(P[idx]); cn.Add(false); idx++; }
            }
            // roda para comecar num canto
            int c0 = cn.IndexOf(true);
            if (c0 < 0) return o;            // nenhum canto ficou: contorno normal (curvas)
            int m = L2.Count;
            List<V> R = new List<V>(m); List<bool> rc = new List<bool>(m);
            for (int i = 0; i < m; i++) { R.Add(L2[(i + c0) % m]); rc.Add(cn[(i + c0) % m]); }
            R.Add(R[0]); rc.Add(true);
            int s0 = 0;
            for (int i = 1; i <= m; i++)
            {
                if (!rc[i]) continue;
                List<V> sp = R.GetRange(s0, i - s0 + 1);
                FitSpan(sp, err, o);
                s0 = i;
            }
            ok = o.Count > 0;
            return o;
        }
        static void FitSpan(List<V> sp, double err, List<V[]> o)
        {
            List<V> q = new List<V>(); q.Add(sp[0]);
            for (int i = 1; i < sp.Count; i++) if ((sp[i] - q[q.Count - 1]).Len() > 1e-6) q.Add(sp[i]);
            if (q.Count < 2) return;
            V p0 = q[0], p1 = q[q.Count - 1];
            if (q.Count == 2) { o.Add(Line(p0, p1)); return; }
            q = SmoothOpen(q, 2, 2);
            FitPath(q, false, err, o);
        }
        // reta: so 2 pontos (sem alavancas). Escreve-se como "L".
        static V[] Line(V a, V b) { return new V[] { a, b }; }

        // ---- MINIMO DE NOS ----
        // 1) retas: troços em que todos os pontos ficam a menos de 'lt' da corda (e sem barriga para um lado) passam a
        //    UMA reta com 2 nos;  2) o resto: curvas Bezier o mais compridas possivel (cada uma vai ate onde o erro
        //    deixa), com as alavancas alinhadas com as retas vizinhas (passagem suave, sem bico).
        public static double MinLinePx = 30;   // comprimento minimo de uma reta (px); definido em Run
        static bool Reta(List<V> q, int a, int b, double lt)
        {
            V p0 = q[a], ch = q[b] - p0; double cl = ch.Len();
            if (cl < 1e-9) return false;
            double s = 0;
            for (int i = a + 1; i < b; i++)
            {
                V w = q[i] - p0; double d = (ch.X * w.Y - ch.Y * w.X) / cl;
                if (Math.Abs(d) > lt) return false;
                s += d;
            }
            if (b - a > 2 && Math.Abs(s / (b - a - 1)) > 0.2 * lt) return false;   // arco suave (barriga): nao e reta
            return true;
        }
        static List<int[]> Retas(List<V> q, double lt, double minLen)
        {
            List<int[]> r = new List<int[]>();
            int n = q.Count, i = 0;
            while (i < n - 1)
            {
                int j = i + 1;
                while (j + 1 < n && Reta(q, i, j + 1, lt)) j++;
                if ((q[j] - q[i]).Len() >= minLen) { r.Add(new int[] { i, j }); i = j; }
                else i++;
            }
            return r;
        }
        static V Tang(List<V> q, int i, int dir) { return Tang(q, i, dir, 4); }
        static V Tang(List<V> q, int i, int dir, int k)
        {
            // direcao da linha no ponto i (dir=+1 para a frente, -1 para tras), medida em ~4 pontos
            int n = q.Count;
            int a = Math.Max(0, i - k), b = Math.Min(n - 1, i + k);
            if (i == 0) b = Math.Min(n - 1, k);
            if (i == n - 1) a = Math.Max(0, n - 1 - k);
            V t = (q[b] - q[a]).Norm();
            return dir > 0 ? t : t * -1;
        }
        // Duas solucoes e fica a que tem MENOS nos: (A) retas detetadas + curvas entre elas; (B) so curvas o mais
        // compridas possivel (as que sairem quase direitas passam a reta). Formas com retas ganham com A, formas
        // redondas (circulos, arcos grandes) com B - assim um arco grande nunca e partido em muitas retas.
        static void FitPath(List<V> q, bool closed, double err, List<V[]> o)
        {
            int n = q.Count;
            double lt = Math.Max(err, 1.5);
            V tS0, tE0;
            if (closed) { V t = (q[1] - q[n - 2]).Norm(); tS0 = t; tE0 = t * -1; }
            else { tS0 = Tang(q, 0, 1); tE0 = Tang(q, n - 1, -1); }
            List<V[]> oa = new List<V[]>(), ob = new List<V[]>();
            FitPathA(q, closed, err, oa, tS0, tE0);
            FitGreedy(q, 0, n - 1, tS0, tE0, err, ob);
            for (int i = 0; i < ob.Count; i++) if (Direita(ob[i], lt)) ob[i] = Line(ob[i][0], ob[i][3]);
            try { Juntar(q, oa, err, lt); } catch { }
            try { Juntar(q, ob, err, lt); } catch { }
            int na = oa.Count, nb = ob.Count;
            o.AddRange(na <= nb ? oa : ob);
        }
        static V TanIni(V[] s)
        {
            if (s.Length == 2) return (s[1] - s[0]).Norm();
            V t = (s[1] - s[0]).Norm(); return t.Len() > 0 ? t : (s[3] - s[0]).Norm();
        }
        static V TanFim(V[] s)
        {
            if (s.Length == 2) return (s[0] - s[1]).Norm();
            V t = (s[2] - s[3]).Norm(); return t.Len() > 0 ? t : (s[0] - s[3]).Norm();
        }
        static V Ini(V[] s) { return s[0]; }
        static V Fim(V[] s) { return s[s.Length - 1]; }
        // Reducao de nos SEM estragar a forma: tenta trocar dois segmentos seguidos por um so, medindo o erro
        // contra os pontos verdadeiros do contorno (nao contra a curva ja simplificada). Mantem as alavancas de fora,
        // por isso as passagens para os vizinhos continuam suaves. Retas compridas nunca sao engolidas por curvas.
        static void Juntar(List<V> q, List<V[]> o, double err, double lt)
        {
            if (o.Count < 2) return;
            int[] idx = new int[o.Count + 1]; idx[0] = 0; int j = 0;
            for (int i = 0; i < o.Count; i++)
            {
                V e = Fim(o[i]); int k = j + 1;
                while (k < q.Count && (q[k] - e).Len() > 1e-9) k++;
                if (k >= q.Count) return;     // nao encontrou (nao deve acontecer): nao mexe
                idx[i + 1] = k; j = k;
            }
            List<int> ix = new List<int>(idx);
            bool mudou = true;
            while (mudou)
            {
                mudou = false;
                for (int i = 0; i + 1 < o.Count; i++)
                {
                    V[] A = o[i], B = o[i + 1];
                    bool la = A.Length == 2 && (Fim(A) - Ini(A)).Len() > 2 * MinLinePx;
                    bool lb = B.Length == 2 && (Fim(B) - Ini(B)).Len() > 2 * MinLinePx;
                    bool duasRetas = A.Length == 2 && B.Length == 2;
                    if (duasRetas && V.Dot(TanIni(A), TanIni(B)) < 0.98) continue;   // canto entre duas retas
                    V[] c; V t1 = TanIni(A), t2 = TanFim(B);
                    if (duasRetas) { V d = (Fim(B) - Ini(A)).Norm(); t1 = d; t2 = d * -1; }   // retas quase alinhadas: uma reta ou arco largo
                    if (!FitOne(q, ix[i], ix[i + 2], t1, t2, err, out c))
                    {
                        if (!duasRetas || !FitOne(q, ix[i], ix[i + 2], TanIni(A), TanFim(B), err, out c)) continue;
                    }
                    bool dir = Direita(c, lt);
                    if ((la || lb) && !dir && !duasRetas) continue;     // uma reta comprida nao e engolida por uma curva
                    o[i] = dir ? Line(c[0], c[3]) : c;
                    o.RemoveAt(i + 1); ix.RemoveAt(i + 1);
                    mudou = true;
                }
            }
        }
        // Bezier quase direita (alavancas em cima da corda, sem passar das pontas): e uma reta
        static bool Direita(V[] c, double lt)
        {
            V ch = c[3] - c[0]; double cl = ch.Len();
            if (cl < 1e-9) return true;
            for (int k = 1; k <= 2; k++)
            {
                V w = c[k] - c[0];
                if (Math.Abs(ch.X * w.Y - ch.Y * w.X) / cl > lt * 0.75) return false;   // desvio maximo da curva ~ 3/4 do das alavancas
                double t = V.Dot(w, ch) / (cl * cl);
                if (t < -0.05 || t > 1.05) return false;
            }
            return true;
        }
        static void FitPathA(List<V> q, bool closed, double err, List<V[]> o, V tS0, V tE0)
        {
            int n = q.Count;
            double lt = Math.Max(err, 1.5);
            List<int[]> L = Retas(q, lt, Math.Max(MinLinePx, 6));
            int cur = 0;
            for (int k = 0; k <= L.Count; k++)
            {
                int a = k < L.Count ? L[k][0] : n - 1;
                if (a > cur)
                {
                    // curva entre 'cur' e 'a' (tangentes das retas vizinhas, se existirem)
                    V t1 = cur == 0 ? tS0 : (k > 0 && L[k - 1][1] == cur ? (q[L[k - 1][1]] - q[L[k - 1][0]]).Norm() : Tang(q, cur, 1));
                    V t2 = a == n - 1 && k == L.Count ? tE0 : (k < L.Count ? (q[L[k][0]] - q[L[k][1]]).Norm() : Tang(q, a, -1));
                    if (closed && a == n - 1 && L.Count > 0 && L[0][0] == 0) t2 = (q[L[0][0]] - q[L[0][1]]).Norm();
                    if (cur == 0 && closed && L.Count > 0 && L[L.Count - 1][1] == n - 1) t1 = (q[L[L.Count - 1][1]] - q[L[L.Count - 1][0]]).Norm();
                    if (a - cur <= 2) o.Add(Line(q[cur], q[a]));
                    else FitGreedy(q, cur, a, t1, t2, err, o);
                }
                if (k < L.Count) { o.Add(Line(q[L[k][0]], q[L[k][1]])); cur = L[k][1]; }
            }
            // retas seguidas quase na mesma direcao (ruido): junta numa so
            for (int i = o.Count - 1; i > 0; i--)
            {
                if (o[i].Length != 2 || o[i - 1].Length != 2) continue;
                V d1 = (o[i - 1][1] - o[i - 1][0]).Norm(), d2 = (o[i][1] - o[i][0]).Norm();
                V ch = o[i][1] - o[i - 1][0]; double cl = ch.Len();
                V w = o[i][0] - o[i - 1][0];
                if (cl > 1e-9 && Math.Abs(ch.X * w.Y - ch.Y * w.X) / cl <= lt * 0.6 && V.Dot(d1, d2) > 0.995)
                { o[i - 1] = Line(o[i - 1][0], o[i][1]); o.RemoveAt(i); }
            }
        }
        // uma Bezier de a ate b cabe dentro do erro?
        static bool FitOne(List<V> P, int a, int b, V t1, V t2, double err, out V[] c)
        {
            if (b - a <= 1)
            {
                double dist = (P[b] - P[a]).Len() / 3;
                c = new V[] { P[a], P[a] + t1 * dist, P[b] + t2 * dist, P[b] }; return true;
            }
            double[] u = Chord(P, a, b);
            c = Gen(P, a, b, u, t1, t2);
            int s; double e = MaxErr(P, a, b, c, u, out s);
            if (e < err * err) return Sane(c);
            if (e > (err * 6) * (err * 6)) return false;
            for (int it = 0; it < 8; it++)
            {
                u = Reparam(P, a, c, u); c = Gen(P, a, b, u, t1, t2); e = MaxErr(P, a, b, c, u, out s);
                if (e < err * err) return Sane(c);
            }
            return false;
        }
        // alavancas razoaveis (sem lacos): cada uma no maximo do tamanho da corda
        static bool Sane(V[] c)
        {
            double ch = (c[3] - c[0]).Len();
            return (c[1] - c[0]).Len() <= ch * 1.2 + 1e-6 && (c[2] - c[3]).Len() <= ch * 1.2 + 1e-6;
        }
        // curvas o mais compridas possivel: de 'cur' procura o ponto mais longe ate onde UMA Bezier ainda serve
        static void FitGreedy(List<V> P, int a, int b, V t1, V t2, double err, List<V[]> o)
        {
            int cur = a; V tc = t1;
            while (cur < b)
            {
                V[] best; int bestE;
                if (FitOne(P, cur, b, tc, t2, err, out best)) { o.Add(best); return; }
                int lo = cur + 1, hi = b - 1; bestE = cur + 1;
                FitOne(P, cur, cur + 1, tc, Tang(P, cur + 1, -1), err, out best);
                while (lo <= hi)
                {
                    int mid = (lo + hi) / 2; V[] c;
                    if (FitOne(P, cur, mid, tc, Tang(P, mid, -1, Math.Max(4, Math.Min(40, (mid - cur) / 8))), err, out c)) { best = c; bestE = mid; lo = mid + 1; }
                    else hi = mid - 1;
                }
                o.Add(best);
                tc = (best[3] - best[2]).Norm();
                if (tc.Len() < 1e-9) tc = Tang(P, bestE, 1);
                cur = bestE;
            }
        }

        // ---- exact Euclidean distance transform (Felzenszwalb) ----
        // featureIsTrue: distance to nearest pixel where mask==true; otherwise to nearest mask==false
        static double[] Edt(bool[] m, int W, int H, bool featureIsTrue)
        {
            double[] g = new double[W * H];
            for (int i = 0; i < W * H; i++) g[i] = (m[i] == featureIsTrue) ? 0 : INF;
            int n = Math.Max(W, H);
            double[] f = new double[n], d = new double[n], z = new double[n + 1];
            int[] v = new int[n];
            for (int x = 0; x < W; x++)
            {
                for (int y = 0; y < H; y++) f[y] = g[y * W + x];
                Edt1(f, H, d, v, z);
                for (int y = 0; y < H; y++) g[y * W + x] = d[y];
            }
            for (int y = 0; y < H; y++)
            {
                for (int x = 0; x < W; x++) f[x] = g[y * W + x];
                Edt1(f, W, d, v, z);
                for (int x = 0; x < W; x++) g[y * W + x] = Math.Sqrt(d[x]);
            }
            return g;
        }
        static void Edt1(double[] f, int n, double[] d, int[] v, double[] z)
        {
            int k = 0; v[0] = 0; z[0] = -INF; z[1] = INF;
            for (int q = 1; q < n; q++)
            {
                double s;
                while (true)
                {
                    int p = v[k];
                    s = ((f[q] + (double)q * q) - (f[p] + (double)p * p)) / (2.0 * q - 2.0 * p);
                    if (s <= z[k] && k > 0) { k--; continue; }
                    if (s <= z[k]) { k = -1; }
                    break;
                }
                k++; v[k] = q; z[k] = s; z[k + 1] = INF;
                if (k == 0) z[0] = -INF;
            }
            k = 0;
            for (int q = 0; q < n; q++)
            {
                while (z[k + 1] < q) k++;
                int p = v[k];
                d[q] = (double)(q - p) * (q - p) + f[p];
            }
        }

        // ---- marching squares at level 0 (inside = field > 0) ----
        static List<List<V>> March(double[] F, int W, int H)
        {
            Dictionary<long, V> pt = new Dictionary<long, V>();
            Dictionary<long, long> nxt = new Dictionary<long, long>();
            for (int y = 0; y < H - 1; y++)
            {
                for (int x = 0; x < W - 1; x++)
                {
                    double fa = F[y * W + x], fb = F[y * W + x + 1], fc = F[(y + 1) * W + x + 1], fd = F[(y + 1) * W + x];
                    int idx = (fa > 0 ? 8 : 0) | (fb > 0 ? 4 : 0) | (fc > 0 ? 2 : 0) | (fd > 0 ? 1 : 0);
                    if (idx == 0 || idx == 15) continue;
                    // edges: 0=T 1=R 2=B 3=L
                    int[] s;
                    switch (idx)
                    {
                        case 8: s = new int[] { 3, 0 }; break;
                        case 4: s = new int[] { 0, 1 }; break;
                        case 2: s = new int[] { 1, 2 }; break;
                        case 1: s = new int[] { 2, 3 }; break;
                        case 12: s = new int[] { 3, 1 }; break;
                        case 6: s = new int[] { 0, 2 }; break;
                        case 3: s = new int[] { 1, 3 }; break;
                        case 9: s = new int[] { 2, 0 }; break;
                        case 14: s = new int[] { 3, 2 }; break;
                        case 13: s = new int[] { 2, 1 }; break;
                        case 11: s = new int[] { 1, 0 }; break;
                        case 7: s = new int[] { 0, 3 }; break;
                        default:
                            {
                                bool cen = (fa + fb + fc + fd) / 4.0 > 0;
                                if (idx == 10) s = cen ? new int[] { 3, 2, 1, 0 } : new int[] { 3, 0, 1, 2 };
                                else s = cen ? new int[] { 0, 3, 2, 1 } : new int[] { 0, 1, 2, 3 };
                                break;
                            }
                    }
                    for (int i = 0; i < s.Length; i += 2)
                    {
                        long k1 = Cross(F, W, x, y, s[i], pt);
                        long k2 = Cross(F, W, x, y, s[i + 1], pt);
                        nxt[k1] = k2;
                    }
                }
            }
            List<List<V>> loops = new List<List<V>>();
            HashSet<long> used = new HashSet<long>();
            foreach (long start in nxt.Keys)
            {
                if (used.Contains(start)) continue;
                List<V> lp = new List<V>();
                long c = start;
                while (!used.Contains(c))
                {
                    used.Add(c); lp.Add(pt[c]);
                    long nn;
                    if (!nxt.TryGetValue(c, out nn)) break;
                    c = nn;
                }
                if (lp.Count > 2) loops.Add(lp);
            }
            return loops;
        }
        static long Cross(double[] F, int W, int x, int y, int e, Dictionary<long, V> pt)
        {
            int ex = x, ey = y; bool h;
            if (e == 0) { h = true; }
            else if (e == 2) { h = true; ey = y + 1; }
            else if (e == 3) { h = false; }
            else { h = false; ex = x + 1; }
            long key = ((long)ey * W + ex) * 2 + (h ? 0 : 1);
            if (!pt.ContainsKey(key))
            {
                double a = F[ey * W + ex];
                double b = h ? F[ey * W + ex + 1] : F[(ey + 1) * W + ex];
                double t = a / (a - b);
                pt[key] = h ? new V(ex + t, ey) : new V(ex, ey + t);
            }
            return key;
        }

        // ---- keep only outer loops (no holes) ----
        static double Area(List<V> l)
        {
            double a = 0; int n = l.Count;
            for (int i = 0; i < n; i++) { V p = l[i], q = l[(i + n - 1) % n]; a += p.X * q.Y - q.X * p.Y; }
            return 0.5 * a;
        }
        static bool Inside(V p, List<V> l)
        {
            bool c = false; int n = l.Count;
            for (int i = 0, j = n - 1; i < n; j = i++)
            {
                V a = l[i], b = l[j];
                if ((a.Y > p.Y) != (b.Y > p.Y) && p.X < (b.X - a.X) * (p.Y - a.Y) / (b.Y - a.Y) + a.X) c = !c;
            }
            return c;
        }
        static List<List<V>> OuterLoops(List<List<V>> loops, double minArea)
        {
            List<double> ar = new List<double>();
            foreach (List<V> l in loops) ar.Add(Math.Abs(Area(l)));
            List<List<V>> res = new List<List<V>>();
            for (int i = 0; i < loops.Count; i++)
            {
                if (ar[i] < minArea) continue;
                bool nested = false;
                for (int j = 0; j < loops.Count && !nested; j++)
                    if (j != i && ar[j] > ar[i] && Inside(loops[i][0], loops[j])) nested = true;
                res.Add(loops[i]);   // inclui os buracos (zonas transparentes dentro da imagem): tambem levam contorno
            }
            return res;
        }

        // ---- resample + smooth ----
        static List<V> Resample(List<V> l, double step)
        {
            List<V> o = new List<V>(); o.Add(l[0]);
            for (int i = 1; i < l.Count; i++)
                if ((l[i] - o[o.Count - 1]).Len() >= step) o.Add(l[i]);
            return o;
        }
        static List<V> Smooth(List<V> l, int passes, int win)
        {
            int n = l.Count; List<V> p = l;
            for (int it = 0; it < passes; it++)
            {
                List<V> q = new List<V>(n);
                for (int i = 0; i < n; i++)
                {
                    double sx = 0, sy = 0;
                    for (int k = -win; k <= win; k++) { V a = p[((i + k) % n + n) % n]; sx += a.X; sy += a.Y; }
                    q.Add(new V(sx / (2 * win + 1), sy / (2 * win + 1)));
                }
                p = q;
            }
            return p;
        }

        // ---- Schneider Bezier fitting ----
        static V Bez(V[] c, double t)
        {
            double mt = 1 - t;
            return c[0] * (mt * mt * mt) + c[1] * (3 * mt * mt * t) + c[2] * (3 * mt * t * t) + c[3] * (t * t * t);
        }
        static V Bez1(V[] c, double t)
        {
            double mt = 1 - t;
            return (c[1] - c[0]) * (3 * mt * mt) + (c[2] - c[1]) * (6 * mt * t) + (c[3] - c[2]) * (3 * t * t);
        }
        static V Bez2(V[] c, double t)
        {
            return (c[2] - c[1] * 2 + c[0]) * (6 * (1 - t)) + (c[3] - c[2] * 2 + c[1]) * (6 * t);
        }
        static double[] Chord(List<V> P, int a, int b)
        {
            double[] u = new double[b - a + 1]; u[0] = 0;
            for (int i = a + 1; i <= b; i++) u[i - a] = u[i - a - 1] + (P[i] - P[i - 1]).Len();
            double L = u[b - a]; if (L <= 0) L = 1;
            for (int i = 0; i < u.Length; i++) u[i] /= L;
            return u;
        }
        static V[] Gen(List<V> P, int a, int b, double[] u, V t1, V t2)
        {
            double C00 = 0, C01 = 0, C11 = 0, X0 = 0, X1 = 0;
            V p0 = P[a], p3 = P[b];
            for (int i = 0; i < u.Length; i++)
            {
                double t = u[i], mt = 1 - t;
                V A1 = t1 * (3 * mt * mt * t), A2 = t2 * (3 * mt * t * t);
                C00 += V.Dot(A1, A1); C01 += V.Dot(A1, A2); C11 += V.Dot(A2, A2);
                V tmp = P[a + i] - (p0 * (mt * mt * mt + 3 * mt * mt * t) + p3 * (3 * mt * t * t + t * t * t));
                X0 += V.Dot(A1, tmp); X1 += V.Dot(A2, tmp);
            }
            double det = C00 * C11 - C01 * C01;
            double seg = (p3 - p0).Len();
            double al = 0, ar = 0;
            if (Math.Abs(det) > 1e-12) { al = (X0 * C11 - X1 * C01) / det; ar = (C00 * X1 - C01 * X0) / det; }
            if (al < 1e-6 * seg || ar < 1e-6 * seg) { al = seg / 3; ar = seg / 3; }
            return new V[] { p0, p0 + t1 * al, p3 + t2 * ar, p3 };
        }
        static double MaxErr(List<V> P, int a, int b, V[] c, double[] u, out int split)
        {
            double m = 0; split = (a + b) / 2;
            for (int i = 1; i < u.Length - 1; i++)
            {
                V d = Bez(c, u[i]) - P[a + i]; double e = V.Dot(d, d);
                if (e >= m) { m = e; split = a + i; }
            }
            return m;
        }
        static double[] Reparam(List<V> P, int a, V[] c, double[] u)
        {
            double[] r = new double[u.Length];
            for (int i = 0; i < u.Length; i++)
            {
                double t = u[i];
                V d = Bez(c, t) - P[a + i], q1 = Bez1(c, t), q2 = Bez2(c, t);
                double num = V.Dot(d, q1), den = V.Dot(q1, q1) + V.Dot(d, q2);
                double nt = Math.Abs(den) > 1e-12 ? t - num / den : t;
                r[i] = Math.Min(1.0, Math.Max(0.0, nt));
            }
            return r;
        }
        static void Fit(List<V> P, int a, int b, V t1, V t2, double err, List<V[]> o)
        {
            if (b - a == 1)
            {
                double dist = (P[b] - P[a]).Len() / 3;
                o.Add(new V[] { P[a], P[a] + t1 * dist, P[b] + t2 * dist, P[b] }); return;
            }
            double[] u = Chord(P, a, b);
            V[] c = Gen(P, a, b, u, t1, t2);
            int s; double e = MaxErr(P, a, b, c, u, out s);
            if (e < err * err) { o.Add(c); return; }
            if (e < (err * 4) * (err * 4))
            {
                for (int it = 0; it < 6; it++)
                {
                    u = Reparam(P, a, c, u); c = Gen(P, a, b, u, t1, t2); e = MaxErr(P, a, b, c, u, out s);
                    if (e < err * err) { o.Add(c); return; }
                }
            }
            s = Math.Max(a + 1, Math.Min(b - 1, s));
            V tc = (P[s - 1] - P[s + 1]).Norm();
            Fit(P, a, s, t1, tc, err, o);
            Fit(P, s, b, tc * -1, t2, err, o);
        }
        static List<V[]> FitClosed(List<V> loop, double err)
        {
            List<V> P = new List<V>(); P.Add(loop[0]);
            for (int i = 1; i < loop.Count; i++) if ((loop[i] - P[P.Count - 1]).Len() > 1e-6) P.Add(loop[i]);
            int n = P.Count;
            // comeca no inicio de uma reta (se houver): o no de arranque fica num sitio natural
            List<V> T = new List<V>(P); T.Add(P[0]);
            List<int[]> L = Retas(T, Math.Max(err, 1.5), Math.Max(MinLinePx, 6));
            int s0 = L.Count > 0 ? L[0][0] % n : 0;
            if (L.Count == 0)
            {   // sem retas: comeca no ponto mais curvo (ai um no e natural)
                double km = -1; int kb = Math.Max(2, n / 60);
                for (int i = 0; i < n; i++)
                {
                    V d1 = P[i] - P[((i - kb) % n + n) % n], d2 = P[(i + kb) % n] - P[i];
                    double k = Math.Abs(Ang(d1, d2)); if (k > km) { km = k; s0 = i; }
                }
            }
            List<V> R = new List<V>(n + 1);
            for (int i = 0; i < n; i++) R.Add(P[(i + s0) % n]);
            R.Add(R[0]);
            List<V[]> o = new List<V[]>();
            FitPath(R, true, err, o);
            return o;
        }
    }
}
'@

Add-Type -TypeDefinition $code -ReferencedAssemblies System.Drawing -Language CSharp
# copia da ultima imagem/resultado para a pasta do plugin (cache), para se poder analisar um contorno que saia mal
function GuardarUltimo {
  try {
    $c = if (Test-Path 'C:\EASY\Dados') { 'C:\EASY\Dados\cache' } else { Join-Path $env:USERPROFILE 'OneDrive\Claude Point Pear\cache' }
    if (Test-Path $c) {
      Copy-Item -LiteralPath $In -Destination (Join-Path $c 'trace_ultimo.png') -Force
      if (Test-Path $Out) { Copy-Item -LiteralPath $Out -Destination (Join-Path $c 'trace_ultimo.txt') -Force }
      "In=$In`r`nWidthMm=$WidthMm`r`nHeightMm=$HeightMm`r`nDists=$Dists`r`nRound=$Round`r`nTol=$Tol`r`nThr=$Thr`r`nMode=$Mode`r`nCantos=$Cantos" | Set-Content -LiteralPath (Join-Path $c 'trace_ultimo_param.txt')
    }
  } catch {}
}
if ($Mode -eq 'bleed') { [CutContourTool.Engine]::Bleed($In, $OutPng, $Out, $WidthMm, $HeightMm, $BleedMm, $Thr) } else { [CutContourTool.Engine]::Run($In, $Out, $WidthMm, $HeightMm, $Dists, $Round, $Tol, $Thr, $Cantos) }
if ($Mode -ne 'bleed') { GuardarUltimo }
