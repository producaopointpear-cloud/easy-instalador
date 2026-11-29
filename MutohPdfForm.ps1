# Torna preenchivel a folha de obra do MUTOH: poe caixas de marcar (cruz) e campos de data nas posicoes pedidas.
# Ao marcar a caixa, a data de hoje aparece no campo; ao desmarcar, limpa-se.
# Funciona sobre PDFs simples feitos pelo CorelDRAW (classic xref, 1 pagina): acrescenta uma atualizacao incremental.
# Uso: powershell -File MutohPdfForm.ps1 -Pdf "C:\...\FOLHA.pdf" -Spec "C|MUTOH|184|232|4.6|4.6;D|MUTOH|166|232|25|4.6"
# Spec: tipo|chave|x_mm|y_mm|larg_mm|alt_mm  (mm medidos do canto superior esquerdo da pagina). C = caixa, D = data (mesma chave).
# Se algo nao for como esperado, o PDF original fica como esta (nunca o estraga). Codigo de saida 0 = feito.
param([Parameter(Mandatory = $true)][string]$Pdf, [Parameter(Mandatory = $true)][string]$Spec)
$ErrorActionPreference = 'Stop'
$enc = [Text.Encoding]::GetEncoding(28591)
$inv = [Globalization.CultureInfo]::InvariantCulture
function N([double]$v) { return $v.ToString('0.###', $inv) }
try {
    $bytes = [IO.File]::ReadAllBytes($Pdf)
    $t = $enc.GetString($bytes)
    if ($t.Contains('/AcroForm') -or $t.Contains('/ObjStm')) { exit 3 }

    # trailer e xref anterior
    $si = $t.LastIndexOf('startxref')
    if ($si -lt 0) { exit 4 }
    $prev = [long](($t.Substring($si + 9).Trim() -split '\s+')[0])
    if ($t.Substring($prev, 4) -ne 'xref') { exit 5 }
    $tr = $t.LastIndexOf('trailer')
    $trailer = $t.Substring($tr, $si - $tr)
    $size = [int]([regex]::Match($trailer, '/Size\s+(\d+)').Groups[1].Value)
    $root = [int]([regex]::Match($trailer, '/Root\s+(\d+)\s+0\s+R').Groups[1].Value)
    $info = [regex]::Match($trailer, '/Info\s+\d+\s+0\s+R').Value
    $idm = [regex]::Match($trailer, '/ID\s*\[[^\]]*\]').Value
    if ($size -lt 2 -or $root -lt 1) { exit 6 }

    function GetObj([int]$num) {
        $m = [regex]::Match($t, "(?m)^$num 0 obj\b")
        if (-not $m.Success) { throw "objeto $num nao encontrado" }
        $e = $t.IndexOf('endobj', $m.Index)
        return $t.Substring($m.Index, $e + 6 - $m.Index)
    }
    $catalog = GetObj $root
    $pagesNum = [int]([regex]::Match($catalog, '/Pages\s+(\d+)\s+0\s+R').Groups[1].Value)
    $pagesObj = GetObj $pagesNum
    $kid = [int]([regex]::Match($pagesObj, '/Kids\s*\[\s*(\d+)\s+0\s+R').Groups[1].Value)
    $pageObj = GetObj $kid
    if ($pageObj.Contains('/Annots') -or $pageObj.Contains('stream')) { exit 7 }
    $mb = [regex]::Match($pageObj, '/MediaBox\s*\[\s*([-\d\.]+)\s+([-\d\.]+)\s+([-\d\.]+)\s+([-\d\.]+)\s*\]')
    if (-not $mb.Success) { exit 8 }
    $pageH = [double]::Parse($mb.Groups[4].Value, $inv) - [double]::Parse($mb.Groups[2].Value, $inv)
    $k = 72.0 / 25.4

    # campos pedidos
    $campos = @()
    foreach ($s in ($Spec -split ';')) {
        if ($s.Trim().Length -eq 0) { continue }
        $p = $s.Split('|')
        if ($p.Count -lt 6) { continue }
        $campos += [pscustomobject]@{ Tipo = $p[0]; Chave = $p[1]; X = [double]::Parse($p[2], $inv); Y = [double]::Parse($p[3], $inv); W = [double]::Parse($p[4], $inv); H = [double]::Parse($p[5], $inv) }
    }
    if ($campos.Count -eq 0) { exit 9 }

    # numeracao dos objetos novos
    $next = $size
    $fontNum = $next++
    $formNum = $next++
    $widgets = @()
    $novos = New-Object System.Collections.ArrayList   # @{Num; Texto}
    foreach ($c in $campos) {
        $x1 = $c.X * $k; $x2 = ($c.X + $c.W) * $k
        $y1 = $pageH - ($c.Y + $c.H) * $k; $y2 = $pageH - $c.Y * $k
        $rect = "[$(N $x1) $(N $y1) $(N $x2) $(N $y2)]"
        $w = $x2 - $x1; $h = $y2 - $y1
        if ($c.Tipo -eq 'C') {
            $wn = $next++; $yes = $next++; $off = $next++
            $widgets += $wn
            $js = "var c = event.target.isBoxChecked(0); var f = this.getField('DAT_$($c.Chave)'); if (f) { if (c) { f.value = util.printd('dd/mm/yyyy', new Date()); } else { f.value = ''; } }"
            $js = $js.Replace('\', '\\').Replace('(', '\(').Replace(')', '\)')
            $d = "$wn 0 obj`r`n<< /Type /Annot /Subtype /Widget /FT /Btn /T (CHK_$($c.Chave)) /Rect $rect /F 4 /P $kid 0 R /MK << /BC [0.1 0.1 0.1] /CA (8) >> /AS /Off /V /Off /AP << /N << /Yes $yes 0 R /Off $off 0 R >> >> /AA << /U << /S /JavaScript /JS ($js) >> >> >>`r`nendobj`r`n"
            [void]$novos.Add(@{ Num = $wn; Texto = $d })
            $m = 0.7
            $cs = "q 0.1 0.1 0.1 RG 1 w 1 J $(N $m) $(N $m) m $(N ($w - $m)) $(N ($h - $m)) l S $(N $m) $(N ($h - $m)) m $(N ($w - $m)) $(N $m) l S Q"
            [void]$novos.Add(@{ Num = $yes; Texto = "$yes 0 obj`r`n<< /Type /XObject /Subtype /Form /BBox [0 0 $(N $w) $(N $h)] /Length $($cs.Length) >>`r`nstream`r`n$cs`r`nendstream`r`nendobj`r`n" })
            [void]$novos.Add(@{ Num = $off; Texto = "$off 0 obj`r`n<< /Type /XObject /Subtype /Form /BBox [0 0 $(N $w) $(N $h)] /Length 0 >>`r`nstream`r`n`r`nendstream`r`nendobj`r`n" })
        } else {
            $wn = $next++
            $widgets += $wn
            $fs = [Math]::Min(8, [Math]::Max(5, $h - 2))
            if ($h -gt 15) { $fs = [Math]::Min(12, $h * 0.6) }   # campos maiores (ex.: PRONTO PARA ENTREGA): letra maior
            $d = "$wn 0 obj`r`n<< /Type /Annot /Subtype /Widget /FT /Tx /T (DAT_$($c.Chave)) /Rect $rect /F 4 /P $kid 0 R /DA (/Helv $(N $fs) Tf 0 g) /Q 1 /V () /MK << /BC [0.1 0.1 0.1] /BG [1 1 1] >> >>`r`nendobj`r`n"
            [void]$novos.Add(@{ Num = $wn; Texto = $d })
        }
    }
    $refs = ($widgets | ForEach-Object { "$_ 0 R" }) -join ' '
    [void]$novos.Add(@{ Num = $fontNum; Texto = "$fontNum 0 obj`r`n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>`r`nendobj`r`n" })
    [void]$novos.Add(@{ Num = $formNum; Texto = "$formNum 0 obj`r`n<< /Fields [$refs] /NeedAppearances true /DA (/Helv 0 Tf 0 g) /DR << /Font << /Helv $fontNum 0 R >> >> >>`r`nendobj`r`n" })

    # objetos alterados: pagina (com /Annots) e catalogo (com /AcroForm)
    $pageNovo = $pageObj.Replace('/Type /Page', "/Type /Page`r`n/Annots [$refs]")
    if ($pageNovo -eq $pageObj) { exit 10 }
    $catNovo = $catalog.Replace('/Type /Catalog', "/Type /Catalog`r`n/AcroForm $formNum 0 R")
    if ($catNovo -eq $catalog) { exit 11 }
    [void]$novos.Add(@{ Num = $kid; Texto = ($pageNovo + "`r`n") })
    [void]$novos.Add(@{ Num = $root; Texto = ($catNovo + "`r`n") })

    # escreve o acrescento e a nova tabela xref
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append("`r`n")
    $base = $bytes.Length
    $offs = @{}
    foreach ($o in $novos) {
        $offs[[int]$o.Num] = $base + $sb.Length
        [void]$sb.Append($o.Texto)
    }
    $xrefPos = $base + $sb.Length
    [void]$sb.Append("xref`r`n")
    $nums = $offs.Keys | Sort-Object
    $i = 0
    while ($i -lt $nums.Count) {
        $j = $i
        while ($j + 1 -lt $nums.Count -and $nums[$j + 1] -eq $nums[$j] + 1) { $j++ }
        [void]$sb.Append("$($nums[$i]) $($j - $i + 1)`r`n")
        for ($q = $i; $q -le $j; $q++) { [void]$sb.Append(("{0:D10} 00000 n`r`n" -f [long]$offs[$nums[$q]])) }
        $i = $j + 1
    }
    [void]$sb.Append("trailer`r`n<< /Size $next /Root $root 0 R $info $idm /Prev $prev >>`r`nstartxref`r`n$xrefPos`r`n%%EOF`r`n")

    $saida = $bytes + $enc.GetBytes($sb.ToString())
    $tmp = $Pdf + '.tmp'
    [IO.File]::WriteAllBytes($tmp, $saida)
    Move-Item -Force $tmp $Pdf
    exit 0
} catch {
    exit 1
}
