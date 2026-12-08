Attribute VB_Name = "TraceContorno"
Option Explicit
'==========================================================================
' TRACE - contorno automatico de IMAGENS (algoritmo do CutContour CNC) com pre-visualizacao no Corel
'
'  - SoImagem: o objeto so tem imagens (sem vetores). So nesse caso o Trace e usado/ativado.
'  - TraceCurva: calcula o contorno pela transparencia da imagem (campo de distancia + Bezier com poucos nos).
'    Nao usa o PowerTRACE. Usa o helper CutContourHelper.ps1 (copiado sozinho para %APPDATA%\CorelCutContour).
'  - Configurar: janela com preview no proprio Corel (linha + nos por cima da imagem); mais/menos nos.
'  - CutContourBotao: botao da barra "MUTOH" (cria a linha CutContour da imagem selecionada).
' Objetos com vetores continuam a usar o contorno normal do Corel (SangriaMiras.ContornoDe).
'==========================================================================
Public Const TRACE_TOL_PADRAO As Double = 0.05   ' mm (menos nos = valor maior)
Private Const APP_KEY As String = "CorelCutContour"
Private Const DPI_BASE As Long = 400             ' 400 dpi = 0,064 mm por pixel (definicao do contorno)
Private Const PX_MIN As Long = 800
Private Const PX_MAX As Long = 7500
Private Const ROUND_MM As Double = 0.5           ' raio minimo nos cantos interiores. 06/12 (Pedro): 0,15 fazia lacos nos cantos apertados (bico)
Private Const NOME_PREV As String = "TRACE PREVIEW"
Public EditarSoObjeto As Boolean ' 05/12 19:40: True = editar UM objeto (frmObra pede para agrupar antes do OK)
Public PreviewBleedMm As Double   ' (ja nao e usado no calculo: o corte e sempre da imagem REAL, sem bleed)
Public PreviewBlApMm As Double    ' 06/12 (Pedro): bleed que JA esta aplicado a imagem no desenho (0 = imagem real)
Public PreviewCantoBl As Boolean  ' esse bleed e "esquerda e baixo"
Public CorteBleedMm As Double     ' 06/12 22:55 (Pedro): bleed da imagem esticada; o corte segue a forma real sem sair da imagem esticada
Private Const NOME_MANUAL As String = "EASY_MANUAL"
Public TraceManual As Boolean     ' True: o utilizador editou os nos a mao; o contorno final e a curva guardada (CopiaManual / TomarManual)
Private mPrevCurva As Shape, mPrevMarcas As Shape, mManualShp As Shape
Private mManDx As Double, mManDy As Double
#If VBA7 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Private mPng As String, mTxt As String
' 08/12 (crash do Corel 0xC0000409 nas paginas a escala): com SemPintar = True o Trace NUNCA deixa o Windows
' pintar o ecra a meio do trabalho (sem DoEvents). O SangriaMiras liga-o enquanto faz os planos e os cortes.
Public SemPintar As Boolean
Private mBX As Double, mBY As Double, mBW As Double, mBH As Double
' 07/12 16:00 (Pedro): 0 = ENCOSTADO a imagem (tirado o recuo de 0,5 mm)
Private mPngBl As Double   ' 23:10 Pedro: bleed com que o PNG foi exportado (imagem esticada)
Private mErro As String
Private mZoom As Double, mOX As Double, mOY As Double, mVistaOk As Boolean

Private Function N(ByVal d As Double) As String
    N = Replace(CStr(d), ",", ".")
End Function

Private Function HelperDir() As String
    HelperDir = Environ$("APPDATA") & "\CorelCutContour\"
End Function

' 06/12 21:50 (Pedro: "quero isto arranjado de uma vez por todas"): o Windows passou a nao deixar correr o
' powershell -ExecutionPolicy Bypass -WindowStyle Hidden lancado pelo Corel (nao saia nada: sem corte e sem bleed).
' Agora usa o CutContourHelper.exe (o MESMO motor, compilado, sem PowerShell). So se o .exe faltar e que usa o .ps1.
Private Function CmdHelper() As String
    Dim e As String
    On Error Resume Next
    e = PastaPlugin() & "CutContourHelper.exe"
    If Len(Dir(e)) = 0 Then e = HelperDir() & "CutContourHelper.exe"
    If Len(Dir(e)) > 0 Then
        CmdHelper = """" & e & """"
    Else
        CmdHelper = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & HelperDir() & "CutContourHelper.ps1"""
    End If
End Function

' 06/12 22:00: o Corel NAO esperava que o helper acabasse (o .exe escrevia o resultado depois de o EASY ja ter
' desistido: "sem resultado do helper" e o corte em retangulo). Agora espera ate o ficheiro aparecer (com texto).
Private Function EsperarTxt(ByVal f As String, ByVal seg As Double) As Boolean
    Dim t0 As Double, t As Double
    On Error Resume Next
    t0 = Timer
    Do
        If Len(Dir(f)) > 0 Then
            If FileLen(f) > 0 Then EsperarTxt = True: Exit Function
        End If
        ' 08/12: espera SEM DoEvents (o DoEvents deixava o Corel pintar as paginas enormes a escala e rebentava)
        Sleep 50
        t = Timer: If t < t0 Then t = t + 86400
    Loop While t - t0 < seg
End Function

Private Function PastaPlugin() As String
    If Len(Dir("C:\EASY\Dados\", vbDirectory)) > 0 Then PastaPlugin = "C:\EASY\Dados\": Exit Function
    PastaPlugin = Environ$("USERPROFILE") & "\OneDrive\Claude Point Pear\"
End Function

Public Function UltimoErro() As String
    UltimoErro = mErro
End Function

' O helper vem da pasta do plugin; copia (ou atualiza) para %APPDATA%\CorelCutContour sem INSTALAR.bat
Private Function GarantirHelper() As Boolean
    Dim fn As Variant, o As String, d As String, copiar As Boolean
    On Error Resume Next
    MkDir HelperDir()
    Err.Clear
    For Each fn In Array("CutContourHelper.ps1", "CutContour.xml")
        o = PastaPlugin() & fn: d = HelperDir() & fn
        If Len(Dir(o)) > 0 Then
            copiar = (Len(Dir(d)) = 0)
            If Not copiar Then copiar = (FileDateTime(o) > FileDateTime(d))
            If copiar Then FileCopy o, d
        End If
    Next
    GarantirHelper = (Len(Dir(HelperDir() & "CutContourHelper.ps1")) > 0)
End Function

' --------------------------------------------------------------------------
' So imagem? (bitmap, ou grupo em que tudo o que la esta sao imagens). Com vetores = False.
' --------------------------------------------------------------------------
Public Function SoImagem(ByVal sh As Shape) As Boolean
    Dim r As ShapeRange, i As Long, temBmp As Boolean, temVet As Boolean
    On Error Resume Next
    If sh Is Nothing Then Exit Function
    If sh.Type = cdrBitmapShape Then SoImagem = True: Exit Function
    If sh.Type <> cdrGroupShape Then Exit Function
    Set r = sh.Shapes.FindShapes(, , True)
    If r Is Nothing Then Exit Function
    For i = 1 To r.Count
        Select Case r(i).Type
            Case cdrGroupShape
            Case cdrBitmapShape: temBmp = True
            Case Else: temVet = True
        End Select
    Next i
    SoImagem = (temBmp And Not temVet)
End Function

' Tem alguma imagem (bitmap, ou grupo com bitmaps, mesmo que tenha tambem texto/vetores)? Nesse caso usa-se o algoritmo do CutContour CNC.
Public Function TemImagem(ByVal sh As Shape) As Boolean
    Dim r As ShapeRange
    On Error Resume Next
    If sh Is Nothing Then Exit Function
    If sh.Type = cdrBitmapShape Then TemImagem = True: Exit Function
    If sh.Type <> cdrGroupShape Then Exit Function
    Set r = sh.Shapes.FindShapes(, cdrBitmapShape, True)
    If Not r Is Nothing Then TemImagem = (r.Count > 0)
End Function

Public Sub LimparCache()
    On Error Resume Next
    If Len(mPng) > 0 Then Kill mPng
    If Len(mTxt) > 0 Then Kill mTxt
    mPng = "": mTxt = "": mPngBl = 0
End Sub

' exporta o objeto (50 dpi, fundo transparente) para PNG; guarda a caixa em mBX/mBY/mBW/mBH
Private Function PrepararPng(ByVal src As Shape, Optional ByVal pxMax As Long = 0, Optional ByVal blMm As Double = 0) As Boolean
    Dim doc As Document, ef As ExportFilter, wpx As Long, hpx As Long, dpi As Double, mx As Double
    On Error GoTo Erro
    Set doc = ActiveDocument
    LimparCache
    On Error Resume Next
    src.Page.Activate
    On Error GoTo Erro
    src.GetBoundingBox mBX, mBY, mBW, mBH
    ' 06/12 23:10 (Pedro): PRIMEIRO o bleed - a imagem toda aumentada blMm para cada lado (sem efeitos de cor);
    ' o corte e o contorno DESSA imagem, blMm para dentro (a imagem real ja nao entra).
    If blMm > 0 Then mBX = mBX - blMm: mBY = mBY - blMm: mBW = mBW + 2 * blMm: mBH = mBH + 2 * blMm
    mPngBl = blMm
    mx = mBW: If mBH > mx Then mx = mBH
    If mx < 0.5 Then mErro = "Objeto demasiado pequeno.": Exit Function
    ' resolucao SEMPRE inteira (o Corel arredonda os dpi; um valor fracionario muda a area exportada e desvia o contorno)
    dpi = DPI_BASE
    If mx / 25.4 * dpi < PX_MIN Then dpi = -Int(-(PX_MIN / (mx / 25.4)))      ' objetos pequenos: mais pixeis (dpi inteiro)
    If mx / 25.4 * dpi > PX_MAX Then dpi = Int(PX_MAX / (mx / 25.4)): If dpi < 10 Then dpi = 10
    ' 06/12 19:45: previews pequenos (janela Objeto, preview do Trace) nao precisam de 400 dpi: menos memoria e mais rapido
    If pxMax > 0 Then If mx / 25.4 * dpi > pxMax Then dpi = Int(pxMax / (mx / 25.4)): If dpi < 10 Then dpi = 10
    dpi = CLng(dpi)
    wpx = CLng(mBW / 25.4 * dpi): hpx = CLng(mBH / 25.4 * dpi)
    If wpx < 10 Then wpx = 10
    If hpx < 10 Then hpx = 10
    mPng = Environ$("TEMP") & "\trace_" & Format(Now, "yyyymmdd_hhnnss") & ".png"
    mTxt = Left$(mPng, Len(mPng) - 4) & ".txt"
    ' 06/12 17:55 (Pedro): separar de vez a imagem e o corte. A imagem e copiada SOZINHA para um documento
    ' temporario, numa pagina com a medida exata do objeto, e exporta-se a PAGINA. Assim o PNG corresponde
    ' sempre ao retangulo mBX/mBY/mBW/mBH (a linha nao fica descentrada) e nada mais do desenho entra no calculo.
    ' O helper faz a silhueta (tudo o que nao e transparente = preto) e tira o contorno dela.
    If Not ExportarNaPagina(doc, src, wpx, hpx, dpi) Then
        Dim exS As Shape, dupS As Shape
        On Error Resume Next
        doc.Activate
        On Error GoTo Erro
        Set exS = src
        ' 07/12 (Pedro): com bleed exporta-se uma copia da imagem ESTICADA blMm para cada lado (apagada a seguir)
        If blMm > 0 Then
            Set dupS = src.Duplicate
            dupS.SetBoundingBox mBX, mBY, mBW, mBH, False
            Set exS = dupS
        End If
        exS.CreateSelection
        Set ef = doc.ExportBitmap(mPng, cdrPNG, cdrSelection, cdrRGBColorImage, wpx, hpx, dpi, dpi, _
                                  cdrNormalAntiAliasing, False, True, False, False, cdrCompressionNone)
        ef.Finish
        If Not dupS Is Nothing Then dupS.Delete
    End If
    PrepararPng = (Len(Dir(mPng)) > 0)
    If Not PrepararPng Then mErro = "Nao consegui exportar a imagem."
    Exit Function
Erro:
    mErro = "Exportar: " & Err.Description
End Function

' copia so a imagem para um documento novo, pagina = medida exata do objeto, e exporta a pagina (transparente)
Private Function ExportarNaPagina(ByVal doc As Document, ByVal src As Shape, ByVal wpx As Long, ByVal hpx As Long, ByVal dpi As Double) As Boolean
    Dim td As Document, pg As Page, cp As Shape, ef As ExportFilter
    On Error GoTo Falhou
    Set td = CreateDocument
    td.Unit = cdrMillimeter
    Set pg = td.Pages(1)
    pg.SetSize mBW, mBH
    Set cp = src.CopyToLayer(td.ActiveLayer)
    If cp Is Nothing Then GoTo Falhou
    cp.SetBoundingBox pg.LeftX, pg.BottomY, mBW, mBH, False
    Set ef = td.ExportBitmap(mPng, cdrPNG, cdrCurrentPage, cdrRGBColorImage, wpx, hpx, dpi, dpi, _
                             cdrNormalAntiAliasing, False, True, False, False, cdrCompressionNone)
    ef.Finish
    ExportarNaPagina = (Len(Dir(mPng)) > 0)
Falhou:
    On Error Resume Next
    If Not td Is Nothing Then td.Dirty = False: td.Close
    doc.Activate
    doc.Unit = cdrMillimeter
End Function

' corre o helper (PowerShell). Devolve "" se correu
Private Function RodarHelper(ByVal lead As Double, ByVal tol As Double) As String
    Dim cmd As String
    On Error Resume Next
    Kill mTxt
    On Error GoTo 0
    ' 07/12 16:05 (Pedro: "0 e encostado; o que acaba em bico acaba em bico"): CorteReal.exe - linha na borda exata,
    ' bicos em bico, sem arredondar cantos. Se faltar, usa o helper antigo.
    Dim crx As String
    crx = PastaPlugin() & "CorteReal.exe"
    If Len(Dir(crx)) > 0 Then cmd = """" & crx & """" Else cmd = CmdHelper()
    cmd = cmd & _
          " -In """ & mPng & """ -Out """ & mTxt & """" & _
          " -WidthMm " & N(mBW) & " -HeightMm " & N(mBH) & _
          " -Dists """ & ";" & N(lead - mPngBl) & """ -Round " & N(ROUND_MM) & " -Tol " & N(tol) & " -Cantos vivos"  ' 23:05 Pedro "tudo mal": corte = so a imagem real (sem -StretchMm)
    On Error Resume Next
    Err.Clear
    CreateObject("WScript.Shell").Run cmd, 0, True
    If Err.Number <> 0 Then RodarHelper = "nao consegui arrancar o PowerShell (memoria?): " & Err.Description: Exit Function
    If EsperarTxt(mTxt, 120) Then Exit Function
    ' nao saiu nada: repete com a saida do PowerShell guardada, para o log dizer PORQUE falhou
    RodarHelper = DiagnosticoHelper(cmd)
End Function

' Corre outra vez o mesmo comando, agora com o que o PowerShell escrever (erros incluidos) a ir
' para um ficheiro, e devolve isso. So corre quando a primeira tentativa ja falhou.
Private Function DiagnosticoHelper(ByVal cmd As String) As String
    Dim lg As String, ps As String, s As String, f As Integer, lin As String, n As Long
    Dim q As String, c2 As String
    On Error Resume Next
    q = Chr$(34)
    ps = HelperDir() & "CutContourHelper.ps1"
    If Len(Dir(ps)) = 0 Then
        DiagnosticoHelper = "falta o helper em " & ps & " (nao foi copiado da pasta do plugin)."
        Exit Function
    End If
    lg = Left$(mPng, Len(mPng) - 4) & "_ps.txt"
    Kill lg
    c2 = "cmd.exe /c " & q & cmd & " > " & q & q & lg & q & q & " 2>&1" & q
    CreateObject("WScript.Shell").Run c2, 0, True
    If EsperarTxt(mTxt, 60) Then Exit Function      ' a segunda tentativa resultou
    If Len(Dir(lg)) > 0 Then
        f = FreeFile
        Open lg For Input As #f
        Do While Not EOF(f) And n < 6
            Line Input #f, lin
            lin = Trim$(lin)
            If Len(lin) > 0 Then
                If Len(s) > 0 Then s = s & " | "
                s = s & lin
                n = n + 1
            End If
        Loop
        Close #f
    End If
    If Len(s) = 0 Then
        DiagnosticoHelper = "o helper nao escreveu mensagem nenhuma (" & cmd & "), por isso parece estar a ser bloqueado (politica de execucao ou antivirus)."
    Else
        DiagnosticoHelper = "o PowerShell respondeu: " & Left$(s, 400)
    End If
End Function

' acrescenta os segmentos Bezier ao subpath e fecha-o (igual ao CutContour CNC)
Private Sub FlushLoop(sp As SubPath, segs As Collection)
    ' 07/12 17:10 (Pedro: espinhos e linhas cruzadas nos buracos pequenos): o Corel, ao juntar segmentos e ao
    ' fechar o laco, mexe sozinho nas alavancas dos nos vizinhos. Agora: cria os segmentos, fecha, poe TODOS os
    ' nos em bico (nao mexem uns nos outros) e volta a por as alavancas EXATAS de cada segmento, encontrado pelo
    ' no onde comeca (ou acaba, se o Corel o tiver invertido).
    Dim i As Long, p As Variant, n As Long
    If sp Is Nothing Or segs Is Nothing Then Exit Sub
    n = segs.Count
    If n = 0 Then Set sp = Nothing: Set segs = Nothing: Exit Sub
    Dim sx() As Double, sy() As Double
    ReDim sx(1 To n): ReDim sy(1 To n)
    On Error Resume Next
    sx(1) = sp.StartNode.PositionX: sy(1) = sp.StartNode.PositionY
    On Error GoTo 0
    For i = 1 To n
        p = segs(i)
        If i < n Then
            If p(0) = "L" Then
                sx(i + 1) = mBX + Val(p(1)): sy(i + 1) = mBY + mBH - Val(p(2))
            Else
                sx(i + 1) = mBX + Val(p(5)): sy(i + 1) = mBY + mBH - Val(p(6))
            End If
        End If
    Next
    ' 17:25: o Closed do Corel NAO acrescenta um segmento: junta o ULTIMO no ao primeiro. Por isso acrescentam-se
    ' TODOS os segmentos (o ultimo acaba no ponto de partida) e so depois se fecha.
    For i = 1 To n
        p = segs(i)
        If p(0) = "L" Then          ' reta verdadeira (sem alavancas)
            sp.AppendLineSegment mBX + Val(p(1)), mBY + mBH - Val(p(2))
        Else
            sp.AppendCurveSegment2 mBX + Val(p(5)), mBY + mBH - Val(p(6)), _
                                   mBX + Val(p(1)), mBY + mBH - Val(p(2)), _
                                   mBX + Val(p(3)), mBY + mBH - Val(p(4))
        End If
    Next
    sp.Closed = True
    On Error Resume Next
    Dim nd As Object, sg As Segment, k As Long, j As Long, ax As Double, ay As Double, bx As Double, by As Double
    For Each nd In sp.Nodes
        nd.Type = cdrCuspNode
    Next nd
    For k = 1 To sp.Segments.Count
        Set sg = sp.Segments(k)
        ax = sg.StartNode.PositionX: ay = sg.StartNode.PositionY
        bx = sg.EndNode.PositionX: by = sg.EndNode.PositionY
        ' 17:35: o segmento j certo e o que comeca E acaba mais perto destes nos (sem tolerancia fixa;
        ' antes, quando a posicao nao batia ao 0,0005 mm, ia buscar as alavancas do segmento seguinte)
        Dim melhor As Long, dm As Double, dd As Double, ex As Double, ey As Double
        melhor = 0: dm = 1E+30
        For j = 1 To n
            If j < n Then ex = sx(j + 1): ey = sy(j + 1) Else ex = sx(1): ey = sy(1)
            dd = Abs(sx(j) - ax) + Abs(sy(j) - ay) + Abs(ex - bx) + Abs(ey - by)
            If dd < dm Then dm = dd: melhor = j
        Next j
        If Abs(ax - bx) + Abs(ay - by) < 0.0005 Then
            sg.Type = cdrLineSegment                ' segmento de comprimento 0
        ElseIf melhor > 0 And dm < 0.05 Then
            p = segs(melhor)
            If p(0) = "L" Then
                sg.Type = cdrLineSegment
            Else
                sg.Type = cdrCurveSegment
                sg.StartingControlPointX = mBX + Val(p(1)): sg.StartingControlPointY = mBY + mBH - Val(p(2))
                sg.EndingControlPointX = mBX + Val(p(3)): sg.EndingControlPointY = mBY + mBH - Val(p(4))
            End If
        End If
    Next k
    On Error GoTo 0
    Set sp = Nothing: Set segs = Nothing
End Sub

' le o resultado do helper e devolve a curva (Nothing se falhou; mErro explica)
Private Function LerCurva(ByVal doc As Document) As Curve
    Dim crv As Curve, sp As SubPath, segs As Collection
    Dim f As Integer, ln As String, p() As String, tem As Boolean, falhou As Boolean
    On Error GoTo Erro
    Set crv = Application.CreateCurve(doc)
    f = FreeFile
    Open mTxt For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        ln = Trim$(ln)
        If Len(ln) > 0 Then
            p = Split(ln, " ")
            Select Case p(0)
            Case "ERROR"
                If InStr(ln, "NOTRANSPARENCY") > 0 Then mErro = "NOTRANSP" Else mErro = Mid$(ln, 7)
                falhou = True
                Exit Do
            Case "LOOP"
                FlushLoop sp, segs
            Case "M"
                FlushLoop sp, segs
                Set sp = crv.CreateSubPath(mBX + Val(p(1)), mBY + mBH - Val(p(2)))
                Set segs = New Collection
                tem = True
            Case "C", "L"
                If Not segs Is Nothing Then segs.Add p
            Case "END"
                FlushLoop sp, segs
            End Select
        End If
    Loop
    Close #f
    If falhou Then Exit Function
    FlushLoop sp, segs
    If Not tem Then mErro = "Nao foi possivel calcular o contorno.": Exit Function
    Set LerCurva = crv
    Exit Function
Erro:
    mErro = "Ler resultado: " & Err.Description
    On Error Resume Next
    Close #f
End Function

' --------------------------------------------------------------------------
' Contorno da imagem 'src' a 'lead' mm (positivo = para fora, negativo = para dentro), tolerancia 'tol' mm.
' Cria a curva na camada 'lyr' e devolve-a (Nothing se falhar; UltimoErro diz porque).
' reutilizar = True: usa o PNG ja exportado (preview: so muda a tolerancia).
' --------------------------------------------------------------------------
Public Function TraceCurva(ByVal src As Shape, ByVal lead As Double, ByVal tol As Double, ByVal lyr As Layer, _
                           Optional ByRef nNos As Long, Optional ByVal reutilizar As Boolean = False) As Shape
    Dim doc As Document, un As cdrUnit, crv As Curve, s As Shape, r As String
    mErro = "": nNos = 0
    If tol <= 0 Then tol = TRACE_TOL_PADRAO
    If Not GarantirHelper() Then mErro = "Nao encontrei o CutContourHelper.ps1 (pasta Claude Point Pear).": Exit Function
    Set doc = ActiveDocument
    un = doc.Unit
    doc.Unit = cdrMillimeter
    On Error GoTo Erro
    If Not reutilizar Or Len(mPng) = 0 Or mPngBl <> 0 Then
        ' 07/12 (Pedro, opcao 2): o corte e SEMPRE o da imagem REAL, colado ao desenho
        If Not PrepararPng(src, 0, 0) Then GoTo Fim
    End If
    r = RodarHelper(lead, tol)
    If Len(r) > 0 Then mErro = r: GoTo Fim
    Set crv = LerCurva(doc)
    If crv Is Nothing Then GoTo Fim
    Set s = lyr.CreateCurve(crv)
    nNos = s.Curve.Nodes.Count
    Set TraceCurva = s
    GoTo Fim
Erro:
    mErro = Err.Description
Fim:
    On Error Resume Next
    doc.Unit = un
End Function

' --------------------------------------------------------------------------
' BLEED verdadeiro da imagem (so imagem com transparencia): prolonga as cores das bordas para fora 'bleed' mm,
' sem esticar a imagem. Devolve a imagem do bleed (para ficar por baixo da original) ou Nothing
' (sem transparencia / falhou: o chamador usa o metodo antigo).
' --------------------------------------------------------------------------
Public Function CriarBleedImagem(ByVal src As Shape, ByVal bleed As Double, ByVal lyr As Layer, Optional ByVal modo As String = "bleed", Optional ByVal pxMax As Long = 0) As Shape
    Dim doc As Document, un As cdrUnit, cmd As String, outPng As String, f As Integer, ln As String, p() As String
    Dim pad As Long, mx As Double, my As Double, bl As Shape, x As Double, y As Double, w As Double, h As Double
    Dim ifl As ImportFilter
    mErro = ""
    If bleed <= 0 Then Exit Function
    If Not GarantirHelper() Then mErro = "helper nao instalado": Exit Function
    Set doc = ActiveDocument
    un = doc.Unit: doc.Unit = cdrMillimeter
    On Error GoTo Fim
    If Not PrepararPng(src, pxMax) Then mErro = "PrepararPng: " & mErro: GoTo Fim
    outPng = Left$(mPng, Len(mPng) - 4) & "_bleed.png"
    On Error Resume Next
    Kill mTxt: Kill outPng
    On Error GoTo Fim
    ' 07/12 (Pedro, opcao 2): bleed = a imagem fica igual e as cores da borda sao puxadas para fora (BleedBorda.exe)
    Dim bb As String
    bb = PastaPlugin() & "BleedBorda.exe"
    If modo = "estender" And Len(Dir(bb)) > 0 Then
        cmd = """" & bb & """" & " -In """ & mPng & """ -Out """ & mTxt & """ -OutPng """ & outPng & """" & _
              " -WidthMm " & N(mBW) & " -HeightMm " & N(mBH) & " -BleedMm " & N(bleed)
    Else
    cmd = CmdHelper() & _
          " -Mode " & modo & " -In """ & mPng & """ -Out """ & mTxt & """ -OutPng """ & outPng & """" & _
          " -WidthMm " & N(mBW) & " -HeightMm " & N(mBH) & " -BleedMm " & N(bleed) & " -Dists "";0"""
    End If
    Err.Clear
    On Error Resume Next
    CreateObject("WScript.Shell").Run cmd, 0, True
    If Err.Number <> 0 Then mErro = "nao consegui arrancar o PowerShell: " & Err.Description: GoTo Fim
    On Error GoTo Fim
    If Not EsperarTxt(mTxt, 90) Then mErro = "sem resultado do helper (" & modo & ")": GoTo Fim
    f = FreeFile
    Open mTxt For Input As #f
    Line Input #f, ln
    Close #f
    p = Split(Trim$(ln), " ")
    If p(0) <> "OK" Or Len(Dir(outPng)) = 0 Then mErro = ln: GoTo Fim
    pad = CLng(p(1)): mx = Val(p(4)): my = Val(p(5))
    ' importa o PNG de bleed para a camada (metodos alternativos conforme a versao do Corel)
    Dim lo As Object, so As Object, n0 As Long
    Set lo = lyr
    lyr.Activate
    n0 = lyr.Shapes.Count
    Dim eImp As String
    On Error Resume Next
    lyr.Import outPng
    If Err.Number <> 0 Then eImp = "Import: " & Err.Number & " " & Err.Description
    If Not SemPintar Then DoEvents      ' 08/12: a meio dos planos nao deixa o Corel pintar
    Err.Clear
    Set bl = Nothing
    Set bl = ActiveShape
    On Error GoTo Fim
    If lyr.Shapes.Count <= n0 Then Set bl = Nothing
    If bl Is Nothing Then mErro = "import falhou (" & eImp & ") n=" & lyr.Shapes.Count & "/" & n0: GoTo Fim
    bl.SetSize mBW + 2 * pad * mx, mBH + 2 * pad * my
    bl.GetBoundingBox x, y, w, h
    bl.Move (mBX - pad * mx) - x, (mBY - pad * my) - y
    Set CriarBleedImagem = bl
Fim:
    If Err.Number <> 0 Then mErro = Err.Description
    On Error Resume Next
    If Len(outPng) > 0 Then Kill outPng
    doc.Unit = un
End Function

' 06/12 18:50 (Pedro): BLEED DAS IMAGENS = a propria imagem estendida 'bleed' mm a toda a volta do corte (a zona
' da borda estica-se para fora; o miolo nao mexe; uma so imagem, sem copias por tras). Troca a imagem 's' pela
' imagem estendida (mesmo centro, mesma camada e ordem) e apaga 's'. Devolve Nothing se nao der (fica 's').
Public Function EstenderImagem(ByVal s As Shape, ByVal bleed As Double, Optional ByVal pxMax As Long = 0) As Shape
    Dim e As Shape, nm As String
    On Error GoTo Fim
    If bleed <= 0 Then Exit Function
    If Not SoImagem(s) Then Exit Function
    nm = s.Name
    Set e = CriarBleedImagem(s, bleed, s.Layer, "estender", pxMax)
    LimparCache
    If e Is Nothing Then Exit Function          ' o motivo fica em mErro (UltimoErro)
    e.OrderFrontOf s
    If Len(nm) > 0 Then e.Name = nm
    s.Delete
    Set EstenderImagem = e
    Exit Function
Fim:
    On Error Resume Next
    mErro = "estender imagem: " & Err.Description
    If Not e Is Nothing Then e.Delete
    Set EstenderImagem = Nothing
End Function

' --------------------------------------------------------------------------
' PREVIEW no proprio Corel: linha magenta + quadrados azuis nos nos, numa camada temporaria
' --------------------------------------------------------------------------
Public Sub LimparPreview()
    Dim pg As Page, L As Layer, achou As Layer
    On Error Resume Next
    Set mPrevCurva = Nothing: Set mPrevMarcas = Nothing
    For Each pg In ActiveDocument.Pages
        Set achou = Nothing
        For Each L In pg.Layers
            If L.Name = NOME_PREV Then Set achou = L: Exit For
        Next L
        If Not achou Is Nothing Then achou.Delete
    Next pg
End Sub

Public Sub PreviewDesenhar(ByVal src As Shape, ByVal lead As Double, ByVal tol As Double, ByRef nNos As Long, ByRef erro As String)
    Dim lyr As Layer, s As Shape, m As Shape, cm As Curve, sp As SubPath, nds As Object
    Dim i As Long, x As Double, y As Double, h As Double, mx As Double, lw As Double, un As cdrUnit
    Dim doc As Document
    On Error GoTo Erro
    erro = "": nNos = 0
    Set doc = ActiveDocument
    un = doc.Unit: doc.Unit = cdrMillimeter
    LimparPreview
    Set lyr = src.Page.CreateLayer(NOME_PREV)
    lyr.Printable = False
    ' com bleed: o contorno e calculado na imagem ESTICADA (tal como vai impressa) e recua o bleed - igual ao trabalho final
    ' (SangriaMiras: refCnt esticado + LeadDe - bleed). Assim o preview coincide com o corte que sai.
    ' A copia esticada so passa para a camada do preview DEPOIS do calculo: essa camada nao imprime e o Corel nao exporta
    ' o que nela esta (o helper recebia uma imagem vazia: "O parametro nao e valido").
    Dim blp As Shape, bx As Double, by As Double, bw As Double, bh As Double
    Dim trSrc As Shape, trLead As Double
    ' 06/12 (Pedro): o corte e SEMPRE o da imagem REAL (medida antes do bleed). O bleed e outra coisa
    ' (pode esticar sem proporcao) e nao entra no calculo do corte.
    Set trSrc = src: trLead = lead
    If PreviewBlApMm > 0 Then
        On Error Resume Next
        Set blp = CopiaReal(src, PreviewBlApMm, PreviewCantoBl, 3)
        If Not blp Is Nothing Then Set trSrc = blp
        Err.Clear
        On Error GoTo Erro
        doc.Unit = cdrMillimeter
    End If
    CorteBleedMm = 0: If PreviewBlApMm <= 0 And Not PreviewCantoBl Then CorteBleedMm = PreviewBleedMm
    Set s = TraceCurva(trSrc, trLead, tol, lyr, nNos, True)
    CorteBleedMm = 0
    If Not blp Is Nothing Then
        ' a copia esticada so serve para o calculo: apaga-se logo (ficava uma 2.a imagem por cima da original, desviada)
        On Error Resume Next
        blp.Delete
        Set blp = Nothing
        Err.Clear
        On Error GoTo Erro
    End If
    If s Is Nothing Then
        erro = UltimoErro()
        LimparPreview
        GoTo Fim
    End If
    ' 06/12 (Pedro): o preview MOSTRA a imagem aumentada com o bleed (a mesma imagem, so esticada, sem efeitos),
    ' por baixo da linha - igual ao que vai impresso. O corte continua a ser o da imagem real (calculado acima).
    ' 06/12 (Pedro): o Trace e SO o corte, sobre a imagem real (uma so imagem). O bleed ve-se depois, no preview.
    ' 06/12 17:20 (Pedro): no Trace quer VER a imagem esticada com o bleed (a linha continua a ser da imagem real)
    If PreviewBlApMm <= 0 And PreviewBleedMm > 0 Then MostrarBleedPreview src, lyr, s
    mx = mBW: If mBH > mx Then mx = mBH
    lw = 0.1     ' 07/12 (Pedro): linha mais fina para se ver melhor (era 0,35)
    h = mx / 1800: If h < 0.12 Then h = 0.12
    If h > 0.6 Then h = 0.6
    s.Fill.ApplyNoFill
    s.Outline.SetProperties Width:=lw
    s.Outline.Color.CopyAssign CreateRGBColor(255, 0, 128)
    Set nds = s.Curve.Nodes
    Set cm = Application.CreateCurve(doc)
    For i = 1 To nds.Count
        x = nds(i).PositionX: y = nds(i).PositionY
        Set sp = cm.CreateSubPath(x - h, y - h)
        sp.AppendLineSegment x + h, y - h
        sp.AppendLineSegment x + h, y + h
        sp.AppendLineSegment x - h, y + h
        sp.Closed = True
    Next i
    Set m = lyr.CreateCurve(cm)
    m.Fill.ApplyUniformFill CreateRGBColor(0, 90, 255)
    m.Outline.SetNoOutline
    Set mPrevCurva = s: Set mPrevMarcas = m
    ActiveWindow.Refresh
    GoTo Fim
Erro:
    erro = Err.Description
Fim:
    On Error Resume Next
    If Not blp Is Nothing Then blp.Delete          ' nunca deixa a copia esticada no desenho
    doc.Unit = un
End Sub

' 06/12 (Pedro): copia da imagem aumentada PreviewBleedMm para cada lado (esticada, como na impressao; com
' "esquerda e baixo" cresce o bleed a esquerda e em baixo e 3 mm a direita e em cima). Fica na camada do preview
' (nao imprime, apaga-se com o preview), bloqueada e por baixo da linha magenta.
Private Sub MostrarBleedPreview(ByVal src As Shape, ByVal lyr As Layer, ByVal linha As Shape)
    Dim d As Shape, x As Double, y As Double, w As Double, h As Double, l As Double, r As Double
    On Error GoTo Fim
    If Not SoImagem(src) Then Exit Sub
    ' 06/12 18:50 (Pedro): o bleed e a propria imagem estendida 3 mm a toda a volta do corte (as pontas das folhas
    ' e o bico ja nao ficam cortados). So se nao der, fica a imagem esticada como antes.
    If Not PreviewCantoBl Then
        Set d = CriarBleedImagem(src, PreviewBleedMm, lyr, "estender", 3000)
        If Not d Is Nothing Then
            d.OrderBackOf linha
            d.Locked = True
            Exit Sub
        End If
    End If
    src.GetBoundingBox x, y, w, h, False
    l = PreviewBleedMm: r = PreviewBleedMm
    If PreviewCantoBl Then r = 3
    Set d = src.Duplicate(0, 0)
    d.MoveToLayer lyr
    d.SetBoundingBox x - l, y - l, w + l + r, h + l + r, False
    d.OrderBackOf linha
    d.Locked = True
    ' 06/12 17:20 (Pedro): ve-se so a imagem esticada (por cima da real, debaixo da linha), sem transparencia
    Exit Sub
Fim:
    On Error Resume Next
    If Not d Is Nothing Then d.Delete
End Sub

' enquadra o objeto na janela do Corel e guarda a vista para repor depois
Public Sub PrepararVista(ByVal src As Shape)
    On Error Resume Next
    mVistaOk = False
    mZoom = ActiveWindow.ActiveView.Zoom
    mOX = ActiveWindow.ActiveView.OriginX: mOY = ActiveWindow.ActiveView.OriginY
    mVistaOk = (Err.Number = 0)
    Err.Clear
    ActiveWindow.ActiveView.ToFitShape src
    If Err.Number <> 0 Then Err.Clear: src.CreateSelection: ActiveWindow.ActiveView.ToFitSelection
    ActiveWindow.Refresh
End Sub

Public Sub ReporVista()
    ' a vista fica enquadrada no objeto (repor o zoom/origem deixava a janela fora do desenho)
    On Error Resume Next
    ActiveWindow.Refresh
End Sub

' Janela do Trace. Devolve True se carregou em Aplicar; lead e tol devolvem os valores escolhidos.
' pedirDist = True: a janela mostra tambem a distancia (mm) ao objeto.
' Mostra o rolo (ultima pagina) no proprio Corel, com os comandos do Corel; a janelinha tem o botao para voltar a ficha
' Preview com edicao: mostra o desenho no Corel e o quadrado pequeno (preto/amarelo) no canto inferior direito, com OK / Cancelar.
' Devolve False so quando o utilizador carrega mesmo em Cancelar (quem chama e que desfaz); em qualquer outro caso devolve True,
' para que uma falha da janela nunca desfaca o trabalho nem deixe a ficha sem aparecer.
Public Function EditarNoCorel(Optional ByVal rolo As Boolean = True) As Boolean
    Dim f As frmObra
    EditarNoCorel = True
    On Error Resume Next
    If rolo Then
        ActiveDocument.Pages(ActiveDocument.Pages.Count).Activate
        ActiveWindow.ActiveView.ToFitPage
    End If
    ActiveWindow.Refresh
    SangriaMiras.EditarModo = True
    EditarSoObjeto = Not rolo      ' 05/12 19:40: editar um objeto -> a janela pede para agrupar antes do OK
    Set f = New frmObra
    Err.Clear
    f.Show vbModeless
    If Err.Number <> 0 Then
        Err.Clear
        f.Show                                 ' o Corel nao aceitou a janela solta: mostra-a normal (a ficha volta sempre)
    Else
        Do While f.Visible
            DoEvents
            Sleep 30
        Loop
    End If
    EditarNoCorel = Not f.CancelouE
    Unload f
    SangriaMiras.EditarModo = False
End Function

Public Sub VerRolo(Optional ByVal rolo As Boolean = True)
    Dim f As frmTrace
    On Error Resume Next
    If rolo Then
        ActiveDocument.Pages(ActiveDocument.Pages.Count).Activate
        ActiveWindow.ActiveView.ToFitPage
    End If
    ActiveWindow.Refresh
    Set f = New frmTrace
    f.PrepararVer
    f.Show vbModeless
    If Err.Number <> 0 Then
        Err.Clear
        f.Show
    Else
        Do While f.Visible
            DoEvents
            Sleep 30
        Loop
    End If
    Unload f
End Sub

' --------------------------------------------------------------------------
' EDICAO MANUAL DOS NOS: o utilizador pode mexer nos nos da linha magenta com a ferramenta Shape (F10) do Corel.
' Ao carregar em Aplicar, essa curva (ja editada) passa a ser o contorno de corte, em vez de ser recalculada.
' --------------------------------------------------------------------------
' tira os quadrados azuis (tapavam a linha) e seleciona a linha de contorno
Public Function EditarNosAMao() As Boolean
    Dim nm As String
    On Error Resume Next
    If mPrevCurva Is Nothing Then Exit Function
    nm = mPrevCurva.Name
    If Err.Number <> 0 Then Err.Clear: Exit Function
    If Not mPrevMarcas Is Nothing Then mPrevMarcas.Delete
    Set mPrevMarcas = Nothing
    Err.Clear
    mPrevCurva.CreateSelection
    EditarNosAMao = (Err.Number = 0)
    ' passa logo para a ferramenta Forma (a 2.a da barra da esquerda, F10): os nos da linha CNC editam-se diretamente.
    ' 1.o pela API do Corel (nao depende do foco do teclado); se falhar, F10 com o foco no Corel
    SangriaMiras.FocoCorel
    Err.Clear
    Application.ActiveTool = cdrToolNodeEdit
    If Err.Number <> 0 Or Application.ActiveTool <> cdrToolNodeEdit Then
        Err.Clear
        SendKeys "{F10}", True      ' F10 = ferramenta Forma do Corel
        DoEvents
    End If
    ' seleciona TODOS os nos da linha: assim o "Reduzir nos" da barra de propriedades da Forma fica logo ativo
    Err.Clear
    mPrevCurva.Curve.Nodes.All.CreateSelection
    Err.Clear
    ActiveWindow.Refresh
End Function

' Reta <-> curva escolhendo o segmento com um clique no desenho (o cursor fica em cruz; Esc cancela).
' Devolve 1 se mudou, 0 se cancelou / nao acertou na linha, -1 se falhou.
Public Function MudarSegmentoClique(ByVal curva As Boolean) As Long
    Dim doc As Document, od As Object, un As cdrUnit, x As Double, y As Double, sh As Long, r As Long
    Dim sg As Object, best As Object, bd As Double, k As Long, px As Double, py As Double, d As Double, off As Double
    MudarSegmentoClique = -1
    On Error Resume Next
    If mPrevCurva Is Nothing Then Exit Function
    Set doc = ActiveDocument: Set od = doc
    un = doc.Unit: doc.Unit = cdrMillimeter
    SangriaMiras.FocoCorel
    Err.Clear
    r = od.GetUserClick(x, y, sh, 30, False, 0)
    If Err.Number <> 0 Then GoTo Fim
    If r <> 0 Then MudarSegmentoClique = 0: GoTo Fim
    ' segmento mais perto do clique (amostras ao longo de cada segmento)
    bd = 1E+30
    For Each sg In mPrevCurva.Curve.Segments
        For k = 0 To 20
            Err.Clear
            sg.GetPointPositionAt px, py, k / 20, cdrRelativeSegmentOffset
            If Err.Number = 0 Then
                d = (px - x) ^ 2 + (py - y) ^ 2
                If d < bd Then bd = d: Set best = sg
            End If
        Next k
    Next sg
    If best Is Nothing Then
        Err.Clear
        Set best = mPrevCurva.Curve.FindSegmentAtPoint(x, y, off, 5)
    End If
    If best Is Nothing Then MudarSegmentoClique = 0: GoTo Fim
    If bd < 1E+30 And Sqr(bd) > 15 Then MudarSegmentoClique = 0: GoTo Fim     ' clique longe da linha (mais de 15 mm)
    Err.Clear
    If curva = (best.Type = cdrCurveSegment) Then MudarSegmentoClique = -2: GoTo Fim   ' ja e assim
    If curva Then best.Type = cdrCurveSegment Else best.Type = cdrLineSegment
    If Err.Number <> 0 Then GoTo Fim
    MudarSegmentoClique = 1
    ' deixa a Forma ativa e o no do fim do segmento escolhido, para puxar logo as alavancas
    Err.Clear
    Application.ActiveTool = cdrToolNodeEdit
    mPrevCurva.CreateSelection
    best.EndNode.CreateSelection
    ActiveWindow.Refresh
Fim:
    doc.Unit = un
End Function

' Tipo de no: 1 = suave (Smooth), 2 = simetrico (Symmetrical), 3 = em bico (Cusp).
' Usa os nos escolhidos com a Forma; se nao houver (ou a linha toda), pede um clique no no a mudar.
' Num no suave/simetrico os segmentos dos dois lados passam a curva (uma reta nao pode ser suave).
' Devolve quantos nos mudaram (0 = nada, -1 = falhou).
Public Function MudarNo(ByVal tipo As Long) As Long
    Dim sel As Object, nd As Object, n As Long, lista As New Collection
    Dim doc As Document, od As Object, un As cdrUnit, x As Double, y As Double, sh As Long, r As Long
    Dim best As Object, bd As Double, d As Double
    MudarNo = -1
    On Error Resume Next
    If mPrevCurva Is Nothing Then Exit Function
    Set doc = ActiveDocument: Set od = doc
    un = doc.Unit: doc.Unit = cdrMillimeter
    Set sel = mPrevCurva.Curve.Selection
    If Not sel Is Nothing Then
        If sel.Count > 0 And sel.Count < mPrevCurva.Curve.Nodes.Count Then
            For Each nd In sel
                lista.Add nd
            Next nd
        End If
    End If
    If lista.Count = 0 Then
        SangriaMiras.FocoCorel
        Err.Clear
        r = od.GetUserClick(x, y, sh, 30, False, 0)
        If Err.Number <> 0 Then GoTo Fim
        If r <> 0 Then MudarNo = 0: GoTo Fim
        bd = 1E+30
        For Each nd In mPrevCurva.Curve.Nodes
            d = (nd.PositionX - x) ^ 2 + (nd.PositionY - y) ^ 2
            If d < bd Then bd = d: Set best = nd
        Next nd
        If best Is Nothing Or Sqr(bd) > 15 Then MudarNo = 0: GoTo Fim
        lista.Add best
    End If
    For Each nd In lista
        Err.Clear
        If tipo <> 3 Then
            If Not nd.PrevSegment Is Nothing Then If nd.PrevSegment.Type <> cdrCurveSegment Then nd.PrevSegment.Type = cdrCurveSegment
            If Not nd.NextSegment Is Nothing Then If nd.NextSegment.Type <> cdrCurveSegment Then nd.NextSegment.Type = cdrCurveSegment
        End If
        Err.Clear
        Select Case tipo
            Case 1: nd.Type = cdrSmoothNode
            Case 2: nd.Type = cdrSymmetricalNode
            Case Else: nd.Type = cdrCuspNode
        End Select
        If Err.Number = 0 Then n = n + 1
    Next nd
    MudarNo = n
    Err.Clear
    Application.ActiveTool = cdrToolNodeEdit
    mPrevCurva.CreateSelection
    If lista.Count = 1 Then lista(1).CreateSelection
    ActiveWindow.Refresh
Fim:
    doc.Unit = un
End Function

' Segmentos dos nos escolhidos com a Forma: 0 = nada (ou a linha toda), 1 = so retas, 2 = so curvas, 3 = misturado
Public Function EstadoSegmentos() As Long
    Dim sel As Object, nd As Object, temR As Boolean, temC As Boolean
    On Error Resume Next
    If mPrevCurva Is Nothing Then Exit Function
    Set sel = mPrevCurva.Curve.Selection
    If sel Is Nothing Then Exit Function
    If sel.Count = 0 Or sel.Count >= mPrevCurva.Curve.Nodes.Count Then Exit Function
    For Each nd In sel
        If Not nd.Segment Is Nothing Then
            If nd.Segment.Type = cdrCurveSegment Then temC = True Else temR = True
        End If
    Next nd
    If temR And temC Then
        EstadoSegmentos = 3
    ElseIf temC Then
        EstadoSegmentos = 2
    ElseIf temR Then
        EstadoSegmentos = 1
    End If
End Function

' tira a selecao dos nos (a linha continua selecionada com a Forma), para o utilizador escolher o segmento
Public Sub SelecionarNenhumNo()
    On Error Resume Next
    If mPrevCurva Is Nothing Then Exit Sub
    mPrevCurva.CreateSelection
    ActiveWindow.Refresh
End Sub

' "Reduzir nos" do Corel (a mesma funcao da barra da ferramenta Forma), aplicado a linha magenta.
' Com a janela do Trace aberta a macro esta a correr e o Corel nao deixa usar a barra de cima; por isso o botao esta na janela.
' Cada clique reduz mais. Devolve o numero de nos que ficaram (-1 se falhou).
Public Function ReduzirNos(ByVal passo As Long) As Long
    Dim un As cdrUnit, marg As Double
    ReduzirNos = -1
    On Error GoTo Fim
    If mPrevCurva Is Nothing Then Exit Function
    un = ActiveDocument.Unit: ActiveDocument.Unit = cdrMillimeter
    marg = 0.03 * passo: If marg > 0.3 Then marg = 0.3   ' o AutoReduce do Corel com margens grandes fazia bicos e laços nas curvas grandes (pega da mala)
    Dim nr As Object                 ' sem tipo: se uma versao do Corel nao tiver AutoReduce, falha so aqui (nao impede o resto de compilar)
    Set nr = mPrevCurva.Curve.Nodes.All
    nr.AutoReduce marg
    ReduzirNos = mPrevCurva.Curve.Nodes.Count
    On Error Resume Next
    mPrevCurva.CreateSelection
    mPrevCurva.Curve.Nodes.All.CreateSelection
    ActiveWindow.Refresh
Fim:
    On Error Resume Next
    ActiveDocument.Unit = un
End Function

' Reta -> curva (curva = True) ou curva -> reta nos segmentos dos nos selecionados na linha magenta (ferramenta Forma).
' Um segmento conta quando o no do fim dele esta selecionado (clicar no segmento com a Forma seleciona esse no).
' Devolve quantos segmentos mudaram (0 = nenhum no selecionado, -1 = falhou).
Public Function MudarSegmentos(ByVal curva As Boolean) As Long
    Dim sel As Object, nd As Object, sg As Object, n As Long
    MudarSegmentos = -1
    On Error Resume Next
    If mPrevCurva Is Nothing Then Exit Function
    Set sel = mPrevCurva.Curve.Selection
    If sel Is Nothing Then MudarSegmentos = 0: Exit Function
    ' nada escolhido, ou a linha toda selecionada (vem do "Editar nos"): nao muda nada aqui (usa-se o clique)
    If sel.Count = 0 Or sel.Count >= mPrevCurva.Curve.Nodes.Count Then MudarSegmentos = 0: Exit Function
    For Each nd In sel
        Set sg = Nothing
        Set sg = nd.Segment
        If Not sg Is Nothing Then
            Err.Clear
            If curva Then sg.Type = cdrCurveSegment Else sg.Type = cdrLineSegment
            If Err.Number = 0 Then n = n + 1
        End If
    Next nd
    Err.Clear
    mPrevCurva.CreateSelection
    sel.CreateSelection
    ActiveWindow.Refresh
    MudarSegmentos = n
End Function

' sai da edicao manual: o proximo Calcular volta a desenhar o contorno automatico
Public Sub SairManual()
    TraceManual = False
End Sub

' guarda uma copia da curva editada numa camada escondida (sobrevive ao fecho do preview) e o seu desvio ao centro do objeto
Private Sub GuardarManual(ByVal src As Shape)
    Dim doc As Document, un As cdrUnit, sh As Shape, lyr As Layer, L As Layer
    Dim x1 As Double, y1 As Double, w1 As Double, h1 As Double, x2 As Double, y2 As Double, w2 As Double, h2 As Double
    TraceManual = False
    On Error GoTo Fim
    If mPrevCurva Is Nothing Then Exit Sub
    Set doc = ActiveDocument
    un = doc.Unit: doc.Unit = cdrMillimeter
    If Not mManualShp Is Nothing Then
        On Error Resume Next
        mManualShp.Delete
        On Error GoTo Fim
        Set mManualShp = Nothing
    End If
    Set sh = mPrevCurva.Duplicate(0, 0)
    For Each L In src.Page.Layers
        If L.Name = NOME_MANUAL Then Set lyr = L: Exit For
    Next L
    If lyr Is Nothing Then Set lyr = src.Page.CreateLayer(NOME_MANUAL)
    sh.MoveToLayer lyr
    lyr.Printable = False
    lyr.Visible = False
    sh.GetBoundingBox x1, y1, w1, h1, False
    ' 06/12 (Pedro): o desvio e medido a imagem REAL (sem o bleed ja aplicado), a mesma referencia que o corte
    ' final usa (ContornoReal). Medir a imagem com bleed deixava a linha editada a mao fora do sitio ("torta").
    Dim rc As Shape
    On Error Resume Next
    Set rc = CopiaReal(src, PreviewBlApMm, PreviewCantoBl, 3)
    On Error GoTo Fim
    If rc Is Nothing Then
        src.GetBoundingBox x2, y2, w2, h2, False
    Else
        rc.GetBoundingBox x2, y2, w2, h2, False
        rc.Delete
    End If
    mManDx = (x1 + w1 / 2) - (x2 + w2 / 2): mManDy = (y1 + h1 / 2) - (y2 + h2 / 2)
    Set mManualShp = sh
    TraceManual = True
Fim:
    On Error Resume Next
    doc.Unit = un
End Sub

' copia da curva manual para uma camada (botao CutContour)
Public Function CopiaManual(ByVal lyr As Layer) As Shape
    Dim c As Shape
    On Error GoTo Fim
    If mManualShp Is Nothing Then Exit Function
    Set c = mManualShp.Duplicate(0, 0)
    c.MoveToLayer lyr
    Set CopiaManual = c
Fim:
End Function

' entrega a curva manual a quem a vai guardar (ficha) e devolve o desvio ao centro do objeto; deixa de ser deste modulo
Public Function TomarManual(ByRef dx As Double, ByRef dy As Double) As Shape
    dx = mManDx: dy = mManDy
    Set TomarManual = mManualShp
    Set mManualShp = Nothing
    TraceManual = False
End Function

Public Sub ApagarCamadaManual()
    Dim pg As Page, i As Long
    On Error Resume Next
    For Each pg In ActiveDocument.Pages
        For i = pg.Layers.Count To 1 Step -1
            If pg.Layers(i).Name = NOME_MANUAL Then pg.Layers(i).Delete
        Next i
    Next pg
    Set mManualShp = Nothing
    TraceManual = False
End Sub

Public Function Configurar(ByVal src As Shape, ByRef lead As Double, ByRef tol As Double, ByVal pedirDist As Boolean) As Boolean
    Dim f As frmTrace
    On Error GoTo Fim
    TraceManual = False
    LimparCache                 ' a imagem do preview e exportada de novo (com ou sem bleed)
    Set f = New frmTrace
    f.Preparar src, lead, tol, pedirDist
    ' tenta nao-modal (zoom com a roda do rato no Corel); se ha uma janela modal aberta (ex.: Bleed, Placas e Corte)
    ' o VBA recusa (erro 401) e abre em modo normal - os botoes de zoom da propria janela funcionam nos dois casos
    On Error Resume Next
    f.Show vbModeless
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo Fim
        f.Show
    Else
        On Error GoTo Fim
        Dim nV As Long
        Do While f.Visible
            DoEvents
            Sleep 30
            nV = nV + 1
            If nV Mod 10 = 0 Then f.Vigiar        ' liga/desliga os botoes Curva/Reta conforme o segmento escolhido
        Loop
    End If
    If f.Aceite Then
        lead = f.Lead: tol = f.Tol: Configurar = True
        If f.Manual Then GuardarManual src
    End If
    Unload f
Fim:
    LimparPreview
    LimparCache
    PreviewBleedMm = 0          ' so vale para esta janela (o botao CutContour da barra nao tem bleed)
    PreviewBlApMm = 0: PreviewCantoBl = False
    ReporVista
End Function

' --------------------------------------------------------------------------
' 06/12 (Pedro): IMAGEM REAL para o corte. Se a imagem do desenho ja tem bleed aplicado ('blAp' mm, esticada sem
' proporcao), devolve uma copia temporaria com a medida e o sitio da imagem REAL (antes do bleed); quem chama apaga-a.
' Bleed normal: blAp em cada lado. "Esquerda e baixo": blAp a esquerda e em baixo + 'exR' mm a direita e em cima.
' Devolve Nothing quando nao ha bleed aplicado ou nao e so imagem (usa-se o proprio objeto).
' --------------------------------------------------------------------------
Public Function CopiaReal(ByVal src As Shape, ByVal blAp As Double, ByVal canto As Boolean, ByVal exR As Double) As Shape
    Dim d As Shape, x As Double, y As Double, w As Double, h As Double, un As cdrUnit
    Dim l As Double, r As Double, b As Double, t As Double
    On Error GoTo Fim
    If blAp <= 0 Then Exit Function
    If Not SoImagem(src) Then Exit Function
    un = ActiveDocument.Unit: ActiveDocument.Unit = cdrMillimeter
    src.GetBoundingBox x, y, w, h, False
    If canto Then
        l = blAp: b = blAp: r = exR: t = exR
    Else
        l = blAp: b = blAp: r = blAp: t = blAp
    End If
    If w - l - r > 0.5 And h - b - t > 0.5 Then
        Set d = src.Duplicate(0, 0)
        d.SetBoundingBox x + l, y + b, w - l - r, h - b - t, False
        Set CopiaReal = d
    End If
    ActiveDocument.Unit = un
    Exit Function
Fim:
    On Error Resume Next
    If Not d Is Nothing Then d.Delete
    ActiveDocument.Unit = un
End Function

' --------------------------------------------------------------------------
' Botao "CutContour" da barra: contorno de corte (linha CutContour) da imagem selecionada, com preview
' --------------------------------------------------------------------------
Public Sub CutContourBotao()
    Dim doc As Document, sh As Shape, agrupou As Boolean, lead As Double, tol As Double
    Dim lyr As Layer, L As Layer, c As Shape, nn As Long, pg As Page
    If Documents.Count = 0 Then EditorLayout.EasyMsg "Abra um documento primeiro.", vbExclamation, "CutContour": Exit Sub
    Set doc = ActiveDocument
    If ActiveSelectionRange.Count = 0 Then
        EditorLayout.EasyMsg "Selecione a imagem (e o texto, se quiser) antes de carregar no CutContour." & vbCr & _
               "Nao selecione retangulos de fundo nem a moldura da pagina.", vbExclamation, "CutContour"
        Exit Sub
    End If
    If ActiveSelectionRange.Count > 1 Then
        Set sh = ActiveSelectionRange.Group: agrupou = True
    Else
        Set sh = ActiveSelectionRange(1)
    End If
    lead = Val(Replace(GetSetting(APP_KEY, "opt", "bleed", "10"), ",", "."))
    tol = Val(Replace(GetSetting(APP_KEY, "opt", "tol", CStr(TRACE_TOL_PADRAO)), ",", "."))
    If tol <= 0 Then tol = TRACE_TOL_PADRAO
    If Configurar(sh, lead, tol, True) Then
        SaveSetting APP_KEY, "opt", "bleed", N(lead)
        SaveSetting APP_KEY, "opt", "tol", N(tol)
        On Error GoTo Falha
        doc.BeginCommandGroup "CutContour (Trace)"
        Set pg = sh.Page
        For Each L In pg.Layers
            If L.Name = "CutContour" Then Set lyr = L: Exit For
        Next L
        If lyr Is Nothing Then Set lyr = pg.CreateLayer("CutContour")
        If lyr.Shapes.Count > 0 Then lyr.Shapes.All.Delete
        If TraceManual Then
            Set c = CopiaManual(lyr)
        Else
            Set c = TraceCurva(sh, lead, tol, lyr, nn)
        End If
        If c Is Nothing Then
            doc.EndCommandGroup
            If UltimoErro() = "NOTRANSP" Then
                EditorLayout.EasyMsg "A selecao nao tem transparencia (o fundo da imagem nao e transparente).", vbExclamation, "CutContour"
            Else
                EditorLayout.EasyMsg "Nao foi possivel calcular o contorno: " & UltimoErro(), vbExclamation, "CutContour"
            End If
        Else
            SangriaMiras.AplicarLinhaCorte c
            doc.EndCommandGroup
        End If
        LimparCache
        ApagarCamadaManual
    End If
    If agrupou Then On Error Resume Next: sh.Ungroup
    Exit Sub
Falha:
    On Error Resume Next
    doc.EndCommandGroup
    EditorLayout.EasyMsg "Erro: " & Err.Description, vbCritical, "CutContour"
End Sub
