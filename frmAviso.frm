VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAviso
   Caption         =   "EASY PRINT - aviso"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmAviso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' ============================================================================================
' frmAviso - janela de aviso / pergunta do EASY PRINT (modulo 02 EDITOR DE JANELAS, 01/12/2026)
' Substitui as janelas do Windows (MsgBox): branca, barra amarela em cima com o titulo a preto,
' o texto numa caixa branca com contorno cinzento e botoes pretos com letras amarelas.
' Usa-se por EditorLayout.Aviso(texto, titulo, botoes) ou EditorLayout.EasyMsg (igual ao MsgBox) - nunca diretamente (assim, se esta janela
' ainda nao estiver instalada, o EditorLayout mostra o MsgBox do Windows e nada rebenta).
' Editavel com Ctrl+E (como as outras janelas): os itens chamam-se av_caixa, av_texto, av_b1..av_b3.
' ============================================================================================

Private mLongo As Boolean
Private mEsc As Boolean         ' 05/12 (Pedro): sem texto = janela pequenina so com 2 quadrados (ex.: Criar | Editar)
Public Resposta As String           ' texto do botao carregado ("" = fechou na cruz)

' --- janela sem a barra do Windows, com sombra e cantos arredondados (sem recortar: recortar tirava a sombra) ---
Private Type RECT_AV
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
Private Type PT_AV
    X As Long
    Y As Long
End Type
Private Type MARGENS_AV
    cxLeftWidth As Long
    cxRightWidth As Long
    cyTopHeight As Long
    cyBottomHeight As Long
End Type
#If VBA7 Then
Private Declare PtrSafe Function FindWindowAV Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function GetWindowLongAV Lib "user32" Alias "GetWindowLongPtrA" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongAV Lib "user32" Alias "SetWindowLongPtrA" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
Private Declare PtrSafe Function GetClassLongAV Lib "user32" Alias "GetClassLongPtrA" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SetClassLongAV Lib "user32" Alias "SetClassLongPtrA" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
Private Declare PtrSafe Function GetClientRectAV Lib "user32" Alias "GetClientRect" (ByVal hwnd As LongPtr, lpRect As RECT_AV) As Long
Private Declare PtrSafe Function ClientToScreenAV Lib "user32" Alias "ClientToScreen" (ByVal hwnd As LongPtr, lpPoint As PT_AV) As Long
Private Declare PtrSafe Function SetWindowPosAV Lib "user32" Alias "SetWindowPos" (ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare PtrSafe Function DwmAtribAV Lib "dwmapi" Alias "DwmSetWindowAttribute" (ByVal hwnd As LongPtr, ByVal dwAttribute As Long, ByRef pvAttribute As Long, ByVal cbAttribute As Long) As Long
Private Declare PtrSafe Function DwmMargemAV Lib "dwmapi" Alias "DwmExtendFrameIntoClientArea" (ByVal hwnd As LongPtr, pMarInset As MARGENS_AV) As Long
Private Declare PtrSafe Function RgnRedondaAV Lib "gdi32" Alias "CreateRoundRectRgn" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, ByVal w As Long, ByVal h As Long) As LongPtr
Private Declare PtrSafe Function RecortarAV Lib "user32" Alias "SetWindowRgn" (ByVal hwnd As LongPtr, ByVal hRgn As LongPtr, ByVal bRedraw As Long) As Long
#Else
Private Declare Function FindWindowAV Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function GetWindowLongAV Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLongAV Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function GetClassLongAV Lib "user32" Alias "GetClassLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetClassLongAV Lib "user32" Alias "SetClassLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function GetClientRectAV Lib "user32" Alias "GetClientRect" (ByVal hwnd As Long, lpRect As RECT_AV) As Long
Private Declare Function ClientToScreenAV Lib "user32" Alias "ClientToScreen" (ByVal hwnd As Long, lpPoint As PT_AV) As Long
Private Declare Function SetWindowPosAV Lib "user32" Alias "SetWindowPos" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare Function DwmAtribAV Lib "dwmapi" Alias "DwmSetWindowAttribute" (ByVal hwnd As Long, ByVal dwAttribute As Long, ByRef pvAttribute As Long, ByVal cbAttribute As Long) As Long
Private Declare Function DwmMargemAV Lib "dwmapi" Alias "DwmExtendFrameIntoClientArea" (ByVal hwnd As Long, pMarInset As MARGENS_AV) As Long
Private Declare Function RgnRedondaAV Lib "gdi32" Alias "CreateRoundRectRgn" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, ByVal w As Long, ByVal h As Long) As Long
Private Declare Function RecortarAV Lib "user32" Alias "SetWindowRgn" (ByVal hwnd As Long, ByVal hRgn As Long, ByVal bRedraw As Long) As Long
#End If

Private WithEvents mTitF As MSForms.Label
Private WithEvents mTit As MSForms.Label
Private WithEvents mTitX As MSForms.Label
Private WithEvents mB1 As MSForms.Label
Private WithEvents mB2 As MSForms.Label
Private WithEvents mB3 As MSForms.Label
Private mBotoes() As String, mNB As Long, mFeito As Boolean, mDef As Long, mH As LongPtr

Private Const COR_BARRA As Long = &HC7FF&         ' amarelo do EASY
Private Const COR_FUNDO As Long = &HE4E4E4        ' fundo cinzento como a janela Objeto / Concluido (01/12 05:01)
Private Const COR_CAIXA As Long = &HFFFFFF        ' caixa do texto branca...
Private Const COR_BORDA As Long = &HC8C8C8        ' ...com contorno cinzento
Private Const COR_TEXTO As Long = &H1A1A1A        ' letras pretas
Private Const BAR_H As Single = 32            ' barra amarela mais estreita (01/12 04:56)
Private Const LARG As Single = 186             ' janela pequena e ao alto (altura ~1,15 x largura); 01/12 04:47 a de 270 era grande demais

' Monta a janela. botoes: "OK", "Sim|Não", "OK|Cancelar"... (separados por |, no maximo 3)
Public Sub Preparar(ByVal texto As String, ByVal titulo As String, ByVal botoes As String)
    Dim l As MSForms.Label, cx As MSForms.Label, w As Single, T As Single, i As Long, bw As Single, gap As Single, x As Single
    On Error Resume Next
    If mFeito Then Exit Sub
    mFeito = True
    Resposta = ""
    If Len(titulo) = 0 Then titulo = "EASY PRINT"
    If Len(botoes) = 0 Then botoes = "OK"
    mBotoes = Split(botoes, "|")
    mNB = UBound(mBotoes) + 1
    If mNB > 3 Then mNB = 3
    mDef = 1                                       ' botao do Enter: o 1.o, ou o marcado com * (ex.: "Sim|*Não")
    For i = 0 To mNB - 1
        If Left$(mBotoes(i), 1) = "*" Then mBotoes(i) = Mid$(mBotoes(i), 2): mDef = i + 1
    Next i
    Me.Caption = "EASY PRINT " & ChrW(183) & " " & titulo & " " & Format(Timer, "0")   ' unico: para encontrar a janela
    Me.BackColor = EditorLayout.CorSalva("frmAviso", "_janela", "back", COR_FUNDO)
    mEsc = (Len(texto) = 0)
    mLongo = (Len(texto) > 250)                    ' texto comprido (ex.: ajuda do editor): letra pequena, alinhada a esquerda
    Me.Width = IIf(mLongo, 300, LARG)
    If mEsc Then Me.Width = 186   ' 05/12 03:40 (Pedro): metade do tamanho (3 quadrados: Pedidos | Criar | Editar)
    w = Me.InsideWidth
    If w < 100 Then w = LARG - 8

    ' barra amarela com o titulo a preto e a cruz
    Set mTitF = Me.Controls.Add("Forms.Label.1", "tit_fundo", True)
    With mTitF
        .Left = 0: .Top = 0: .Width = w: .Height = BAR_H
        .BackStyle = 1: .BackColor = COR_BARRA: .BorderStyle = 0: .Caption = ""
    End With
    Set mTit = Me.Controls.Add("Forms.Label.1", "tit_barra", True)
    With mTit
        .Left = 34: .Top = 6: .Width = w - 68: .Height = BAR_H - 8
        .BackStyle = 0: .ForeColor = &H0&: .Caption = UCase$(titulo)
        .Font.Name = "Segoe UI Black": .Font.Size = 11: .Font.Bold = True
        .TextAlign = fmTextAlignCenter: .WordWrap = True                ' ate duas linhas
        .AutoSize = True: .AutoSize = False: .Width = w - 68: .Left = 34
        .Top = (BAR_H - .Height) / 2                                    ' ao meio da barra
        If mEsc Then   ' 05/12 03:40 (Pedro): FICHA DE SERVICO ao meio, letra mais pequena, numa linha so
            .Font.Size = 9: .WordWrap = False: .AutoSize = True: .AutoSize = False
            .Left = 26: .Width = w - 52: .TextAlign = fmTextAlignCenter: .Top = (BAR_H - .Height) / 2
        End If
    End With
    Set mTitX = Me.Controls.Add("Forms.Label.1", "tit_x", True)
    With mTitX
        .Left = w - 32: .Top = (BAR_H - 24) / 2: .Width = 24: .Height = 24
        .BackStyle = 0: .ForeColor = &H0&: .Caption = ChrW(&H2715)
        .Font.Name = "Segoe UI Symbol": .Font.Size = 12: .Font.Bold = True
        .TextAlign = fmTextAlignCenter: .ControlTipText = "Fechar"
    End With

    Dim bh As Single: bh = 20
    If mEsc Then
        ' so os 2 quadrados, sem caixa de texto
        T = BAR_H + 9
        gap = 6: bw = (w - 24 - (mNB - 1) * gap) / mNB: bh = 22
        GoTo PorBotoes
    End If
    ' texto: mede a altura com AutoSize e poe-no numa caixa branca com contorno cinzento
    T = BAR_H + 14
    Set l = Me.Controls.Add("Forms.Label.1", "av_texto", True)
    With l
        .Left = 38: .Top = T + 10: .Width = w - 76
        .BackStyle = 0: .ForeColor = COR_TEXTO
        .Font.Name = "Segoe UI": .Font.Size = IIf(mLongo, 8, 9): .Font.Bold = False: .Font.Weight = 400
        .WordWrap = True: .Caption = texto
        .AutoSize = True
        .AutoSize = False
        If .Height < 20 Then .Height = 20
        .Width = w - 76
        .TextAlign = IIf(mLongo, fmTextAlignLeft, fmTextAlignCenter)
    End With
    Set cx = Me.Controls.Add("Forms.Label.1", "av_caixa", True)
    With cx
        .Left = 26: .Top = T: .Width = w - 52: .Height = l.Height + 20   ' caixa branca longe das bordas da janela
        .BackStyle = 1: .BackColor = COR_CAIXA: .BorderStyle = 1: .BorderColor = COR_BORDA
        .SpecialEffect = 0: .Caption = ""
    End With
    If cx.Height < LARG * 1.05 - 12 - T - 50 Then cx.Height = LARG * 1.05 - 12 - T - 50   ' ao alto, sem ficar grande
    l.Top = cx.Top + (cx.Height - l.Height) / 2                    ' texto ao meio da caixa
    ' cartao branco de cantos redondos com sombra (desenhado numa imagem, como na janela Objeto)
    Dim fi As String, im As MSForms.Image
    fi = ImagemRedonda(cx.Width + 4, cx.Height + 4, 0, 0, 4, 4, 12, Me.BackColor, COR_CAIXA, COR_CAIXA)
    If Len(fi) > 0 Then Set im = NovaImagem("fx_caixa", cx.Left, cx.Top, cx.Width + 4, cx.Height + 4, fi)
    If Not im Is Nothing Then
        cx.BackStyle = 0: cx.BorderStyle = 0                       ' a caixa fica so para o editor (Ctrl+E)
        im.ZOrder 1
    End If
    cx.ZOrder 1
    If Not im Is Nothing Then im.ZOrder 1
    l.ZOrder 0

    ' botoes pretos com letras amarelas, ao centro
    T = cx.Top + cx.Height + 14
    bw = 72: gap = 8
    If mNB * bw + (mNB - 1) * gap > w - 24 Then bw = (w - 24 - (mNB - 1) * gap) / mNB   ' cabem sempre na largura
PorBotoes:
    x = (w - (mNB * bw + (mNB - 1) * gap)) / 2
    For i = 1 To mNB
        Set l = Me.Controls.Add("Forms.Label.1", "av_b" & i, True)
        With l
            .Left = x + (i - 1) * (bw + gap): .Top = T: .Width = bw: .Height = bh
            .BackStyle = 1: .BackColor = &H0&: .ForeColor = COR_BARRA
            .Font.Name = "Segoe UI": .Font.Size = IIf(mEsc, 8, 9): .Font.Bold = True
            .Caption = mBotoes(i - 1): .TextAlign = fmTextAlignCenter
            .BorderStyle = 0: .SpecialEffect = 0
        End With
        Select Case i
        Case 1: Set mB1 = l
        Case 2: Set mB2 = l
        Case 3: Set mB3 = l
        End Select
    Next i
    ' as letras dos botoes ficam a meio na altura
    For i = 1 To mNB
        Set l = Me.Controls("av_b" & i)
        ' 05/12 00:10 (Pedro, "nunca centras na verticalidade"): centrar o MEIO DAS LETRAS e nao a etiqueta.
        ' No Segoe UI as letras vao de 0,38 a 1,08 do tamanho a contar do topo da etiqueta -> meio a 0,74.
        l.Height = l.Font.Size * 1.45: l.Top = T + bh / 2 - l.Font.Size * 0.74
        ' botao preto REDONDO (pilula), como o OK das outras janelas (01/12 05:13)
        Set im = Nothing
        fi = ImagemRedonda(bw, bh, 0, 0, 0, 0, IIf(mEsc, 6, 10), Me.BackColor, &H0&, &H0&)   ' quadrados: cantos redondos
        If Len(fi) > 0 Then Set im = NovaImagem("av_ib" & i, l.Left, T, bw, bh, fi)
        If Not im Is Nothing Then
            l.BackStyle = 0
            im.ZOrder 1
        Else
            Set cx = Me.Controls.Add("Forms.Label.1", "av_fb" & i, True)
            cx.Left = l.Left: cx.Top = T: cx.Width = bw: cx.Height = bh
            cx.BackStyle = 1: cx.BackColor = &H0&: cx.BorderStyle = 0: cx.Caption = ""
            cx.ZOrder 1
        End If
        l.ZOrder 0
    Next i
    Me.Height = Me.Height - Me.InsideHeight + T + bh + IIf(mEsc, 10, 14)
    ' sombra: liga a sombra das janelas do EASY antes de a janela aparecer (vale para esta e para as seguintes)
    mH = FindWindowAV("ThunderDFrame", Me.Caption)
    If mH <> 0 Then SetClassLongAV mH, -26, GetClassLongAV(mH, -26) Or &H20000       ' GCL_STYLE |= CS_DROPSHADOW
End Sub

' tira a barra e a moldura do Windows (fica so a barra amarela), mantem o tamanho do interior, cantos arredondados
Private Sub SemBarraDoWindows()
    Dim rc As RECT_AV, pt As PT_AV, st As LongPtr, v As Long, mg As MARGENS_AV
    On Error Resume Next
    If mH = 0 Then mH = FindWindowAV("ThunderDFrame", Me.Caption)
    If mH = 0 Then Exit Sub
    GetClientRectAV mH, rc
    ClientToScreenAV mH, pt
    st = GetWindowLongAV(mH, -16)                                   ' GWL_STYLE
    SetWindowLongAV mH, -16, st And Not &HC40000                    ' sem WS_CAPTION e sem moldura de redimensionar
    st = GetWindowLongAV(mH, -20)
    SetWindowLongAV mH, -20, st And Not &H20301                     ' sem a moldura clara a volta (tira branca)
    SetWindowPosAV mH, 0, pt.X, pt.Y, rc.Right, rc.Bottom, &H4 Or &H10 Or &H20   ' NOZORDER|NOACTIVATE|FRAMECHANGED
    RecortarAV mH, RgnRedondaAV(0, 0, rc.Right + 1, rc.Bottom + 1, 48, 48), 1   ' cantos redondos sempre (como SangriaMiras.CantosEasy)
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    Kill "C:\EASY\Dados\aguarde_forcar.txt"      ' 05/12 19:45: a ampulheta forcada nao pode tapar um aviso do EASY
    EditorLayout.Aplicar Me                       ' o que o editor (Ctrl+E) gravou para esta janela
    SemBarraDoWindows                             ' so a barra amarela, com sombra (sem recortar a janela)
    CentrarJanela Me.Caption
End Sub

Private Sub Responder(ByVal i As Long)
    If i >= 1 And i <= mNB Then Resposta = mBotoes(i - 1) Else Resposta = ""
    Me.Hide
End Sub

Private Sub mB1_Click(): Responder 1: End Sub
Private Sub mB2_Click(): Responder 2: End Sub
Private Sub mB3_Click(): Responder 3: End Sub

Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then Responder mDef: Exit Sub                 ' Enter = botao principal
    If KeyCode = 27 Then                                           ' Esc = ultimo botao (Cancelar / Nao) ou fechar
        If mNB > 1 And Not mEsc Then Responder mNB Else Responder 0   ' na janela Criar|Editar o Esc so fecha
        Exit Sub
    End If
    EditorLayout.FormTecla Me, KeyCode, Shift                      ' Ctrl+E: editor de janelas
End Sub

Private Sub UserForm_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EditorLayout.FormMouse Me, 0, Button, Shift, X, Y
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EditorLayout.FormMouse Me, 1, Button, Shift, X, Y
End Sub
Private Sub UserForm_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EditorLayout.FormMouse Me, 2, Button, Shift, X, Y
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    EditorLayout.GuardarSeLigado Me
    If CloseMode = vbFormControlMenu Then Cancel = True: Responder 0
End Sub

' --- barra amarela: arrastar e fechar ---
Private Sub mTitF_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then BarraArrastar Me
End Sub
Private Sub mTit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then BarraArrastar Me
End Sub
Private Sub mTitX_Click()
    Responder 0
End Sub

' ---------- cartao branco de cantos redondos (copia das janelas Objeto / Concluido) ----------
Private Function PastaUI() As String
    If Len(Dir("C:\EASY\Dados\", vbDirectory)) > 0 Then PastaUI = "C:\EASY\Dados\ui\" Else PastaUI = Environ("TEMP") & "\easy_ui\"
End Function

Private Function NovaImagem(ByVal nome As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single, ByVal ficheiro As String) As MSForms.Image
    Dim im As MSForms.Image
    On Error GoTo Erro
    Set im = Me.Controls.Add("Forms.Image.1", nome, True)
    im.Left = L: im.Top = T: im.Width = w: im.Height = h
    im.BorderStyle = 0: im.BackStyle = 0: im.SpecialEffect = 0
    im.PictureSizeMode = 1
    im.Picture = LoadPicture(ficheiro)
    Set NovaImagem = im
    Exit Function
Erro:
    On Error Resume Next
    If Not im Is Nothing Then Me.Controls.Remove nome
    Set NovaImagem = Nothing
End Function

Private Function ImagemRedonda(ByVal w As Single, ByVal h As Single, ByVal mL As Single, ByVal mT As Single, _
                               ByVal mR As Single, ByVal mB As Single, ByVal r As Single, _
                               ByVal bg As Long, ByVal fill As Long, ByVal borda As Long) As String
    Const S As Double = 2
    Dim pasta As String, fic As String, iw As Long, ih As Long, rowB As Long, buf() As Byte
    Dim px As Long, py As Long, o As Long, f As Integer
    Dim cx As Double, cy As Double, hw As Double, hh As Double, rr As Double, so As Double, bl As Double
    Dim d As Double, ds As Double, sa As Double, a As Double, fx As Double, fy As Double
    Dim cr As Double, cg As Double, cb As Double
    On Error GoTo Erro
    pasta = PastaUI()
    fic = pasta & "r_" & CLng(w) & "x" & CLng(h) & "_" & CLng(r) & "_" & Hex(bg) & "_" & Hex(fill) & "_" & Hex(borda) & ".bmp"
    If Len(Dir(fic)) > 0 Then ImagemRedonda = fic: Exit Function
    On Error Resume Next
    MkDir Left$(pasta, Len(pasta) - 1)
    On Error GoTo Erro
    iw = CLng(w * S): ih = CLng(h * S)
    If iw < 4 Or ih < 4 Then Exit Function
    rowB = ((iw * 3 + 3) \ 4) * 4
    ReDim buf(0 To rowB * ih - 1)
    cx = (mL + (w - mR)) / 2 * S: cy = (mT + (h - mB)) / 2 * S
    hw = ((w - mR) - mL) / 2 * S: hh = ((h - mB) - mT) / 2 * S
    rr = r * S: If rr > hw Then rr = hw
    If rr > hh Then rr = hh
    so = 1.5 * S: bl = 2.5 * S
    For py = 0 To ih - 1
        fy = py + 0.5
        o = (ih - 1 - py) * rowB
        For px = 0 To iw - 1
            fx = px + 0.5
            cr = bg And &HFF: cg = (bg \ &H100) And &HFF: cb = (bg \ &H10000) And &HFF
            ds = DistRR(fx - so, fy - so, cx, cy, hw, hh, rr)
            If ds < bl Then
                If ds <= 0 Then sa = 0.2 Else sa = 0.2 * (1 - ds / bl) * (1 - ds / bl)
                cr = cr * (1 - sa): cg = cg * (1 - sa): cb = cb * (1 - sa)
            End If
            d = DistRR(fx, fy, cx, cy, hw, hh, rr)
            a = 0.5 - d: If a < 0 Then a = 0
            If a > 1 Then a = 1
            If a > 0 Then
                cr = cr + ((borda And &HFF) - cr) * a
                cg = cg + (((borda \ &H100) And &HFF) - cg) * a
                cb = cb + (((borda \ &H10000) And &HFF) - cb) * a
                a = 0.5 - (d + S): If a < 0 Then a = 0
                If a > 1 Then a = 1
                If a > 0 Then
                    cr = cr + ((fill And &HFF) - cr) * a
                    cg = cg + (((fill \ &H100) And &HFF) - cg) * a
                    cb = cb + (((fill \ &H10000) And &HFF) - cb) * a
                End If
            End If
            buf(o + px * 3) = CByte(cb): buf(o + px * 3 + 1) = CByte(cg): buf(o + px * 3 + 2) = CByte(cr)
        Next px
    Next py
    f = FreeFile
    Open fic For Binary Access Write As #f
    Put #f, , CByte(66): Put #f, , CByte(77)
    Put #f, , CLng(54 + rowB * ih): Put #f, , CLng(0): Put #f, , CLng(54)
    Put #f, , CLng(40): Put #f, , CLng(iw): Put #f, , CLng(ih)
    Put #f, , CInt(1): Put #f, , CInt(24)
    Put #f, , CLng(0): Put #f, , CLng(rowB * ih): Put #f, , CLng(2835): Put #f, , CLng(2835)
    Put #f, , CLng(0): Put #f, , CLng(0)
    Put #f, , buf
    Close #f
    ImagemRedonda = fic
    Exit Function
Erro:
    On Error Resume Next
    Close #f
    ImagemRedonda = ""
End Function

Private Function DistRR(ByVal x As Double, ByVal y As Double, ByVal cx As Double, ByVal cy As Double, _
                        ByVal hw As Double, ByVal hh As Double, ByVal r As Double) As Double
    Dim qx As Double, qy As Double, ox As Double, oy As Double, m As Double
    qx = Abs(x - cx) - (hw - r): qy = Abs(y - cy) - (hh - r)
    If qx > 0 Then ox = qx Else ox = 0
    If qy > 0 Then oy = qy Else oy = 0
    If qx > qy Then m = qx Else m = qy
    If m > 0 Then m = 0
    DistRR = Sqr(ox * ox + oy * oy) + m - r
End Function
