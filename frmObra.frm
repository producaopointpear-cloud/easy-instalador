VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmObra
   Caption         =   "SERVICO"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmObra"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
#If VBA7 Then
#Else
' CorelDRAW X6 e anteriores (VBA6): LongPtr nao existe, usa-se Long
Private Enum LongPtr
    LongPtr_Dummy = 0
End Enum
#End If
#If VBA7 Then
Private Declare PtrSafe Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hwnd As LongPtr, ByVal attr As Long, ByRef pv As Long, ByVal cb As Long) As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal cls As String, ByVal titulo As String) As LongPtr
#Else
Private Declare Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hwnd As Long, ByVal attr As Long, ByRef pv As Long, ByVal cb As Long) As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private Declare Function FindWindowA Lib "user32" (ByVal cls As String, ByVal titulo As String) As Long
#End If
Private mEscalada As Boolean
Private WithEvents mTitF As MSForms.Label
Private WithEvents mTit As MSForms.Label
Private WithEvents mTitX As MSForms.Label
Private WithEvents mTitC As MSForms.Label        ' "Nova ficha" ao centro da barra (tambem arrasta a janela)
Private mFundo As Long
Private WithEvents mPr0 As MSForms.Label
Private WithEvents mPr1 As MSForms.Label
Private WithEvents mPr2 As MSForms.Label
Private WithEvents mPr3 As MSForms.Label
Private WithEvents mPr4 As MSForms.Label
Private WithEvents mPr5 As MSForms.Label
Private WithEvents mPr6 As MSForms.Label
Private WithEvents mPr7 As MSForms.Label
Private mPedLst(0 To 7) As String, mPedHov As Long     ' 05/12 03:18: lista dos PEDIDOS (pasta de cada linha / linha com o rato)
Private mFCy As Single, mFCw As Single, mFCbw As Single   ' 05/12 02:54: janela "Ficha concluida" com a barra a andar
Private Const FUNDO_JANELA As Long = &HE4E4E4
Private BX As Single                ' botoes: esquerda (calculada para ficarem centrados), largura, altura e distancia entre eles
Private Const BW As Single = 150
Private Const BH As Single = 34
Private Const BP As Single = 50

' Menu inicial do botao SERVICO: escolhe-se a area de trabalho. Por agora so o MUTOH esta ativo.
' Botoes: retangulos arredondados SEM contorno, so com sombra (imagem desenhada em C:\MUTOH\ui\) e o texto por cima.
Public Escolha As String        ' "" = nenhuma (fechou a janela); "MUTOH" = abrir o MUTOH
Private WithEvents bMutoh As MSForms.Label
Private WithEvents bUv As MSForms.Label
Private WithEvents bDtf As MSForms.Label
Private WithEvents bCnc As MSForms.Label
Private WithEvents bLaser As MSForms.Label
Private WithEvents bCut As MSForms.Label
Private WithEvents bXerox As MSForms.Label
Private WithEvents bEditar As MSForms.Label
' --- NOVA FICHA (04/12/2026, pedido do Pedro): o 1.o ecra do botao SERVICO passa a ser a ficha nova (cliente,
' descricao, data de entrega, responsavel) com as areas por baixo: PRINT, UV, DTF, CNC, LASER, XEROX e EDITAR.
' O que se escreve aqui vai para SangriaMiras.Nova* e a janela SERVICOS do fim ja aparece preenchida.
Private WithEvents txtNCli As MSForms.ComboBox      ' 04/12 23:30: com sugestoes ao escrever (sem seta)
Private WithEvents txtNDesc As MSForms.ComboBox
Private WithEvents txtNEnt As MSForms.TextBox
Private WithEvents txtNResp As MSForms.ComboBox
Private WithEvents mSug As MSForms.ListBox          ' 05/12 00:35: lista de sugestoes propria (por baixo do campo)
Private mSugAlvo As Object
Private txtNObs As MSForms.TextBox                 ' 04/12 23:32: observacoes (opcional)
Private mHist(1 To 3) As Collection     ' historico: 1 clientes, 2 descricoes, 3 responsaveis
Private WithEvents bNCanc As MSForms.Label
Private mNBusy As Boolean
' 04/12 23:50 (Pedro): botoes pretos com letras amarelas; com o rato por cima ficam AMARELOS com letras pretas
Private mHovOk As String, mHover As String
Private WithEvents mCrt1 As MSForms.Image
Private WithEvents mCrt2 As MSForms.Image
Private WithEvents mCrt3 As MSForms.Image
Private WithEvents bOkE As MSForms.Label           ' quadrado de editar: botoes redondos com sombra
Private WithEvents bCancE As MSForms.Label
Private WithEvents bOkC As MSForms.Label           ' so na janela "Concluido" / rever (botao OK)
Private WithEvents bCancC As MSForms.Label         ' so na janela de rever (botao Cancelar)
Public Confirmou As Boolean      ' modo rever: True = OK, False = cancelar
Public CancelouE As Boolean      ' modo editar: True so quando se carrega mesmo em Cancelar
' --- modo "Escolher ficha" (EDITAR): tabela com as fichas do EasyPrint; Escolha = numero da ficha ---
' A tabela e feita de etiquetas (linhas visiveis) + barra de deslocar, para a linha escolhida ficar AMARELA com letra preta.
Private WithEvents mProc As MSForms.TextBox
Private WithEvents mCatch As MSForms.Label        ' etiqueta transparente por cima das linhas: apanha os cliques
Private WithEvents mSb As MSForms.ScrollBar
Private WithEvents bFAbrir As MSForms.CommandButton
Private WithEvents bFCanc As MSForms.CommandButton
Private mFLin As Collection         ' todas as fichas: Array(num, cliente, descricao, qtd, inicio, entrega, responsavel, desenho)
Private mFil As Collection          ' as que passam no filtro "Procurar"
Private mCel(0 To 17, 0 To 8) As MSForms.Label
Private mTopo As Long, mSel As Long
Private Const F_NV As Long = 18       ' linhas visiveis
Private Const F_RH As Single = 18     ' altura de cada linha
Private Const F_COLS As String = "36;110;46;132;40;88;58;70;56"   ' N.o, Cliente, Area, Descricao, Qtd., Inicio (data e hora), Entrega, Responsavel, Editavel
Private Const F_LW As Single = 670
Private WithEvents mImg As MSForms.Image            ' preview da ficha escolhida (clique = imagem seguinte)
Private mLblPv As MSForms.Label
Private mPvNum As String, mPvLst As Collection, mPvIdx As Long
Private Const F_AMARELO As Long = &HC7FF&

Private Function Btn(ByVal nome As String, ByVal cap As String, ByVal T As Single, ByVal ativo As Boolean) As MSForms.Label
    Dim b As MSForms.Label, im As MSForms.Image, f As String, cor As Long, tx As Long
    On Error Resume Next
    If ativo Then
        cor = &H0&: tx = &HC7FF&          ' preto com letras amarelas
    Else
        cor = &H0&: tx = &H9A9A9A&
    End If
    cor = EditorLayout.CorSalva("frmObra", nome, "back", cor)
    tx = EditorLayout.CorSalva("frmObra", nome, "fore", tx)
    ' fundo arredondado com sombra (sem friso: contorno = mesma cor do enchimento)
    f = ImagemRedonda(BW + 5, BH + 5, 0, 0, 5, 5, 9, mFundo, cor, cor)
    If Len(f) > 0 Then Set im = NovaImagem("fx_" & nome, BX, T, BW + 5, BH + 5, f)
    ' texto por cima (transparente), apanha o clique
    Set b = Me.Controls.Add("Forms.Label.1", nome, True)
    b.Left = BX: b.Top = T: b.Width = BW: b.Height = BH
    b.Caption = cap
    b.Font.Name = "Segoe UI": b.Font.Size = 14: b.Font.Bold = True
    b.ForeColor = tx
    b.TextAlign = fmTextAlignCenter
    b.BorderStyle = 0: b.SpecialEffect = 0
    If im Is Nothing Then
        b.BackStyle = 1: b.BackColor = cor
    Else
        b.BackStyle = 0
    End If
    ' texto ao meio na altura: margem por cima
    b.Top = T + 6: b.Height = 28
    If ativo Then b.ControlTipText = "Abrir " & cap Else b.ControlTipText = "EM BREVE"
    Set Btn = b
End Function

Private Sub UserForm_Initialize()
    Dim lbl As MSForms.Label
    Dim off As Single, altura As Single
    If SangriaMiras.PedidosModo Then IniciarPedidos: Exit Sub
    If SangriaMiras.EditarModo Then IniciarEditar: Exit Sub
    If SangriaMiras.ConcluidoModo Then IniciarConcluido: Exit Sub
    If SangriaMiras.FichasModo Then IniciarFichas: Exit Sub
    IniciarNovaFicha
End Sub

' ============================== NOVA FICHA ==============================
' Janela no design EASY: fundo cinzento clarinho, barra amarela, logotipos a esquerda, cartao branco com os 4 campos
' e cartao branco com as areas (botoes pretos redondos com letras amarelas). Uma area escolhida = abre essa area.
Private Sub IniciarNovaFicha()
    Dim W As Single, cx As Single, cw As Single, y As Single, colW As Single, i As Long, bw2 As Single, x As Single
    Dim nomes As Variant, caps As Variant, mods As Variant, b As MSForms.Label, ativo As Boolean
    Escolha = ""
    Me.Caption = Chr(160)       ' barra de titulo sem texto (espaco invisivel: o titulo continua a servir para encontrar a janela)
    mFundo = EditorLayout.CorSalva("frmObra", "_janela", "back", FUNDO_JANELA)
    Me.BackColor = mFundo
    Me.Width = 690
    Me.Height = 440
    W = Me.InsideWidth: If W < 100 Then W = 680
    If Me.InsideHeight > 100 Then Me.Height = Me.Height - Me.InsideHeight + 392 Else Me.Height = 420

    ' coluna da esquerda: logotipo Point Pear, logotipo EASY e a data da atualizacao
    NovaImagem "imgNLogoPP", 23, 50, 64, 64, PB() & "\logo_janela.jpg"     ' 04/12: logotipos mais pequenos
    On Error Resume Next
    Me.Controls("imgNLogoPP").PictureSizeMode = 3          ' zoom (sem deformar)
    On Error GoTo 0
    NovaImagem "imgNLogoEasy", 23, 286, 64, 55, PB() & "\logo_easy_menu.bmp"
    PorAtualizadoN 0, 344, 110     ' 04/12 23:40: EASY no canto de baixo (enfiamento das Observacoes) e "Atualizado" SEMPRE por baixo do EASY

    ' cartao 1: os 4 campos da ficha
    cx = 110: cw = W - cx - 14: y = 44
    Cartao "crtNFicha", cx, y, cw, 118
    colW = (cw - 14 * 3) / 2
    Set txtNCli = CampoC("txtNCli", "Cliente *", cx + 14, y + 10, colW)
    Set txtNDesc = CampoC("txtNDesc", "Descri" & ChrW(231) & ChrW(227) & "o *", cx + 28 + colW, y + 10, colW)
    Set txtNEnt = Campo("txtNEnt", "Data de entrega", cx + 14, y + 62, colW)          ' 04/12 23:28: nao obrigatoria
    Set txtNResp = CampoC("txtNResp", "Respons" & ChrW(225) & "vel *", cx + 28 + colW, y + 62, colW)
    Set mHist(1) = LerHistN("clientes"): Set mHist(2) = LerHistN("descricoes"): Set mHist(3) = LerHistN("responsaveis")
    txtNEnt.ControlTipText = "Por exemplo 20122026 ou 20/12/2026"

    ' o que ja estava escrito (voltou ao menu) ou o ultimo responsavel deste PC
    mNBusy = True                    ' a preencher: sem abrir sugestoes
    txtNCli.Text = SangriaMiras.NovaCli
    txtNDesc.Text = SangriaMiras.NovaDesc
    txtNEnt.Text = SangriaMiras.NovaEnt
    txtNResp.Text = SangriaMiras.NovaResp
    If Len(txtNResp.Text) = 0 Then txtNResp.Text = GetSetting("MUTOH", "NovaFicha", "Responsavel", "")
    mNBusy = False

    ' cartao 2: as areas (sem titulo; CNC e LASER num so botao "CNC - LASER", pedido do Pedro 04/12)
    y = y + 118 + 10
    Cartao "crtNArea", cx, y, cw, 56
    nomes = Array("bMutoh", "bUv", "bDtf", "bCnc", "bXerox", "bEditar", "bNCanc")
    caps = Array("PRINT", "UV", "DTF", "CNC - LASER", "XEROX", "EDITAR", "Cancelar")
    mods = Array("", "UvArea", "DtfArea", "CncArea", "XrxArea", "", "")
    bw2 = (cw - 28 - 5 * 6) / 6.6   ' 06/12 (Pedro): sem o EDITAR (ja esta na janela FICHA DE SERVICO)                 ' CNC - LASER e mais largo (1,6 botoes)
    x = cx + 14
    For i = 0 To 6
        If i = 5 Then GoTo ProxArea
        ativo = True
        If Len(mods(i)) > 0 Then ativo = AreaExiste(CStr(mods(i)))
        If i = 3 Then ativo = AreaExiste("CncArea") Or AreaExiste("LasArea")
        If i = 5 Then
            Set b = BotaoN(CStr(nomes(i)), CStr(caps(i)), x, y + 12, bw2, 32, &HC7FF&, &H111111)        ' EDITAR: amarelo, letras pretas
        ElseIf i = 6 Then
            Set b = BotaoN(CStr(nomes(i)), CStr(caps(i)), x, y + 12, bw2, 32, &H808080, &HFFFFFF)       ' Cancelar: cinzento
        Else
            Set b = BotaoN(CStr(nomes(i)), CStr(caps(i)), x, y + 12, IIf(i = 3, bw2 * 1.6, bw2), 32, &H111111, IIf(ativo, &HC7FF&, &H9A9A9A))
        End If
        If i = 5 Then
            b.ControlTipText = "Editar uma ficha antiga (n" & ChrW(227) & "o precisa dos campos de cima)"
        ElseIf i = 6 Then
            b.ControlTipText = "Fechar sem fazer nada"
        ElseIf ativo Then
            b.ControlTipText = "Abrir " & caps(i)
        Else
            b.ControlTipText = "EM BREVE"
        End If
        Select Case i
            Case 0: Set bMutoh = b
            Case 1: Set bUv = b
            Case 2: Set bDtf = b
            Case 3: Set bCnc = b
            Case 4: Set bXerox = b
            Case 5: Set bEditar = b
            Case 6: Set bNCanc = b
        End Select
        If i <= 4 And ativo Then mHovOk = mHovOk & ";" & nomes(i) & ";"
        x = x + IIf(i = 3, bw2 * 1.6, bw2) + 6
ProxArea:
    Next i

    ' cartao 3: observacoes (opcional), por baixo das areas
    On Error Resume Next
    Set mCrt1 = Me.Controls("crtNFicha"): Set mCrt2 = Me.Controls("crtNArea")
    On Error GoTo 0
    y = y + 56 + 10
    Cartao "crtNObs", cx, y, cw, 130          ' 05/12 00:12: observacoes maiores
    Dim lo As MSForms.Label, fo As String
    On Error Resume Next
    Set lo = Me.Controls.Add("Forms.Label.1", "lbl_txtNObs", True)
    With lo
        .Left = cx + 14: .Top = y + 10: .Width = cw - 28: .Height = 14
        .Caption = "Observa" & ChrW(231) & ChrW(245) & "es": .Font.Name = "Segoe UI": .Font.Size = 9
        .ForeColor = &H404040: .BackStyle = 0
    End With
    fo = ImagemRedonda(cw - 28, 92, 0, 0, 0, 0, 5, &HFFFFFF, &HFFFFFF, &HB4B4B4)
    If Len(fo) > 0 Then NovaImagem "fx_txtNObs", cx + 14, y + 26, cw - 28, 92, fo
    Set txtNObs = Me.Controls.Add("Forms.TextBox.1", "txtNObs", True)
    With txtNObs
        .Left = cx + 20: .Top = y + 30: .Width = cw - 40: .Height = 84
        .Font.Name = "Segoe UI": .Font.Size = 12           ' letra maior (05/12)
        .BackColor = &HFFFFFF: .ForeColor = &H1A1A1A
        .MultiLine = True: .EnterKeyBehavior = True: .WordWrap = True
        .SpecialEffect = 0
        If Len(fo) > 0 Then .BorderStyle = 0 Else .BorderStyle = 1: .BorderColor = &HB4B4B4
        .Text = SangriaMiras.NovaObs
    End With
    Set mCrt3 = Me.Controls("crtNObs")
    On Error GoTo 0
End Sub

' cartao branco com contorno cinzento e cantos redondos (imagem por tras dos controlos)
Private Sub Cartao(ByVal nome As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single)
    Dim f As String, lb As MSForms.Label
    f = ImagemRedonda(w + 4, h + 4, 0, 0, 4, 4, 8, mFundo, &HFFFFFF, &HC8C8C8)
    If Len(f) > 0 Then
        NovaImagem nome, L, T, w + 4, h + 4, f
    Else
        Set lb = Me.Controls.Add("Forms.Label.1", nome, True)
        lb.Left = L: lb.Top = T: lb.Width = w: lb.Height = h
        lb.BackStyle = 1: lb.BackColor = &HFFFFFF: lb.BorderStyle = 1: lb.BorderColor = &HC8C8C8: lb.Caption = ""
    End If
End Sub

' etiqueta pequena preta com letras amarelas (como "Vinil" na janela do video)
Private Sub Etiqueta(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal T As Single, ByVal w As Single)
    Dim f As String, lb As MSForms.Label
    f = ImagemRedonda(w, 17, 0, 0, 0, 0, 4, &HFFFFFF, &H111111, &H111111)
    If Len(f) > 0 Then NovaImagem "fx_" & nome, L, T, w, 17, f
    Set lb = Me.Controls.Add("Forms.Label.1", nome, True)
    With lb
        .Left = L: .Top = T + 1: .Width = w: .Height = 15
        .Caption = cap: .Font.Name = "Segoe UI": .Font.Size = 9: .Font.Bold = True
        .ForeColor = &HC7FF&: .TextAlign = fmTextAlignCenter
        If Len(f) > 0 Then .BackStyle = 0 Else .BackStyle = 1: .BackColor = &H111111
    End With
End Sub

' campo: titulo pequeno por cima e caixa branca de cantos redondos
Private Function Campo(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal T As Single, ByVal w As Single) As MSForms.TextBox
    Dim lb As MSForms.Label, tb As MSForms.TextBox, f As String
    Set lb = Me.Controls.Add("Forms.Label.1", "lbl_" & nome, True)
    With lb
        .Left = L: .Top = T: .Width = w: .Height = 14
        .Caption = cap: .Font.Name = "Segoe UI": .Font.Size = 9
        .ForeColor = &H404040: .BackStyle = 0
    End With
    f = ImagemRedonda(w, 24, 0, 0, 0, 0, 5, &HFFFFFF, &HFFFFFF, &HB4B4B4)
    If Len(f) > 0 Then NovaImagem "fx_" & nome, L, T + 16, w, 24, f
    Set tb = Me.Controls.Add("Forms.TextBox.1", nome, True)
    With tb
        .Left = L + 6: .Top = T + 19: .Width = w - 12: .Height = 18
        .Font.Name = "Segoe UI": .Font.Size = 11
        .BackColor = &HFFFFFF: .ForeColor = &H1A1A1A
        .SpecialEffect = 0
        If Len(f) > 0 Then .BorderStyle = 0 Else .BorderStyle = 1: .BorderColor = &HB4B4B4
    End With
    Set Campo = tb
End Function

' campo com SUGESTOES: caixa (sem seta) onde, ao escrever, aparece logo a lista do que ja foi usado
Private Function CampoC(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal T As Single, ByVal w As Single) As MSForms.ComboBox
    Dim lb As MSForms.Label, cb As MSForms.ComboBox, f As String
    Set lb = Me.Controls.Add("Forms.Label.1", "lbl_" & nome, True)
    With lb
        .Left = L: .Top = T: .Width = w: .Height = 14
        .Caption = cap: .Font.Name = "Segoe UI": .Font.Size = 9
        .ForeColor = &H404040: .BackStyle = 0
    End With
    f = ImagemRedonda(w, 24, 0, 0, 0, 0, 5, &HFFFFFF, &HFFFFFF, &HB4B4B4)
    If Len(f) > 0 Then NovaImagem "fx_" & nome, L, T + 16, w, 24, f
    Set cb = Me.Controls.Add("Forms.ComboBox.1", nome, True)
    With cb
        .Left = L + 6: .Top = T + 19: .Width = w - 12: .Height = 18
        .Font.Name = "Segoe UI": .Font.Size = 11
        .BackColor = &HFFFFFF: .ForeColor = &H1A1A1A
        .Style = 0: .MatchEntry = 2: .MatchRequired = False      ' escreve-se a vontade; a lista so sugere
        .ShowDropButtonWhen = 0                                   ' sem seta
        .ListRows = 8
        .SpecialEffect = 0
        If Len(f) > 0 Then .BorderStyle = 0 Else .BorderStyle = 1: .BorderColor = &HB4B4B4
    End With
    Set CampoC = cb
End Function

' Ao escrever: a lista mostra so o que comeca (ou tem) o que ja se escreveu, e abre-se logo
Private Sub Sugerir(ByVal cb As MSForms.ComboBox, ByVal qual As Long, ByVal maiusc As Boolean)
    ' 05/12 00:35 (Pedro): a lista da propria caixa so deixava escolher a 1.a/2.a sugestao. Agora as sugestoes aparecem
    ' numa lista PROPRIA por baixo do campo: setas para cima/baixo, Enter ou clique para escolher, Esc fecha a lista.
    Dim t As String, p As Long, v As Variant, n As Long, u As String, prim As New Collection, resto As New Collection
    If mNBusy Then Exit Sub
    mNBusy = True
    On Error Resume Next
    t = cb.Text: p = cb.SelStart
    If maiusc And t <> UCase$(t) Then t = UCase$(t): cb.Text = t: cb.SelStart = p
    u = UCase$(Trim$(t))
    CriarSug
    mSug.Clear
    If Len(u) > 0 And Not mHist(qual) Is Nothing Then
        For Each v In mHist(qual)
            If UCase$(Left$(v, Len(u))) = u Then
                If UCase$(v) <> u Then prim.Add v
            ElseIf InStr(1, v, u, vbTextCompare) > 0 Then
                resto.Add v
            End If
        Next
        For Each v In prim
            If n < 30 Then mSug.AddItem v: n = n + 1
        Next
        For Each v In resto
            If n < 30 Then mSug.AddItem v: n = n + 1
        Next
    End If
    If n > 0 Then
        Set mSugAlvo = cb
        mSug.Left = cb.Left - 6: mSug.Top = cb.Top + cb.Height + 5: mSug.Width = cb.Width + 12
        mSug.Height = IIf(n > 7, 7, n) * 15.5 + 4
        mSug.ListIndex = -1
        mSug.Visible = True: mSug.ZOrder 0
    Else
        FecharSug
    End If
    mNBusy = False
End Sub

Private Sub CriarSug()
    If Not mSug Is Nothing Then Exit Sub
    Set mSug = Me.Controls.Add("Forms.ListBox.1", "lstSug", False)
    With mSug
        .Font.Name = "Segoe UI": .Font.Size = 10
        .BackColor = &HFFFFFF: .ForeColor = &H1A1A1A
        .BorderStyle = 1: .BorderColor = &HB4B4B4: .SpecialEffect = 0
        .TabStop = False
    End With
End Sub

Private Sub FecharSug()
    On Error Resume Next
    If mSug Is Nothing Then Exit Sub
    mSug.Visible = False
    Set mSugAlvo = Nothing
End Sub

Private Sub EscolherSug()
    Dim v As String
    On Error Resume Next
    If mSug Is Nothing Or mSugAlvo Is Nothing Then Exit Sub
    If mSug.ListIndex < 0 Then Exit Sub
    v = mSug.List(mSug.ListIndex)
    mNBusy = True
    mSugAlvo.Text = v
    mSugAlvo.SelStart = Len(v)
    mNBusy = False
    mSugAlvo.SetFocus
    FecharSug
End Sub

' teclas no campo com a lista aberta: True = a tecla foi usada pela lista
Private Function TeclaSug(ByVal cb As Object, ByVal k As Long) As Boolean
    On Error Resume Next
    If mSug Is Nothing Then Exit Function
    If Not mSug.Visible Or Not (mSugAlvo Is cb) Then Exit Function
    Select Case k
        Case 40: If mSug.ListIndex < mSug.ListCount - 1 Then mSug.ListIndex = mSug.ListIndex + 1
                 TeclaSug = True                                      ' seta para baixo
        Case 38: If mSug.ListIndex > 0 Then mSug.ListIndex = mSug.ListIndex - 1
                 TeclaSug = True                                      ' seta para cima
        Case 13, 9: If mSug.ListIndex >= 0 Then EscolherSug: TeclaSug = (k = 13)   ' Enter / Tab escolhe
        Case 27: FecharSug: TeclaSug = True                           ' Esc so fecha a lista
    End Select
End Function

Private Sub mSug_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EscolherSug
End Sub

' Historico (o mesmo da janela SERVICOS): ficheiros <campo>_<PC>.txt na pasta partilhada da PRODUCAO
' (\\...\PRODUCAO\EASY\historico) e na pasta deste PC. O mais recente primeiro, sem repetidos.
Private Function LerHistN(ByVal campo As String) As Collection
    Dim c As New Collection, vistos As Object, pastas As New Collection, p As Variant, d As String, fics As Collection, fc As Variant
    On Error Resume Next
    Set vistos = CreateObject("Scripting.Dictionary")
    For Each p In Array("\\PRODUCAO\PRODUCAO", "\\192.168.1.5\PRODUCAO", "\\192.168.1.8\PRODUCAO", "\\100.69.173.78\PRODUCAO")
        If Len(Dir(p & "\EASY\historico\", vbDirectory)) > 0 Then pastas.Add p & "\EASY\historico\": Exit For
    Next
    pastas.Add PB() & "\Instalador Servi" & ChrW(231) & "os\historico\"
    pastas.Add PB() & "\historico\"
    For Each p In pastas
        Set fics = New Collection
        d = Dir(p & campo & "_" & Environ$("COMPUTERNAME") & ".txt")      ' primeiro o deste PC
        If Len(d) > 0 Then fics.Add p & d
        d = Dir(p & campo & "*.txt")
        Do While Len(d) > 0
            fics.Add p & d
            d = Dir()
        Loop
        For Each fc In fics
            LerFichN CStr(fc), c, vistos
        Next
    Next
    Set LerHistN = c
End Function

Private Sub LerFichN(ByVal p As String, ByVal c As Collection, ByVal vistos As Object)
    Dim f As Integer, ln As String
    On Error Resume Next
    f = FreeFile
    Open p For Input As #f
    If Err.Number <> 0 Then Exit Sub
    Do While Not EOF(f)
        Line Input #f, ln
        ln = Trim$(ln)
        If Len(ln) > 0 Then
            If Not vistos.Exists(UCase$(ln)) Then vistos.Add UCase$(ln), 1: c.Add ln
        End If
    Loop
    Close #f
End Sub

' botao redondo (imagem com sombra). O TEXTO fica SEMPRE centrado no retangulo (na altura e na largura): a etiqueta do
' texto ajusta-se ao tamanho das letras e e posta ao meio; por cima fica uma etiqueta transparente do tamanho do botao
' que apanha o clique (04/12 23:30, Pedro: "as letras nao estao centradas... nao pode voltar a acontecer").
Private Function BotaoN(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal T As Single, _
                        ByVal w As Single, ByVal h As Single, ByVal cor As Long, ByVal tx As Long, _
                        Optional ByVal bg As Long = &HFFFFFF) As MSForms.Label
    Dim b As MSForms.Label, lt As MSForms.Label, f As String
    On Error Resume Next
    cor = EditorLayout.CorSalva("frmObra", nome, "back", cor)
    tx = EditorLayout.CorSalva("frmObra", nome, "fore", tx)
    f = ImagemRedonda(w + 4, h + 4, 0, 0, 4, 4, 9, bg, cor, cor)
    If Len(f) > 0 Then NovaImagem "fx_" & nome, L, T, w + 4, h + 4, f
    Set lt = Me.Controls.Add("Forms.Label.1", "t_" & nome, True)
    With lt
        .Caption = cap: .Font.Name = "Segoe UI": .Font.Size = 11: .Font.Bold = True
        .ForeColor = tx: .BorderStyle = 0: .SpecialEffect = 0: .WordWrap = False
        .AutoSize = True                              ' fica do tamanho exato do texto
        .AutoSize = False
        .Left = L + (w - .Width) / 2                  ' ao meio na largura
        ' ao meio na ALTURA (04/12 23:49, Pedro: as letras ficavam sempre encostadas em cima): a etiqueta do Segoe UI tem
        ' espaco vazio por baixo das letras, por isso centra-se o MEIO DAS MAIUSCULAS e nao a etiqueta:
        ' as maiusculas vao de 0,38 a 1,08 do tamanho da letra a contar do topo -> o meio esta a 0,73 do tamanho
        .Height = .Font.Size * 1.45
        .Top = T + h / 2 - .Font.Size * 0.74           ' (regra unica para todos os botoes do EASY, igual ao frmAviso)
        If Len(f) > 0 Then .BackStyle = 0 Else .BackStyle = 1: .BackColor = cor
    End With
    Set b = Me.Controls.Add("Forms.Label.1", nome, True)
    With b
        .Left = L: .Top = T: .Width = w: .Height = h
        .Caption = "": .BackStyle = 0: .BorderStyle = 0: .SpecialEffect = 0
    End With
    Set BotaoN = b
End Function

' "Atualizado <data>" por baixo dos logotipos
Private Sub PorAtualizadoN(ByVal L As Single, ByVal T As Single, ByVal w As Single)
    ' 04/12 23:48 (Pedro): por baixo do EASY, logo a VERSAO e depois a data/hora da atualizacao (2 etiquetas separadas:
    ' a mudanca de linha numa so etiqueta nao aparecia e o texto saia da janela)
    Dim lb As MSForms.Label, txt As String, ver As String, f As Integer, p As Variant
    On Error Resume Next
    For Each p In Array(PB() & "\versao.txt", "C:\EASY\Instalador Servi" & ChrW(231) & "os\versao.txt")
        If Len(ver) = 0 And Len(Dir(p)) > 0 Then
            f = FreeFile: Open p For Input As #f: Line Input #f, ver: Close #f
            ver = Trim$(ver)
        End If
    Next
    txt = GetSetting("MUTOH", "Atualizar", "Quando", "")
    If Len(txt) = 0 Then
        If Len(Dir(PB() & "\SangriaMiras.bas")) > 0 Then txt = Format(FileDateTime(PB() & "\SangriaMiras.bas"), "dd/mm/yyyy HH:nn")
    End If
    If Len(ver) > 0 Then
        Set lb = Me.Controls.Add("Forms.Label.1", "lblNVersao", True)
        With lb
            .Left = L: .Top = T: .Width = w: .Height = 14
            .Caption = "Vers" & ChrW(227) & "o " & LCase(ver)   ' 05/12 (Pedro): letra da versao em minuscula (3.2b)
            .Font.Name = "Segoe UI": .Font.Size = 9: .Font.Bold = True
            .ForeColor = &H1A1A1A: .BackStyle = 0: .TextAlign = fmTextAlignCenter: .WordWrap = False
        End With
    End If
    If Len(txt) > 0 Then
        Set lb = Me.Controls.Add("Forms.Label.1", "lblNAtual", True)
        With lb
            .Left = L: .Top = T + 14: .Width = w: .Height = 13
            .Caption = txt
            .Font.Name = "Segoe UI": .Font.Size = 7.5: .Font.Bold = True
            .ForeColor = &H606060: .BackStyle = 0: .TextAlign = fmTextAlignCenter: .WordWrap = False
        End With
    End If
End Sub

' Verifica os 4 campos e guarda-os para o resto do servico. False = falta alguma coisa (ja avisou).
Private Function NovaFichaOk() As Boolean
    Dim cli As String, desc As String, ent As String, resp As String, dg As String, dd As Date, okD As Boolean
    cli = UCase$(Trim$(txtNCli.Text)): desc = Trim$(txtNDesc.Text)
    ent = Trim$(txtNEnt.Text): resp = UCase$(Trim$(txtNResp.Text))
    If Len(cli) = 0 Then MsgN "Preencha o Cliente.": txtNCli.SetFocus: Exit Function
    If Len(desc) = 0 Then MsgN "Preencha a Descri" & ChrW(231) & ChrW(227) & "o do trabalho.": txtNDesc.SetFocus: Exit Function
    If Len(ent) = 0 Then okD = True: GoTo DataOk          ' data de entrega nao e obrigatoria
    dg = Replace(Replace(Replace(ent, "/", ""), "-", ""), ".", "")
    If Len(dg) = 8 And IsNumeric(dg) Then
        On Error Resume Next
        dd = DateSerial(CInt(Mid$(dg, 5, 4)), CInt(Mid$(dg, 3, 2)), CInt(Left$(dg, 2)))
        okD = (Err.Number = 0)
        If okD Then okD = (Day(dd) = CInt(Left$(dg, 2)) And Month(dd) = CInt(Mid$(dg, 3, 2)))
        On Error GoTo 0
    End If
    If Not okD Then MsgN "Escreva a data de entrega s" & ChrW(243) & " com n" & ChrW(250) & "meros, por exemplo 20122026.": txtNEnt.SetFocus: Exit Function
DataOk:
    If Len(ent) > 0 And dd < Date Then MsgN "A data de entrega n" & ChrW(227) & "o pode ser anterior a hoje (" & Format(Date, "dd/mm/yyyy") & ").": txtNEnt.SetFocus: Exit Function
    If Len(resp) = 0 Then MsgN "Preencha o Respons" & ChrW(225) & "vel (quem faz a ficha).": txtNResp.SetFocus: Exit Function
    SangriaMiras.NovaCli = cli
    SangriaMiras.NovaDesc = desc
    If Len(ent) > 0 Then SangriaMiras.NovaEnt = Format(dd, "dd/mm/yyyy") Else SangriaMiras.NovaEnt = ""
    SangriaMiras.NovaResp = resp
    SangriaMiras.NovaObs = Trim$(txtNObs.Text)
    SaveSetting "MUTOH", "NovaFicha", "Responsavel", resp
    NovaFichaOk = True
End Function

Private Sub MsgN(ByVal t As String)
    EditorLayout.EasyMsg t, vbExclamation, "SERVI" & ChrW(199) & "O"
End Sub

' cliente e responsavel sempre em maiusculas (ja ao escrever)
Private Sub txtNCli_Change(): Sugerir txtNCli, 1, True: End Sub
Private Sub txtNDesc_Change(): Sugerir txtNDesc, 2, False: End Sub
Private Sub txtNResp_Change(): Sugerir txtNResp, 3, True: End Sub
Private Sub Maiusc(ByVal tb As Object)
    Dim p As Long
    If mNBusy Then Exit Sub
    If tb.Text = UCase$(tb.Text) Then Exit Sub
    mNBusy = True
    p = tb.SelStart
    tb.Text = UCase$(tb.Text)
    tb.SelStart = p
    mNBusy = False
End Sub

' Esc em qualquer campo = Cancelar
Private Sub txtNCli_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If TeclaSug(txtNCli, KeyCode) Then KeyCode = 0: Exit Sub
    If KeyCode = 27 Then bNCanc_Click
End Sub
Private Sub txtNCli_Enter()
    If Not (mSugAlvo Is txtNCli) Then FecharSug
End Sub
Private Sub txtNDesc_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If TeclaSug(txtNDesc, KeyCode) Then KeyCode = 0: Exit Sub
    If KeyCode = 27 Then bNCanc_Click
End Sub
Private Sub txtNDesc_Enter()
    If Not (mSugAlvo Is txtNDesc) Then FecharSug
End Sub
Private Sub txtNEnt_Enter()
    FecharSug
End Sub
Private Sub txtNEnt_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 27 Then bNCanc_Click
End Sub
Private Sub txtNResp_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If TeclaSug(txtNResp, KeyCode) Then KeyCode = 0: Exit Sub
    If KeyCode = 27 Then bNCanc_Click
End Sub
Private Sub txtNResp_Enter()
    If Not (mSugAlvo Is txtNResp) Then FecharSug
End Sub

' ---- rato por cima dos botoes: amarelo com letras pretas ----
Private Sub HoverOn(ByVal nome As String)
    If mHover = nome Then Exit Sub
    HoverOff
    If InStr(mHovOk, ";" & nome & ";") = 0 Then Exit Sub
    PintarBotao nome, &HC7FF&, &H111111
    mHover = nome
End Sub
Private Sub HoverOff()
    If Len(mHover) = 0 Then Exit Sub
    PintarBotao mHover, &H111111, &HC7FF&
    mHover = ""
End Sub
Private Sub PintarBotao(ByVal nome As String, ByVal cor As Long, ByVal tx As Long)
    Dim im As Object, f As String
    On Error Resume Next
    Set im = Me.Controls("fx_" & nome)
    If Not im Is Nothing Then
        f = ImagemRedonda(im.Width, im.Height, 0, 0, 4, 4, 9, &HFFFFFF, cor, cor)
        If Len(f) > 0 Then im.Picture = LoadPicture(f)
    End If
    Me.Controls("t_" & nome).ForeColor = tx
End Sub
Private Sub bMutoh_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverOn "bMutoh": End Sub
Private Sub bUv_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverOn "bUv": End Sub
Private Sub bDtf_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverOn "bDtf": End Sub
Private Sub bCnc_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverOn "bCnc": End Sub
Private Sub bXerox_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverOn "bXerox": End Sub
Private Sub bEditar_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverOff: End Sub
Private Sub bNCanc_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverOff: End Sub
Private Sub mCrt1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverOff: HoverPed -1: End Sub
Private Sub mCrt2_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverOff: End Sub
Private Sub mCrt3_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverOff: End Sub

Private Sub bNCanc_Click()
    Escolha = ""
    Me.Hide
End Sub
' ============================ fim NOVA FICHA ============================

' Data da ultima atualizacao do EASY neste PC, por baixo do logotipo.
' Em vez da janela que saltava no arranque (prendia o Corel), a data fica sempre aqui a vista.
Private Sub PorDataAtualizacao(ByVal T As Single)
    Dim lb As MSForms.Label, w As Single, txt As String
    On Error Resume Next
    ' le direto do registo (nao chama o InstaladorMUTOH: esse modulo nem sempre esta atualizado ao mesmo tempo)
    txt = GetSetting("MUTOH", "Atualizar", "Quando", "")
    ' ainda sem registo: usa a data do proprio ficheiro instalado
    If Len(txt) = 0 Then
        If Len(Dir(PB() & "\SangriaMiras.bas")) > 0 Then txt = Format(FileDateTime(PB() & "\SangriaMiras.bas"), "dd/mm/yyyy HH:nn")
    End If
    If Len(txt) = 0 Then Exit Sub
    txt = "Atualizado " & txt
    w = Me.InsideWidth: If w < 100 Then w = Me.Width - 8
    Set lb = Me.Controls.Add("Forms.Label.1", "lblAtualizado", True)
    With lb
        .Left = 0: .Top = T: .Width = w: .Height = 20
        .Caption = txt
        .Font.Name = "Segoe UI": .Font.Size = 10: .Font.Bold = True
        .ForeColor = &H404040: .BackStyle = 0: .TextAlign = fmTextAlignCenter
        .WordWrap = False
    End With
End Sub

' o logotipo e a data "Atualizado" nunca ficam cortados no fundo da janela: se passarem do fundo, sobem os dois
Private Sub LogoDentro()
    Dim lg As Object, dt As Object, fundo As Single, d As Single
    On Error Resume Next
    Set lg = Me.Controls("imgLogoMenu"): Set dt = Me.Controls("lblAtualizado")
    If dt Is Nothing Then Exit Sub
    fundo = 525 + BP - 18                         ' altura util da janela menos a margem (cantos redondos)
    d = dt.Top + dt.Height - fundo
    If d > 0 Then
        dt.Top = dt.Top - d
        If Not lg Is Nothing Then lg.Top = lg.Top - d
    End If
    If Not lg Is Nothing Then                     ' e a data fica sempre por baixo do logotipo, sem o tapar
        If dt.Top < lg.Top + lg.Height Then lg.Top = dt.Top - lg.Height
    End If
End Sub

' Logotipo Easy Print (imagem ja com sombra, logo_easy_menu.bmp); se faltar, nao aparece
Private Sub PorLogoMenu(ByVal T As Single)
    Const LW As Single = 112
    Const LH As Single = 96
    Dim im As MSForms.Image
    On Error Resume Next
    If Me.InsideWidth > 100 Then BX = (Me.InsideWidth - LW) / 2 Else BX = 14
    Set im = NovaImagem("imgLogoMenu", BX, T, LW, LH, PB() & "\logo_easy_menu.bmp")
    If Me.InsideWidth > 100 Then BX = (Me.InsideWidth - BW) / 2 - 4 Else BX = 10    ' botoes um bocadinho para a esquerda
End Sub

Private Sub UserForm_Activate()
    Dim k As Double
    On Error Resume Next
    If SangriaMiras.PedidosModo Then AtivarPedidos: Exit Sub
    If SangriaMiras.EditarModo Then AtivarEditar: Exit Sub
    If SangriaMiras.ConcluidoModo Then AtivarConcluido: Exit Sub
    If SangriaMiras.FichasModo Then AtivarFichas: Exit Sub
    If Not mEscalada Then
        mEscalada = True
        k = FatorEcra(Me.Caption, Me.Width)      ' monitores grandes: encolhe para o mesmo tamanho fisico
        If k < 0.97 Then Me.Zoom = CInt(100 * k): Me.Width = Me.Width * k: Me.Height = Me.Height * k
    End If
    BarraAzul Me.Caption
    ' 05/12 00:11 (Pedro): "SERVICO" encostado a esquerda e "Nova ficha" ao centro da barra
    BarraCriar Me, "SERVI" & ChrW(199) & "O", False, 100
    Set mTitF = Me.Controls("tit_fundo"): Set mTit = Me.Controls("tit_barra"): Set mTitX = Me.Controls("tit_x")
    TituloDois "Nova ficha"
    EditorLayout.Aplicar Me
    CentrarJanela Me.Caption, 8       ' nova ficha: ao centro do Corel, um pouco mais acima
    BarraCortar Me
    CantosRedondos
    If Len(txtNCli.Text) = 0 Then txtNCli.SetFocus Else txtNDesc.SetFocus
End Sub

' Janela "Concluido" / "Verifique no Corel" (fim do trabalho), no estilo das outras janelas do EASY (pedido do Pedro, 29/11):
' fundo cinzento claro, cartao branco com sombra e cantos redondos com o texto e as miniaturas, faixa preta/amarela em cima
' e botoes pretos com letras amarelas. Sem verde. Fica ao centro do monitor.
Private Sub IniciarConcluido()
    Dim l As MSForms.Label, w As Single, rev As Boolean, nl As Long, hh As Single, T0 As Single, hc As Single
    Dim f As String, im As MSForms.Image, yy As Single, oi As Long, pth As String, bw As Single, yb As Single
    On Error Resume Next
    Escolha = "": Confirmou = False
    rev = SangriaMiras.ConfirmarModo
    mFundo = EditorLayout.CorSalva("frmObra", "_janela", "back", FUNDO_JANELA)   ' 05/12: ANTES da janela nova (sem isto o fundo das caixas redondas saia PRETO)
    If Not rev Then Me.BackColor = mFundo: IniciarFichaConcluida: Exit Sub      ' 05/12: janela nova "Ficha concluida"
    Me.BackColor = mFundo
    If rev Then
        Me.Caption = "SERVI" & ChrW(199) & "O " & ChrW(183) & " rever no Corel"
        nl = SangriaMiras.NObjetos()
        If nl < 1 Then nl = 1
        hh = nl * 26
        Me.Width = 224                           ' 13:28 mais pequena
    Else
        Me.Caption = "SERVI" & ChrW(199) & "O " & ChrW(183) & " conclu" & ChrW(237) & "do"
        hh = 0
        Me.Width = 150                           ' 13:28 mais pequena
    End If
    w = Me.InsideWidth
    If w < 100 Then w = Me.Width - 8
    T0 = BarraHF(Me) + 14                    ' 01/12: mais espaco entre o cartao branco e o fundo
    hc = 56 + hh + IIf(rev, 4, 0)                  ' altura do cartao branco
    If Not rev Then hc = Me.Width * 1.45 - T0 - 10 - 33 - 30   ' concluido: janela AO ALTO como as outras (Pedro 01/12)
    ' altura util: faixa + cartao + botoes + margem
    Me.Height = 200
    yb = T0 + hc + 14
    If Me.InsideHeight > 20 Then Me.Height = Me.Height - Me.InsideHeight + yb + 19 + 20 Else Me.Height = yb + 19 + 14 + 30
    ' cartao branco com sombra
    f = ImagemRedonda(w - 36 + 4, hc + 4, 0, 0, 4, 4, 9, mFundo, &HFFFFFF, &HFFFFFF)
    If Len(f) > 0 Then Set im = NovaImagem("fx_cartaoC", 18, T0, w - 36 + 4, hc + 4, f)
    If Not im Is Nothing Then im.ZOrder 1
    Set l = Me.Controls.Add("Forms.Label.1", "lblConc", True)
    With l
        .Left = 18: .Top = T0 + IIf(rev, 8, hc / 2 - 22): .Width = w - 36: .Height = 22
        .Caption = IIf(rev, "Verifique no Corel", "Conclu" & ChrW(237) & "do")
        .Font.Name = "Segoe UI": .Font.Size = IIf(rev, 10, 11): .Font.Bold = True
        .ForeColor = &H1A1A1A: .BackStyle = 0: .TextAlign = fmTextAlignCenter
    End With
    Set l = Me.Controls.Add("Forms.Label.1", "lblPlanos", True)
    With l
        .Left = 18: .Top = T0 + IIf(rev, 32, hc / 2 + 4): .Width = w - 36: .Height = IIf(rev, 16, 28)
        ' 04/12 23:58 (Pedro): no fim ja nao diz "Planos a imprimir" (com varios trabalhos nao fazia sentido)
        If rev Then .Caption = "Planos a imprimir: " & SangriaMiras.PlanosAImprimir() Else .Caption = "Ficha e ficheiros guardados": .WordWrap = True
        .Font.Name = "Segoe UI": .Font.Size = 8: .Font.Bold = True
        .ForeColor = &H606060: .BackStyle = 0: .TextAlign = fmTextAlignCenter
    End With
    If rev Then
        ' uma linha por objeto, com a miniatura do objeto a esquerda
        yy = T0 + 54
        For oi = 1 To SangriaMiras.NObjetos()
            pth = SangriaMiras.PreviewObj(oi)
            If Len(pth) > 0 Then NovaImagem "imgOb" & oi, 30, yy, 22, 22, pth
            Set l = Me.Controls.Add("Forms.Label.1", "lblOb" & oi, True)
            With l
                .Left = 58: .Top = yy + 5: .Width = w - 36 - 50: .Height = 13
                .Caption = SangriaMiras.LinhaObjeto(oi)
                .Font.Name = "Segoe UI": .Font.Size = 8: .Font.Bold = False
                .ForeColor = &H1A1A1A: .BackStyle = 0: .TextAlign = fmTextAlignLeft
            End With
            yy = yy + 26
        Next oi
    End If
    ' botoes pretos com letras amarelas (como o menu)
    bw = 62
    If rev Then
        Set bOkC = BotaoPeq("bOkC", "OK", w / 2 - bw - 5, yb, bw, &H0&, F_AMARELO)
        Set bCancC = BotaoPeq("bCancC", "Cancelar", w / 2 + 5, yb, bw, &H0&, F_AMARELO)
    Else
        Set bOkC = BotaoPeq("bOkC", "OK", (w - bw) / 2, yb, bw, &H0&, F_AMARELO)
    End If
End Sub

Private Sub AtivarConcluido()
    On Error Resume Next
    BarraAzul Me.Caption
    BarraCriar Me, IIf(SangriaMiras.ConfirmarModo, "REVER", "Conclus" & ChrW(227) & "o da ficha"), False, 100   ' 05/12 04:34 (Pedro): so "Conclusao da ficha"
    Set mTitF = Me.Controls("tit_fundo"): Set mTit = Me.Controls("tit_barra"): Set mTitX = Me.Controls("tit_x")
    ' 05/12 02:54 (Pedro): em cima diz "FICHA CONCLUIDA", encostado a esquerda (regra de todas as janelas)
    If Not SangriaMiras.ConfirmarModo Then mTit.TextAlign = 1: mTit.Left = 16: mTit.Width = Me.InsideWidth - 70
    CentrarJanela Me.Caption, IIf(SangriaMiras.ConfirmarModo, 7, 6)   ' rever: no sitio do menu das areas (a direita, em cima); concluido: ao centro do monitor
    BarraCortar Me
    CantosRedondos
End Sub

Private Sub bOkC_Click()
    Confirmou = True
    Me.Hide
End Sub

Private Sub bCancC_Click()
    Confirmou = False
    CancelouE = True
    Me.Hide
End Sub

' Quadrado pequeno (preto e amarelo, estilo EASY) no canto inferior direito do Corel:
' fica aberto enquanto se edita o desenho; OK guarda, Cancelar desfaz.
Private Sub IniciarEditar()
    Dim w As Single, bw As Single, T As Single
    Escolha = "": Confirmou = False: CancelouE = False
    Me.Caption = "EDITAR" & Chr(160)
    mFundo = EditorLayout.CorSalva("frmObra", "_janela", "back", FUNDO_JANELA)
    Me.BackColor = mFundo
    Me.Width = 140
    Me.Height = 118
    ' area util = faixa amarela pequena + botoes + margem em baixo
    If Me.InsideHeight > 20 Then Me.Height = Me.Height - Me.InsideHeight + 56
    w = Me.InsideWidth
    If w < 60 Then w = Me.Width - 8
    bw = (w - 26) / 2
    T = BarraHF(Me) + 5
    If TraceContorno.EditarSoObjeto Then
        ' 05/12 19:40 (Pedro): lembrar de agrupar antes do OK
        Dim lgA As MSForms.Label
        Set lgA = Me.Controls.Add("Forms.Label.1", "lblAgrupe", True)
        lgA.Left = 4: lgA.Top = T - 1: lgA.Width = w - 8: lgA.Height = 13
        lgA.Caption = "No fim, agrupe os objetos (Ctrl+G)"
        lgA.Font.Name = "Segoe UI": lgA.Font.Size = 7: lgA.Font.Bold = True
        lgA.ForeColor = &H1A1A1A: lgA.BackStyle = 0: lgA.TextAlign = fmTextAlignCenter
        T = T + 14: Me.Height = Me.Height + 14
    End If
    Set bOkE = BotaoPeq("bOkE", "OK", 8, T, bw, F_AMARELO, &H0&)
    Set bCancE = BotaoPeq("bCancE", "Cancelar", 18 + bw, T, bw, &HFFFFFF, &H0&)
    bOkE.ControlTipText = "Guardar e voltar " & ChrW(224) & " janela"
    bCancE.ControlTipText = "Voltar " & ChrW(224) & " janela (para desfazer o que editou, use Ctrl+Z no Corel antes de carregar aqui)"
End Sub

' Botao pequeno do quadrado de editar: retangulo arredondado com sombra, sem friso, e o texto por cima
Private Function BotaoPeq(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal T As Single, _
                          ByVal w As Single, ByVal cor As Long, ByVal tx As Long) As MSForms.Label
    Const H As Single = 19
    Dim b As MSForms.Label, im As MSForms.Image, f As String
    On Error Resume Next
    f = ImagemRedonda(w + 4, H + 4, 0, 0, 4, 4, 7, mFundo, cor, cor)
    If Len(f) > 0 Then Set im = NovaImagem("fx_" & nome, L, T, w + 4, H + 4, f)
    Set b = Me.Controls.Add("Forms.Label.1", nome, True)
    b.Left = L: b.Top = T + 3: b.Width = w: b.Height = H - 5
    b.Caption = cap
    b.Font.Name = "Segoe UI": b.Font.Size = 8: b.Font.Bold = True
    b.ForeColor = tx: b.TextAlign = fmTextAlignCenter
    b.BorderStyle = 0: b.SpecialEffect = 0
    If im Is Nothing Then
        b.BackStyle = 1: b.BackColor = cor
    Else
        b.BackStyle = 0
    End If
    Set BotaoPeq = b
End Function

Private Sub bOkE_Click()
    ' 05/12 19:40 (Pedro): nao deixa fazer OK com varios objetos soltos selecionados - tem de os agrupar
    Dim nSel As Long
    On Error Resume Next
    nSel = 0: nSel = ActiveSelectionRange.Count
    On Error GoTo 0
    If TraceContorno.EditarSoObjeto And nSel > 1 Then
        EditorLayout.Aviso "Agrupe os objetos (Ctrl+G) antes de carregar em OK.", "EDITAR"
        Exit Sub
    End If
    Confirmou = True
    Me.Hide
End Sub

Private Sub bCancE_Click()
    Confirmou = False
    CancelouE = True
    Me.Hide
End Sub

Private Sub AtivarEditar()
    On Error Resume Next
    BarraAzul Me.Caption
    BarraCriar Me, "EDITAR", False, 100
    Set mTitF = Me.Controls("tit_fundo"): Set mTit = Me.Controls("tit_barra"): Set mTitX = Me.Controls("tit_x")
    CentrarJanela Me.Caption, 4
    BarraCortar Me
    CantosRedondos
End Sub

' ======================= ESCOLHER FICHA (botao EDITAR) =======================
' Tabela com as fichas do EasyPrint (as mais recentes primeiro). Clica-se na linha (fica amarela) e em "Editar ficha"
' (ou duplo clique / Enter). A caixa "Procurar" filtra por qualquer coluna; setas para cima/baixo mudam a linha.
Private Sub IniciarFichas()
    Dim w As Single, T As Single, hdr As Variant, wd As Variant, i As Long, j As Long, x As Single, l As MSForms.Label, LT As Single, LW As Single
    Escolha = ""
    Me.Caption = "EDITAR FICHA" & Chr(160)
    Me.BackColor = &HF3F3F3
    Me.Width = 1004
    Me.Height = 560
    w = Me.InsideWidth
    If w < 100 Then w = Me.Width - 12
    CarregarFichas SangriaMiras.FichasTxt
    T = 46
    Set l = Me.Controls.Add("Forms.Label.1", "lblProc", True)
    With l
        .Left = 14: .Top = T + 3: .Width = 60: .Height = 16
        .Caption = "Procurar:": .BackStyle = 0
        .Font.Name = "Segoe UI": .Font.Size = 10: .ForeColor = &H404040
    End With
    Set mProc = Me.Controls.Add("Forms.TextBox.1", "txtProc", True)
    With mProc
        .Left = 74: .Top = T: .Width = 260: .Height = 20
        .Font.Name = "Segoe UI": .Font.Size = 10
        .SpecialEffect = 0: .BorderStyle = 1: .BorderColor = &HC8C8C8
        .ControlTipText = "Escreva parte do cliente, descri" & ChrW(231) & ChrW(227) & "o, respons" & ChrW(225) & "vel ou n" & ChrW(250) & "mero"
    End With
    T = T + 30
    wd = Split(F_COLS, ";")
    hdr = Array("N." & ChrW(186), "Cliente", ChrW(193) & "rea", "Descri" & ChrW(231) & ChrW(227) & "o", "Qtd.", "In" & ChrW(237) & "cio", "Entrega", "Respons" & ChrW(225) & "vel", "Edit" & ChrW(225) & "vel")
    x = 15
    For i = 0 To UBound(hdr)
        Set l = Me.Controls.Add("Forms.Label.1", "hdr" & i, True)
        With l
            .Left = x: .Top = T: .Width = Val(wd(i)): .Height = 16
            .Caption = " " & hdr(i): .BackStyle = 0
            .Font.Name = "Segoe UI": .Font.Size = 8: .Font.Bold = True: .ForeColor = &H202020
        End With
        x = x + Val(wd(i))
    Next i
    T = T + 18
    ' caixa branca com moldura cinzenta
    LT = T: LW = F_LW
    Set l = Me.Controls.Add("Forms.Label.1", "lstFundo", True)
    With l
        .Left = 14: .Top = LT: .Width = LW: .Height = F_NV * F_RH + 2
        .BackStyle = 1: .BackColor = &HFFFFFF: .BorderStyle = 1: .BorderColor = &HC8C8C8: .Caption = ""
    End With
    ' celulas das linhas visiveis
    For i = 0 To F_NV - 1
        x = 15
        For j = 0 To 8
            Set l = Me.Controls.Add("Forms.Label.1", "c" & i & "_" & j, True)
            With l
                .Left = x: .Top = LT + 1 + i * F_RH: .Width = Val(wd(j)): .Height = F_RH
                .BackStyle = 1: .BackColor = &HFFFFFF: .ForeColor = &H202020
                .Font.Name = "Segoe UI": .Font.Size = 8
                .WordWrap = False: .Caption = ""
            End With
            Set mCel(i, j) = l
            x = x + Val(wd(j))
        Next j
        ' resto da linha (ate a barra de deslocar) tambem fica amarelo
        mCel(i, 8).Width = (14 + LW - 18) - mCel(i, 8).Left
    Next i
    Set mSb = Me.Controls.Add("Forms.ScrollBar.1", "sbFichas", True)
    With mSb
        .Left = 14 + LW - 17: .Top = LT + 1: .Width = 16: .Height = F_NV * F_RH
        .Orientation = fmOrientationVertical
        .Min = 0: .Max = 0: .SmallChange = 1: .LargeChange = F_NV
    End With
    Set mCatch = Me.Controls.Add("Forms.Label.1", "lstClique", True)
    With mCatch
        .Left = 15: .Top = LT + 1: .Width = LW - 19: .Height = F_NV * F_RH
        .BackStyle = 0: .Caption = ""
    End With
    mCatch.ZOrder 0
    ' painel de preview (direita da lista)
    Set l = Me.Controls.Add("Forms.Label.1", "lblPvT", True)
    With l
        .Left = 14 + LW + 14: .Top = 49: .Width = 280: .Height = 16
        .Caption = "Preview da ficha": .BackStyle = 0
        .Font.Name = "Segoe UI": .Font.Size = 10: .Font.Bold = True: .ForeColor = &H404040
    End With
    Set mImg = Me.Controls.Add("Forms.Image.1", "imgPv", True)
    With mImg
        .Left = 14 + LW + 14: .Top = LT: .Width = 280: .Height = F_NV * F_RH + 2 - 24
        .BackColor = &HFFFFFF: .BorderStyle = 1: .BorderColor = &HC8C8C8
        .PictureSizeMode = 3: .PictureAlignment = 2
        .ControlTipText = "Clique para ver a imagem seguinte"
    End With
    Set mLblPv = Me.Controls.Add("Forms.Label.1", "lblPvInfo", True)
    With mLblPv
        .Left = 14 + LW + 14: .Top = LT + F_NV * F_RH + 2 - 20: .Width = 280: .Height = 20
        .Caption = "": .BackStyle = 0: .WordWrap = True
        .Font.Name = "Segoe UI": .Font.Size = 9: .ForeColor = &H707070
    End With
    T = LT + F_NV * F_RH + 2 + 12
    Set bFCanc = Me.Controls.Add("Forms.CommandButton.1", "bFCanc", True)
    With bFCanc
        .Width = 110: .Height = 30: .Left = 14 + LW - 110: .Top = T
        .Caption = "Cancelar": .Cancel = True
        .Font.Name = "Segoe UI": .Font.Size = 11
    End With
    Set bFAbrir = Me.Controls.Add("Forms.CommandButton.1", "bFAbrir", True)
    With bFAbrir
        .Width = 130: .Height = 30: .Left = 14 + LW - 110 - 10 - 130: .Top = T
        .Caption = "Editar ficha": .Default = True
        .Font.Name = "Segoe UI": .Font.Size = 11: .Font.Bold = True
        .BackColor = &H0&: .ForeColor = F_AMARELO
    End With
    Set l = Me.Controls.Add("Forms.Label.1", "lblDica", True)
    With l
        .Left = 14: .Top = T + 1: .Width = 330: .Height = 30: .WordWrap = True
        .Caption = "Clique na ficha e em Editar ficha (ou duplo clique)." & vbCr & "Edit" & ChrW(225) & "vel: Sim = tem o desenho Corel gravado; N" & ChrW(227) & "o = n" & ChrW(227) & "o d" & ChrW(225) & " para editar.": .BackStyle = 0
        .Font.Name = "Segoe UI": .Font.Size = 9: .ForeColor = &H707070
    End With
    If Me.InsideHeight > 100 Then Me.Height = Me.Height - Me.InsideHeight + T + 30 + 14 Else Me.Height = T + 30 + 14 + 30
    FiltrarFichas ""
End Sub

Private Sub AtivarFichas()
    On Error Resume Next
    BarraAzul Me.Caption
    BarraCriar Me, "EDITAR FICHA", False, 100
    Set mTitF = Me.Controls("tit_fundo"): Set mTit = Me.Controls("tit_barra"): Set mTitX = Me.Controls("tit_x")
    CentrarJanela Me.Caption
    BarraCortar Me
    CantosRedondos
    mProc.SetFocus
End Sub

' le o texto de /api/fichas.txt: num|cliente|descricao|estado|corel|responsavel|prazo|criadoEm|quantidades
' (um servidor antigo so manda as 5 primeiras colunas: as outras ficam em branco)
Private Sub CarregarFichas(ByVal txt As String)
    Dim ln As Variant, p() As String, i As Long, c(0 To 9) As String
    Set mFLin = New Collection
    For Each ln In Split(Replace(txt, vbCr, ""), vbLf)
        p = Split(ln, "|")
        If UBound(p) >= 4 Then
            If Len(Trim$(p(0))) > 0 Then
                For i = 0 To 9
                    If i <= UBound(p) Then c(i) = Trim$(p(i)) Else c(i) = ""
                Next i
                mFLin.Add Array(c(0), c(1), AreaDe(c(9), c(4)), c(2), c(8), DataHora(c(7)), DataCurta(c(6)), c(5), IIf(Len(c(4)) > 0, "Sim", "N" & ChrW(227) & "o"))
            End If
        End If
    Next ln
End Sub

' Area do menu onde o trabalho foi feito. Se o servidor mandar a coluna "area" (10.a), usa-a; senao: ficha com
' desenho Corel gravado = feita no EASY, que por agora so cria fichas na area PRINT; ficha feita fora do Corel = "-"
Private Function AreaDe(ByVal area As String, ByVal corel As String) As String
    If Len(area) > 0 Then
        AreaDe = UCase$(area)
    ElseIf Len(corel) > 0 Then
        AreaDe = "PRINT"
    Else
        AreaDe = "-"
    End If
End Function

' "2026-11-22T08:15:52.123Z" (hora UTC do servidor) -> "22/11/26 08:15" na hora deste PC
Private Function DataHora(ByVal s As String) As String
    Dim d As Date
    On Error GoTo Curta
    If Len(s) < 16 Or Mid$(s, 11, 1) <> "T" Then GoTo Curta
    d = DateSerial(Val(Left$(s, 4)), Val(Mid$(s, 6, 2)), Val(Mid$(s, 9, 2))) + TimeSerial(Val(Mid$(s, 12, 2)), Val(Mid$(s, 15, 2)), 0)
    If InStr(s, "Z") > 0 Then d = d + DifUtc()
    DataHora = Format(d, "dd/mm/yy hh:nn")
    Exit Function
Curta:
    DataHora = DataCurta(s)
End Function

' diferenca entre a hora deste PC e a hora UTC (Portugal: 0 no inverno, +1 h no verao), calculada uma vez
Private Function DifUtc() As Double
    Static feito As Boolean, dif As Double
    Dim w As Object
    If Not feito Then
        feito = True
        On Error Resume Next
        Set w = CreateObject("WbemScripting.SWbemDateTime")
        w.SetVarDate Now, True
        dif = CDbl(Now) - CDbl(w.GetVarDate(False))
        dif = Round(dif * 96) / 96     ' arredonda aos 15 minutos
    End If
    DifUtc = dif
End Function

' "2026-11-25" ou "2026-11-22T08:15:52Z" -> "25/11/26"
Private Function DataCurta(ByVal s As String) As String
    If Len(s) >= 10 Then
        If Mid$(s, 5, 1) = "-" And Mid$(s, 8, 1) = "-" Then DataCurta = Mid$(s, 9, 2) & "/" & Mid$(s, 6, 2) & "/" & Mid$(s, 3, 2): Exit Function
    End If
    DataCurta = s
End Function

Private Sub FiltrarFichas(ByVal filtro As String)
    Dim r As Variant, j As Long, ok As Boolean
    filtro = LCase$(Trim$(filtro))
    Set mFil = New Collection
    If Not mFLin Is Nothing Then
        For Each r In mFLin
            ok = (Len(filtro) = 0)
            If Not ok Then
                For j = 0 To 8
                    If InStr(1, LCase$(r(j)), filtro, vbBinaryCompare) > 0 Then ok = True: Exit For
                Next j
            End If
            If ok Then mFil.Add r
        Next r
    End If
    mTopo = 0
    If mFil.Count > 0 Then mSel = 0 Else mSel = -1
    On Error Resume Next
    If mFil.Count > F_NV Then mSb.Max = mFil.Count - F_NV Else mSb.Max = 0
    mSb.Value = 0
    mSb.Enabled = (mFil.Count > F_NV)
    On Error GoTo 0
    DesenharFichas
End Sub

' escreve as linhas visiveis; a escolhida fica amarela com letra preta, as outras brancas
Private Sub DesenharFichas()
    Dim i As Long, j As Long, idx As Long, r As Variant, cor As Long
    On Error Resume Next
    For i = 0 To F_NV - 1
        idx = mTopo + i
        If idx = mSel Then cor = F_AMARELO Else cor = &HFFFFFF
        If idx < mFil.Count Then
            r = mFil(idx + 1)
            For j = 0 To 8
                mCel(i, j).Caption = " " & r(j)
                mCel(i, j).BackColor = cor
                mCel(i, j).ForeColor = &H0&
            Next j
        Else
            For j = 0 To 8
                mCel(i, j).Caption = ""
                mCel(i, j).BackColor = &HFFFFFF
            Next j
        End If
    Next i
    PvAtualiza
End Sub

' Mostra no painel a imagem (preview) da ficha escolhida; as imagens vem do servidor EasyPrint (anexos do tipo Preview)
Private Sub PvAtualiza()
    Dim num As String
    On Error Resume Next
    If mImg Is Nothing Then Exit Sub
    If mSel < 0 Or mSel >= mFil.Count Then
        mPvNum = "": Set mImg.Picture = Nothing: mLblPv.Caption = "": Exit Sub
    End If
    num = CStr(mFil(mSel + 1)(0))
    If num <> mPvNum Then
        mPvNum = num: mPvIdx = 0
        Set mPvLst = SangriaMiras.ListaPreviews(num)
        PvMostrar
    End If
End Sub

Private Sub PvMostrar()
    Dim f As String, a As Variant
    On Error Resume Next
    Set mImg.Picture = Nothing
    If mPvLst Is Nothing Then mLblPv.Caption = "Sem preview.": Exit Sub
    If mPvLst.Count = 0 Then mLblPv.Caption = "Sem preview: esta ficha n" & ChrW(227) & "o enviou imagens.": Exit Sub
    If mPvIdx >= mPvLst.Count Then mPvIdx = 0
    a = mPvLst(mPvIdx + 1)
    f = SangriaMiras.BaixarPreview(mPvNum, CStr(a(0)))
    If Len(f) = 0 Then mLblPv.Caption = "N" & ChrW(227) & "o consegui carregar a imagem.": Exit Sub
    Set mImg.Picture = LoadPicture(f)
    mLblPv.Caption = CStr(a(1)) & "  (" & (mPvIdx + 1) & "/" & mPvLst.Count & ")" & IIf(mPvLst.Count > 1, " - clique na imagem para ver a seguinte", "")
End Sub

Private Sub mImg_Click()
    If mPvLst Is Nothing Then Exit Sub
    If mPvLst.Count < 2 Then Exit Sub
    mPvIdx = mPvIdx + 1
    PvMostrar
End Sub

Private Sub MostrarLinha(ByVal idx As Long)
    If mFil.Count = 0 Then Exit Sub
    If idx < 0 Then idx = 0
    If idx > mFil.Count - 1 Then idx = mFil.Count - 1
    mSel = idx
    If mSel < mTopo Then mTopo = mSel
    If mSel > mTopo + F_NV - 1 Then mTopo = mSel - F_NV + 1
    On Error Resume Next
    If mSb.Value <> mTopo Then mSb.Value = mTopo        ' (o mSb_Change volta a desenhar)
    On Error GoTo 0
    DesenharFichas
End Sub

Private Sub EscolherFicha()
    If mSel < 0 Or mSel >= mFil.Count Then
        EditorLayout.EasyMsg "Clique primeiro na ficha que quer editar.", vbInformation, "EDITAR FICHA"
        Exit Sub
    End If
    Escolha = CStr(mFil(mSel + 1)(0))
    Me.Hide
End Sub

Private Sub mCatch_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim idx As Long
    If Button <> 1 Then Exit Sub
    idx = mTopo + Int(Y / F_RH)
    If idx >= 0 And idx < mFil.Count Then mSel = idx: DesenharFichas
End Sub
Private Sub mCatch_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    EscolherFicha
End Sub
Private Sub mSb_Change()
    mTopo = mSb.Value: DesenharFichas
End Sub
Private Sub mSb_Scroll()
    mTopo = mSb.Value: DesenharFichas
End Sub
Private Sub mProc_Change()
    FiltrarFichas mProc.Text
End Sub
Private Sub mProc_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Select Case KeyCode
        Case 40: MostrarLinha mSel + 1: KeyCode = 0          ' seta para baixo
        Case 38: MostrarLinha mSel - 1: KeyCode = 0          ' seta para cima
        Case 34: MostrarLinha mSel + F_NV: KeyCode = 0       ' Page Down
        Case 33: MostrarLinha mSel - F_NV: KeyCode = 0       ' Page Up
    End Select
End Sub
Private Sub bFAbrir_Click()
    EscolherFicha
End Sub
Private Sub bFCanc_Click()
    Escolha = ""
    Me.Hide
End Sub

' Windows 11: janela com cantos redondos (a sombra curta e a do proprio Windows). Noutros Windows nao faz nada.
Private Sub CantosRedondos()
    Dim h As LongPtr, v As Long
    On Error Resume Next
    h = FindWindowA(vbNullString, Me.Caption)
    If h = 0 Then Exit Sub
    v = 2                                   ' DWMWCP_ROUND
    DwmSetWindowAttribute h, 33, v, 4       ' DWMWA_WINDOW_CORNER_PREFERENCE
End Sub

Private Sub bEditar_Click()
    Escolha = "EDITAR"
    Me.Hide
End Sub

Private Sub bMutoh_Click()
    If Not NovaFichaOk() Then Exit Sub
    Escolha = "MUTOH"
    Me.Hide
End Sub

Private Sub EmBreve(ByVal quem As String)
    EditorLayout.EasyMsg quem & ": EM BREVE", vbInformation, "SERVI" & ChrW(199) & "O"
End Sub
Private Sub bUv_Click(): EscolherArea "UV", "UvArea": End Sub
Private Sub bDtf_Click(): EscolherArea "DTF", "DtfArea": End Sub
Private Sub bCnc_Click()       ' botao "CNC - LASER": abre a area CNC; se so houver a LASER, abre essa
    If AreaExiste("CncArea") Then
        EscolherArea "CNC", "CncArea"
    ElseIf AreaExiste("LasArea") Then
        EscolherArea "LASER", "LasArea"
    Else
        EmBreve "CNC - LASER"
    End If
End Sub
Private Sub bLaser_Click(): EscolherArea "LASER", "LasArea": End Sub
Private Sub bCut_Click(): EscolherArea "CUT", "CutArea": End Sub
Private Sub bXerox_Click(): EscolherArea "XEROX", "XrxArea": End Sub

' Area do menu: se o modulo dela ja existe no Corel, fecha o menu e o SangriaMiras.MUTOH abre-a (pelo nome);
' se ainda nao existe, "EM BREVE" como antes.
Private Sub EscolherArea(ByVal quem As String, ByVal modulo As String)
    If Not AreaExiste(modulo) Then EmBreve quem: Exit Sub
    If Not NovaFichaOk() Then Exit Sub
    Escolha = quem
    Me.Hide
End Sub

' O modulo da area esta instalado no GlobalMacros (e tem codigo)? Qualquer erro = nao.
Private Function AreaExiste(ByVal modulo As String) As Boolean
    Dim pj As Object, cp As Object
    On Error Resume Next
    For Each pj In Application.VBE.VBProjects
        If StrComp(pj.Name, "GlobalMacros", vbTextCompare) = 0 Then
            For Each cp In pj.VBComponents
                If StrComp(cp.Name, modulo, vbTextCompare) = 0 Then AreaExiste = (cp.CodeModule.CountOfLines > 0): Exit Function
            Next
        End If
    Next
End Function

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    EditorLayout.GuardarSeLigado Me   ' editor de janelas ligado: guarda antes de fechar
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Escolha = ""
        Me.Hide
    End If
End Sub

Private Function NovaImagem(ByVal nome As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single, ByVal ficheiro As String) As MSForms.Image
    Dim im As MSForms.Image
    On Error GoTo Erro
    Set im = Me.Controls.Add("Forms.Image.1", nome, True)
    im.Left = L: im.Top = T: im.Width = w: im.Height = h
    im.BorderStyle = 0: im.BackStyle = 0: im.SpecialEffect = 0
    im.PictureSizeMode = 1   ' esticar
    im.Picture = LoadPicture(ficheiro)
    Set NovaImagem = im
    Exit Function
Erro:
    On Error Resume Next
    If Not im Is Nothing Then Me.Controls.Remove nome
    Set NovaImagem = Nothing
End Function

' Desenha (uma vez) um retangulo arredondado com contorno e sombra suave num BMP e devolve o caminho.
' Medidas em unidades da janela; mL/mT/mR/mB = margens a volta do retangulo (a sombra fica a direita/em baixo).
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
    pasta = PB() & "\ui\"
    fic = pasta & "r_" & CLng(w) & "x" & CLng(h) & "_" & CLng(r) & "_" & Hex(bg) & "_" & Hex(fill) & "_" & Hex(borda) & ".bmp"
    If Len(Dir(fic)) > 0 Then ImagemRedonda = fic: Exit Function
    On Error Resume Next
    MkDir PB()
    MkDir pasta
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
            ' sombra
            ds = DistRR(fx - so, fy - so, cx, cy, hw, hh, rr)
            If ds < bl Then
                If ds <= 0 Then sa = 0.2 Else sa = 0.2 * (1 - ds / bl) * (1 - ds / bl)
                cr = cr * (1 - sa): cg = cg * (1 - sa): cb = cb * (1 - sa)
            End If
            ' contorno e enchimento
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

' distancia (com sinal) de um ponto ao retangulo arredondado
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

' Pasta de dados e instalacao do plugin: OneDrive\Claude Point Pear (igual em todos os PCs); nunca usa C:\MUTOH
Private Function PB() As String
    If Len(Dir("C:\EASY\Dados\", vbDirectory)) > 0 Then PB = "C:\EASY\Dados": Exit Function   ' arrumacao C:\EASY (PCs de desenvolvimento e PRODUCAO)
    Dim p As String
    Dim pbU As String, pbO As String, pbD As String, pbN As New Collection, pbK As Variant
    pbU = Environ("USERPROFILE")
    p = pbU & "\OneDrive\Claude Point Pear"
    On Error Resume Next
    ' se o OneDrive deste PC tiver outro nome (ex.: "OneDrive - Empresa"), procura la a pasta Claude Point Pear
    If Len(Dir(p, vbDirectory)) = 0 Then
        pbO = Environ("OneDrive")
        If Len(pbO) > 0 Then
            If Len(Dir(pbO & "\Claude Point Pear", vbDirectory)) > 0 Then p = pbO & "\Claude Point Pear"
        End If
    End If
    If Len(Dir(p, vbDirectory)) = 0 Then
        pbD = Dir(pbU & "\OneDrive*", vbDirectory)
        Do While Len(pbD) > 0
            pbN.Add pbD
            pbD = Dir()
        Loop
        For Each pbK In pbN
            If Len(Dir(pbU & "\" & pbK & "\Claude Point Pear", vbDirectory)) > 0 Then p = pbU & "\" & pbK & "\Claude Point Pear": Exit For
        Next
    End If
    On Error GoTo 0
    PB = p
End Function

' --- editor de janela: botao direito no fundo (ver EditorLayout) ---
Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If SangriaMiras.ConcluidoModo And Not bOkC Is Nothing Then
        If KeyCode = 13 Then bOkC_Click: Exit Sub                               ' Enter = OK
        If KeyCode = 27 Then                                                    ' Esc = Cancelar (rever) ou OK (concluido)
            If Not bCancC Is Nothing Then bCancC_Click Else bOkC_Click
            Exit Sub
        End If
    End If
    EditorLayout.FormTecla Me, KeyCode, Shift      ' Ctrl+E: editor de janelas
End Sub

Private Sub UserForm_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EditorLayout.FormMouse Me, 0, Button, Shift, X, Y
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    HoverOff
    EditorLayout.FormMouse Me, 1, Button, Shift, X, Y
End Sub
Private Sub UserForm_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    EditorLayout.FormMouse Me, 2, Button, Shift, X, Y
End Sub

' --- barra de titulo propria: arrastar e fechar ---
Private Sub mTitF_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then BarraArrastar Me
End Sub
Private Sub mTit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then BarraArrastar Me
End Sub
' titulo da barra em dois: o texto de sempre encostado a esquerda e "centro" ao meio da barra
Private Sub TituloDois(ByVal centro As String)
    On Error Resume Next
    mTit.TextAlign = 1: mTit.Left = 14: mTit.Width = 160
    Set mTitC = Me.Controls.Add("Forms.Label.1", "tit_centro", True)
    With mTitC
        .Left = 0: .Top = mTit.Top: .Width = Me.InsideWidth: .Height = mTit.Height
        .Caption = centro: .BackStyle = 0: .ForeColor = mTit.ForeColor
        .Font.Name = mTit.Font.Name: .Font.Size = mTit.Font.Size: .Font.Bold = True
        .TextAlign = 2: .WordWrap = False
    End With
    mTitC.ZOrder 0: mTit.ZOrder 0: mTitX.ZOrder 0
End Sub

' ============================== PEDIDOS ==============================
' 05/12/2026 03:18 (Pedro): lista dos pedidos do telemovel (PRODUCAO\PEDIDOS). Clicar numa linha = Escolha e a pasta do
' pedido (o SangriaMiras poe os ficheiros no Corel e abre a Nova ficha preenchida). Linhas redondas, amarelas com o rato.
Private Sub IniciarPedidos()
    Dim W As Single, y As Single, t As String, lns As Variant, a() As String, i As Long, k As Long, n As Long
    Dim lb As MSForms.Label, hc As Single, yb As Single, rt As Single, f As String, xs As Variant, ws As Variant, hd As Variant
    On Error Resume Next
    Escolha = "": mPedHov = -1
    Me.Caption = "PEDIDOS" & Chr(160)
    mFundo = EditorLayout.CorSalva("frmObra", "_janela", "back", FUNDO_JANELA)
    Me.BackColor = mFundo
    Me.Width = 700: Me.Height = 420                ' 05/12 19:24: mais larga para a coluna Data
    W = Me.InsideWidth: If W < 100 Then W = 690
    t = SangriaMiras.PedidosLista()
    If t <> "#SEMREDE#" And Len(t) > 0 Then
        lns = Split(t, vbLf)
        n = UBound(lns) + 1
        If n > 8 Then n = 8
    End If
    y = 44
    hc = 38 + IIf(n = 0, 34, n * 32)
    Cartao "crtPed", 16, y, W - 32, hc
    Set mCrt1 = Me.Controls("crtPed")
    ' 05/12 19:24 (Pedro): Data (dia e hora do pedido) a seguir ao numero do pedido
    Dim ix As Variant: ix = Array(1, 6, 2, 3, 4, 5)       ' campo da linha de PedidosLista em cada coluna
    xs = Array(34, 100, 190, 350, 470, 568)
    ws = Array(62, 86, 156, 116, 94, W - 32 - 568 - 14)
    hd = Array("Pedido", "Data", "Cliente", "Trabalho", "Entrega", "Pedido por")
    For k = 0 To 5
        Set lb = Me.Controls.Add("Forms.Label.1", "pr_hd" & k, True)
        With lb
            .Left = xs(k): .Top = y + 11: .Width = ws(k): .Height = 14
            .Caption = hd(k): .Font.Name = "Segoe UI": .Font.Size = 8: .ForeColor = &H646464: .BackStyle = 0
        End With
    Next k
    If n = 0 Then
        Set lb = Me.Controls.Add("Forms.Label.1", "pr_vazio", True)
        With lb
            .Left = 16: .Width = W - 32: .Font.Name = "Segoe UI": .Font.Size = 10: .ForeColor = &H1A1A1A: .BackStyle = 0
            .TextAlign = fmTextAlignCenter
            .Caption = IIf(t = "#SEMREDE#", "Sem liga" & ChrW(231) & ChrW(227) & "o " & ChrW(224) & " pasta PRODUCAO.", "N" & ChrW(227) & "o h" & ChrW(225) & " pedidos por fazer.")
            .Height = .Font.Size * 1.45: .Top = y + 38 + 17 - .Font.Size * 0.74
        End With
    End If
    For i = 0 To n - 1
        a = Split(lns(i) & "|||||||", "|")
        mPedLst(i) = a(0)
        rt = y + 32 + i * 32
        f = ImagemRedonda(W - 48, 28, 0, 0, 0, 0, 7, &HFFFFFF, &HF0F0F0, &HF0F0F0)
        If Len(f) > 0 Then NovaImagem "pr_bg" & i, 24, rt, W - 48, 28, f
        For k = 0 To 5
            Set lb = Me.Controls.Add("Forms.Label.1", "pr_c" & i & "_" & k, True)
            With lb
                .Caption = a(ix(k)): .Font.Name = "Segoe UI": .Font.Size = IIf(k = 0, 10, 9.5): .Font.Bold = (k = 0 Or k = 2)
                .ForeColor = &H1A1A1A: .BackStyle = 0: .WordWrap = False
                .Left = xs(k): .Width = ws(k)
                .Height = .Font.Size * 1.45: .Top = rt + 14 - .Font.Size * 0.74      ' letras ao meio da linha (regra 0,74)
            End With
        Next k
        Set lb = Me.Controls.Add("Forms.Label.1", "pr_hit" & i, True)
        With lb
            .Left = 24: .Top = rt: .Width = W - 48: .Height = 28
            .Caption = "": .BackStyle = 0: .BorderStyle = 0
            .ControlTipText = "Abrir o pedido " & a(1) & " no Corel"
        End With
        Select Case i
            Case 0: Set mPr0 = lb
            Case 1: Set mPr1 = lb
            Case 2: Set mPr2 = lb
            Case 3: Set mPr3 = lb
            Case 4: Set mPr4 = lb
            Case 5: Set mPr5 = lb
            Case 6: Set mPr6 = lb
            Case 7: Set mPr7 = lb
        End Select
    Next i
    yb = y + hc + 14
    Set bNCanc = BotaoN("bNCanc", "Cancelar", (W - 110) / 2, yb, 110, 30, &H808080, &HFFFFFF, mFundo)
    If Me.InsideHeight > 20 Then Me.Height = Me.Height - Me.InsideHeight + yb + 30 + 18 Else Me.Height = yb + 30 + 48
End Sub

Private Sub AtivarPedidos()
    On Error Resume Next
    Kill PB() & "\aguarde_forcar.txt"      ' 05/12 18:00: a tabela ja apareceu -> a ampulheta forcada sai
    BarraAzul Me.Caption
    BarraCriar Me, "PEDIDOS", False, 100
    Set mTitF = Me.Controls("tit_fundo"): Set mTit = Me.Controls("tit_barra"): Set mTitX = Me.Controls("tit_x")
    mTit.TextAlign = 1: mTit.Left = 16: mTit.Width = Me.InsideWidth - 70      ' titulo encostado a esquerda
    CentrarJanela Me.Caption, 8
    BarraCortar Me
    CantosRedondos
End Sub

' linha com o rato por cima: amarela
Private Sub HoverPed(ByVal i As Long)
    Dim f As String
    On Error Resume Next
    If i = mPedHov Then Exit Sub
    If mPedHov >= 0 Then
        f = ImagemRedonda(Me.Controls("pr_bg" & mPedHov).Width, 28, 0, 0, 0, 0, 7, &HFFFFFF, &HF0F0F0, &HF0F0F0)
        Me.Controls("pr_bg" & mPedHov).Picture = LoadPicture(f)
    End If
    mPedHov = i
    If i >= 0 Then
        f = ImagemRedonda(Me.Controls("pr_bg" & i).Width, 28, 0, 0, 0, 0, 7, &HFFFFFF, &HC7FF&, &HC7FF&)
        Me.Controls("pr_bg" & i).Picture = LoadPicture(f)
    End If
End Sub

Private Sub EscolherPed(ByVal i As Long)
    If i < 0 Or i > 7 Then Exit Sub
    If Len(mPedLst(i)) = 0 Then Exit Sub
    Escolha = mPedLst(i)
    Me.Hide
End Sub
Private Sub mPr0_Click(): EscolherPed 0: End Sub
Private Sub mPr1_Click(): EscolherPed 1: End Sub
Private Sub mPr2_Click(): EscolherPed 2: End Sub
Private Sub mPr3_Click(): EscolherPed 3: End Sub
Private Sub mPr4_Click(): EscolherPed 4: End Sub
Private Sub mPr5_Click(): EscolherPed 5: End Sub
Private Sub mPr6_Click(): EscolherPed 6: End Sub
Private Sub mPr7_Click(): EscolherPed 7: End Sub
Private Sub mPr0_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverPed 0: End Sub
Private Sub mPr1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverPed 1: End Sub
Private Sub mPr2_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverPed 2: End Sub
Private Sub mPr3_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverPed 3: End Sub
Private Sub mPr4_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverPed 4: End Sub
Private Sub mPr5_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverPed 5: End Sub
Private Sub mPr6_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverPed 6: End Sub
Private Sub mPr7_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single): HoverPed 7: End Sub
' ============================ fim PEDIDOS ============================

' ============================ FICHA CONCLUIDA ============================
' 05/12/2026 (Pedro): no fim do servico, em vez de "Concluido / Ficha e ficheiros guardados": a ficha de servico com o
' numero (quadrado amarelo a direita, "Ficha de servico n.o" por cima), cliente, descricao, data de entrega e responsavel,
' as PASTAS onde ficou tudo (cliente + cada area usada), a barra amarela cheia, "Concluido" e OK.
Private Sub IniciarFichaConcluida()
    Dim W As Single, y As Single, i As Long, lb As MSForms.Label, f As String, linhas As Variant, a() As String
    Dim campos As Variant, tits As Variant, v As String, n As Long, h2 As Single, yb As Single, bx As Single
    On Error Resume Next
    Me.Caption = "SERVI" & ChrW(199) & "O " & ChrW(183) & " conclu" & ChrW(237) & "do"
    Me.Width = 540: Me.Height = 420
    W = Me.InsideWidth: If W < 100 Then W = 530
    y = 44
    Cartao "crtFC1", 16, y, W - 32, 100
    tits = Array("Cliente", "Descri" & ChrW(231) & ChrW(227) & "o", "Data de entrega", "Respons" & ChrW(225) & "vel")
    campos = Array("cli", "desc", "ent", "resp")
    n = 0
    For i = 0 To 3
        v = SangriaMiras.FichaCampo(CStr(campos(i)))
        If Len(v) > 0 Or i <> 2 Then
            Set lb = Me.Controls.Add("Forms.Label.1", "lblFCt" & i, True)
            With lb
                .Left = 30: .Top = y + 12 + n * 21: .Width = 92: .Height = 15
                .Caption = tits(i): .Font.Name = "Segoe UI": .Font.Size = 9: .ForeColor = &H646464: .BackStyle = 0
            End With
            Set lb = Me.Controls.Add("Forms.Label.1", "lblFCv" & i, True)
            With lb
                .Left = 124: .Top = y + 11 + n * 21: .Width = W - 32 - 150 - 108: .Height = 16
                .Caption = v: .Font.Name = "Segoe UI": .Font.Size = 10: .Font.Bold = True: .ForeColor = &H1A1A1A
                .BackStyle = 0: .WordWrap = False
            End With
            n = n + 1
        End If
    Next i
    bx = W - 16 - 14 - 100
    Set lb = Me.Controls.Add("Forms.Label.1", "lblFCn", True)
    With lb
        .Left = bx - 20: .Top = y + 10: .Width = 140: .Height = 15
        .Caption = "Ficha de servi" & ChrW(231) & "o n." & ChrW(186): .Font.Name = "Segoe UI": .Font.Size = 9: .Font.Bold = True
        .ForeColor = &H1A1A1A: .BackStyle = 0: .TextAlign = fmTextAlignCenter
    End With
    f = ImagemRedonda(100, 56, 0, 0, 0, 0, 10, &HFFFFFF, &HC7FF&, &HC7FF&)
    If Len(f) > 0 Then NovaImagem "fx_FCnum", bx, y + 30, 100, 56, f
    Set lb = Me.Controls.Add("Forms.Label.1", "lblFCnum", True)
    With lb
        .Caption = SangriaMiras.FichaCampo("num"): .Font.Name = "Segoe UI": .Font.Size = 24: .Font.Bold = True
        .ForeColor = &H111111: .TextAlign = fmTextAlignCenter: .WordWrap = False
        .Left = bx: .Width = 100
        .Height = .Font.Size * 1.45: .Top = y + 30 + 28 - .Font.Size * 0.74
        If Len(f) > 0 Then .BackStyle = 0 Else .BackStyle = 1: .BackColor = &HC7FF&
    End With
    mFCy = y + 100 + 10: mFCw = W
    PorPastasFC Not SangriaMiras.ProgressoFC
End Sub

' Cartao "Pastas" + barra amarela + "Concluido" + OK. final=False: a barra comeca vazia, o texto diz o passo e nao ha OK
' (o trabalho ainda esta a ser feito: SangriaMiras chama Progresso a cada passo e Terminar no fim).
Private Sub PorPastasFC(ByVal final As Boolean)
    Dim W As Single, y As Single, i As Long, lb As MSForms.Label, f As String, linhas As Variant, a() As String
    Dim n As Long, h2 As Single, yb As Single, nm As Variant, t As String
    On Error Resume Next
    W = mFCw: y = mFCy
    Set bOkC = Nothing
    For Each nm In Array("crtFC2", "lblFCp", "fx_FCtrk", "fx_FCbar", "lblFCok", "fx_bOkC", "t_bOkC", "bOkC")
        Me.Controls.Remove CStr(nm)
    Next nm
    For i = 0 To 30
        Me.Controls.Remove "fx_FCe" & i: Me.Controls.Remove "lblFCe" & i: Me.Controls.Remove "lblFCc" & i
    Next i
    Err.Clear
    t = SangriaMiras.PastasFicha()
    If Len(t) = 0 Then t = "Cliente|..."
    linhas = Split(t, vbLf)
    n = UBound(linhas) + 1: If n < 1 Then n = 1
    h2 = 34 + n * 22
    Cartao "crtFC2", 16, y, W - 32, h2
    Set lb = Me.Controls.Add("Forms.Label.1", "lblFCp", True)
    With lb
        .Left = 30: .Top = y + 10: .Width = 100: .Height = 14
        .Caption = "Pastas": .Font.Name = "Segoe UI": .Font.Size = 9: .ForeColor = &H646464: .BackStyle = 0
    End With
    For i = 0 To UBound(linhas)
        a = Split(linhas(i) & "|", "|")
        f = ImagemRedonda(56, 17, 0, 0, 0, 0, 5, &HFFFFFF, &H111111, &H111111)
        If Len(f) > 0 Then NovaImagem "fx_FCe" & i, 30, y + 30 + i * 22, 56, 17, f
        Set lb = Me.Controls.Add("Forms.Label.1", "lblFCe" & i, True)
        With lb
            .Caption = a(0): .Font.Name = "Segoe UI": .Font.Size = 8: .Font.Bold = True
            .ForeColor = &HC7FF&: .TextAlign = fmTextAlignCenter: .WordWrap = False
            .Left = 30: .Width = 56
            .Height = .Font.Size * 1.45: .Top = y + 30 + i * 22 + 8.5 - .Font.Size * 0.74
            If Len(f) > 0 Then .BackStyle = 0 Else .BackStyle = 1: .BackColor = &H111111
        End With
        Set lb = Me.Controls.Add("Forms.Label.1", "lblFCc" & i, True)
        With lb
            .Left = 94: .Width = W - 32 - 92: .Caption = a(1)
            .Font.Name = "Consolas": .Font.Size = 8.5: .Font.Bold = True: .ForeColor = &H1A1A1A
            .BackStyle = 0: .WordWrap = False
            .Height = .Font.Size * 1.45: .Top = y + 30 + i * 22 + 8.5 - .Font.Size * 0.74
            .ControlTipText = a(1)
        End With
    Next i
    yb = y + h2 + 12
    ' barra: fundo cinzento e por cima a parte amarela, que anda com o trabalho (cheia no fim)
    f = ImagemRedonda(W - 32, 7, 0, 0, 0, 0, 3, mFundo, &HD2D2D2, &HD2D2D2)
    If Len(f) > 0 Then NovaImagem "fx_FCtrk", 16, yb, W - 32, 7, f
    mFCbw = W - 32
    BarraFC IIf(final, 1, 0), 16, yb
    Set lb = Me.Controls.Add("Forms.Label.1", "lblFCok", True)
    With lb
        .Left = 0: .Top = yb + 14: .Width = W: .Height = 18
        .Caption = IIf(final, "Conclu" & ChrW(237) & "do", "A gravar...")
        .Font.Name = "Segoe UI": .Font.Size = 10: .Font.Bold = final
        .ForeColor = IIf(final, &H1A1A1A, &H646464): .BackStyle = 0: .TextAlign = fmTextAlignCenter
    End With
    ' o OK so aparece quando a barra chega ao fim
    If final Then Set bOkC = BotaoN("bOkC", "OK", (W - 90) / 2, yb + 38, 90, 28, &H111111, &HC7FF&, mFundo)
    If Me.InsideHeight > 20 Then Me.Height = Me.Height - Me.InsideHeight + yb + 38 + 28 + 16 Else Me.Height = yb + 38 + 28 + 46
End Sub

' parte amarela da barra (frac 0..1), arredondada aos 5 % para nao desenhar imagens a mais
Private Sub BarraFC(ByVal frac As Single, Optional ByVal L As Single = -1, Optional ByVal T As Single = -1)
    Dim im As Object, f As String, wf As Single
    On Error Resume Next
    If frac < 0 Then frac = 0
    If frac > 1 Then frac = 1
    frac = Int(frac * 20 + 0.5) / 20
    wf = mFCbw * frac: If wf < 8 Then wf = 8
    f = ImagemRedonda(wf, 7, 0, 0, 0, 0, 3, &HD2D2D2, &HC7FF&, &HC7FF&)
    If Len(f) = 0 Then Exit Sub
    Set im = Nothing
    Set im = Me.Controls("fx_FCbar")
    If im Is Nothing Then
        Set im = NovaImagem("fx_FCbar", L, T, wf, 7, f)
    Else
        im.Width = wf: im.Picture = LoadPicture(f)
    End If
    im.ZOrder 0
End Sub

' chamado pelo SangriaMiras a cada passo do trabalho (a janela esta aberta sem prender o Corel)
Public Sub Progresso(ByVal frac As Single, ByVal txt As String)
    On Error Resume Next
    BarraFC frac
    Me.Controls("lblFCok").Caption = txt
    Me.Repaint
    DoEvents
End Sub

' fim do trabalho: pastas certas, barra cheia, "Concluido" e o botao OK
Public Sub Terminar()
    On Error Resume Next
    PorPastasFC True
    SangriaMiras.RefazerRegiao Me
    SangriaMiras.CentrarJanela Me.Caption, 6
    Me.Repaint
    DoEvents
End Sub

Private Sub mTitC_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then BarraArrastar Me
End Sub
Private Sub mTitX_Click()
    BarraFechar Me
End Sub
' v2026-11-22b (forca a atualizacao do instalador)
