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
Private mFundo As Long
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
    If SangriaMiras.EditarModo Then IniciarEditar: Exit Sub
    If SangriaMiras.ConcluidoModo Then IniciarConcluido: Exit Sub
    If SangriaMiras.FichasModo Then IniciarFichas: Exit Sub
    Escolha = ""
    Me.Caption = Chr(160)       ' barra de titulo sem texto (espaco invisivel: o titulo continua a servir para encontrar a janela)
    mFundo = EditorLayout.CorSalva("frmObra", "_janela", "back", FUNDO_JANELA)
    Me.BackColor = mFundo
    Me.Width = 200
    Me.Height = 430
    ' altura da area util = barra (26) + botoes + margem em baixo
    If Me.InsideHeight > 100 Then Me.Height = Me.Height - Me.InsideHeight + 525 + BP Else Me.Height = 545 + BP   ' +18: linha da data da atualizacao
    ' centrar os botoes na largura util (o retangulo, sem a sombra de 5 a direita)
    If Me.InsideWidth > 100 Then BX = (Me.InsideWidth - BW) / 2 - 4 Else BX = 10    ' botoes um bocadinho para a esquerda
    off = 8                      ' botoes a partir de 38 (a barra azul ocupa os primeiros 26)
    Set bMutoh = Btn("bMutoh", "PRINT", 38 + off, True)          ' 01/12 13:40: o botao da area MUTOH chama-se PRINT (por dentro continua MUTOH)
    Set bUv = Btn("bUv", "UV", 38 + off + BP, AreaExiste("UvArea"))
    Set bDtf = Btn("bDtf", "DTF", 38 + off + 2 * BP, AreaExiste("DtfArea"))
    Set bCnc = Btn("bCnc", "CNC", 38 + off + 3 * BP, AreaExiste("CncArea"))
    Set bLaser = Btn("bLaser", "LASER", 38 + off + 4 * BP, AreaExiste("LasArea"))
    Set bCut = Btn("bCut", "CUT", 38 + off + 5 * BP, AreaExiste("CutArea"))
    Set bXerox = Btn("bXerox", "XEROX", 38 + off + 6 * BP, AreaExiste("XrxArea"))
    Set bEditar = Btn("bEditar", "EDITAR", 38 + off + 7 * BP, True)
    bEditar.ControlTipText = "Editar uma ficha antiga (abre o desenho e as janelas já preenchidas)"
    PorLogoMenu 388 + BP          ' logotipo Easy Print com sombra, por baixo do XEROX
    PorDataAtualizacao 388 + BP + 99
End Sub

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
    If SangriaMiras.EditarModo Then AtivarEditar: Exit Sub
    If SangriaMiras.ConcluidoModo Then AtivarConcluido: Exit Sub
    If SangriaMiras.FichasModo Then AtivarFichas: Exit Sub
    If Not mEscalada Then
        mEscalada = True
        k = FatorEcra(Me.Caption, Me.Width)      ' monitores grandes: encolhe para o mesmo tamanho fisico
        If k < 0.97 Then Me.Zoom = CInt(100 * k): Me.Width = Me.Width * k: Me.Height = Me.Height * k
    End If
    BarraAzul Me.Caption
    BarraCriar Me, ChrW(193) & "REA", False, 100
    Set mTitF = Me.Controls("tit_fundo"): Set mTit = Me.Controls("tit_barra"): Set mTitX = Me.Controls("tit_x")
    EditorLayout.Aplicar Me
    LogoDentro
    CentrarJanela Me.Caption, 5       ' menu das areas: mais a direita
    BarraCortar Me
    CantosRedondos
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
    mFundo = EditorLayout.CorSalva("frmObra", "_janela", "back", FUNDO_JANELA)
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
        .Left = 18: .Top = T0 + IIf(rev, 32, hc / 2 + 4): .Width = w - 36: .Height = 16
        .Caption = "Planos a imprimir: " & SangriaMiras.PlanosAImprimir()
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
    BarraCriar Me, IIf(SangriaMiras.ConfirmarModo, "REVER", "CONCLU" & ChrW(205) & "DO"), False, 100
    Set mTitF = Me.Controls("tit_fundo"): Set mTit = Me.Controls("tit_barra"): Set mTitX = Me.Controls("tit_x")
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
    Escolha = "MUTOH"
    Me.Hide
End Sub

Private Sub EmBreve(ByVal quem As String)
    EditorLayout.EasyMsg quem & ": EM BREVE", vbInformation, "SERVI" & ChrW(199) & "O"
End Sub
Private Sub bUv_Click(): EscolherArea "UV", "UvArea": End Sub
Private Sub bDtf_Click(): EscolherArea "DTF", "DtfArea": End Sub
Private Sub bCnc_Click(): EscolherArea "CNC", "CncArea": End Sub
Private Sub bLaser_Click(): EscolherArea "LASER", "LasArea": End Sub
Private Sub bCut_Click(): EscolherArea "CUT", "CutArea": End Sub
Private Sub bXerox_Click(): EscolherArea "XEROX", "XrxArea": End Sub

' Area do menu: se o modulo dela ja existe no Corel, fecha o menu e o SangriaMiras.MUTOH abre-a (pelo nome);
' se ainda nao existe, "EM BREVE" como antes.
Private Sub EscolherArea(ByVal quem As String, ByVal modulo As String)
    If Not AreaExiste(modulo) Then EmBreve quem: Exit Sub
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
Private Sub mTitX_Click()
    BarraFechar Me
End Sub
' v2026-11-22b (forca a atualizacao do instalador)
