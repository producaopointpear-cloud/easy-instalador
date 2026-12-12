VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSangria 
   Caption         =   "frmSangria"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmSangria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private WithEvents mTitF As MSForms.Label
Private WithEvents mTit As MSForms.Label
Private WithEvents mTitX As MSForms.Label
Private mEscalada As Boolean

Public Cancelado As Boolean
Public Sangria As Double
Public Rotulos As Boolean       ' True = rotulos: folha so deste objeto, plano de 50 cm (cresce ate 90 cm) e repeticoes
Public SemMiras As Boolean      ' esta peca nao leva miras
Public AfastX As Double, AfastY As Double   ' afastamento entre pecas na planificacao (mm)
Private mPreSem As Boolean, mPreAx As Double, mPreAy As Double, mPreOk As Boolean, mExtraFeito As Boolean
Private chkSemMiras As MSForms.CheckBox
Private WithEvents txtAfX As MSForms.TextBox
Private WithEvents txtAfY As MSForms.TextBox
Private WithEvents chkContPrint As MSForms.CheckBox
Private txtContD As MSForms.TextBox, mPreContOn As Boolean, mPreContD As Double, mPreContOk As Boolean
Public RestoBleed As Boolean     ' usar o mesmo bleed nos que faltam
Public RestoPlaca As Boolean     ' usar a mesma placa/descricao nos que faltam
Public RestoQtd As Boolean       ' usar a mesma quantidade nos que faltam
Public RestoVinil As Boolean     ' usar o mesmo vinil e laminacao nos que faltam
Public BleedCanto As Boolean     ' bleed so para a esquerda e para baixo (o canto de cima a direita fica)
Private WithEvents optCanto As MSForms.OptionButton
Private WithEvents txtCanto As MSForms.TextBox
Private lblCantoMm As MSForms.Label, mFixoCanto As Boolean, mCantoProg As Boolean
Public placa As String        ' "" = sem placa; senão ex.: "PVC 3 mm", "DBOND", "Alveolar"
Public Descricao As String
Public Quantidade As Long
Public Corte As String          ' "R" = retangulo (limites), "C" = contorno da forma
Public Voltar As Boolean           ' True = quer voltar ao objeto anterior (ou ao menu OBRA, se for o primeiro)
Public Cor As String
Public Destino As String          ' "CNC", "PLOT" (Roland), "LASER" ou "GRAPH" (GraphTech)
Public Lead As Double           ' contorno: mm (0 = no limite, + para fora, - para dentro)
Public ContPrint As Boolean     ' PRINT: desenhar contorno a volta do objeto (ou de todas as copias da quantidade)
Public ContDist As Double       ' PRINT: distancia do contorno ao objeto, em mm
Public PedirVer As Boolean       ' (nao usado) o preview mostra o desenho no Corel sem esconder a janela
Public PedirTrace As Boolean     ' o botao Trace foi carregado: a janela esconde-se, o Trace abre com o Corel livre (zoom/pan) e depois a janela volta
Public TraceLead As Double
Private mJaAtivou As Boolean
Public TraceTol As Double       ' Trace (imagem sem vetores): tolerancia escolhida no preview, mm (0 = padrao)
Private WithEvents btnTrace As MSForms.CommandButton
Private mSoImg As Boolean
Private WithEvents optCRet As MSForms.CheckBox
Private WithEvents optCCont As MSForms.CheckBox
Private WithEvents optDCnc As MSForms.CheckBox
Private WithEvents optDPlot As MSForms.CheckBox
Private WithEvents optDLaser As MSForms.CheckBox
Private WithEvents optDGraph As MSForms.CheckBox
Private txtLead As MSForms.TextBox, lblLead As MSForms.Label
Private WithEvents txtQtd As MSForms.TextBox
Private mPrevPeca As String   ' 05/12: imagem do objeto sozinho (para montar o plano dos rotulos sem voltar ao Corel)
Private mUltMont As String    ' 05/12: valores do ultimo plano de rotulos montado
Private mPrevMostrado As String
Private mUltMontP As String   ' imagem do ultimo plano de rotulos montado
Private mNMont As Long
Private mFixo As Double      ' >0: o bleed vem do objeto anterior e não se pode mudar

Private mNormal As Double
Private mDobrar As Double

Private WithEvents btnOk As MSForms.CommandButton
' --- janela "Objeto" (nova disposicao): impressao por objeto e bleed 0 ---
Private WithEvents impMono As MSForms.CheckBox
Private WithEvents impPoli As MSForms.CheckBox
Private WithEvents impCast As MSForms.CheckBox
Private WithEvents impFosco As MSForms.CheckBox
Private WithEvents impTransp As MSForms.CheckBox
Private WithEvents impEsp As MSForms.CheckBox
Private WithEvents impBri As MSForms.CheckBox
Private WithEvents impMat As MSForms.CheckBox
Private WithEvents impMicro As MSForms.CheckBox
Private WithEvents impLona As MSForms.CheckBox
Private WithEvents impRoll As MSForms.CheckBox
Private WithEvents impTec As MSForms.CheckBox
Private WithEvents impVulc As MSForms.CheckBox
Private WithEvents impIlhos As MSForms.CheckBox
Private impResto As MSForms.CheckBox, mRestantes As Long, mVinFixo As Boolean   ' "Igual nos restantes" do vinil
Private WithEvents optZero As MSForms.OptionButton
Public Vinil As String          ' impressao deste objeto: monomérico, polimérico, cast, fosco, transparente, transparente (espelhado) ou ""
Public Laminacao As String      ' brilho, mate ou ""
Private mPreVin As String, mPreLam As String, mPreZero As Boolean, mExclImp As Boolean, mImpFeito As Boolean, mLayNovo As Boolean
Attribute btnOk.VB_VarHelpID = -1
Private WithEvents btnCancelar As MSForms.CommandButton
Private WithEvents btnVoltar As MSForms.CommandButton
Attribute btnCancelar.VB_VarHelpID = -1
Private WithEvents txtMm As MSForms.TextBox
Attribute txtMm.VB_VarHelpID = -1
Private WithEvents optPers As MSForms.OptionButton
Attribute optPers.VB_VarHelpID = -1
Private WithEvents chkPlaca As MSForms.CheckBox
Attribute chkPlaca.VB_VarHelpID = -1
Private WithEvents imgPrev As MSForms.Image
Private mFx As Boolean
Private WithEvents imgZ As MSForms.Image
Private fraZ As MSForms.Frame, lblZ As MSForms.Label
Private WithEvents btnZMais As MSForms.CommandButton
Private WithEvents btnZMenos As MSForms.CommandButton
Private WithEvents btnZTudo As MSForms.CommandButton
Private WithEvents btnZFechar As MSForms.CommandButton
Private mZf As Double, mZX As Single, mZY As Single, mZOcupado As Boolean
' roda do rato na vista grande: le as mensagens WM_MOUSEWHEEL da fila (sem ganchos nem callbacks)
#If VBA7 Then
#Else
' CorelDRAW X6 e anteriores (VBA6): LongPtr nao existe, usa-se Long
Private Enum LongPtr
    LongPtr_Dummy = 0
End Enum
#End If
Private Type PONTO_MR
    x As Long
    y As Long
End Type
Private Type MSG_MR
    hwnd As LongPtr
    message As Long
    wParam As LongPtr
    lParam As LongPtr
    time As Long
    pt As PONTO_MR
End Type
#If VBA7 Then
Private Declare PtrSafe Function PeekMessageMR Lib "user32" Alias "PeekMessageA" (lpMsg As MSG_MR, ByVal hwnd As LongPtr, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Private Declare PtrSafe Sub SleepMR Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function GetCursorPosPZ Lib "user32" Alias "GetCursorPos" (lpPoint As PONTO_MR) As Long
' para a janela ficar invisivel enquanto se arruma (nao se ver o desenho antigo, alto, com "Objeto" a esquerda)
Private Declare PtrSafe Function FindWindowOV Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function GetWindowLongOV Lib "user32" Alias "GetWindowLongPtrA" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
Private Declare PtrSafe Function SetWindowLongOV Lib "user32" Alias "SetWindowLongPtrA" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
Private Declare PtrSafe Function SetLayeredOV Lib "user32" Alias "SetLayeredWindowAttributes" (ByVal hwnd As LongPtr, ByVal crKey As Long, ByVal bAlpha As Byte, ByVal dwFlags As Long) As Long
#Else
Private Declare Function FindWindowOV Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function GetWindowLongOV Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLongOV Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function SetLayeredOV Lib "user32" Alias "SetLayeredWindowAttributes" (ByVal hwnd As Long, ByVal crKey As Long, ByVal bAlpha As Byte, ByVal dwFlags As Long) As Long
Private Declare Function PeekMessageMR Lib "user32" Alias "PeekMessageA" (lpMsg As MSG_MR, ByVal hwnd As Long, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Private Declare Sub SleepMR Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
Private Declare Function GetCursorPosPZ Lib "user32" Alias "GetCursorPos" (lpPoint As PONTO_MR) As Long
#End If
Private mZAberta As Boolean
Private mHwndOV As LongPtr          ' janela do Windows desta janela (para a esconder/mostrar enquanto se arruma)
Private Const RODA_ATIVA As Boolean = False
' quadrados de selecao grandes (desenhados por cima dos normais)
Private WithEvents cx1 As MSForms.Label
Private WithEvents cx2 As MSForms.Label
Private WithEvents cx3 As MSForms.Label
Private WithEvents cx4 As MSForms.Label
Private WithEvents cx5 As MSForms.Label
Private WithEvents cx6 As MSForms.Label
Private WithEvents cx7 As MSForms.Label
Private WithEvents cx8 As MSForms.Label
Private WithEvents cx9 As MSForms.Label
Private WithEvents cx10 As MSForms.Label
Private WithEvents cx11 As MSForms.Label
Private WithEvents cx12 As MSForms.Label
Private WithEvents cx13 As MSForms.Label
Private WithEvents cx14 As MSForms.Label
Private WithEvents cx15 As MSForms.Label
Private WithEvents cx16 As MSForms.Label
Private WithEvents cx17 As MSForms.Label
Private WithEvents cx18 As MSForms.Label
Private WithEvents cx19 As MSForms.Label
Private WithEvents cx20 As MSForms.Label
Private WithEvents cx21 As MSForms.Label
Private WithEvents cx22 As MSForms.Label
Private WithEvents cx23 As MSForms.Label
Private WithEvents cx24 As MSForms.Label
Private WithEvents cx25 As MSForms.Label
Private WithEvents cx26 As MSForms.Label
Private WithEvents cx27 As MSForms.Label
Private WithEvents cx28 As MSForms.Label
Private WithEvents cx29 As MSForms.Label
Private WithEvents cx30 As MSForms.Label
Private WithEvents cx31 As MSForms.Label
Private WithEvents cx32 As MSForms.Label
Private WithEvents cx33 As MSForms.Label
Private WithEvents cx34 As MSForms.Label
Private WithEvents cx35 As MSForms.Label
Private WithEvents cx36 As MSForms.Label
Private WithEvents cx37 As MSForms.Label
Private WithEvents cx38 As MSForms.Label
Private WithEvents cx39 As MSForms.Label
Private WithEvents cx40 As MSForms.Label
Private WithEvents cx41 As MSForms.Label
Private WithEvents cx42 As MSForms.Label
Private WithEvents cx43 As MSForms.Label
Private WithEvents cx44 As MSForms.Label
Private mAlvo(1 To 44) As Object, mBox(1 To 44) As MSForms.Label, mCat(1 To 44) As MSForms.Label, mNCx As Long, mCxFeito As Boolean, mEmCx As Boolean
Private Const ESP_X As Single = 1.08, ESP_Y As Single = 1.25, MAIS_LARGO As Single = 85, DESLOC As Single = 210
Private Const BANDA As Single = 46   ' espaco da barra azul de titulo (BarraCriar)
Private lblInfo As MSForms.Label
Private lblDim As MSForms.Label
Private mDimTxt As String
Private optNormal As MSForms.OptionButton
Private optDobrar As MSForms.OptionButton
Private WithEvents chkRot As MSForms.CheckBox
Private chkRestoBleed As MSForms.CheckBox
Private chkRestoPlaca As MSForms.CheckBox
Private chkRestoQtd As MSForms.CheckBox
Private mQtdFixa As Boolean
Private mPlacaFixa As Boolean
Private WithEvents optPvc3 As MSForms.CheckBox
Private WithEvents optPvc5 As MSForms.CheckBox
Private WithEvents optPvc8 As MSForms.CheckBox
Private WithEvents optDbond As MSForms.CheckBox
Private WithEvents optAlv As MSForms.CheckBox
Private WithEvents optAcr As MSForms.CheckBox
Private WithEvents optMad As MSForms.CheckBox
Private lblLeadMm As MSForms.Label
Private WithEvents txtAlvMm As MSForms.TextBox
Private WithEvents txtAcrMm As MSForms.TextBox
Private WithEvents txtMadMm As MSForms.TextBox
Private WithEvents optOutro As MSForms.CheckBox
Private WithEvents txtOutroMm As MSForms.TextBox
Private WithEvents txtOutroNome As MSForms.TextBox
Private lblOutroN As MSForms.Label
Private txtDesc As MSForms.TextBox
Private WithEvents pbOk As MSForms.Label
Private WithEvents pbTrace As MSForms.Label   ' 05/12: Trace redondo (imagem + etiqueta por cima do botao)
Private WithEvents pbVoltar As MSForms.Label
Private WithEvents pbCancelar As MSForms.Label
Private lblPl As MSForms.Label
Private cboCor As MSForms.ComboBox
Private mBusy As Boolean, mPrevOcup As Boolean
Private mCxCnt As Long        ' numero de controlos da ultima vez que se procuraram caixas novas
Private mRotFrente As Boolean   ' quadrado grande do Rotulos ja posto por cima da caixa preta
Private mUltPrev As String    ' valores do ultimo preview: se nada que se veja mudou, nao volta a calcular (clicar nas caixas ficava lento)
Private lblT As MSForms.Label
Private Const TAM_LETRA As Single = 12.5  ' tamanho da letra da janela
' 12/12 (Pedro): PAINELIZACAO - objetos maiores que 1,55 m: botao amarelo por cima dos Rotulos abre o menu dos paineis
Public PainelCfg As String          ' "" = sem paineis; senao "cols|rows|sob|max|pw|ph|rodar|marcas|guia|linhas|guiaM|num|grande|cor|mascara|modo"
Private mPnzPrev As String          ' imagem do objeto (preview) para o menu dos paineis
Private mPnzBusy As Boolean
Private mPnzN As Long
Private mPnzMask As String          ' "1" = imprimir esse painel, "0" = nao
Private pnzFr As MSForms.Frame
Private WithEvents pbPainel As MSForms.Label
Private WithEvents pzOptA As MSForms.OptionButton
Private WithEvents pzOptP As MSForms.OptionButton
Private WithEvents pzAlto As MSForms.OptionButton   ' 12/12 02:06: paineis ao alto (cortes verticais) ou deitados
Private WithEvents pzDeit As MSForms.OptionButton
Private WithEvents pzRows As MSForms.TextBox
Private WithEvents pzCols As MSForms.TextBox
Private WithEvents pzMax As MSForms.TextBox
Private WithEvents pzIgual As MSForms.CheckBox
Private WithEvents pzPw As MSForms.TextBox
Private WithEvents pzPh As MSForms.TextBox
Private WithEvents pzRodar As MSForms.CheckBox
Private WithEvents pzSob As MSForms.TextBox
Private pzBlSob As MSForms.TextBox      ' 12/12 02:40: bleed no lado da sobreposicao (0 a 3 mm)
Private pzMarcas As MSForms.CheckBox, pzGuia As MSForms.CheckBox, pzLinhas As MSForms.CheckBox, pzGuiaM As MSForms.CheckBox, pzNum As MSForms.CheckBox
Private pzGrande As MSForms.OptionButton, pzPeq As MSForms.OptionButton
Private pzCor As MSForms.ComboBox
Private WithEvents pzLst As MSForms.ListBox
Private WithEvents pzOk As MSForms.Label
Private WithEvents pzCanc As MSForms.Label
Private pzImg As MSForms.Image
Private mPzA(1 To 16) As Object, mPzB(1 To 16) As MSForms.Label, mPzN As Long   ' 12/12: quadrados grandes do menu dos paineis
Private WithEvents pzQ1 As MSForms.Label
Private WithEvents pzQ2 As MSForms.Label
Private WithEvents pzQ3 As MSForms.Label
Private WithEvents pzQ4 As MSForms.Label
Private WithEvents pzQ5 As MSForms.Label
Private WithEvents pzQ6 As MSForms.Label
Private WithEvents pzQ7 As MSForms.Label
Private WithEvents pzQ8 As MSForms.Label
Private WithEvents pzQ9 As MSForms.Label
Private WithEvents pzQ10 As MSForms.Label
Private WithEvents pzQ11 As MSForms.Label
Private WithEvents pzQ12 As MSForms.Label
Private WithEvents pzQ13 As MSForms.Label
Private WithEvents pzQ14 As MSForms.Label
Private WithEvents pzQ15 As MSForms.Label
Private WithEvents pzQ16 As MSForms.Label
Private WithEvents pzZoomB As MSForms.Label
Private WithEvents pzZoomX As MSForms.Label
Private WithEvents pzZoomMais As MSForms.Label
Private WithEvents pzZoomMenos As MSForms.Label
Private WithEvents pzZc As MSForms.Frame       ' 12/12 02:40: arrastar com o rato (pan) no zoom
Private mPzArr As Boolean, mPzP0 As PONTO_MR, mPzSL As Single, mPzST As Single
Private pzZoomL As MSForms.Label, mPzZ As Single   ' 12/12 02:36: zoom de aproximar mesmo
Private pzTitPrev As MSForms.Label, pzTitLst As MSForms.Label, pzAviso As MSForms.Label
Private Const PNZ_LIMITE As Double = 1550   ' mm: acima disto (largura ou altura) aparece o botao Painelizacao
Private Const PNZ_MAX As Double = 1500      ' mm: largura maxima de cada painel por defeito (rolo 1,58 m - margens - marcas)

'Caixa pequena de mm a direita de ALVEOLAR / ACRILICO / MADEIRA (com "mm" a seguir)
Private Function CaixaMm(ByVal nome As String, ByVal nomeLbl As String, ByVal T As Single) As MSForms.TextBox
    Dim tb As MSForms.TextBox, lb As MSForms.Label
    Set tb = Me.Controls.Add("Forms.TextBox.1", nome, True)
    tb.Left = 358: tb.Top = T - 1: tb.Width = 34: tb.Height = 22: tb.Text = ""
    tb.ControlTipText = "Espessura em mm"
    Set lb = Me.Controls.Add("Forms.Label.1", nomeLbl, True)
    lb.Left = 398: lb.Top = T + 2: lb.Width = 270: lb.Height = 15: lb.Caption = "mm"
    Set CaixaMm = tb
End Function
Private Function Opt(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal T As Single, ByVal w As Single) As MSForms.CheckBox
    Dim o As MSForms.CheckBox
    Set o = Me.Controls.Add("Forms.CheckBox.1", nome, True)
    o.Caption = cap: o.Left = L: o.Top = T: o.Width = w: o.Height = 20: o.WordWrap = False
    Set Opt = o
End Function


Private Sub UserForm_Initialize()
    Dim lblMm As MSForms.Label, lblD As MSForms.Label
    Cancelado = True
    Me.Caption = "Bleed, Placas e Corte"
    Me.Width = 365
    Me.Height = 434

    Set imgPrev = Me.Controls.Add("Forms.Image.1", "imgPrev", True)
    With imgPrev
        .Left = 12: .Top = 10: .Width = 340: .Height = 450
        .BorderStyle = fmBorderStyleSingle
        .BackColor = &HFFFFFF
        .PictureSizeMode = fmPictureSizeModeZoom
        .ControlTipText = "Clique para ampliar (clique outra vez para voltar)"
    End With

    Set lblInfo = Me.Controls.Add("Forms.Label.1", "lblInfo", True)
    With lblInfo
        .Left = 12: .Top = 362: .Width = 340: .Height = 40
        .TextAlign = fmTextAlignCenter
    End With

    Set lblT = Me.Controls.Add("Forms.Label.1", "lblT", True)
    With lblT
        .Left = 140: .Top = 13: .Width = 215: .Height = 20
        .Caption = "Bleed imagem"
        .Font.Bold = True: .TextAlign = fmTextAlignCenter
    End With

    Set optNormal = Me.Controls.Add("Forms.OptionButton.1", "optNormal", True)
    With optNormal
        .Left = 140: .Top = 34: .Width = 205: .Height = 20
        .Value = True
    End With

    Set optDobrar = Me.Controls.Add("Forms.OptionButton.1", "optDobrar", True)
    With optDobrar
        .Left = 140: .Top = 62: .Width = 205: .Height = 20
    End With

    Set optPers = Me.Controls.Add("Forms.OptionButton.1", "optPers", True)
    With optPers
        .Left = 140: .Top = 90: .Width = 130: .Height = 20
        .Caption = "Personalizado"
        .ControlTipText = "Escreve os mm do bleed. 0 = sem bleed; negativo = para dentro"
    End With

    Set txtMm = Me.Controls.Add("Forms.TextBox.1", "txtMm", True)
    With txtMm
        .Left = 274: .Top = 89: .Width = 50: .Height = 22
        .Text = ""
    End With

    Set lblMm = Me.Controls.Add("Forms.Label.1", "lblMm", True)
    With lblMm
        .Left = 334: .Top = 92: .Width = 30: .Height = 16
        .Caption = "mm"
    End With

    ' bleed so para a esquerda e para baixo (pedido do Pedro, 29/11): o canto de cima a direita fica no sitio
    Set optCanto = Me.Controls.Add("Forms.OptionButton.1", "optCanto", True)
    With optCanto
        .Left = 140: .Top = 90: .Width = 130: .Height = 20
        .Caption = "Esq. + baixo"
        .ControlTipText = "O bleed cresce s" & ChrW(243) & " para a esquerda e para baixo; o canto de cima " & ChrW(224) & " direita fica no s" & ChrW(237) & "tio"
    End With
    Set txtCanto = Me.Controls.Add("Forms.TextBox.1", "txtCanto", True)
    With txtCanto
        .Left = 274: .Top = 89: .Width = 50: .Height = 22
        mCantoProg = True: .Text = "10": mCantoProg = False     ' sugestao: 10 mm (pedido do Pedro, 29/11); nao escolhe a opcao sozinho
    End With
    Set lblCantoMm = Me.Controls.Add("Forms.Label.1", "lblCantoMm", True)
    With lblCantoMm
        .Left = 334: .Top = 92: .Width = 30: .Height = 16
        .Caption = "mm"
    End With

    Set chkPlaca = Me.Controls.Add("Forms.CheckBox.1", "chkPlaca", True)
    With chkPlaca
        .Left = 140: .Top = 146: .Width = 205: .Height = 20
        .Caption = "Placa": .Visible = False
    End With
    Set lblPl = Me.Controls.Add("Forms.Label.1", "lblPl", True)
    With lblPl
        .Left = 140: .Top = 147: .Width = 215: .Height = 18
        .Caption = "Placas:": .Font.Bold = True: .TextAlign = fmTextAlignCenter
    End With
    Set optPvc3 = Opt("optPvc3", "PVC 3 mm", 150, 170, 99)
    Set optPvc5 = Opt("optPvc5", "PVC 5 mm", 150, 202, 99)
    Set optPvc8 = Opt("optPvc8", "PVC 8 mm", 150, 234, 99)
    Set optDbond = Opt("optDbond", "DBOND", 150, 266, 99)
    Set optAlv = Opt("optAlv", "ALVEOLAR", 262, 170, 116)
    Set optAcr = Opt("optAcr", "ACR" & ChrW(205) & "LICO", 262, 202, 116)
    Set optMad = Opt("optMad", "MADEIRA", 262, 234, 116)
    Set txtAlvMm = CaixaMm("txtAlvMm", "lblAlvMm", 170)
    Set txtAcrMm = CaixaMm("txtAcrMm", "lblAcrMm", 202)
    Set txtMadMm = CaixaMm("txtMadMm", "lblMadMm", 234)
    ' placa "Outro" (pedido do Pedro, 29/11): ao lado do DBOND; por baixo, o nome do material e os mm
    Set optOutro = Opt("optOutro", "OUTRO", 262, 266, 116)
    Set txtOutroMm = CaixaMm("txtOutroMm", "lblOutroMm", 284)
    Set lblOutroN = Me.Controls.Add("Forms.Label.1", "lblOutroN", True)
    With lblOutroN
        .Left = 150: .Top = 286: .Width = 70: .Height = 18: .Caption = "Material:"
    End With
    Set txtOutroNome = Me.Controls.Add("Forms.TextBox.1", "txtOutroNome", True)
    With txtOutroNome
        .Left = 222: .Top = 283: .Width = 130: .Height = 22: .Text = ""
        .ControlTipText = "Nome do material da placa (ex.: K-LINE, CART" & ChrW(195) & "O PLUMA)"
    End With

    Dim lblCor As MSForms.Label
    Set lblCor = Me.Controls.Add("Forms.Label.1", "lblCor", True)
    With lblCor
        .Left = 185: .Top = 300: .Width = 44: .Height = 22
        .Caption = "Cor:": .Font.Size = 14: .Font.Bold = True
    End With
    Set cboCor = Me.Controls.Add("Forms.ComboBox.1", "cboCor", True)
    With cboCor
        .Left = 235: .Top = 297: .Width = 170: .Height = 27
        .Style = 2: .ListRows = 8
        .AddItem "Branco   ": .AddItem "Preto   ": .AddItem "Dourado   "
        .AddItem "Espelhado   ": .AddItem "Escovado   ": .AddItem "Transparente   "
        .ControlTipText = "Cor da placa"
        .ListIndex = 0: .Font.Size = 14: .TextAlign = fmTextAlignRight
    End With

    Dim lblC As MSForms.Label
    Set lblC = Me.Controls.Add("Forms.Label.1", "lblCorte", True)
    With lblC
        .Left = 140: .Top = 356: .Width = 215: .Height = 18
        .Caption = "Corte:": .Font.Bold = True: .TextAlign = fmTextAlignCenter
    End With
    Set optCRet = Opt("optCRet", "Retângulo", 258, 382, 98)
    Set optCCont = Opt("optCCont", "Contorno", 358, 382, 104)
    optCRet.Value = True
    Set lblLead = Me.Controls.Add("Forms.Label.1", "lblLead", True)
    With lblLead
        .Left = 150: .Top = 385: .Width = 34: .Height = 18
        .Caption = "Bleed"
    End With
    Set txtLead = Me.Controls.Add("Forms.TextBox.1", "txtLead", True)
    With txtLead
        .Left = 185: .Top = 381: .Width = 30: .Height = 22
        .Text = "0"
        .ControlTipText = "0 = mesmo no limite do objeto; positivo = para fora; negativo = para dentro (ex.: -1,5)"
    End With
    Set lblLeadMm = Me.Controls.Add("Forms.Label.1", "lblLeadMm", True)
    With lblLeadMm
        .Left = 217: .Top = 385: .Width = 26: .Height = 18
        .Caption = "mm"
    End With
    Set optDCnc = Opt("optDCnc", "CNC", 150, 420, 90)
    Set optDPlot = Opt("optDPlot", "Roland", 262, 420, 84)     ' Roland: corte na plotter Roland, leva as miras Roland
    Set optDLaser = Opt("optDLaser", "Laser", 354, 420, 90)
    Set optDGraph = Opt("optDGraph", "GraphTech", 354, 420, 90)   ' GraphTech: por configurar (para ja sem miras nem retangulo)
    optDGraph.ControlTipText = "GraphTech (por configurar): sem miras"
    optDCnc.WordWrap = False: optDPlot.WordWrap = False: optDLaser.WordWrap = False: optDGraph.WordWrap = False
    Set lblD = Me.Controls.Add("Forms.Label.1", "lblD", True)
    With lblD
        .Left = 140: .Top = 456: .Width = 215: .Height = 16
        .Caption = "Descrição (opcional):"
    End With
    Set txtDesc = Me.Controls.Add("Forms.TextBox.1", "txtDesc", True)
    With txtDesc
        .Left = 194: .Top = 474: .Width = 199: .Height = 100
        .MultiLine = True: .EnterKeyBehavior = False: .WordWrap = True: .ScrollBars = fmScrollBarsVertical
    End With

    Dim lblQ As MSForms.Label
    Set lblQ = Me.Controls.Add("Forms.Label.1", "lblQ", True)
    With lblQ
        .Left = 156: .Top = 592: .Width = 105: .Height = 22
        .Caption = "Quantidade:": .Font.Bold = True: .Font.Size = 15
    End With
    Set txtQtd = Me.Controls.Add("Forms.TextBox.1", "txtQtd", True)
    With txtQtd
        .Left = 256: .Top = 587: .Width = 66: .Height = 30
        .Text = "1": .TextAlign = fmTextAlignCenter
    End With

    Set chkRot = Me.Controls.Add("Forms.CheckBox.1", "chkRot", True)
    With chkRot
        .Left = 14: .Top = 624: .Width = 130: .Height = 26
        .Caption = "R" & ChrW(243) & "tulos"
        .Font.Size = 14
        .ControlTipText = "R" & ChrW(243) & "tulos: folha s" & ChrW(243) & " deste objeto, plano de 50 cm (cresce at" & ChrW(233) & " 90 cm para aproveitar) e eu digo as repeti" & ChrW(231) & ChrW(245) & "es"
    End With

    Set chkRestoBleed = Me.Controls.Add("Forms.CheckBox.1", "chkRestoBleed", True)
    With chkRestoBleed
        .Left = 140: .Top = 112: .Width = 215: .Height = 34
        .WordWrap = True: .Font.Size = 14
        .Visible = False
    End With

    Set chkRestoPlaca = Me.Controls.Add("Forms.CheckBox.1", "chkRestoPlaca", True)
    With chkRestoPlaca
        .Left = 150: .Top = 330: .Width = 215: .Height = 26
        .WordWrap = False: .Font.Size = 14
        .Visible = False
    End With

    Set chkRestoQtd = Me.Controls.Add("Forms.CheckBox.1", "chkRestoQtd", True)
    With chkRestoQtd
        .Left = 150: .Top = 624: .Width = 260: .Height = 26
        .WordWrap = False: .Font.Size = 14
        .Visible = False
    End With

    Dim lin As MSForms.Label
    Set lin = Me.Controls.Add("Forms.Label.1", "lin", True)
    With lin
        .Left = 140: .Top = 138: .Width = 205: .Height = 2
        .BackColor = &H808080
    End With

    Dim lin2 As MSForms.Label
    Set lin2 = Me.Controls.Add("Forms.Label.1", "lin2", True)
    With lin2
        .Left = 140: .Top = 346: .Width = 205: .Height = 2
        .BackColor = &H808080
    End With

    Set btnOk = Me.Controls.Add("Forms.CommandButton.1", "btnOk", True)
    With btnOk
        .Left = 140: .Top = 668: .Width = 90: .Height = 28
        .Caption = "Seguinte"
    End With

    Set btnCancelar = Me.Controls.Add("Forms.CommandButton.1", "btnCancelar", True)
    With btnCancelar
        .Left = 250: .Top = 668: .Width = 90: .Height = 28
        .Caption = "Cancelar"
        .Cancel = True
    End With

    Set btnVoltar = Me.Controls.Add("Forms.CommandButton.1", "btnVoltar", True)
    With btnVoltar
        .Left = 240: .Top = 668: .Width = 90: .Height = 28
        .Caption = "Anterior"
        .ControlTipText = "Volta ao objeto anterior sem perder nada (no primeiro, ao menu OBRA). Seguinte avanca para o seguinte"
    End With

    AtualizarPlaca
    AtualizarCorte
    Painel "painelDir", 132, 6, 224, 652
    PorLogo 82, 440, 200, 200
    LetraMaior
    Dim lblCr As MSForms.Label
    Set lblCr = Me.Controls.Add("Forms.Label.1", "lblCreditoh", True)
    With lblCr
        .Left = 12: .Top = 672: .Width = 340: .Height = 16
        .Caption = ChrW(169) & " Copyright, Graphic Producer, & Point Pear"
        .TextAlign = fmTextAlignCenter: .Font.Size = 9
    End With
    Espacar
    ' Anterior a esquerda, Seguinte (antes era OK) a direita dele, antes de Cancelar
    Dim xOk As Single: xOk = btnOk.Left
    btnOk.Left = btnVoltar.Left: btnVoltar.Left = xOk
    txtDesc.Left = 402: txtDesc.Width = 265
    Tema
    Dim lblBanda As MSForms.Label
    Set lblBanda = Me.Controls.Add("Forms.Label.1", "lblBanda", True)
    With lblBanda
        .Left = 0: .Top = 0: .Width = 715: .Height = BANDA
        .BackStyle = 1: .BackColor = &HC7FF&: .ForeColor = &H0&
        .Caption = "Bleed, Placas e Corte"
        .Font.Name = "Segoe UI": .Font.Size = 20: .Font.Bold = True
        .TextAlign = fmTextAlignCenter
    End With
    lblBanda.Visible = False
    On Error Resume Next
    Me.Zoom = 80: Me.Width = 600: Me.Height = 790
End Sub

Public Sub Preparar(ByVal caminho As String, ByVal info As String, _
                    ByVal normal As Double, ByVal dobrar As Double, ByVal restantes As Long, _
                    Optional ByVal fixo As Double = 0, _
                    Optional ByVal placaFixa As Boolean = False, Optional ByVal pPlaca As String = "", _
                    Optional ByVal pQtd As Long = 1, Optional ByVal pDesc As String = "", _
                    Optional ByVal qtdFixa As Boolean = False)
    mRestantes = restantes
    mPnzPrev = caminho
    mNormal = normal
    mFixo = fixo
    mDobrar = dobrar
    optNormal.Caption = "Normal (" & normal & " mm)"
    optDobrar.Caption = "Dobrar para dentro (" & dobrar & " mm)"
    Dim iq As Long
    iq = InStr(info, vbCrLf)
    If iq > 0 Then
        mDimTxt = Trim$(Mid$(info, iq + 2))
        If InStr(mDimTxt, ":") > 0 Then mDimTxt = Trim$(Mid$(mDimTxt, InStr(mDimTxt, ":") + 1))
        lblInfo.Caption = Left$(info, iq - 1)
    Else
        mDimTxt = "": lblInfo.Caption = info
    End If
    If restantes > 0 Then
        btnOk.Caption = "Seguinte"
        chkRestoBleed.Caption = "Bleed igual nos restantes"
        chkRestoPlaca.Caption = "Sem placa nos restantes"
        chkRestoQtd.Caption = "Mesma quantidade nos restantes"
        chkRestoBleed.Visible = (fixo = 0)
        chkRestoPlaca.Visible = False         ' "Sem placa nos restantes" tirado (pedido do Pedro, 29/11)
        chkRestoQtd.Visible = Not qtdFixa
    End If
    If fixo <> 0 Then
        optNormal.Enabled = False: optDobrar.Enabled = False: optPers.Enabled = False: txtMm.Enabled = False
        optCanto.Enabled = False: txtCanto.Enabled = False
        optNormal.Value = False: optDobrar.Value = False: optPers.Value = True
        txtMm.Text = CStr(IIf(Abs(fixo) < 0.0001, 0, fixo))
        lblT.Caption = "Bleed: " & IIf(Abs(fixo) < 0.0001, 0, fixo) & " mm (igual)"
    End If
    If qtdFixa Then
        txtQtd.Text = CStr(pQtd)
        txtQtd.Enabled = False
    End If
    If placaFixa Then
        mPlacaFixa = True
        chkPlaca.Value = (Len(pPlaca) > 0)
        If pPlaca = "PVC 3 mm" Then optPvc3.Value = True
        If pPlaca = "PVC 5 mm" Then optPvc5.Value = True
        If pPlaca = "PVC 8 mm" Then optPvc8.Value = True
        If pPlaca = "DBOND" Then optDbond.Value = True
        If pPlaca Like "Alveolar*" Then optAlv.Value = True: txtAlvMm.Text = MmDe(pPlaca)
        If pPlaca Like "ACR*LICO*" Then optAcr.Value = True: txtAcrMm.Text = MmDe(pPlaca)
        If pPlaca Like "MADEIRA*" Then optMad.Value = True: txtMadMm.Text = MmDe(pPlaca)
        If EhOutra(pPlaca) Then PorOutraPlaca pPlaca
        txtDesc.Text = pDesc
        chkPlaca.Enabled = False
        optPvc3.Enabled = False: optPvc5.Enabled = False: optPvc8.Enabled = False
        optDbond.Enabled = False: optAlv.Enabled = False: optAcr.Enabled = False: optMad.Enabled = False
        txtAlvMm.Enabled = False: txtAcrMm.Enabled = False: txtMadMm.Enabled = False
        optOutro.Enabled = False: txtOutroMm.Enabled = False: txtOutroNome.Enabled = False
        txtDesc.Enabled = False
        lblPl.Caption = "Placas: " & IIf(Len(pPlaca) > 0, pPlaca, "sem placa") & " (igual)"
    End If
    On Error Resume Next
    If Len(caminho) > 0 Then imgPrev.Picture = LoadPicture(caminho): mUltPrev = "": mPrevMostrado = "": mUltMont = ""
    AtualizarCorte
End Sub

' Repoe o que ja tinha sido escolhido para este objeto (ao voltar atras)
Public Sub SemAnterior()
    btnVoltar.Visible = False   ' primeiro objeto: nao ha anterior
End Sub

Public Sub Restaurar(ByVal sang As Double, ByVal pl As String, ByVal desc As String, ByVal q As Long, _
                     ByVal corte As String, ByVal ld As Double, ByVal dest As String, Optional ByVal pCor As String = "", _
                     Optional ByVal pRot As Boolean = False, Optional ByVal pCanto As Boolean = False)
    On Error Resume Next
    Dim ic As Long
    chkRot.Value = pRot
    If Len(pCor) > 0 Then
        For ic = 0 To cboCor.ListCount - 1
            If Trim$(cboCor.List(ic)) = pCor Then cboCor.ListIndex = ic
        Next ic
    End If
    If mFixo = 0 And sang <> 0 Then
        If pCanto Then
            txtCanto.Text = CStr(sang)
            optCanto.Value = True
        ElseIf Abs(sang) < 0.0001 Then
            mPreZero = True                ' "Sem bleed" (o botao so existe quando a janela abre)
        ElseIf sang = mNormal Then
            optNormal.Value = True
        ElseIf sang = mDobrar Then
            optDobrar.Value = True
        Else
            txtMm.Text = CStr(sang)
            optPers.Value = True
        End If
    End If
    If Not mPlacaFixa Then
        If pl = "PVC 3 mm" Then optPvc3.Value = True
        If pl = "PVC 5 mm" Then optPvc5.Value = True
        If pl = "PVC 8 mm" Then optPvc8.Value = True
        If pl = "DBOND" Then optDbond.Value = True
        If pl Like "Alveolar*" Then optAlv.Value = True: txtAlvMm.Text = MmDe(pl)
        If pl Like "ACR*LICO*" Then optAcr.Value = True: txtAcrMm.Text = MmDe(pl)
        If pl Like "MADEIRA*" Then optMad.Value = True: txtMadMm.Text = MmDe(pl)
        If EhOutra(pl) Then PorOutraPlaca pl
        txtDesc.Text = desc
    End If
    If q >= 1 Then txtQtd.Text = CStr(q)
    If corte = "C" Then
        optCCont.Value = True
        txtLead.Text = CStr(ld)
    Else
        optCRet.Value = True
    End If
    If True Then
        mBusy = True
        optDPlot.Value = (InStr(dest, "PLOT") > 0)
        optDLaser.Value = (InStr(dest, "LASER") > 0)
        optDGraph.Value = (InStr(dest, "GRAPH") > 0)
        optDCnc.Value = (InStr(dest, "CNC") > 0)
        mBusy = False
    End If
    CaixasGrandes
End Sub
' Tema das janelas. TEMA_JANELAS: 1 = cinzento claro tipo Windows (por defeito), 2 = escuro estilo Android
Private Sub Tema()
    Const TEMA_JANELAS As Long = 1
    Dim FUNDO As Long, CARTAO As Long, CAMPO As Long, TEXTO As Long, TEXTO2 As Long
    Dim DESTAQUE As Long, BOTAO As Long, TXT_BOTAO As Long, CONTORNO As Long, LINHA As Long
    If TEMA_JANELAS = 2 Then
        FUNDO = &H181214: CARTAO = &H261F21: CAMPO = &H3B3436
        TEXTO = &HE9E0E6: TEXTO2 = &HD0C4CA: CONTORNO = &H998F93: LINHA = &H4F4549
        DESTAQUE = &HFFBCD0: BOTAO = &HFFBCD0: TXT_BOTAO = &H721E38
    Else
        FUNDO = &HE4E4E4: CARTAO = &HFBFBFB: CAMPO = &HFFFFFF
        TEXTO = &H1A1A1A: TEXTO2 = &H606060: CONTORNO = &HA0A0A0: LINHA = &HD0D0D0
        DESTAQUE = &HB16300: BOTAO = &HE1E1E1: TXT_BOTAO = &H1A1A1A
    End If
    Dim c As Object
    On Error Resume Next
    Me.BackColor = FUNDO
    For Each c In Me.Controls
        c.Font.Name = "Segoe UI"
        Select Case TypeName(c)
        Case "Label"
            c.SpecialEffect = 0
            If Left$(c.Name, 6) = "painel" Then
                c.BackStyle = 1: c.BackColor = CARTAO: c.BorderStyle = 1: c.BorderColor = LINHA: c.ZOrder 1
            ElseIf c.Height <= 3 Then
                c.BackStyle = 1: c.BackColor = LINHA
            ElseIf c.Name = "lblResumoImp" Then
                c.BackStyle = 1: c.BackColor = CARTAO: c.ForeColor = DESTAQUE: c.BorderStyle = 0
            Else
                c.BackStyle = 0
                If c.Font.Bold Or c.Font.Size > TAM_LETRA Then
                    c.ForeColor = DESTAQUE
                ElseIf c.Name = "lblInfo" Or Right$(c.Name, 1) = "h" Then
                    c.ForeColor = TEXTO2
                Else
                    c.ForeColor = TEXTO
                End If
            End If
        Case "CheckBox", "OptionButton"
            c.BackStyle = 0: c.ForeColor = TEXTO
            ' quadrados de selecao um pouco maiores (o quadrado cresce com a letra)
            If Left$(c.Name, 8) <> "chkResto" Then c.Font.Size = TAM_LETRA + 0.5: If c.Height < 23 Then c.Height = 23
        Case "TextBox", "ComboBox"
            c.BackColor = CAMPO: c.ForeColor = TEXTO: c.SpecialEffect = 0
            If mFx Then c.BorderStyle = 0 Else c.BorderStyle = 1: c.BorderColor = CONTORNO
            If c.Name = "txtQtd" Then c.ForeColor = DESTAQUE: c.Font.Bold = True: c.Font.Size = 17: c.TextAlign = fmTextAlignCenter
        Case "CommandButton"
            c.BackColor = BOTAO: c.ForeColor = TXT_BOTAO: c.Font.Bold = True
        Case "Image"
            If c.Name <> "imgLogo" Then c.BorderStyle = 1: c.BorderColor = LINHA: c.SpecialEffect = 0
        End Select
    Next
    If TEMA_JANELAS <> 2 Then BordasRedondas FUNDO, CARTAO, CAMPO, CONTORNO, LINHA
End Sub



' ---------- Cantos redondos e sombra (imagens desenhadas por codigo e guardadas em C:\MUTOH\ui\) ----------
Private Sub BordasRedondas(ByVal FUNDO As Long, ByVal CARTAO As Long, ByVal CAMPO As Long, ByVal CONTORNO As Long, ByVal LINHA As Long)
    Dim nomes() As String, n As Long, c As Object, i As Long, im As MSForms.Image, f As String
    On Error Resume Next
    If mFx Then Exit Sub
    mFx = True
    ReDim nomes(0 To Me.Controls.Count)
    For Each c In Me.Controls
        nomes(n) = c.Name: n = n + 1
    Next
    ' 1) campos de escrever
    For i = 0 To n - 1
        Set c = Nothing
        Set c = Me.Controls(nomes(i))
        If Not c Is Nothing Then
            If TypeName(c) = "TextBox" Or TypeName(c) = "ComboBox" Then
                f = ImagemRedonda(c.Width + 9, c.Height + 8, 1, 1, 3, 3, 5, FUNDO, CAMPO, CAMPO)
                If Len(f) > 0 Then
                    Set im = NovaImagem("fx_" & c.Name, c.Left - 4, c.Top - 3, c.Width + 9, c.Height + 8, f)
                    If Not im Is Nothing Then
                        im.ZOrder 1
                        c.BorderStyle = 0: c.BackColor = CAMPO
                    End If
                End If
            End If
        End If
    Next
    ' 2) cartoes (paineis)
    For i = 0 To n - 1
        Set c = Nothing
        Set c = Me.Controls(nomes(i))
        If Not c Is Nothing Then
            If TypeName(c) = "Label" And Left$(c.Name, 6) = "painel" Then
                f = ImagemRedonda(c.Width + 4, c.Height + 4, 0, 0, 4, 4, 9, FUNDO, CARTAO, CARTAO)
                If Len(f) > 0 Then
                    Set im = NovaImagem("fx_" & c.Name, c.Left, c.Top, c.Width + 4, c.Height + 4, f)
                    If Not im Is Nothing Then
                        im.ZOrder 1
                        c.Visible = False
                    End If
                End If
            End If
        End If
    Next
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

' ---------- Zoom da pre-visualizacao ----------
' Clicar na imagem abre a vista grande: botoes Ampliar / Reduzir / Ver tudo / Fechar,
' arrastar com o rato para mover a imagem, duplo clique para ampliar.
' depois de editar no Corel: troca so a imagem do preview (o resto da janela fica como esta)
Public Sub AtualizarPreview(ByVal caminho As String)
    On Error Resume Next
    If chkRot.Value Then LogRot "preview: AtualizarPreview " & caminho
    If Len(caminho) > 0 Then imgPrev.Picture = LoadPicture(caminho): mUltPrev = "": mPrevMostrado = "": mUltMont = ""
End Sub

' depois de editar no Corel: a "Medida real" passa a ser a do objeto como ficou (Pedro 01/12 17:54)
Public Sub AtualizarMedida(ByVal txt As String)
    On Error Resume Next
    If Len(txt) = 0 Then Exit Sub
    mDimTxt = txt
    If Not lblDim Is Nothing Then lblDim.Caption = txt
End Sub

' Rotulos: liga logo "Sem miras" (os planos de rotulos nunca levam miras; as miras sao postas a mao depois)
Private Sub chkRot_Click()
    On Error Resume Next
    If chkRot.Value Then chkSemMiras.Value = True
    AtualizarCaixas
    PreverAgora
End Sub

' 05/12 (Pedro): com Rotulos ligado, mudar a quantidade ou o afastamento refaz logo o plano no preview
Private Sub txtQtd_Change()
    On Error Resume Next
    If chkRot.Value Then PreverAgora
End Sub
Private Sub txtAfX_Change()
    On Error Resume Next
    If chkRot.Value Then PreverAgora
End Sub
Private Sub txtAfY_Change()
    On Error Resume Next
    If chkRot.Value Then PreverAgora
End Sub

Private Sub imgPrev_Click()
    ' esconde a janela para editar o desenho no Corel; a janela volta com tudo o que estava preenchido
    Recolher
    PedirVer = True
    Me.Hide
End Sub

Private Function BotaoZ(ByVal nome As String, ByVal cap As String, ByVal L As Single) As MSForms.CommandButton
    Dim b As MSForms.CommandButton
    Set b = Me.Controls.Add("Forms.CommandButton.1", nome, True)
    b.Caption = cap: b.Left = L: b.Top = 5: b.Width = 96: b.Height = 26
    b.Font.Name = "Segoe UI": b.Font.Size = TAM_LETRA: b.Font.Bold = True
    b.BackColor = &HE1E1E1: b.ForeColor = &H1A1A1A
    b.TakeFocusOnClick = False
    Set BotaoZ = b
End Function

Private Sub AbrirZoom()
    Dim w As Single, h As Single
    On Error Resume Next
    If imgPrev.Picture Is Nothing Then Exit Sub
    w = Me.InsideWidth: h = Me.InsideHeight    ' InsideWidth ja vem em unidades do desenho (com Zoom 59 dividir por Zoom deixava a vista 70 % maior que a janela)
    If fraZ Is Nothing Then
        Set lblZ = Me.Controls.Add("Forms.Label.1", "lblZ", True)
        lblZ.Caption = "": lblZ.BackStyle = 1: lblZ.BackColor = Me.BackColor
        lblZ.Left = 0: lblZ.Top = 0: lblZ.Width = w: lblZ.Height = h
        Set fraZ = Me.Controls.Add("Forms.Frame.1", "fraZ", True)
        fraZ.Caption = "": fraZ.BackColor = &HFFFFFF: fraZ.SpecialEffect = 0
        fraZ.BorderStyle = 1: fraZ.BorderColor = &HA0A0A0
        fraZ.Left = 6: fraZ.Top = 36: fraZ.Width = w - 12: fraZ.Height = h - 42
        fraZ.ScrollBars = 0
        Set imgZ = fraZ.Controls.Add("Forms.Image.1", "imgZ", True)
        imgZ.BorderStyle = 0: imgZ.BackStyle = 0: imgZ.PictureSizeMode = 3
        imgZ.MousePointer = 15
        Set btnZMais = BotaoZ("btnZMais", "+  Ampliar", 6)
        Set btnZMenos = BotaoZ("btnZMenos", "-  Reduzir", 108)
        Set btnZTudo = BotaoZ("btnZTudo", "Ver tudo", 210)
        Set btnZFechar = BotaoZ("btnZFechar", ChrW(10005), w - 66)
        btnZFechar.Width = 60: btnZFechar.Height = 30: btnZFechar.Top = 3: btnZFechar.Font.Name = "Segoe UI Symbol": btnZFechar.Font.Size = 18
        btnZFechar.BackColor = &H3C3CD6: btnZFechar.ForeColor = &HFFFFFF: btnZFechar.ControlTipText = "Fechar (Esc)"
    End If
    imgZ.Picture = imgPrev.Picture
    lblZ.Visible = True: lblZ.ZOrder 0
    fraZ.Visible = True: fraZ.ZOrder 0
    btnZMais.Visible = True: btnZMais.ZOrder 0
    btnZMenos.Visible = True: btnZMenos.ZOrder 0
    btnZTudo.Visible = True: btnZTudo.ZOrder 0
    btnZFechar.Visible = True: btnZFechar.ZOrder 0
    mZf = 1
    AplicarZoom 0.5, 0.5
    ' roda do rato DESLIGADA: o Corel prendeu no teste de 18/11/2026 (ligar so mudando RODA_ATIVA)
    If RODA_ATIVA Then LerRoda
End Sub

' muda o tamanho da imagem (mZf = 1: cabe toda) mantendo o ponto (cxr, cyr) ao centro
Private Sub AplicarZoom(ByVal cxr As Double, ByVal cyr As Double)
    Dim iw As Single, ih As Single, w As Single, h As Single
    On Error Resume Next
    iw = fraZ.InsideWidth: ih = fraZ.InsideHeight
    w = iw * mZf: h = ih * mZf
    PorImagemZ iw / 2 - w * cxr, ih / 2 - h * cyr, w, h
End Sub

' coloca a imagem sem deixar fugir para fora da vista
Private Sub PorImagemZ(ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single)
    Dim iw As Single, ih As Single
    On Error Resume Next
    iw = fraZ.InsideWidth: ih = fraZ.InsideHeight
    If L > 0 Then L = 0
    If T > 0 Then T = 0
    If L < iw - w Then L = iw - w
    If T < ih - h Then T = ih - h
    imgZ.Move L, T, w, h
End Sub

Private Sub MudarZoom(ByVal fator As Double)
    Dim cxr As Double, cyr As Double
    On Error Resume Next
    cxr = (fraZ.InsideWidth / 2 - imgZ.Left) / imgZ.Width
    cyr = (fraZ.InsideHeight / 2 - imgZ.Top) / imgZ.Height
    mZf = mZf * fator
    If mZf < 1 Then mZf = 1
    If mZf > 6 Then mZf = 6
    AplicarZoom cxr, cyr
End Sub

Private Sub btnZMais_Click(): MudarZoom 1.5: End Sub
Private Sub btnZMenos_Click(): MudarZoom 1 / 1.5: End Sub
Private Sub btnZTudo_Click(): mZf = 1: AplicarZoom 0.5, 0.5: End Sub

Private Sub btnZFechar_Click()
    On Error Resume Next
    mZAberta = False
    fraZ.Visible = False: lblZ.Visible = False
    btnZMais.Visible = False: btnZMenos.Visible = False
    btnZTudo.Visible = False: btnZFechar.Visible = False
End Sub

' arrastar: move a imagem dentro da vista (o ponto agarrado fica debaixo do rato)
Private Sub imgZ_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mZX = X: mZY = Y
    If Button = 2 Then MudarZoom 1 / 1.5   ' clique direito: reduzir
End Sub

Private Sub imgZ_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim dx As Single, dy As Single
    On Error Resume Next
    If (Button And 1) = 0 Or mZOcupado Then Exit Sub
    dx = X - mZX: dy = Y - mZY
    If Abs(dx) < 2 And Abs(dy) < 2 Then Exit Sub
    mZOcupado = True
    PorImagemZ imgZ.Left + dx, imgZ.Top + dy, imgZ.Width, imgZ.Height
    mZOcupado = False
End Sub

' Enquanto a vista grande esta aberta: roda para cima amplia, para baixo reduz
Private Sub LerRoda()
    Dim m As MSG_MR, d As Long, w As LongPtr
    On Error GoTo Fim
    If mZAberta Then Exit Sub
    mZAberta = True
    Do While mZAberta
        Do While PeekMessageMR(m, 0, &H20A, &H20A, 1) <> 0
            w = m.wParam
            d = CLng((w \ &H10000) And &HFFFF&)
            If d > 32767 Then d = d - 65536
            If d > 0 Then
                MudarZoom 1.25
            ElseIf d < 0 Then
                MudarZoom 0.8
            End If
        Loop
        DoEvents
        If Not Me.Visible Then Exit Do
        If fraZ Is Nothing Then Exit Do
        If Not fraZ.Visible Then Exit Do
        SleepMR 15
    Loop
Fim:
    mZAberta = False
End Sub

' duplo clique: ampliar nesse ponto
Private Sub imgZ_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    MudarZoom 1.5
End Sub

' Mais espaco entre linhas e colunas (afasta os controlos sem os encolher)
Private Sub Espacar()
    Dim c As Object
    On Error Resume Next
    ' coluna da direita mais larga (os textos compridos cabem numa linha)
    For Each c In Me.Controls
        If c.Left >= 130 And c.Width >= 200 Then c.Width = c.Width + MAIS_LARGO
        If c.Name = "btnCancelar" Then c.Left = c.Left + MAIS_LARGO
        If c.Left >= 130 Then c.Left = c.Left + DESLOC   ' espaco a esquerda para a pre-visualizacao maior
    Next
    For Each c In Me.Controls
        c.Left = c.Left * ESP_X: c.Top = c.Top * ESP_Y + BANDA
        If Left$(c.Name, 6) = "painel" Or c.Height <= 3 Then c.Width = c.Width * ESP_X
        If Left$(c.Name, 6) = "painel" Then c.Height = c.Height * ESP_Y
    Next
End Sub

' ---------- Quadrados de selecao grandes ----------
' Por cima de cada quadradinho normal desenha um quadrado maior (o certo e a bola em Wingdings) e uma
' "tampa" transparente que apanha o clique em todo o controlo e muda o valor do controlo verdadeiro.
Private Sub CaixasGrandes()
    Const S As Single = 20
    Dim c As Object, bx As MSForms.Label, ct As MSForms.Label, n As Long
    On Error Resume Next
    mCxFeito = True
    n = mNCx
    For Each c In Me.Controls
        If (TypeName(c) = "CheckBox" Or TypeName(c) = "OptionButton") And Left$(c.Name, 2) <> "pz" Then
            If Not JaTemCaixa(c) And n < UBound(mAlvo) Then
                n = n + 1
                Set mAlvo(n) = c
                c.Caption = "    " & LTrim$(c.Caption)
                Set bx = Me.Controls.Add("Forms.Label.1", "cxBox" & n, True)
                bx.Left = c.Left: bx.Top = c.Top + (c.Height - S) / 2: bx.Width = S: bx.Height = S
                bx.BackStyle = 1: bx.BackColor = &HFFFFFF
                bx.BorderStyle = 1: bx.BorderColor = &H808080: bx.SpecialEffect = 0
                bx.Font.Name = "Segoe UI Symbol": bx.Font.Size = 14: bx.Font.Bold = False
                bx.TextAlign = 2: bx.Caption = ""
                Set mBox(n) = bx
                Set ct = Me.Controls.Add("Forms.Label.1", "cxCat" & n, True)
                ct.Left = c.Left: ct.Top = c.Top: ct.Width = c.Width: ct.Height = c.Height
                ct.BackStyle = 0: ct.BorderStyle = 0: ct.Caption = ""
                ct.ControlTipText = c.ControlTipText
                Set mCat(n) = ct
                bx.ZOrder 0: ct.ZOrder 0      ' sempre por cima do quadradinho original (senao ficava pequeno)
                Select Case n
                Case 1: Set cx1 = ct
                Case 2: Set cx2 = ct
                Case 3: Set cx3 = ct
                Case 4: Set cx4 = ct
                Case 5: Set cx5 = ct
                Case 6: Set cx6 = ct
                Case 7: Set cx7 = ct
                Case 8: Set cx8 = ct
                Case 9: Set cx9 = ct
                Case 10: Set cx10 = ct
                Case 11: Set cx11 = ct
                Case 12: Set cx12 = ct
                Case 13: Set cx13 = ct
                Case 14: Set cx14 = ct
                Case 15: Set cx15 = ct
                Case 16: Set cx16 = ct
                Case 17: Set cx17 = ct
                Case 18: Set cx18 = ct
                Case 19: Set cx19 = ct
                Case 20: Set cx20 = ct
                Case 21: Set cx21 = ct
                Case 22: Set cx22 = ct
                Case 23: Set cx23 = ct
                Case 24: Set cx24 = ct
                Case 25: Set cx25 = ct
                Case 26: Set cx26 = ct
                Case 27: Set cx27 = ct
                Case 28: Set cx28 = ct
                Case 29: Set cx29 = ct
                Case 30: Set cx30 = ct
                Case 31: Set cx31 = ct
                Case 32: Set cx32 = ct
                Case 33: Set cx33 = ct
                Case 34: Set cx34 = ct
                Case 35: Set cx35 = ct
                Case 36: Set cx36 = ct
                Case 37: Set cx37 = ct
                Case 38: Set cx38 = ct
                Case 39: Set cx39 = ct
                Case 40: Set cx40 = ct
                Case 41: Set cx41 = ct
                Case 42: Set cx42 = ct
                Case 43: Set cx43 = ct
                Case 44: Set cx44 = ct
                End Select
            End If
        End If
    Next
    mNCx = n
    If Not mEmCx Then AtualizarCaixas
End Sub

Private Function JaTemCaixa(ByVal c As Object) As Boolean
    Dim i As Long
    On Error Resume Next
    For i = 1 To mNCx
        If mAlvo(i).Name = c.Name Then JaTemCaixa = True: Exit Function
    Next i
End Function

' desenha o certo / a bola conforme o valor de cada controlo
' So muda o que mudou: antes cada clique repunha as 44 caixas (posicao, cor, visivel...) e procurava caixas novas
' em todos os controlos; cada propriedade posta redesenha a janela, por isso clicar ficava lento.
Private Sub AtualizarCaixas()
    Dim i As Long, a As Object, cap As String, v As Boolean, x As Single, y As Single, fc As Long, bc As Long
    On Error Resume Next
    If Not mEmCx And Me.Controls.Count <> mCxCnt Then
        mEmCx = True: CaixasGrandes: mEmCx = False
        mCxCnt = Me.Controls.Count
    End If
    For i = 1 To mNCx
        Set a = mAlvo(i)
        If a Is chkRot Then                       ' Rotulos: quadrado de selecao MAIOR e POR CIMA da caixa preta (estava escondido por baixo dela)
            If a.Font.Size <> 14 Then a.Font.Size = 14
            ' quadrado do visto IGUAL aos outros (Sem miras...); so a palavra fica mais para a direita (05:12)
            If Left$(a.Caption, 7) <> Space(7) Then a.Caption = Space(7) & LTrim$(a.Caption)
            If Not mRotFrente Then mRotFrente = True: mBox(i).ZOrder 0: mCat(i).ZOrder 0
        End If
        If a.Value Then
            If TypeName(a) = "OptionButton" Then cap = ChrW(&H25CF) Else cap = ChrW(&H2713)
        Else
            cap = ""
        End If
        If mBox(i).Caption <> cap Then mBox(i).Caption = cap
        x = a.Left: y = a.Top + (a.Height - mBox(i).Height) / 2
        If mBox(i).Left <> x Then mBox(i).Left = x
        If mBox(i).Top <> y Then mBox(i).Top = y
        If mCat(i).Left <> a.Left Then mCat(i).Left = a.Left
        If mCat(i).Top <> a.Top Then mCat(i).Top = a.Top
        If mCat(i).Width <> a.Width Then mCat(i).Width = a.Width
        If mCat(i).Height <> a.Height Then mCat(i).Height = a.Height
        v = a.Visible And Not EditorLayout.Oculto(Me.Name, mBox(i).Name)
        If mBox(i).Visible <> v Then mBox(i).Visible = v
        v = a.Visible And Not EditorLayout.Oculto(Me.Name, mCat(i).Name)
        If mCat(i).Visible <> v Then mCat(i).Visible = v
        If a.Enabled Then fc = &H1A1A1A: bc = &HFFFFFF Else fc = &HA0A0A0: bc = &HE8E8E8
        If mBox(i).ForeColor <> fc Then mBox(i).ForeColor = fc
        If mBox(i).BackColor <> bc Then mBox(i).BackColor = bc
    Next i
End Sub

Private Sub ClicarCaixa(ByVal i As Long)
    Dim a As Object
    On Error Resume Next
    Set a = mAlvo(i)
    If a Is Nothing Then Exit Sub
    If Not a.Enabled Then Exit Sub
    If TypeName(a) = "OptionButton" Then a.Value = True Else a.Value = Not a.Value
    AtualizarCaixas
    PreverAgora
End Sub

' O preview mostra logo o que foi escolhido (bleed, miras, corte); atualiza ao clicar
Private Sub PreverAgora()
    Dim p As String, tc As Boolean
    If mPrevOcup Or Not Me.Visible Then Exit Sub
    mPrevOcup = True
    On Error Resume Next
    Recolher
    tc = (Corte = "C" Or Len(Destino) > 0 Or Len(placa) > 0)
    ' so o bleed, as miras e o corte mudam o desenho do preview: o resto (vinil, laminacao, placa...) nao o recalcula
    Dim k As String
    SangriaMiras.PrevCanto = BleedCanto
    k = CStr(Sangria) & "|" & CStr(BleedCanto) & "|" & Corte & "|" & CStr(Lead) & "|" & CStr(SemMiras) & "|" & CStr(tc)
    If k <> mUltPrev Or Len(mPrevPeca) = 0 Then
        p = SangriaMiras.PreviewObjeto(Sangria, Corte, Lead, SemMiras, tc)
        If Len(p) > 0 Then mUltPrev = k: mPrevPeca = p: mUltMont = ""
    End If
    p = mPrevPeca
    ' 05/12 (Pedro): Rotulos ligado = o preview mostra logo a montagem do plano dos rotulos
    If Rotulos And Len(p) > 0 Then
        Dim km As String
        km = mUltPrev & "|" & CStr(Quantidade) & "|" & CStr(AfastX) & "|" & CStr(AfastY) & "|" & mDimTxt
        If km = mUltMont And Len(mUltMontP) > 0 Then
            p = mUltMontP
        Else
            Dim pm As String
            pm = MontarPlanoRot(mPrevPeca)
            If Len(pm) > 0 Then p = pm: mUltMont = km: mUltMontP = pm
        End If
    End If
    If Len(p) > 0 And p <> mPrevMostrado Then
        Err.Clear
        imgPrev.Picture = LoadPicture(p)
        If Err.Number <> 0 Then LogRot "preview: nao carreguei " & p & " (erro " & Err.Number & " " & Err.Description & ")": Err.Clear Else mPrevMostrado = p
        If ZoomAberto() Then imgZ.Picture = imgPrev.Picture
        imgPrev.Visible = True: Me.Repaint
    End If
    If Rotulos Then LogRot "preview: rotulos ligado, mostrado " & mPrevMostrado
    mPrevOcup = False
End Sub

' 05/12 (Pedro): plano dos rotulos para o preview, igual a planificacao: rolo de 1,00 m (util 980 mm), plano ate 600 mm,
' a peca deitada com o lado maior na largura (se couber), R = menor numero de repeticoes para as copias caberem num plano,
' e a ultima fila cheia (nunca espacos vazios). A imagem junta-se com o PowerShell, sem mexer no desenho do Corel.
Private Function MontarPlanoRot(ByVal peca As String) As String
    Const UTIL_ROT As Double = 980, MAXPL_ROT As Double = 600, MARG As Double = 10, ESC As Double = 0.9
    Dim W As Double, H As Double, sg As Double, wP As Double, hP As Double, ax As Double, ay As Double
    Dim cols As Long, filasMax As Long, cap As Long, q As Long, R As Long, c As Long, filas As Long, rod As Boolean
    Dim compr As Double, iX As Long, outp As String, ps As String, t As String, a() As String
    On Error GoTo Fim
    If Len(peca) = 0 Then Exit Function
    If Len(Dir(peca)) = 0 Then Exit Function
    ' medida do objeto (sem bleed): "100 x 50 mm"
    t = LCase$(Replace(Replace(mDimTxt, "mm", ""), ",", "."))
    iX = InStr(t, "x")
    If iX = 0 Then LogRot "plano rotulos: sem medida ('" & mDimTxt & "')": Exit Function
    W = Val(Trim$(Left$(t, iX - 1))): H = Val(Trim$(Mid$(t, iX + 1)))
    If W <= 0 Or H <= 0 Then Exit Function
    sg = Abs(Sangria)
    If BleedCanto Then W = W + sg + 3: H = H + sg + 3 Else W = W + 2 * sg: H = H + 2 * sg
    ax = AfastX: ay = AfastY
    q = Quantidade: If q < 1 Then q = 1
    ' lado maior na largura do rolo (se couber), como na planificacao
    If W >= H Then wP = W: hP = H Else wP = H: hP = W
    If wP > UTIL_ROT Then
        If W >= H Then wP = H: hP = W Else wP = W: hP = H
    End If
    rod = (Abs(wP - W) > 0.001)
    cols = Int((UTIL_ROT + ax) / (wP + ax) + 0.0001): If cols < 1 Then cols = 1
    If hP > MAXPL_ROT Then
        filasMax = 1: cols = 1
    Else
        filasMax = Int((MAXPL_ROT + ay) / (hP + ay) + 0.0001): If filasMax < 1 Then filasMax = 1
    End If
    cap = cols * filasMax
    ' 07/12 16:15 (Pedro): plano dos rotulos SEMPRE cheio ate ao maximo (600 mm); so as repeticoes mudam
    R = (q + cap - 1) \ cap: If R < 1 Then R = 1
    c = cap
    filas = filasMax
    compr = filas * hP + (filas - 1) * ay
    ' em pixeis (0,9 px por mm): folha com a margem de 10 mm a volta
    Dim fw As Long, fh As Long, pw As Long, ph As Long, gx As Long, gy As Long, mg As Long, x0 As Long, y0 As Long, bw As Long, bh As Long, tx As Long
    mg = CLng(MARG * ESC): pw = CLng(wP * ESC): ph = CLng(hP * ESC): gx = CLng(ax * ESC): gy = CLng(ay * ESC)
    If pw < 2 Then pw = 2
    If ph < 2 Then ph = 2
    fw = CLng((UTIL_ROT + 2 * MARG) * ESC): fh = CLng((compr + 2 * MARG) * ESC)
    x0 = 16: y0 = 16: tx = 48
    bw = fw + 2 * x0: bh = fh + y0 + 12 + tx
    ' 05/12 23:30: nome NOVO em cada montagem (com 2 nomes alternados, no 2.o objeto a imagem antiga ficava no preview)
    mNMont = mNMont + 1
    outp = Environ("TEMP") & "\mutoh_rot_" & Format(Now, "hhnnss") & "_" & mNMont & ".jpg"
    On Error Resume Next
    If Len(mUltMontP) > 0 And mUltMontP <> mPrevMostrado Then Kill mUltMontP
    If mNMont = 1 Then Kill Environ("TEMP") & "\mutoh_rot_*.jpg"   ' restos de outras vezes
    On Error GoTo Fim
    t = "'Plano de r'+[char]0xF3+'tulos 1000 x " & CStr(CLng(compr + 2 * MARG)) & " mm   |   " & c & " por plano   |   imprimir " & R & _
        "x = " & (c * R) & " un.'"
    ps = "Add-Type -AssemblyName System.Drawing; $p=[Drawing.Image]::FromFile('" & peca & "'); " & _
         IIf(rod, "$p.RotateFlip([Drawing.RotateFlipType]::Rotate90FlipNone); ", "") & _
         "$b=New-Object Drawing.Bitmap " & bw & "," & bh & "; $g=[Drawing.Graphics]::FromImage($b); " & _
         "$g.InterpolationMode=[Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic; $g.SmoothingMode=[Drawing.Drawing2D.SmoothingMode]::AntiAlias; " & _
         "$g.Clear([Drawing.Color]::FromArgb(228,228,228)); " & _
         "$g.FillRectangle([Drawing.Brushes]::White," & x0 & "," & y0 & "," & fw & "," & fh & "); " & _
         "$g.DrawRectangle((New-Object Drawing.Pen ([Drawing.Color]::FromArgb(140,140,140)),2)," & x0 & "," & y0 & "," & fw & "," & fh & "); " & _
         "for($r=0;$r -lt " & filas & ";$r++){ for($k=0;$k -lt " & cols & ";$k++){ " & _
         "$g.DrawImage($p," & (x0 + mg) & "+$k*" & (pw + gx) & "," & (y0 + mg) & "+$r*" & (ph + gy) & "," & pw & "," & ph & ") } }; " & _
         "$f=New-Object Drawing.Font('Segoe UI',18,[Drawing.FontStyle]::Bold); " & _
         "$g.DrawString(" & t & ",$f,[Drawing.Brushes]::Black," & x0 & "," & (y0 + fh + 10) & "); " & _
         "$b.Save('" & outp & "',[Drawing.Imaging.ImageFormat]::Jpeg); $g.Dispose(); $b.Dispose(); $p.Dispose()"
    CreateObject("WScript.Shell").Run "powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command """ & ps & """", 0, True
    If Len(Dir(outp)) > 0 Then MontarPlanoRot = outp
    LogRot "plano rotulos: " & mDimTxt & " q=" & q & " -> " & c & " por plano, " & R & "x, " & IIf(Len(MontarPlanoRot) > 0, "ok", "FALHOU (sem imagem)")
    Exit Function
Fim:
    LogRot "plano rotulos: erro " & Err.Number & " " & Err.Description & " (medida '" & mDimTxt & "')"
    MontarPlanoRot = ""
End Function

' registo do plano dos rotulos (Dados\servico.log), para ver no PC o que se passou
Private Sub LogRot(ByVal t As String)
    Dim fn As Integer
    On Error Resume Next
    fn = FreeFile
    Open "C:\EASY\Dados\servico.log" For Append As #fn
    Print #fn, Format(Now, "hh:nn:ss") & "  " & t
    Close #fn
End Sub
Private Sub cx1_Click(): ClicarCaixa 1: End Sub
Private Sub cx2_Click(): ClicarCaixa 2: End Sub
Private Sub cx3_Click(): ClicarCaixa 3: End Sub
Private Sub cx4_Click(): ClicarCaixa 4: End Sub
Private Sub cx5_Click(): ClicarCaixa 5: End Sub
Private Sub cx6_Click(): ClicarCaixa 6: End Sub
Private Sub cx7_Click(): ClicarCaixa 7: End Sub
Private Sub cx8_Click(): ClicarCaixa 8: End Sub
Private Sub cx9_Click(): ClicarCaixa 9: End Sub
Private Sub cx10_Click(): ClicarCaixa 10: End Sub
Private Sub cx11_Click(): ClicarCaixa 11: End Sub
Private Sub cx12_Click(): ClicarCaixa 12: End Sub
Private Sub cx13_Click(): ClicarCaixa 13: End Sub
Private Sub cx14_Click(): ClicarCaixa 14: End Sub
Private Sub cx15_Click(): ClicarCaixa 15: End Sub
Private Sub cx16_Click(): ClicarCaixa 16: End Sub
Private Sub cx17_Click(): ClicarCaixa 17: End Sub
Private Sub cx18_Click(): ClicarCaixa 18: End Sub
Private Sub cx19_Click(): ClicarCaixa 19: End Sub
Private Sub cx20_Click(): ClicarCaixa 20: End Sub
Private Sub cx21_Click(): ClicarCaixa 21: End Sub
Private Sub cx22_Click(): ClicarCaixa 22: End Sub
Private Sub cx23_Click(): ClicarCaixa 23: End Sub
Private Sub cx24_Click(): ClicarCaixa 24: End Sub
Private Sub cx25_Click(): ClicarCaixa 25: End Sub
Private Sub cx26_Click(): ClicarCaixa 26: End Sub
Private Sub cx27_Click(): ClicarCaixa 27: End Sub
Private Sub cx28_Click(): ClicarCaixa 28: End Sub
Private Sub cx29_Click(): ClicarCaixa 29: End Sub
Private Sub cx30_Click(): ClicarCaixa 30: End Sub
Private Sub cx31_Click(): ClicarCaixa 31: End Sub
Private Sub cx32_Click(): ClicarCaixa 32: End Sub
Private Sub cx33_Click(): ClicarCaixa 33: End Sub
Private Sub cx34_Click(): ClicarCaixa 34: End Sub
Private Sub cx35_Click(): ClicarCaixa 35: End Sub
Private Sub cx36_Click(): ClicarCaixa 36: End Sub
Private Sub cx37_Click(): ClicarCaixa 37: End Sub
Private Sub cx38_Click(): ClicarCaixa 38: End Sub
Private Sub cx39_Click(): ClicarCaixa 39: End Sub
Private Sub cx40_Click(): ClicarCaixa 40: End Sub
Private Sub cx41_Click(): ClicarCaixa 41: End Sub
Private Sub cx42_Click(): ClicarCaixa 42: End Sub
Private Sub cx43_Click(): ClicarCaixa 43: End Sub
Private Sub cx44_Click(): ClicarCaixa 44: End Sub

' a vista grande da pre-visualizacao esta aberta?
Private Function ZoomAberto() As Boolean
    On Error Resume Next
    If Not fraZ Is Nothing Then ZoomAberto = fraZ.Visible
End Function

Private Sub FecharZoom()
    On Error Resume Next
    mZAberta = False
    fraZ.Visible = False: lblZ.Visible = False
    btnZMais.Visible = False: btnZMenos.Visible = False
    btnZTudo.Visible = False: btnZFechar.Visible = False
End Sub

Private Sub Painel(ByVal nome As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single)
    Dim p As MSForms.Label
    Set p = Me.Controls.Add("Forms.Label.1", nome, True)
    p.Left = L: p.Top = T: p.Width = w: p.Height = h: p.Caption = ""
End Sub

' Logotipo Point Pear (logo_janela.jpg); se faltar, nao aparece
Private Sub PorLogo(ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single)
    Dim im As MSForms.Image
    Set im = Me.Controls.Add("Forms.Image.1", "imgLogo", True)
    im.Left = L: im.Top = T: im.Width = w: im.Height = h
    im.BorderStyle = 0: im.BackStyle = 0
    im.PictureSizeMode = fmPictureSizeModeZoom
    On Error Resume Next
    im.Picture = LoadPicture(PB() & "\logo_janela.jpg")
    If Err.Number <> 0 Then im.Visible = False
End Sub

' Letra maior em todos os controlos (tamanho em TAM_LETRA)
Private Sub LetraMaior()
    Dim c As Object
    On Error Resume Next
    For Each c In Me.Controls
        If c.Font.Size < TAM_LETRA Then c.Font.Size = TAM_LETRA
    Next
End Sub

' Corte: Retangulo ou Contorno (so um); o valor em mm so conta no Contorno
Private Sub optCRet_Click()
    If mBusy Then Exit Sub
    mBusy = True
    optCCont.Value = Not optCRet.Value
    mBusy = False
    AtualizarCorte
End Sub
Private Sub optCCont_Click()
    If mBusy Then Exit Sub
    mBusy = True
    optCRet.Value = Not optCCont.Value
    mBusy = False
    AtualizarCorte
End Sub
' destinos marcados juntos, ex.: "CNC,PLOT,LASER"
Private Function DestJunto() As String
    Dim r As String
    If optDCnc.Value Then r = "CNC"
    If optDPlot.Value Then r = r & IIf(Len(r) > 0, ",", "") & "PLOT"
    If optDLaser.Value Then r = r & IIf(Len(r) > 0, ",", "") & "LASER"
    If optDGraph.Value Then r = r & IIf(Len(r) > 0, ",", "") & "GRAPH"
    DestJunto = r
End Function

Private Sub ExclDest(ByVal quem As String)
    ' 01/12 (Pedro): Roland e GraphTech NUNCA os dois; CNC e Laser NUNCA os dois.
    ' (Roland/GraphTech com CNC/Laser continua a poder: ha trabalhos que passam por duas fases)
    On Error Resume Next
    Select Case quem
        Case "plot": If optDPlot.Value Then optDGraph.Value = False
        Case "graph": If optDGraph.Value Then optDPlot.Value = False
        Case "cnc": If optDCnc.Value Then optDLaser.Value = False
        Case "laser": If optDLaser.Value Then optDCnc.Value = False
    End Select
    AtualizarCaixas
End Sub
Private Sub optDCnc_Click(): ExclDest "cnc": End Sub
Private Sub optDPlot_Click(): ExclDest "plot": End Sub
Private Sub optDLaser_Click(): ExclDest "laser": End Sub
Private Sub optDGraph_Click(): ExclDest "graph": End Sub
Private Sub AtualizarCorte()
    On Error Resume Next
    Dim tp As Boolean, tc As Boolean
    tp = True                           ' o corte pode existir com ou sem placa
    tc = optCCont.Value
    optCRet.Enabled = tp: optCCont.Enabled = tp
    txtLead.Enabled = tc: lblLead.Enabled = tc: lblLeadMm.Enabled = tc
    If Not btnTrace Is Nothing Then btnTrace.Enabled = (tc And mSoImg)
    If Not pbTrace Is Nothing Then If btnTrace.Enabled Then pbTrace.ForeColor = &H0& Else pbTrace.ForeColor = &HA0A0A0
    optDCnc.Enabled = tp: optDPlot.Enabled = tp: optDLaser.Enabled = tp: optDGraph.Enabled = tp
End Sub

Private Sub AtualizarPlaca()
    If mBusy Then Exit Sub
    mBusy = True
    chkPlaca.Value = (optPvc3.Value Or optPvc5.Value Or optPvc8.Value Or optDbond.Value Or optAlv.Value Or optAcr.Value Or optMad.Value Or optOutro.Value)
    mBusy = False
    AtualizarCorte
End Sub

' so uma placa de cada vez; clicar outra vez na escolhida tira-a (sem placa)
Private Sub ExclPlaca(ByVal quem As String)
    If mBusy Then Exit Sub
    mBusy = True
    If quem <> "optPvc3" Then optPvc3.Value = False
    If quem <> "optPvc5" Then optPvc5.Value = False
    If quem <> "optPvc8" Then optPvc8.Value = False
    If quem <> "optDbond" Then optDbond.Value = False
    If quem <> "optAlv" Then optAlv.Value = False
    If quem <> "optAcr" Then optAcr.Value = False
    If quem <> "optMad" Then optMad.Value = False
    If quem <> "optOutro" Then optOutro.Value = False
    mBusy = False
    AtualizarPlaca
End Sub
Private Sub optPvc3_Click(): ExclPlaca "optPvc3": End Sub
Private Sub optPvc5_Click(): ExclPlaca "optPvc5": End Sub
Private Sub optPvc8_Click(): ExclPlaca "optPvc8": End Sub
Private Sub optDbond_Click(): ExclPlaca "optDbond": End Sub
'" 10 mm" a partir do que se escreveu na caixa (vazio se nada)
Private Function ComMm(ByVal s As String) As String
    s = Trim$(Replace(s, ",", "."))
    If Len(s) > 0 And Val(s) > 0 Then ComMm = " " & Replace(CStr(Val(s)), ".", ",") & " mm"
End Function
'mm escritos numa placa guardada (ex.: "Alveolar 10 mm" -> "10")
Private Function MmDe(ByVal pl As String) As String
    Dim p() As String
    p = Split(Trim$(pl), " ")
    If UBound(p) >= 2 Then If p(UBound(p)) = "mm" Then MmDe = p(UBound(p) - 1)
End Function
Private Sub optAlv_Click(): ExclPlaca "optAlv": End Sub
Private Sub optAcr_Click(): ExclPlaca "optAcr": End Sub
Private Sub txtAlvMm_Change(): If Len(Trim$(txtAlvMm.Text)) > 0 And Not optAlv.Value Then optAlv.Value = True
End Sub
Private Sub txtAcrMm_Change(): If Len(Trim$(txtAcrMm.Text)) > 0 And Not optAcr.Value Then optAcr.Value = True
End Sub
Private Sub txtMadMm_Change(): If Len(Trim$(txtMadMm.Text)) > 0 And Not optMad.Value Then optMad.Value = True
End Sub
Private Sub optMad_Click(): ExclPlaca "optMad": End Sub
Private Sub optOutro_Click(): ExclPlaca "optOutro": End Sub
Private Sub txtOutroMm_Change(): If Len(Trim$(txtOutroMm.Text)) > 0 And Not optOutro.Value Then optOutro.Value = True
End Sub
Private Sub txtOutroNome_Change(): If Len(Trim$(txtOutroNome.Text)) > 0 And Not optOutro.Value Then optOutro.Value = True
End Sub
' placa que nao e nenhuma das de lista = "Outro" (guardada como "NOME 5 mm")
Private Function EhOutra(ByVal pl As String) As Boolean
    pl = Trim$(pl)
    If Len(pl) = 0 Then Exit Function
    If pl = "PVC 3 mm" Or pl = "PVC 5 mm" Or pl = "PVC 8 mm" Or pl = "DBOND" Then Exit Function
    If pl Like "Alveolar*" Or pl Like "ACR*LICO*" Or pl Like "MADEIRA*" Then Exit Function
    EhOutra = True
End Function
Private Sub PorOutraPlaca(ByVal pl As String)
    Dim mm As String, nome As String
    On Error Resume Next
    pl = Trim$(pl)
    mm = MmDe(pl): nome = pl
    If Len(mm) > 0 Then nome = Trim$(Left$(pl, Len(pl) - Len(mm) - 4))
    If UCase$(nome) = "OUTRO" Then nome = ""
    optOutro.Value = True: txtOutroNome.Text = nome: txtOutroMm.Text = mm
End Sub
Private Function PlacaOutra() As String
    Dim nome As String
    nome = UCase$(Trim$(txtOutroNome.Text))
    If Len(nome) = 0 Then nome = "OUTRO"
    PlacaOutra = nome & ComMm(txtOutroMm.Text)
End Function

Private Sub UserForm_Activate()
    Dim k As Double
    On Error Resume Next
    If mJaAtivou Then          ' voltou do Trace: so reposiciona e refaz o preview
        CentrarJanela Me.Caption
        AtualizarCorte
        mUltPrev = "": PreverAgora   ' 01/12: voltou (Trace / editar no Corel): o preview com o corte e as miras volta a aparecer
        Exit Sub
    End If
    mJaAtivou = True
    JanelaVisivel False           ' invisivel enquanto se arruma (so aparece ja com o desenho final)
    If Not mEscalada Then
        mEscalada = True
        k = FatorEcra(Me.Caption, Me.Width)      ' monitores grandes: encolhe para o mesmo tamanho fisico
        If k >= 0.97 Then k = 1
        k = k * 1.1                              ' 05/12 (Pedro): janela Objeto (Impressao, Bleed, Placas, Corte) um bocadinho maior
        Me.Zoom = CInt(Me.Zoom * k): Me.Width = Me.Width * k: Me.Height = Me.Height * k
    End If
    BarraAzul Me.Caption
    BarraCriar Me, "Objeto", False, 80
    Set mTitF = Me.Controls("tit_fundo"): Set mTit = Me.Controls("tit_barra"): Set mTitX = Me.Controls("tit_x")
    mTit.TextAlign = 1: mTit.Left = 14                ' 01/12: a palavra "Objeto" encostada a esquerda da barra (pedido do Pedro)
    CriarExtras
    CriarImpressao
    Me.Height = Me.Height + 12 * Me.Zoom / 100      ' espaco para a quantidade e os botoes grandes
    CentrarJanela Me.Caption
    BarraCortar Me
    CaixasGrandes
    CentrarQtd
    CaixasAzuis
    QtdPerto
    BaixarTopo
    PosBotoes
    BotoesAmarelos
    QtdAmarela
    PorEasyCanto 0.127
    AlinharBotoes
    EspacarSecoes
    DescerQtd
    LayoutNovo                    ' janela "Objeto": preview ao alto + 5 cartoes (descricao, impressao, bleed, placas, corte)
    EditorLayout.Aplicar Me       ' por ultimo: o que o editor gravou e a posicao final (depois de todos os ajustes acima)
    ColunaBleed                   ' cartao do Bleed: titulo ao meio, Rotulos em destaque e as opcoes numa so coluna
    DestDuasLinhas                ' corte: Roland + GraphTech numa linha, CNC + Laser na linha de baixo
    DistribuirCartao "card_corte", "lblCorte", "chkRestoBleed"   ' corte: as linhas espalhadas ate ao fundo do cartao
    PorOutroLinha                 ' placas: linha do "Outro" (material + mm) por baixo do DBOND / OUTRO
    DistribuirCartao "card_placas", "lblPl", "chkRestoPlaca"   ' placas: linhas espalhadas ate a Cor
    PorIgualTodos                 ' impressao: "Igual para todos" no fundo do cartao
    AlinharCor                    ' placas: a caixa redonda da cor por tras da lista (estava desviada para cima)
    LetraFinal                    ' a mesma letra em todos os cartoes; Rotulos, Sem miras e Igual para todos a negrito
    PorGraphTech                  ' corte: CNC / Roland / Laser / GraphTech na mesma linha (depois da letra final)
    RestoBleedFinal               ' "Bleed igual nos restantes" sempre por baixo da caixa preta dos Rotulos (01/12)
    EditorLayout.AplicarSo Me, "chkRot|bx_chkRot"   ' 05/12 (Pedro): Rotulos movidos no editor ficam onde ele os pos (o codigo acima reposicionava-os)
    mRotFrente = False
    AtualizarCaixas               ' os quadrados grandes acompanham a posicao final dos controlos
    FilaBotoes                    ' Anterior / Seguinte / Cancelar sempre na mesma linha, sem ficarem uns em cima dos outros
    EditorFinal                   ' 05/12: o que o editor gravou fica mesmo (por ultimo) + janela mais larga para a esquerda
    ArrumarFinal                  ' 05/12 23:45 (Pedro): titulos dentro dos cartoes, linhas alinhadas, mesma letra, Rotulos maior, quantidade
    mRotFrente = False
    AtualizarCaixas
    CentrarJanela Me.Caption
    Me.Repaint
    JanelaVisivel True
    mUltPrev = "": PreverAgora   ' 01/12: o preview com o corte e as miras logo ao abrir (tambem ao voltar atras e no 2.o objeto)
End Sub

' 05/12 (Pedro): aplica POR ULTIMO as posicoes gravadas no editor (linhas U|frmSangria|item) - o codigo da janela
' arrumava os cartoes depois do Aplicar e tapava o que o editor gravou. Linha D|frmSangria|dx: a janela cresce dx
' para a esquerda (tudo anda dx para a direita e a janela fica dx mais larga).
Private Sub EditorFinal()
    Static feito As Boolean
    Dim f As Integer, ln As String, p() As String, U As Object, G As Object, k As Variant, c As Object, dx As Single, fich As String
    On Error Resume Next
    If feito Then Exit Sub
    feito = True
    fich = "C:\EASY\Dados\layout.ini"
    If Len(Dir(fich)) = 0 Then fich = Environ("USERPROFILE") & "\OneDrive\Claude Point Pear\layout.ini"
    If Len(Dir(fich)) = 0 Then Exit Sub
    Set U = CreateObject("Scripting.Dictionary"): Set G = CreateObject("Scripting.Dictionary")
    f = FreeFile
    Open fich For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        p = Split(Trim$(ln), "|")
        If UBound(p) >= 2 Then
            If p(1) = Me.Name Then
                If p(0) = "U" Then U(p(2)) = 1
                If p(0) = "G" And UBound(p) >= 6 Then G(p(2)) = Trim$(ln)
                If p(0) = "D" Then dx = Val(p(2))
            End If
        End If
    Loop
    Close #f
    For Each k In U.Keys
        If G.Exists(k) Then
            p = Split(G(k), "|")
            Set c = Nothing: Set c = Me.Controls(CStr(k))
            If Not c Is Nothing Then c.Left = Val(p(3)): c.Top = Val(p(4)): c.Width = Val(p(5)): c.Height = Val(p(6))
        End If
    Next
    If dx <> 0 Then
        For Each c In Me.Controls
            If c.Parent.Name = Me.Name And c.Name <> "tit_fundo" And c.Name <> "tit_barra" Then c.Left = c.Left + dx
        Next
        Me.Width = Me.Width + dx * Me.Zoom / 100
        Set c = Nothing: Set c = Me.Controls("tit_fundo"): If Not c Is Nothing Then c.Width = c.Width + dx
        Set c = Nothing: Set c = Me.Controls("tit_barra"): If Not c Is Nothing Then c.Width = c.Width + dx
        SangriaMiras.RefazerRegiao Me
    End If
End Sub

' Mostra / esconde a janela sem a fechar (transparencia da janela do Windows: 0 = invisivel, 255 = normal)
Private Sub JanelaVisivel(ByVal ver As Boolean)
    Dim h As LongPtr, ex As LongPtr
    On Error Resume Next
    If mHwndOV = 0 Then mHwndOV = FindWindowOV("ThunderDFrame", Me.Caption)   ' a mesma janela ao esconder e ao mostrar
    h = mHwndOV
    If h = 0 Then Exit Sub
    ex = GetWindowLongOV(h, -20)                          ' GWL_EXSTYLE
    If (ex And &H80000) = 0 Then SetWindowLongOV h, -20, ex Or &H80000    ' WS_EX_LAYERED
    SetLayeredOV h, 0, IIf(ver, 255, 0), 2               ' LWA_ALPHA
End Sub

' Quantidade e "Mesma quantidade nos restantes": descem para ficarem a meio entre o texto do objeto e o logotipo
Private Sub DescerQtd()
    Static feito As Boolean
    Dim v As Variant, c As Object, i As Long, topo As Single, fundo As Single, acima As Single, abaixo As Single, dy As Single, lg As Object, tx As Object
    If feito Then Exit Sub
    feito = True
    On Error Resume Next
    Set lg = Me.Controls("imgLogo")
    If lg Is Nothing Then Exit Sub
    Set tx = Me.Controls("lblDim")
    acima = tx.Top + tx.Height
    topo = Me.Controls("bx_lblQ").Top
    fundo = Me.Controls("fx_txtQtd").Top + Me.Controls("fx_txtQtd").Height
    If chkRestoQtd.Visible Then
        If chkRestoQtd.Top + chkRestoQtd.Height > fundo Then fundo = chkRestoQtd.Top + chkRestoQtd.Height
    End If
    If chkRestoQtd.Visible Then
        chkRestoQtd.Width = 300
        chkRestoQtd.Left = tx.Left + (tx.Width - chkRestoQtd.Width) / 2
        chkRestoQtd.Top = Me.Controls("fx_txtQtd").Top + Me.Controls("fx_txtQtd").Height + 12
        For i = 1 To mNCx
            If mAlvo(i) Is chkRestoQtd Then
                mBox(i).Left = chkRestoQtd.Left: mBox(i).Top = chkRestoQtd.Top + (chkRestoQtd.Height - mBox(i).Height) / 2
                mCat(i).Left = chkRestoQtd.Left: mCat(i).Top = chkRestoQtd.Top: mCat(i).Width = chkRestoQtd.Width: mCat(i).Height = chkRestoQtd.Height
                chkRestoQtd.ZOrder 1: mBox(i).ZOrder 0: mCat(i).ZOrder 0
            End If
        Next i
        fundo = chkRestoQtd.Top + chkRestoQtd.Height
    End If
    dy = ((lg.Top - fundo) - (topo - acima)) / 2
    If dy < 6 Then dy = 6
    If dy > 60 Then dy = 60
    For Each v In Array("bx_lblQ", "lblQ", "txtQtd", "fx_txtQtd", "chkRestoQtd")
        Set c = Nothing: Set c = Me.Controls(CStr(v))
        If Not c Is Nothing Then c.Top = c.Top + dy
    Next v
    For i = 1 To mNCx
        If mAlvo(i) Is chkRestoQtd Then mBox(i).Top = mBox(i).Top + dy: mCat(i).Top = mCat(i).Top + dy
    Next i
End Sub

' Distribui as areas da janela da direita (Bleed / Placas / Cor / Corte / Descricao) ate aos botoes Seguinte e Cancelar (uma so vez)
Private Sub EspacarSecoes()
    Static feito As Boolean
    Dim c As Object, pn As Object, fx As Object, b As Object, il As Object
    Dim v As Variant, ctl As Object, yl As Single, tLead As Single, tLin As Single, tP As Single, tCor As Single, tSem As Single, tCorte As Single, tRet As Single, tCnc As Single, tPln As Single, tDesc As Single
    Dim alvo As Single, atual As Single, disp As Single, f As Single, E As Single, U As Single, s As Single, t As Single, n As String
    Const gLin As Single = 18, gPl As Single = 14, gCor As Single = 14, gSem As Single = 16, gCte As Single = 22, gRet As Single = 8, gLead As Single = 10, gCnc As Single = 16, gPln As Single = 18
    If feito Then LogEsp "ja feito": Exit Sub
    feito = True
    On Error Resume Next
    LogEsp "inicio"
    Set pn = Me.Controls("painelDir")
    If pn Is Nothing Then LogEsp "sem painelDir": Exit Sub
    tLin = Me.Controls("lin").Top: tP = Me.Controls("lblPl").Top: tCor = Me.Controls("lblCor").Top
    tSem = Me.Controls("chkRestoPlaca").Top: tCorte = Me.Controls("lblCorte").Top: tRet = Me.Controls("optCRet").Top
    tCnc = Me.Controls("optDCnc").Top: tPln = Me.Controls("chkContPrint").Top: tDesc = Me.Controls("lblD").Top
    Set b = Nothing: Set b = Me.Controls("pil_btnOk")
    If b Is Nothing Then Set b = Me.Controls("btnOk")
    alvo = b.Top - 6
    atual = pn.Top + pn.Height
    Set fx = Nothing: Set fx = Me.Controls("fx_painelDir")
    If Not fx Is Nothing Then atual = fx.Top + fx.Height      ' o branco que se ve e a imagem fx_painelDir
    tLead = Me.Controls("lblLead").Top
    U = gLin + gPl + gCor + gSem + gCte + gRet + gLead + gCnc + gPln
    disp = alvo - atual
    LogEsp "alvo=" & alvo & " atual=" & atual & " disp=" & disp & " pnTop=" & pn.Top & " pnH=" & pn.Height & " InsideH=" & Me.InsideHeight & " Zoom=" & Me.Zoom & " tLin=" & tLin & " tP=" & tP & " tDesc=" & tDesc & " erro=" & Err.Number
    If disp <= 0 Then Exit Sub
    f = 0.72 * disp / U: E = disp - U * f      ' 72% do espaco livre vai para afastar as areas, o resto para a descricao descer
    For Each c In Me.Controls
        n = c.Name
        If n <> "painelDir" And n <> "fx_painelDir" And Left$(n, 4) <> "tit_" And n <> "lblBanda" And n <> "btnOk" And n <> "btnVoltar" And n <> "btnCancelar" And Left$(n, 4) <> "pil_" And Left$(n, 4) <> "pit_" And Left$(n, 2) <> "pb" And n <> "lblCreditoh" Then
            If c.Left >= pn.Left - 2 And c.Left < pn.Left + pn.Width And c.Top >= pn.Top And c.Top < pn.Top + pn.Height Then
                t = c.Top: s = 0
                If t >= tLin - 1 Then s = s + gLin * f
                If t >= tP - 4 Then s = s + gPl * f
                If t >= tCor - 4 Then s = s + gCor * f
                If t > tSem + 6 Then s = s + gSem * f
                If t >= tCorte - 4 Then s = s + gCte * f
                If t >= tRet - 4 Then s = s + gRet * f
                If t >= tLead - 10 Then s = s + gLead * f
                If t >= tCnc - 4 Then s = s + gCnc * f
                If t >= tPln - 4 Then s = s + gPln * f
                If t >= tDesc - 4 Then s = s + E
                If s <> 0 Then c.Top = t + s
            End If
        End If
    Next c
    pn.Height = alvo - pn.Top
    With Me.Controls("chkContPrint")
        .Font.Bold = True: .Font.Size = TAM_LETRA - 0.5: .ForeColor = &H0&
    End With
    ' etiquetas (caixas pretas) um pouco mais para cima; o traco de baixo da "Sem placa" fica a meio entre ela e o "Corte"
    For Each v In Array("lblT", "bx_lblT", "lblPl", "bx_lblPl", "lblCorte", "bx_lblCorte")
        Set ctl = Nothing: Set ctl = Me.Controls(CStr(v))
        If Not ctl Is Nothing Then ctl.Top = ctl.Top - 6
    Next v
    Set ctl = Nothing: Set ctl = Me.Controls("lin2")
    If Not ctl Is Nothing Then
        yl = (Me.Controls("chkRestoPlaca").Top + Me.Controls("chkRestoPlaca").Height + Me.Controls("bx_lblCorte").Top) / 2
        ctl.Top = yl - ctl.Height / 2
    End If
    If Not fx Is Nothing Then fx.Height = alvo - fx.Top
    Set il = Nothing: Set il = Me.Controls("imgLogo")
    If Not il Is Nothing Then il.Top = Me.Controls("txtDesc").Top + Me.Controls("txtDesc").Height + 23 - il.Height
    LogEsp "fim f=" & f & " E=" & E
End Sub

' ===== 05/12 23:45 (Pedro: "titulos fora da janela, cor em cima do material, corte em cima do bleed, quantidades por cima,
' letra diferente nas 4 janelas, Rotulos mais comprido e com mais destaque") =====
' Corre por ULTIMO (depois do editor): arruma os 4 cartoes a partir das posicoes reais dos cartoes.
Private Sub ArrumarFinal()
    Dim cI As Object, cB As Object, cP As Object, cC As Object, c As Object, bx As Object
    Dim t As Single, h As Single, dyT As Single, y0 As Single, y1 As Single, passo As Single, n As Long, k As Long
    Dim col1 As Single, col2 As Single, xr As Single, v As Variant
    On Error Resume Next
    Set cI = CtlN("card_imp"): Set cB = CtlN("card_bleed"): Set cP = CtlN("card_placas"): Set cC = CtlN("card_corte")
    If cI Is Nothing Or cB Is Nothing Or cP Is Nothing Or cC Is Nothing Then Exit Sub
    ' cartoes alinhados (os de cima com o mesmo topo e altura; os de baixo tambem)
    t = cI.Top: If cB.Top < t Then t = cB.Top
    h = cI.Top + cI.Height: If cB.Top + cB.Height > h Then h = cB.Top + cB.Height
    cI.Top = t: cB.Top = t: cI.Height = h - t: cB.Height = h - t
    t = cP.Top: If cC.Top < t Then t = cC.Top
    If t < h + 10 Then t = h + 10
    h = cP.Top + cP.Height: If cC.Top + cC.Height > h Then h = cC.Top + cC.Height
    cP.Top = t: cC.Top = t: cP.Height = h - t: cC.Height = h - t
    ' titulos: todos DENTRO do cartao, ao meio, a mesma distancia do topo que o "Impressao"
    Set bx = CtlN("bx_impT")
    If bx Is Nothing Then Set bx = CtlN("impT")
    dyT = 8: If Not bx Is Nothing Then dyT = bx.Top - cI.Top
    If dyT < 4 Or dyT > 20 Then dyT = 8
    TituloNoCartao "impT", cI, dyT
    TituloNoCartao "lblT", cB, dyT
    TituloNoCartao "lblPl", cP, dyT
    TituloNoCartao "lblCorte", cC, dyT
    ' a mesma letra nos 4 cartoes
    For Each c In Me.Controls
        Select Case TypeName(c)
        Case "CheckBox", "OptionButton"
            If c.Name <> "chkRot" And c.Name <> "chkRestoQtd" Then
                If DentroDe(c, cI) Or DentroDe(c, cB) Or DentroDe(c, cP) Or DentroDe(c, cC) Then c.Font.Name = "Segoe UI": c.Font.Size = TAM_LETRA + 0.5
            End If
        Case "Label"
            If EtiquetaSimples(c) Then
                If DentroDe(c, cI) Or DentroDe(c, cB) Or DentroDe(c, cP) Or DentroDe(c, cC) Then c.Font.Name = "Segoe UI": c.Font.Size = TAM_LETRA + 0.5
            End If
        End Select
    Next c
    ' PLACAS: 6 linhas (+1 com "igual nos restantes") por baixo do titulo
    y0 = TituloFundo("lblPl", cP) + 12: y1 = cP.Top + cP.Height - 18   ' 05/12 23:55 (Pedro): mais afastado da caixa
    n = 6: If chkRestoPlaca.Visible Then n = 7
    passo = (y1 - y0) / n
    col1 = cP.Left + 26: col2 = cP.Left + 142: xr = cP.Left + 252
    ' 06/12 00:35 (Pedro): as caixas dos mm e o "mm" muito juntos: o "mm" fica 8 depois da caixa (redonda)
    Set bx = CtlN("fx_txtAlvMm"): If bx Is Nothing Then Set bx = CtlN("txtAlvMm")
    Dim xm As Single: xm = xr + 40: If Not bx Is Nothing Then xm = xr + bx.Width + 8
    NaLinha "optPvc3", col1, y0 + passo * 0.5: NaLinha "optAlv", col2, y0 + passo * 0.5
    NaLinha "txtAlvMm", xr, y0 + passo * 0.5: NaLinha "lblAlvMm", xm, y0 + passo * 0.5
    NaLinha "optPvc5", col1, y0 + passo * 1.5: NaLinha "optAcr", col2, y0 + passo * 1.5
    NaLinha "txtAcrMm", xr, y0 + passo * 1.5: NaLinha "lblAcrMm", xm, y0 + passo * 1.5
    NaLinha "optPvc8", col1, y0 + passo * 2.5: NaLinha "optMad", col2, y0 + passo * 2.5
    NaLinha "txtMadMm", xr, y0 + passo * 2.5: NaLinha "lblMadMm", xm, y0 + passo * 2.5
    NaLinha "optDbond", col1, y0 + passo * 3.5: NaLinha "optOutro", col2, y0 + passo * 3.5
    NaLinha "txtOutroMm", xr, y0 + passo * 3.5: NaLinha "lblOutroMm", xm, y0 + passo * 3.5
    NaLinha "lblOutroN", col1, y0 + passo * 4.5: NaLinha "txtOutroNome", col1 + 78, y0 + passo * 4.5
    NaLinha "lblCor", col1, y0 + passo * 5.5
    Set bx = CtlN("bx_lblCor")
    If bx Is Nothing Then Set bx = CtlN("lblCor")
    If Not bx Is Nothing Then NaLinha "cboCor", bx.Left + bx.Width + 12, y0 + passo * 5.5
    AlinharCor
    If n = 7 Then NaLinha "chkRestoPlaca", col1, y0 + passo * 6.5
    ' CORTE: 5 linhas por baixo do titulo; a 2.a coluna alinhada
    y0 = TituloFundo("lblCorte", cC) + 6: y1 = cC.Top + cC.Height - 8
    passo = (y1 - y0) / 5
    col1 = cC.Left + 16: col2 = cC.Left + cC.Width / 2 + 6
    NaLinha "optCRet", col1, y0 + passo * 0.5: NaLinha "optCCont", col2, y0 + passo * 0.5
    For Each v In Array("lblLead", "txtLead", "lblLeadMm", "btnTrace")
        NaLinha CStr(v), -1, y0 + passo * 1.5
    Next v
    NaLinha "lblLead", col1, y0 + passo * 1.5
    TraceRedondo
    NaLinha "optDPlot", col1, y0 + passo * 2.5: NaLinha "optDGraph", col2, y0 + passo * 2.5
    NaLinha "optDCnc", col1, y0 + passo * 3.5: NaLinha "optDLaser", col2, y0 + passo * 3.5
    For Each v In Array("chkContPrint", "lblContD", "txtContD", "lblContMm")
        NaLinha CStr(v), -1, y0 + passo * 4.5
    Next v
    NaLinha "chkContPrint", col1, y0 + passo * 4.5
    ' ROTULOS: caixa preta mais comprida, ao meio do cartao do bleed
    RotulosGrande cB
    PainelRedondo cB      ' 12/12: botao Painelizacao por cima dos Rotulos (objetos > 1,55 m)
    ' QUANTIDADE: o "mesma quantidade nos restantes" por baixo (estava por cima da caixa da quantidade)
    QtdArrumar
End Sub

Private Function DentroDe(ByVal c As Object, ByVal cd As Object) As Boolean
    On Error Resume Next
    DentroDe = (c.Left >= cd.Left - 2 And c.Left < cd.Left + cd.Width And c.Top >= cd.Top - 2 And c.Top < cd.Top + cd.Height)
End Function

' titulo (caixa preta bx_ + palavra) dentro do cartao, ao meio, a dy do topo; letras centradas na caixa
Private Sub TituloNoCartao(ByVal nome As String, ByVal cd As Object, ByVal dy As Single)
    Dim c As Object, bx As Object, cx As Single, w As Single, h As Single, f As String
    On Error Resume Next
    Set c = CtlN(nome): Set bx = CtlN("bx_" & nome)
    If c Is Nothing Then Exit Sub
    cx = cd.Left + cd.Width / 2
    ' 05/12 23:55 (Pedro): a mesma letra em todos os titulos e as caixas pretas maiores, cantos redondos, texto ao meio
    If Right$(Trim$(c.Caption), 1) = ":" Then c.Caption = Left$(Trim$(c.Caption), Len(Trim$(c.Caption)) - 1)
    c.Font.Name = "Segoe UI": c.Font.Bold = True: c.Font.Size = TAM_LETRA + 0.5
    If Not bx Is Nothing Then
        w = Len(c.Caption) * c.Font.Size * 0.62 + 36: h = 28
        f = ImagemRedonda(w, h, 0, 0, 0, 0, 9, &HFBFBFB, &H0&, &H0&)
        If Len(f) > 0 Then bx.Picture = LoadPicture(f): bx.Width = w: bx.Height = h
        bx.Left = cx - bx.Width / 2: bx.Top = cd.Top + dy
        c.Width = bx.Width: c.Left = bx.Left: c.TextAlign = fmTextAlignCenter
        c.Height = c.Font.Size * 1.45
        c.Top = bx.Top + bx.Height / 2 - c.Font.Size * 0.74
        bx.ZOrder 0: c.ZOrder 0
    Else
        c.Left = cx - c.Width / 2: c.Top = cd.Top + dy
    End If
End Sub

' etiqueta de texto normal (nao e titulo, caixa, botao, quadrado...)
Private Function EtiquetaSimples(ByVal c As Object) As Boolean
    Dim n As String
    On Error Resume Next
    n = c.Name
    If Len(c.Caption) = 0 Then Exit Function
    If Left$(n, 2) = "cx" Or Left$(n, 3) = "bx_" Or Left$(n, 3) = "fx_" Or Left$(n, 4) = "pil_" Or Left$(n, 4) = "pit_" Or Left$(n, 5) = "card_" Then Exit Function
    If Left$(n, 4) = "tit_" Or Left$(n, 6) = "painel" Then Exit Function
    If Not CtlN("bx_" & n) Is Nothing Then Exit Function      ' titulos e etiquetas com caixa preta
    If n = "impT" Or n = "lblT" Or n = "lblPl" Or n = "lblCorte" Or n = "lblCor" Then Exit Function
    EtiquetaSimples = True
End Function

' Trace: botao redondo amarelo com letras pretas (a imagem e a etiqueta ficam por cima do botao, que fica escondido)
Private Sub TraceRedondo()
    Dim b As Object, im As Object, l As MSForms.Label, f As String, w As Single, h As Single, L0 As Single, T0 As Single
    On Error Resume Next
    Set b = CtlN("btnTrace")
    If b Is Nothing Then Exit Sub
    w = 86: h = 30
    L0 = b.Left: T0 = b.Top + b.Height / 2 - h / 2
    Set im = CtlN("pil_btnTrace")
    If im Is Nothing Then
        f = ImagemRedonda(w, h, 0, 0, 0, 0, h / 2, &HFBFBFB, &HC7FF&, &HC7FF&)
        If Len(f) = 0 Then Exit Sub
        Set im = NovaImagem("pil_btnTrace", L0, T0, w, h, f)
        If im Is Nothing Then Exit Sub
    End If
    im.Left = L0: im.Top = T0: im.Width = w: im.Height = h
    Set l = CtlN("pit_btnTrace")
    If l Is Nothing Then Set l = Me.Controls.Add("Forms.Label.1", "pit_btnTrace", True)
    l.Caption = "Trace": l.TextAlign = fmTextAlignCenter: l.BackStyle = 0
    l.Font.Name = "Segoe UI": l.Font.Bold = True: l.Font.Size = TAM_LETRA + 0.5
    l.Left = L0: l.Width = w: l.Height = l.Font.Size * 1.45
    l.Top = T0 + h / 2 - l.Font.Size * 0.74
    l.ControlTipText = b.ControlTipText
    If b.Enabled Then l.ForeColor = &H0& Else l.ForeColor = &HA0A0A0
    b.Visible = False
    im.ZOrder 0: l.ZOrder 0
    Set pbTrace = l
End Sub

Private Function TituloFundo(ByVal nome As String, ByVal cd As Object) As Single
    Dim c As Object
    On Error Resume Next
    Set c = CtlN("bx_" & nome)
    If c Is Nothing Then Set c = CtlN(nome)
    If c Is Nothing Then TituloFundo = cd.Top + 30 Else TituloFundo = c.Top + c.Height
End Function

' poe o controlo (e a sua caixa bx_/fx_) com o MEIO na altura yc; x = -1 deixa a esquerda como esta
Private Sub NaLinha(ByVal nome As String, ByVal x As Single, ByVal yc As Single)
    Dim c As Object, ref As Object, nt As Single, nl As Single
    On Error Resume Next
    Set c = CtlN(nome)
    If c Is Nothing Then Exit Sub
    Set ref = CtlN("bx_" & nome)
    If ref Is Nothing Then Set ref = CtlN("fx_" & nome)
    If ref Is Nothing Then Set ref = CtlN("pil_" & nome)
    If ref Is Nothing Then Set ref = c
    If x < 0 Then nl = ref.Left Else nl = x
    If TypeName(c) = "Label" And ref Is c Then
        c.Height = c.Font.Size * 1.45
        nt = yc - c.Font.Size * 0.74
    Else
        nt = yc - ref.Height / 2
    End If
    MoverC nome, nl - ref.Left, nt - ref.Top
    If TypeName(c) = "Label" And Not ref Is c Then
        c.Height = c.Font.Size * 1.45
        c.Top = ref.Top + ref.Height / 2 - c.Font.Size * 0.74
    End If
End Sub

' Rotulos: caixa preta com quase a largura do cartao, ao meio, letra maior
Private Sub RotulosGrande(ByVal cd As Object)
    Dim im As Object, f As String, w As Single, h As Single, yc As Single
    On Error Resume Next
    Set im = CtlN("bx_chkRot")
    If im Is Nothing Then Exit Sub
    yc = im.Top + im.Height / 2
    w = 170: If w > cd.Width - 40 Then w = cd.Width - 40
    h = 30          ' 12/12 (Pedro): Rotulos mais pequeno (era largura do cartao - 80 e altura 50)
    f = ImagemRedonda(w, h, 0, 0, 0, 0, 10, &HFBFBFB, &H0&, &H0&)
    If Len(f) > 0 Then im.Picture = LoadPicture(f)
    im.Width = w: im.Height = h
    im.Left = cd.Left + (cd.Width - w) / 2: im.Top = yc - h / 2
    chkRot.Width = 120: chkRot.Height = 24
    chkRot.Left = im.Left + (w - chkRot.Width) / 2
    chkRot.Top = im.Top + (h - chkRot.Height) / 2
    chkRot.ForeColor = &HC7FF&: chkRot.Font.Bold = True
    im.ZOrder 0: chkRot.ZOrder 0
End Sub

' Quantidade: "Quantidade:" + caixa numa linha; o "mesma quantidade nos restantes" por baixo, ao meio
Private Sub QtdArrumar()
    Dim a As Object, b As Object, L As Single, R As Single, fundo As Single
    On Error Resume Next
    If Not chkRestoQtd.Visible Then Exit Sub
    Set a = CtlN("bx_lblQ"): If a Is Nothing Then Set a = CtlN("lblQ")
    Set b = CtlN("fx_txtQtd"): If b Is Nothing Then Set b = CtlN("txtQtd")
    If a Is Nothing Or b Is Nothing Then Exit Sub
    L = a.Left: R = b.Left + b.Width
    fundo = a.Top + a.Height: If b.Top + b.Height > fundo Then fundo = b.Top + b.Height
    chkRestoQtd.WordWrap = False: chkRestoQtd.Height = 23
    If chkRestoQtd.Width < 200 Then chkRestoQtd.Width = 240
    chkRestoQtd.Left = (L + R) / 2 - chkRestoQtd.Width / 2
    chkRestoQtd.Top = fundo + 6
End Sub

Private Sub LogEsp(ByVal t As String)
    Dim n As Integer
    On Error Resume Next
    n = FreeFile
    Open PB() & "\espaco_log.txt" For Append As #n
    Print #n, Format(Now, "hh:nn:ss") & " " & t
    Close #n
End Sub

' Quantidade: janela amarela com o numero a preto
' A caixa "Quantidade:" fica logo encostada ao quadrado do numero
Private Sub QtdPerto()
    Dim bx As Object, lq As Object, fx As Object, y As Single, yc As Single, wt As Single, cx As Single, il As Object
    On Error Resume Next
    Set bx = Me.Controls("bx_lblQ")
    Set lq = Me.Controls("lblQ")
    Set fx = Me.Controls("fx_txtQtd")
    If lq Is Nothing Then Exit Sub
    txtQtd.Width = 84: txtQtd.Height = 40
    txtQtd.Font.Size = 20: txtQtd.Font.Bold = True: txtQtd.TextAlign = fmTextAlignCenter
    ' por baixo do preview, da frase "Objeto 1 de 1 / Medida real", centrado com ela
    lblInfo.Font.Size = 13: lblInfo.WordWrap = True: lblInfo.Height = 22      ' "Objeto 1 de 1"
    If lblDim Is Nothing Then Set lblDim = Me.Controls.Add("Forms.Label.1", "lblDim", True)
    With lblDim
        .Caption = mDimTxt: .Font.Size = 13: .Font.Bold = True: .TextAlign = fmTextAlignCenter
        .ForeColor = lblInfo.ForeColor: .BackStyle = fmBackStyleTransparent
        .Left = lblInfo.Left: .Width = lblInfo.Width: .Top = lblInfo.Top + 22: .Height = 22
    End With
    lblInfo.Top = imgPrev.Top + imgPrev.Height + 4
    lblDim.Top = lblInfo.Top + 22
    lblInfo.Height = 44
    cx = lblInfo.Left + lblInfo.Width / 2
    y = lblInfo.Top + lblInfo.Height + 20
    yc = y + 26
    If Not bx Is Nothing Then
        wt = bx.Width + 8 + txtQtd.Width
        bx.Left = cx - wt / 2
        bx.Top = yc - bx.Height / 2
        lq.Left = bx.Left + (bx.Width - lq.Width) / 2: lq.Top = bx.Top + (bx.Height - lq.Height) / 2
        txtQtd.Left = bx.Left + bx.Width + 8
        bx.Visible = True
    Else
        wt = lq.Width + 8 + txtQtd.Width
        lq.Left = cx - wt / 2: lq.Top = yc - lq.Height / 2
        txtQtd.Left = lq.Left + lq.Width + 8
    End If
    txtQtd.Top = yc - txtQtd.Height / 2
    If Not fx Is Nothing Then fx.Width = txtQtd.Width + 12: fx.Height = txtQtd.Height + 14: fx.Left = txtQtd.Left - 6: fx.Top = txtQtd.Top - 7
    lq.Visible = True: lq.ZOrder 0
    txtQtd.ZOrder 0
    ' o logotipo Point Pear desce para dar lugar a quantidade
    Set il = Nothing: Set il = Me.Controls("imgLogo")
    If Not il Is Nothing Then il.Top = txtDesc.Top + txtDesc.Height + 23 - il.Height      ' base do logotipo = fim da janela da direita
End Sub

Private Sub pbOk_Click(): btnOk_Click: End Sub
Private Sub pbTrace_Click()
    On Error Resume Next
    If btnTrace.Enabled Then btnTrace_Click
End Sub
Private Sub pbVoltar_Click(): btnVoltar_Click: End Sub
Private Sub pbCancelar_Click(): btnCancelar_Click: End Sub

' Seguinte / Anterior / Cancelar: maiores, em fila e centrados com a janela da descricao
Private Sub PosBotoes()
    Dim bw As Single, n As Variant, c As Object, lista(1 To 3) As Object, k As Long, tot As Single, x As Single, y As Single, cx As Single
    On Error Resume Next
    For Each n In Array("btnVoltar", "btnOk", "btnCancelar")
        Set c = Nothing
        Set c = Me.Controls(CStr(n))
        If Not c Is Nothing Then
            If c.Visible Then k = k + 1: Set lista(k) = c: c.Height = 32
        End If
    Next n
    If k = 0 Then Exit Sub
    bw = 113
    If k = 3 Then bw = (Me.Controls("painelDir").Width - 20) / 3      ' 3 botoes: o da esquerda e o da direita alinham com as margens do painel
    tot = k * bw + (k - 1) * 10
    cx = txtDesc.Left + txtDesc.Width / 2
    y = Me.InsideHeight - 22 - 35.5          ' base dos botoes alinhada com a base do logotipo
    x = Me.Controls("painelDir").Left + Me.Controls("painelDir").Width - tot      ' alinhados a direita com o painel
    Dim i As Long
    For i = 1 To k
        lista(i).Width = bw: lista(i).Left = x: lista(i).Top = y: x = x + bw + 10
    Next i
End Sub

' "Bleed imagem" (caixa preta) e o quadrado do preview descem um bocadinho
Private Sub BaixarTopo()
    Dim c As Object
    On Error Resume Next
    Set c = Nothing: Set c = Me.Controls("lblT")
    If Not c Is Nothing Then c.Top = c.Top + 8
    Set c = Nothing: Set c = Me.Controls("bx_lblT")
    If Not c Is Nothing Then c.Top = c.Top + 8
    Set c = Nothing: Set c = Me.Controls("imgPrev")
    If Not c Is Nothing Then c.Top = c.Top + 8: c.Height = c.Height - 8
End Sub

' base dos botoes (Seguinte / Anterior / Cancelar) alinhada com a base do copyright e do logotipo
Private Sub AlinharBotoes()
    Dim lb As Object, p As Object, n As Variant, dy As Single, c As Variant
    On Error Resume Next
    Set lb = Me.Controls("lblCreditoh")
    If lb Is Nothing Then Exit Sub
    For Each n In Array("btnOk", "btnVoltar", "btnCancelar")
        Set p = Nothing
        Set p = Me.Controls("pit_" & CStr(n))
        If Not p Is Nothing Then
            dy = (lb.Top + lb.Height) - (p.Top + 32.5)
            Exit For
        End If
    Next n
    If Abs(dy) < 0.5 Then Exit Sub
    For Each n In Array("btnOk", "btnVoltar", "btnCancelar")
        For Each c In Array("pil_", "pit_", "")
            Set p = Nothing
            Set p = Me.Controls(CStr(c) & CStr(n))
            If Not p Is Nothing Then p.Top = p.Top + dy
        Next c
    Next n
End Sub

Private Sub BotoesAmarelos()
    On Error Resume Next
    Set pbOk = Pilula("btnOk")
    Set pbVoltar = Pilula("btnVoltar")
    Set pbCancelar = Pilula("btnCancelar")
End Sub
' Botao grande, completamente redondo, amarelo com sombra e letras pretas.
' O botao verdadeiro fica por baixo (Enter/Esc continuam a funcionar); a imagem e a etiqueta por cima recebem o clique.
Private Function Pilula(ByVal nome As String) As MSForms.Label
    Dim b As Object, im As MSForms.Image, l As MSForms.Label, f As String
    Dim w As Single, h As Single, L0 As Single, T0 As Single
    On Error Resume Next
    Set b = Nothing
    Set b = Me.Controls(nome)
    If b Is Nothing Then Exit Function
    b.BackColor = &HC7FF&: b.ForeColor = &H0&
    If Not b.Visible Then Exit Function
    Set l = Nothing
    Set l = Me.Controls("pit_" & nome)
    If Not l Is Nothing Then
        l.Caption = b.Caption
        Set Pilula = l
        Exit Function
    End If
    w = b.Width: h = 43
    L0 = b.Left + b.Width / 2 - w / 2
    T0 = b.Top + b.Height / 2 - h / 2 - 2
    f = ImagemRedonda(w + 4, h + 5, 0, 0, 4, 5, h / 2, Me.BackColor, &HC7FF&, &HC7FF&)
    If Len(f) = 0 Then Exit Function
    Set im = NovaImagem("pil_" & nome, L0, T0, w + 4, h + 5, f)
    If im Is Nothing Then Exit Function
    Set l = Me.Controls.Add("Forms.Label.1", "pit_" & nome, True)
    l.Left = L0: l.Width = w: l.Height = 22: l.Top = T0 + (h - 22) / 2
    l.Caption = b.Caption: l.TextAlign = 2: l.BackStyle = 0
    l.ForeColor = &H0&: l.Font.Name = "Segoe UI": l.Font.Size = 16: l.Font.Bold = True
    l.MousePointer = 0
    Set Pilula = l
End Function

Private Sub QtdAmarela()
    Dim fx As Object, L As Single, T As Single, w As Single, h As Single, f As String, im As MSForms.Image
    On Error Resume Next
    txtQtd.BackColor = &HC7FF&: txtQtd.ForeColor = &H0&
    Set fx = Nothing
    Set fx = Me.Controls("fx_txtQtd")
    If fx Is Nothing Then Exit Sub
    L = fx.Left: T = fx.Top: w = fx.Width: h = fx.Height
    ' so o redondo: a caixa de texto fica transparente, sem moldura, centrada no redondo
    txtQtd.BackStyle = fmBackStyleTransparent: txtQtd.BorderStyle = fmBorderStyleNone: txtQtd.SpecialEffect = fmSpecialEffectFlat
    txtQtd.Width = 64: txtQtd.Height = 32
    txtQtd.Left = L + (w - txtQtd.Width) / 2: txtQtd.Top = T + (h - txtQtd.Height) / 2 + 1
    Me.Controls.Remove "fx_txtQtd"
    f = ImagemRedonda(w, h, 1, 1, 3, 3, h / 2, Me.BackColor, &HC7FF&, &HC7FF&)
    If Len(f) > 0 Then Set im = NovaImagem("fx_txtQtd", L, T, w, h, f)
    If Not im Is Nothing Then im.ZOrder 1
End Sub

' Textos a azul passam a caixa preta com cantos redondos e letras amarelas (feito no fim, com tudo ja no sitio)
Private Sub CaixasAzuis()
    Dim c As Object, p As Object, im As MSForms.Image, f As String, w As Single, h As Single, cx As Single, ta As Long, bg As Long
    Dim lista As New Collection, k As Variant
    Static feito As Boolean
    If feito Then Exit Sub
    feito = True
    On Error Resume Next
    For Each c In Me.Controls
        If TypeName(c) = "Label" Then
            If c.ForeColor = &HB16300 And Len(c.Caption) > 0 And c.Visible And c.Height > 3 And c.Height <= 34 Then
                If Left$(c.Name, 3) <> "rs_" And Left$(c.Name, 4) <> "tit_" And Left$(c.Name, 3) <> "bx_" And c.Name <> "lblResumoImp" And c.Name <> "lblBanda" Then lista.Add c.Name
            End If
        End If
    Next
    For Each k In lista
        Set c = Nothing
        Set c = Me.Controls(CStr(k))
        If Not c Is Nothing Then
            ta = c.TextAlign: cx = c.Left + c.Width / 2
            c.Font.Bold = False
            c.WordWrap = False: c.AutoSize = True
            w = c.Width + 26: h = c.Height + 4
            c.AutoSize = False
            c.Width = w: c.Height = h - 4
            If ta = 2 Then c.Left = cx - w / 2 Else c.Left = c.Left - 13
            c.Top = c.Top
            c.TextAlign = 2: c.ForeColor = &HC7FF&: c.BackStyle = 0
            bg = Me.BackColor
            For Each p In Me.Controls
                If Left$(p.Name, 6) = "painel" Then
                    If c.Left + w / 2 >= p.Left And c.Left + w / 2 <= p.Left + p.Width And c.Top + h / 2 >= p.Top And c.Top + h / 2 <= p.Top + p.Height Then bg = p.BackColor
                End If
            Next
            f = ImagemRedonda(w, h, 0, 0, 0, 0, 8, bg, &H0&, &H0&)
            Set im = Nothing
            If Len(f) > 0 Then Set im = NovaImagem("bx_" & c.Name, c.Left, c.Top - 1, w, h, f)
            If Not im Is Nothing Then c.ZOrder 0
        End If
    Next
End Sub

' Logotipo Easy Print no canto de baixo, a esquerda (alinhado com os botoes), com fade e movimento
Private Sub PorEasyCanto(ByVal frac As Single)
    Dim im As MSForms.Image, w As Single, h As Single, lb As Object
    Static feito As Boolean
    If feito Then Exit Sub
    feito = True
    On Error Resume Next
    w = Me.InsideWidth * frac: h = w * 0.8
    Set im = Me.Controls.Add("Forms.Image.1", "imgEasyCanto", True)
    im.Width = w: im.Height = h
    im.Left = 24 - 0.05 * w                         ' encostado ao canto de baixo, a esquerda
    im.Top = Me.InsideHeight - 22 - 0.9 * h
    im.BorderStyle = 0: im.BackStyle = 0: im.SpecialEffect = 0: im.PictureSizeMode = 1
    Err.Clear
    im.Picture = LoadPicture(PB() & "\logo_easy_canto.jpg")
    If Err.Number <> 0 Then im.Visible = False
    im.ZOrder 0
    ' copyright pequeno, a comecar no canto inferior direito do logotipo
    Err.Clear
    Set lb = Nothing
    Set lb = Me.Controls("lblCreditoh")
    If lb Is Nothing Then Set lb = Me.Controls.Add("Forms.Label.1", "lblCreditoh", True)
    lb.Caption = ChrW(169) & " Copyright, Graphic Producer, & Point Pear"
    lb.Font.Name = "Segoe UI": lb.Font.Size = 10: lb.Font.Bold = False
    lb.BackStyle = 0: lb.ForeColor = &H606060: lb.TextAlign = 1: lb.WordWrap = False
    lb.Width = 300: lb.Height = 17
    lb.Left = im.Left + 0.95 * w + 3
    lb.Top = im.Top + 0.9 * h - lb.Height
    lb.ZOrder 0
End Sub

' O numero da quantidade fica ao meio do quadrado (na vertical o texto do MSForms cola ao topo)
Private Sub CentrarQtd()
    Static feito As Boolean
    On Error Resume Next
    If feito Then Exit Sub
    feito = True
    With txtQtd
        .Top = .Top + 3
        .Height = .Height - 5
    End With
End Sub

' ---------- "Sem miras" e afastamento X / Y entre pecas (por baixo do bleed) ----------
Public Sub Extras(ByVal semMiras As Boolean, ByVal ax As Double, ByVal ay As Double)
    mPreSem = semMiras: mPreAx = ax: mPreAy = ay: mPreOk = True
End Sub

' contorno do PRINT: valores com que a janela abre (ao voltar atras)
Public Sub ExtrasContorno(ByVal ligado As Boolean, ByVal dist As Double)
    mPreContOn = ligado: mPreContD = dist: mPreContOk = True
End Sub

' Trace: tolerancia com que a janela abre (ao voltar atras)
Public Sub ExtrasTrace(ByVal tol As Double)
    TraceTol = tol
End Sub

' Botao Trace (ao lado do Bleed de corte): so fica ativo quando o objeto e so imagem (sem vetores) e o corte e "Contorno"
Private Sub CriarBotaoTrace()
    On Error Resume Next
    Set btnTrace = Me.Controls.Add("Forms.CommandButton.1", "btnTrace", True)
    With btnTrace
        .Caption = "Trace": .Font.Name = "Segoe UI": .Font.Size = TAM_LETRA + 1.5: .Font.Bold = True
        .Left = lblLeadMm.Left + lblLeadMm.Width + 6: .Top = txtLead.Top - 6: .Width = 84: .Height = 33
        .BackColor = &H33D6FF: .ForeColor = &H0&   ' amarelo com letra preta
        .ControlTipText = "Imagem sem vetores: contorno autom" & Chr(225) & "tico com preview no Corel (mais ou menos n" & Chr(243) & "s). S" & Chr(243) & " fica ativo com Corte = Contorno."
    End With
    mSoImg = SangriaMiras.ObjetoSoImagem()
    AtualizarCorte
End Sub

Private Sub btnTrace_Click()
    Recolher
    ' esconde esta janela: o Trace corre depois (SangriaMiras), com o Corel livre para zoom e pan, e esta janela volta a abrir
    TraceLead = Val(Replace(Trim(txtLead.Text), ",", "."))
    PedirTrace = True
    Cancelado = False
    Me.Hide
End Sub

Private Function CaixaTxt(ByVal nome As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal txt As String) As MSForms.TextBox
    Dim tb As MSForms.TextBox
    Set tb = Me.Controls.Add("Forms.TextBox.1", nome, True)
    tb.Left = L: tb.Top = T: tb.Width = w: tb.Height = 26
    tb.Text = txt: tb.TextAlign = fmTextAlignCenter
    tb.Font.Name = "Segoe UI": tb.Font.Size = TAM_LETRA + 0.5
    tb.BackColor = &HFFFFFF: tb.ForeColor = &H1A1A1A: tb.BorderStyle = 1: tb.BorderColor = &HA0A0A0
    Set CaixaTxt = tb
End Function

Private Function EtiqExtra(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal neg As Boolean) As MSForms.Label
    Dim lb As MSForms.Label
    Set lb = Me.Controls.Add("Forms.Label.1", nome, True)
    lb.Left = L: lb.Top = T: lb.Width = w: lb.Height = 22: lb.Caption = cap
    lb.BackStyle = 0: lb.Font.Name = "Segoe UI": lb.Font.Size = TAM_LETRA + 0.5: lb.Font.Bold = neg
    lb.ForeColor = &H1A1A1A
    Set EtiqExtra = lb
End Function

' Desce tudo o que esta por baixo do bleed e abre espaco para as 2 linhas novas (so uma vez)
Private Sub CriarExtras()
    Const D As Single = 78
    Dim c As Object, lim As Single, x0 As Single, y1 As Single, y2 As Single, ln As MSForms.Label
    On Error Resume Next
    If mExtraFeito Then Exit Sub
    mExtraFeito = True
    lim = optPers.Top + optPers.Height + 4
    x0 = optNormal.Left
    For Each c In Me.Controls
        If c.Left >= x0 - 8 And c.Top > lim And Left$(c.Name, 4) <> "tit_" And c.Name <> "lblBanda" Then c.Top = c.Top + D
        If c.Name = "painelDir" Then c.Height = c.Height + D
    Next
    Me.Height = Me.Height + D * Me.Zoom / 100
    y1 = lim + 8: y2 = y1 + 38
    Set chkSemMiras = Me.Controls.Add("Forms.CheckBox.1", "chkSemMiras", True)
    chkSemMiras.Caption = "Sem miras": chkSemMiras.Left = x0: chkSemMiras.Top = y1: chkSemMiras.Width = 200: chkSemMiras.Height = 23
    chkSemMiras.WordWrap = False: chkSemMiras.BackStyle = 0: chkSemMiras.Font.Name = "Segoe UI": chkSemMiras.Font.Size = TAM_LETRA + 0.5
    chkSemMiras.ForeColor = &H1A1A1A
    chkSemMiras.ControlTipText = "Marcar = esta peca fica sem miras (cantos de corte)"
    EtiqExtra "lblAfast", "Afast. X", x0, y2 + 3, 82, True
    Set txtAfX = CaixaTxt("txtAfX", x0 + 84, y2, 56, "5")
    EtiqExtra "lblAfY", "Y", x0 + 150, y2 + 3, 22, True
    Set txtAfY = CaixaTxt("txtAfY", x0 + 172, y2, 56, "5")
    EtiqExtra "lblAfMm", "mm", x0 + 236, y2 + 3, 36, False
    txtAfX.ControlTipText = "Afastamento horizontal entre pecas no rolo (mm)"
    txtAfY.ControlTipText = "Afastamento vertical entre pecas no rolo (mm)"
    If mPreOk Then
        chkSemMiras.Value = mPreSem
        txtAfX.Text = Replace(CStr(mPreAx), ",", ".")
        txtAfY.Text = Replace(CStr(mPreAy), ",", ".")
        txtAfX.Text = CStr(mPreAx): txtAfY.Text = CStr(mPreAy)
    End If
    ArrumarCorte
    CriarBotaoTrace
    CriarContornoPrint
End Sub

' Corte: primeiro "Retangulo" e "Contorno"; por baixo vem o "Bleed de corte" (mm). Desce o que esta por baixo (so uma vez).
Private Sub ArrumarCorte()
    Dim c As Object, x0 As Single, lim As Single, dR As Single, xa As Single, dx As Single
    On Error Resume Next
    x0 = optNormal.Left
    dR = optDCnc.Top - optCRet.Top
    If dR < 20 Or dR > 45 Then dR = 29
    xa = lblLead.Left
    dx = optCCont.Left - optCRet.Left
    lim = optDCnc.Top - 4
    For Each c In Me.Controls
        If c.Left >= x0 - 8 And c.Top >= lim And Left$(c.Name, 4) <> "tit_" And c.Name <> "lblBanda" Then c.Top = c.Top + dR
        If c.Name = "painelDir" Then c.Height = c.Height + dR
    Next
    Me.Height = Me.Height + dR * Me.Zoom / 100
    optCRet.Left = xa: optCCont.Left = xa + dx
    lblLead.Caption = "Bleed de corte": lblLead.WordWrap = False: lblLead.Width = 104
    lblLead.Top = lblLead.Top + dR: txtLead.Top = txtLead.Top + dR: lblLeadMm.Top = lblLeadMm.Top + dR
    txtLead.Left = xa + 108: lblLeadMm.Left = txtLead.Left + txtLead.Width + 4
    ' as imagens de fundo e os quadrados grandes acompanham os controlos que mudaram de sitio
    Dim fx As Object, i As Long
    Set fx = Nothing: Set fx = Me.Controls("fx_txtLead")
    If Not fx Is Nothing Then fx.Left = txtLead.Left - 4: fx.Top = txtLead.Top - 3
    Set fx = Nothing: Set fx = Me.Controls("fx_painelDir")
    If Not fx Is Nothing Then fx.Height = fx.Height + dR
    For i = 1 To mNCx
        If mAlvo(i) Is optCRet Then mBox(i).Left = optCRet.Left: mCat(i).Left = optCRet.Left
        If mAlvo(i) Is optCCont Then mBox(i).Left = optCCont.Left: mCat(i).Left = optCCont.Left
    Next i
End Sub

' Linha "Contorno plano" + distancia (mm) logo por baixo do Corte (CNC / Cut / Laser). Desce o que esta por baixo (so uma vez).
Private Sub CriarContornoPrint()
    Const D2 As Single = 30
    Dim c As Object, lim As Single, x0 As Single, xl As Single, y As Single
    On Error Resume Next
    x0 = optNormal.Left
    xl = optDCnc.Left
    lim = optDCnc.Top + optDCnc.Height + 2
    For Each c In Me.Controls
        If c.Left >= x0 - 8 And c.Top >= lim And Left$(c.Name, 4) <> "tit_" And c.Name <> "lblBanda" Then c.Top = c.Top + D2
        If c.Name = "painelDir" Then c.Height = c.Height + D2
    Next
    Me.Height = Me.Height + D2 * Me.Zoom / 100
    y = lim + 2
    Set chkContPrint = Me.Controls.Add("Forms.CheckBox.1", "chkContPrint", True)
    chkContPrint.Caption = "Contorno plano": chkContPrint.Left = xl: chkContPrint.Top = y + 1: chkContPrint.Width = 126: chkContPrint.Height = 23
    chkContPrint.WordWrap = False: chkContPrint.BackStyle = 0: chkContPrint.Font.Name = "Segoe UI": chkContPrint.Font.Size = TAM_LETRA + 0.5
    chkContPrint.ForeColor = &H1A1A1A
    chkContPrint.ControlTipText = "PRINT: desenha um contorno a volta do objeto (ou de todas as copias, se a quantidade for maior que 1) " & "a distancia indicada"
    EtiqExtra "lblContD", "Dist.", xl + 132, y + 3, 42, False
    Set txtContD = CaixaTxt("txtContD", xl + 176, y, 52, "10")   ' sugestao: 10 mm (pedido do Pedro, 29/11)
    EtiqExtra "lblContMm", "mm", xl + 234, y + 3, 36, False
    txtContD.ControlTipText = "Distancia (mm) do contorno ao limite do objeto ou do conjunto das copias"
    If mPreContOk Then
        chkContPrint.Value = mPreContOn
        If mPreContD > 0 Then txtContD.Text = CStr(mPreContD)
    End If
    txtContD.Enabled = chkContPrint.Value
End Sub

Private Sub chkContPrint_Click()
    On Error Resume Next
    txtContD.Enabled = chkContPrint.Value
End Sub

' le "Sem miras" e os afastamentos (mm); valor vazio ou invalido = 5
Private Sub LerExtras()
    Dim v As String
    On Error Resume Next
    SemMiras = chkSemMiras.Value
    ContPrint = False: ContDist = 0
    ContPrint = chkContPrint.Value
    v = Replace(Trim$(txtContD.Text), ",", ".")
    ContDist = Val(v): If ContDist < 0 Then ContDist = 0
    If Not ContPrint Then ContDist = 0
    v = Replace(Trim$(txtAfX.Text), ",", ".")
    If Len(v) > 0 And Val(v) >= 0 Then AfastX = Val(v) Else AfastX = 5
    v = Replace(Trim$(txtAfY.Text), ",", ".")
    If Len(v) > 0 And Val(v) >= 0 Then AfastY = Val(v) Else AfastY = 5
End Sub

Private Sub chkPlaca_Click()
End Sub

Private Sub txtMm_Change()
    If mFixo = 0 And Len(txtMm.Text) > 0 Then optPers.Value = True
    PreverAgora
End Sub

Private Sub optPers_Click()
    If mFixo = 0 Then txtMm.SetFocus
End Sub

Private Sub txtCanto_Change()
    If mCantoProg Then Exit Sub
    If mFixo = 0 And Len(txtCanto.Text) > 0 Then optCanto.Value = True
    PreverAgora
End Sub

Private Sub optCanto_Click()
    If mFixo = 0 Then
        If Len(Trim$(txtCanto.Text)) = 0 Then mCantoProg = True: txtCanto.Text = "10": mCantoProg = False
        txtCanto.SetFocus
    End If
    PreverAgora
End Sub

' "Bleed igual nos restantes" com o bleed "so esquerda e baixo": fica escolhido e cinzento
Public Sub FixoCanto()
    On Error Resume Next
    mFixoCanto = True
    optPers.Value = False: optCanto.Value = True
    txtCanto.Text = txtMm.Text
    optCanto.Enabled = False: txtCanto.Enabled = False
End Sub

' Recolhe o que esta escrito sem validar nada (usado no Anterior, para nao perder dados)
Public Sub Recolher()
    Dim v As String
    On Error Resume Next
    LerExtras
    LerImpressao
    BleedCanto = False: SangriaMiras.PrevCanto = mFixoCanto
    If mFixo <> 0 Then
        If Abs(mFixo) < 0.0001 Then Sangria = 0 Else Sangria = mFixo   ' ~0 = bleed 0 fixo
        BleedCanto = mFixoCanto
    ElseIf optCanto.Value Then
        v = Replace(Trim(txtCanto.Text), ",", ".")
        If Len(v) > 0 Then Sangria = Val(v) Else Sangria = mNormal
        If Sangria = 0 Then Sangria = 0.000001
        BleedCanto = True
        SangriaMiras.PrevCanto = True
    ElseIf optNormal.Value Then
        Sangria = mNormal
    ElseIf optDobrar.Value Then
        Sangria = mDobrar
    ElseIf ZeroOn() Then
        Sangria = 0.000001
    Else
        v = Replace(Trim(txtMm.Text), ",", ".")
        If Len(v) > 0 Then Sangria = Val(v) Else Sangria = mNormal
    End If
    placa = ""
    If chkPlaca.Value Then
        If optPvc3.Value Then
            placa = "PVC 3 mm"
        ElseIf optPvc5.Value Then
            placa = "PVC 5 mm"
        ElseIf optPvc8.Value Then
            placa = "PVC 8 mm"
        ElseIf optDbond.Value Then
            placa = "DBOND"
        ElseIf optAlv.Value Then
            placa = "Alveolar" & ComMm(txtAlvMm.Text)
        ElseIf optAcr.Value Then
            placa = "ACR" & ChrW(205) & "LICO" & ComMm(txtAcrMm.Text)
        ElseIf optMad.Value Then
            placa = "MADEIRA" & ComMm(txtMadMm.Text)
        ElseIf optOutro.Value Then
            placa = PlacaOutra()
        End If
    End If
    Rotulos = False
    Rotulos = chkRot.Value
    If Rotulos Then SemMiras = True          ' rotulos: o plano vai sempre sem miras
    Descricao = Trim(Replace(Replace(txtDesc.Text, vbCr, " "), vbLf, " "))
    If optCCont.Value Then
        Corte = "C"
        Lead = Val(Replace(Trim(txtLead.Text), ",", "."))
        Destino = DestJunto()
        If Len(Destino) = 0 Then Destino = "CNC"
    Else
        ' sem destino escolhido e sem placa = este objeto nao tem corte
        Corte = "R": Lead = 0: Destino = ""
        Destino = DestJunto()
        If chkPlaca.Value And Len(Destino) = 0 Then Destino = "CNC"
    End If
    Quantidade = Val(Trim(txtQtd.Text))
    If Quantidade < 1 Then Quantidade = 1
    Cor = Trim$(cboCor.Text)
End Sub

Private Sub btnVoltar_Click()
    If ZoomAberto() Then FecharZoom: Exit Sub
    Recolher
    Voltar = True
    Cancelado = False
    Me.Hide
End Sub

Private Sub btnCancelar_Click()
    If ZoomAberto() Then FecharZoom: Exit Sub   ' Esc na vista grande so a fecha
    Cancelado = True
    Me.Hide
End Sub

Private Sub btnOk_Click()
    Dim v As String
    LerExtras
    LerImpressao
    If ZoomAberto() Then FecharZoom: Exit Sub   ' Enter na vista grande so a fecha
    BleedCanto = False: SangriaMiras.PrevCanto = mFixoCanto
    If mFixo <> 0 Then
        If Abs(mFixo) < 0.0001 Then Sangria = 0 Else Sangria = mFixo   ' ~0 = bleed 0 fixo
        BleedCanto = mFixoCanto
    ElseIf optCanto.Value Then
        v = Replace(Trim(txtCanto.Text), ",", ".")
        If Len(v) = 0 Or Val(v) <= 0 Then
            EditorLayout.EasyMsg "Escreva os mm do bleed para a esquerda e para baixo (ex.: 5).", vbExclamation, "Bleed e miras"
            txtCanto.SetFocus
            Exit Sub
        End If
        Sangria = Val(v)
        BleedCanto = True
        SangriaMiras.PrevCanto = True
    ElseIf optNormal.Value Then
        Sangria = mNormal
    ElseIf optDobrar.Value Then
        Sangria = mDobrar
    ElseIf ZeroOn() Then
        Sangria = 0.000001                ' "Sem bleed" (~0: guardado como escolha, igual ao bleed 0 fixo)
    Else
        v = Replace(Trim(txtMm.Text), ",", ".")
        If Len(v) = 0 Or (Val(v) = 0 And InStr("0.-", Left$(v, 1)) = 0) Then
            EditorLayout.EasyMsg "Escreva o bleed em mm (ex.: 0, 5, 12,5 ou -2).", vbExclamation, "Bleed e miras"
            txtMm.SetFocus
            Exit Sub
        End If
        Sangria = Val(v)
    End If
    placa = ""
    If chkPlaca.Value Then
        If optPvc3.Value Then
            placa = "PVC 3 mm"
        ElseIf optPvc5.Value Then
            placa = "PVC 5 mm"
        ElseIf optPvc8.Value Then
            placa = "PVC 8 mm"
        ElseIf optDbond.Value Then
            placa = "DBOND"
        ElseIf optAlv.Value Then
            placa = "Alveolar" & ComMm(txtAlvMm.Text)
        ElseIf optAcr.Value Then
            placa = "ACR" & ChrW(205) & "LICO" & ComMm(txtAcrMm.Text)
        ElseIf optMad.Value Then
            placa = "MADEIRA" & ComMm(txtMadMm.Text)
        ElseIf optOutro.Value Then
            If Len(Trim$(txtOutroNome.Text)) = 0 Then
                EditorLayout.EasyMsg "Escreva o nome do material da placa (Outro).", vbExclamation, "Bleed e miras"
                txtOutroNome.SetFocus
                Exit Sub
            End If
            placa = PlacaOutra()
        Else
            EditorLayout.EasyMsg "Escolha o tipo de placa (PVC 3, 5, 8 mm, DBOND, ALVEOLAR, ACR" & ChrW(205) & "LICO, MADEIRA ou OUTRO).", vbExclamation, "Bleed e miras"
            Exit Sub
        End If
    End If
    Rotulos = False
    Rotulos = chkRot.Value
    If Rotulos Then SemMiras = True          ' rotulos: o plano vai sempre sem miras
    Descricao = Trim(Replace(Replace(txtDesc.Text, vbCr, " "), vbLf, " "))
    If optCCont.Value Then
        Corte = "C"
        Lead = Val(Replace(Trim(txtLead.Text), ",", "."))
        If Not (optDCnc.Value Or optDPlot.Value Or optDLaser.Value Or optDGraph.Value) Then
            EditorLayout.EasyMsg "Escolha para onde vai o contorno: CNC, Roland, Laser ou GraphTech.", vbExclamation, "Bleed e miras"
            Exit Sub
        End If
        Destino = DestJunto()
        If Len(Destino) = 0 Then Destino = "CNC"
    Else
        Corte = "R": Lead = 0: Destino = ""
        Destino = DestJunto()
        If chkPlaca.Value And Len(Destino) = 0 Then Destino = "CNC"
    End If
    ' o material e obrigatorio: e por ele que se juntam os planos e se faz um PDF para cada material
    If Len(Vinil) = 0 And Len(placa) = 0 Then
        EditorLayout.EasyMsg "Escolha o material deste objeto (vinil, lona, tecido ou roll-up).", vbExclamation, "Bleed e miras"
        Exit Sub
    End If
    Cor = Trim$(cboCor.Text)
    Quantidade = Val(Trim(txtQtd.Text))
    If Quantidade < 1 Then
        EditorLayout.EasyMsg "A quantidade tem de ser 1 ou mais.", vbExclamation, "Bleed e miras"
        txtQtd.SetFocus
        Exit Sub
    End If
    RestoBleed = chkRestoBleed.Visible And chkRestoBleed.Value
    RestoPlaca = chkRestoPlaca.Visible And chkRestoPlaca.Value
    RestoQtd = chkRestoQtd.Visible And chkRestoQtd.Value
    RestoVinil = False
    If Not impResto Is Nothing Then RestoVinil = impResto.Visible And impResto.Value
    Cancelado = False
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    EditorLayout.GuardarSeLigado Me   ' editor de janelas ligado: guarda antes de fechar
    mZAberta = False
    ' com a vista grande aberta, o X so fecha a vista grande (nao cancela o trabalho)
    If CloseMode = vbFormControlMenu And ZoomAberto() Then
        Cancel = True
        FecharZoom
        Exit Sub
    End If
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Cancelado = True
        Me.Hide
    End If
End Sub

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

' ======================================================================================
' JANELA "OBJETO" (nova disposicao)
'   esquerda: preview ao alto, objeto/medida, quantidade, logotipos
'   direita, em cartoes separados (cantos redondos e sombra):
'     [ Descricao (pequena, a toda a largura)            ]
'     [ Impressao (vinil + laminacao) ] [ Bleed imagem   ]
'     [ Placas                        ] [ Corte          ]
' Os controlos antigos nao mudam: os blocos (bleed, placas, corte) sao deslocados inteiros.
' ======================================================================================
Public Sub ExtrasImpressao(ByVal vin As String, ByVal lam As String)
    mPreVin = vin: mPreLam = lam
    If mImpFeito Then AplicarImpressao
End Sub

Private Function ZeroOn() As Boolean
    On Error Resume Next
    ZeroOn = optZero.Value
End Function

Private Function CtlN(ByVal nome As String) As Object
    On Error Resume Next
    Set CtlN = Me.Controls(nome)
End Function

Private Function ChkImp(ByVal nome As String, ByVal cap As String) As MSForms.CheckBox
    Dim c As MSForms.CheckBox
    Set c = Me.Controls.Add("Forms.CheckBox.1", nome, True)
    c.Caption = cap: c.Left = optNormal.Left: c.Top = optNormal.Top: c.Width = 150: c.Height = 23
    c.WordWrap = False: c.BackStyle = 0: c.Font.Name = "Segoe UI": c.Font.Size = TAM_LETRA + 0.5
    c.ForeColor = &H1A1A1A
    Set ChkImp = c
End Function

Private Function EtqImp(ByVal nome As String, ByVal cap As String, ByVal pilula As Boolean) As MSForms.Label
    Dim lb As MSForms.Label
    Set lb = Me.Controls.Add("Forms.Label.1", nome, True)
    lb.Caption = cap: lb.Left = optNormal.Left: lb.Top = optNormal.Top: lb.Width = 150: lb.Height = 20
    lb.BackStyle = 0: lb.Font.Name = "Segoe UI": lb.Font.Size = TAM_LETRA: lb.Font.Bold = True
    lb.WordWrap = False
    If pilula Then lb.ForeColor = &HB16300: lb.TextAlign = 2 Else lb.ForeColor = &H1A1A1A
    Set EtqImp = lb
End Function

' cria os controlos da Impressao e o "Sem bleed" (antes dos quadrados grandes e das caixas pretas)
Private Sub CriarImpressao()
    On Error Resume Next
    If mImpFeito Then Exit Sub
    mImpFeito = True
    EtqImp "impT", "Impress" & ChrW(227) & "o", True          ' caixa preta, como "Placas" e "Corte"
    EtqImp "impVin", "Vinil", False
    EtqImp "impLam", "Lamina" & ChrW(231) & ChrW(227) & "o", False
    Set impMono = ChkImp("impMono", "Monom" & ChrW(233) & "rico")
    Set impPoli = ChkImp("impPoli", "Polim" & ChrW(233) & "rico")
    Set impCast = ChkImp("impCast", "Cast")
    Set impFosco = ChkImp("impFosco", "Fosco")
    Set impTransp = ChkImp("impTransp", "Transparente")
    Set impEsp = ChkImp("impEsp", "Espelhado")
    Set impBri = ChkImp("impBri", "Brilho")
    Set impMat = ChkImp("impMat", "Mate")
    Set impMicro = ChkImp("impMicro", "Microperfurado")
    EtqImp "impOut", "Lonas e outros", False
    Set impLona = ChkImp("impLona", "Lona")
    Set impRoll = ChkImp("impRoll", "Roll-up")
    Set impTec = ChkImp("impTec", "Tecido")
    Set impVulc = ChkImp("impVulc", "Vulcanizada")
    Set impIlhos = ChkImp("impIlhos", "Com ilh" & ChrW(243) & "s")
    Set impResto = ChkImp("impResto", "Igual para todos")
    impResto.ControlTipText = "Usar este vinil e esta lamina" & ChrW(231) & ChrW(227) & "o em todos os objetos que faltam"
    impResto.Visible = (mRestantes > 0 And Not mVinFixo)
    Set optZero = Me.Controls.Add("Forms.OptionButton.1", "optZero", True)
    With optZero
        .Caption = "Sem bleed": .Left = optNormal.Left: .Top = optDobrar.Top: .Width = 150: .Height = optNormal.Height
        .BackStyle = 0: .Font.Name = optNormal.Font.Name: .Font.Size = optNormal.Font.Size: .ForeColor = optNormal.ForeColor
        .WordWrap = False
        .ControlTipText = "Sem bleed (0 mm)"
        If mFixo <> 0 Then .Enabled = False
    End With
    If mPreZero And mFixo = 0 Then optZero.Value = True
    ' titulos dos cartoes todos do mesmo tamanho (antes de as caixas pretas serem desenhadas a medida deles)
    Dim tn As Variant, tc As Object
    For Each tn In Array("impT", "lblT", "lblPl", "lblCorte")
        Set tc = CtlN(CStr(tn))
        If Not tc Is Nothing Then tc.Font.Name = "Segoe UI": tc.Font.Size = TAM_LETRA + 1.5: tc.Font.Bold = True: tc.AutoSize = False: tc.Height = 22
    Next tn
    AplicarImpressao
End Sub

Private Sub AplicarImpressao()
    Dim v As String
    On Error Resume Next
    mExclImp = True
    v = LCase$(mPreVin)
    impMono.Value = (v Like "monom*")
    impPoli.Value = (v Like "polim*")
    impCast.Value = (v = "cast")
    impFosco.Value = (v = "fosco")
    impTransp.Value = (v Like "transp*")
    impEsp.Value = (InStr(v, "espelhado") > 0)
    impMicro.Value = (v Like "microperf*")
    impLona.Value = (v Like "lona*")
    impRoll.Value = (v Like "roll*")
    impTec.Value = (v = "tecido")
    impVulc.Value = (v Like "lona*" And InStr(v, "vulcanizada") > 0)
    impIlhos.Value = (v Like "lona*" And InStr(v, "ilh") > 0)
    impVulc.Enabled = impLona.Value: impIlhos.Enabled = impLona.Value
    impBri.Value = (LCase$(mPreLam) = "brilho")
    impMat.Value = (LCase$(mPreLam) = "mate")
    impEsp.Enabled = True
    If mVinFixo Then BloquearImp
    mExclImp = False
    If mCxFeito Then AtualizarCaixas
End Sub

' "Igual nos restantes" ligado num objeto anterior: o vinil e a laminacao ficam como estao (cinzentos)
Public Sub FixarVinil()
    mVinFixo = True
    On Error Resume Next
    If Not impResto Is Nothing Then impResto.Visible = False
    If mImpFeito Then BloquearImp
End Sub

Private Sub BloquearImp()
    Dim n As Variant
    On Error Resume Next
    For Each n In Array("impMono", "impPoli", "impCast", "impFosco", "impTransp", "impEsp", "impMicro", "impLona", "impRoll", "impVulc", "impIlhos", "impTec", "impBri", "impMat")
        Me.Controls(CStr(n)).Enabled = False
    Next n
End Sub

Private Sub LerImpressao()
    On Error Resume Next
    Vinil = "": Laminacao = ""
    If Not mImpFeito Then Vinil = mPreVin: Laminacao = mPreLam: Exit Sub
    If impMono.Value Then Vinil = "monom" & ChrW(233) & "rico"
    If impPoli.Value Then Vinil = "polim" & ChrW(233) & "rico"
    If impCast.Value Then Vinil = "cast"
    If impFosco.Value Then Vinil = "fosco"
    If impTransp.Value Then Vinil = "transparente" & IIf(impEsp.Value, " (espelhado)", "")
    If impMicro.Value Then Vinil = "microperfurado"
    If impRoll.Value Then Vinil = "roll-up"
    If impTec.Value Then Vinil = "tecido"
    If impLona.Value Then
        Vinil = "lona"
        If impVulc.Value And impIlhos.Value Then
            Vinil = "lona (vulcanizada, com ilh" & ChrW(243) & "s)"
        ElseIf impVulc.Value Then
            Vinil = "lona (vulcanizada)"
        ElseIf impIlhos.Value Then
            Vinil = "lona (com ilh" & ChrW(243) & "s)"
        End If
    End If
    If impBri.Value Then Laminacao = "brilho"
    If impMat.Value Then Laminacao = "mate"
End Sub

' vinil: um tipo de cada vez (clicar outra vez tira-o); "Espelhado" so com Transparente
Private Sub ExclVin(ByVal quem As String)
    Dim n As Variant
    If mExclImp Then Exit Sub
    mExclImp = True
    On Error Resume Next
    If Len(quem) > 0 Then
        For Each n In Array("impMono", "impPoli", "impCast", "impFosco", "impTransp", "impMicro", "impLona", "impRoll", "impTec")
            If n <> quem Then Me.Controls(CStr(n)).Value = False
        Next n
    End If
    impEsp.Enabled = True                          ' Espelhado e um tipo de Transparente
    If Not impTransp.Value Then impEsp.Value = False
    impVulc.Enabled = impLona.Value: impIlhos.Enabled = impLona.Value
    If Not impLona.Value Then impVulc.Value = False: impIlhos.Value = False
    mExclImp = False
    AtualizarCaixas
End Sub
Private Sub impMono_Click(): If impMono.Value Then ExclVin "impMono" Else ExclVin ""
End Sub
Private Sub impPoli_Click(): If impPoli.Value Then ExclVin "impPoli" Else ExclVin ""
End Sub
Private Sub impCast_Click(): If impCast.Value Then ExclVin "impCast" Else ExclVin ""
End Sub
Private Sub impFosco_Click(): If impFosco.Value Then ExclVin "impFosco" Else ExclVin ""
End Sub
Private Sub impTransp_Click(): If impTransp.Value Then ExclVin "impTransp" Else ExclVin ""
End Sub
' Espelhado faz parte do Transparente: marcar Espelhado marca tambem o Transparente
Private Sub impEsp_Click()
    If mExclImp Then Exit Sub
    If impEsp.Value And Not impTransp.Value Then
        impTransp.Value = True              ' dispara o impTransp_Click (tira os outros vinis)
        If Not impEsp.Value Then mExclImp = True: impEsp.Value = True: mExclImp = False
        AtualizarCaixas
    End If
End Sub
Private Sub impMicro_Click(): If impMicro.Value Then ExclVin "impMicro" Else ExclVin ""
End Sub
Private Sub impLona_Click(): If impLona.Value Then ExclVin "impLona" Else ExclVin ""
End Sub
Private Sub impRoll_Click(): If impRoll.Value Then ExclVin "impRoll" Else ExclVin ""
End Sub
Private Sub impTec_Click(): If impTec.Value Then ExclVin "impTec" Else ExclVin ""
End Sub
' laminacao: brilho ou mate (um so)
Private Sub ExclLam(ByVal quem As String)
    If mExclImp Then Exit Sub
    mExclImp = True
    On Error Resume Next
    If quem = "impBri" Then impMat.Value = False
    If quem = "impMat" Then impBri.Value = False
    mExclImp = False
    AtualizarCaixas
End Sub
Private Sub impBri_Click(): If impBri.Value Then ExclLam "impBri"
End Sub
Private Sub impMat_Click(): If impMat.Value Then ExclLam "impMat"
End Sub
Private Sub optZero_Click()
    AtualizarCaixas
    PreverAgora
End Sub

' topo de uma etiqueta com caixa preta (a caixa "bx_" pode estar um pouco acima)
Private Function TopoEtq(ByVal nome As String) As Single
    Dim a As Object, b As Object
    Set a = CtlN(nome): Set b = CtlN("bx_" & nome)
    If a Is Nothing Then Exit Function
    TopoEtq = a.Top
    If Not b Is Nothing Then If b.Top < TopoEtq Then TopoEtq = b.Top
End Function

' move um controlo e as suas imagens de fundo (bx_ caixa preta, fx_ campo redondo, pil_/pit_ botoes)
' 01/12 (Pedro): Anterior, Seguinte e Cancelar ficavam uns em cima dos outros (o editor tinha posto o Seguinte
' e o Cancelar num sitio e o Anterior ficava noutro). Agora: o Seguinte fica onde esta; o Anterior encosta a
' esquerda dele e o Cancelar a direita, todos a mesma altura, 10 de intervalo. A descricao encolhe se for preciso.
Private Function RefBotao(ByVal nome As String) As Object
    Dim c As Object
    Set c = CtlN("pil_" & nome)
    If Not c Is Nothing Then If Not c.Visible Then Set c = Nothing
    If c Is Nothing Then Set c = CtlN(nome)
    Set RefBotao = c
End Function

Private Sub FilaBotoes()
    ' 01/12 (Pedro): mais curtos, dentro da largura do cartao de cima (Corte); Anterior | Seguinte | Cancelar
    Dim cd As Object, lst(1 To 3) As String, k As Long, i As Long, ok As Object, T0 As Single
    Dim bw As Single, x As Single, b As Object, pl As Object, pt As Object, f As String, im As Object, xMin As Single
    On Error Resume Next
    Set cd = CtlN("card_corte")
    Set ok = RefBotao("btnOk")
    If cd Is Nothing Or ok Is Nothing Then Exit Sub
    If Not btnVoltar Is Nothing Then If btnVoltar.Visible Then k = k + 1: lst(k) = "btnVoltar"
    k = k + 1: lst(k) = "btnOk"
    If Not btnCancelar Is Nothing Then k = k + 1: lst(k) = "btnCancelar"
    bw = (cd.Width - (k - 1) * 10) / k
    T0 = ok.Top
    x = cd.Left: xMin = x
    For i = 1 To k
        Set b = CtlN(lst(i)): Set pl = CtlN("pil_" & lst(i)): Set pt = CtlN("pit_" & lst(i))
        If Not pl Is Nothing Then
            MoverC lst(i), 0, T0 - pl.Top
            pl.Left = x: pl.Width = bw + 4
            f = ImagemRedonda(bw + 4, pl.Height, 0, 0, 4, 5, (pl.Height - 5) / 2, Me.BackColor, &HC7FF&, &HC7FF&)
            If Len(f) > 0 Then pl.Picture = LoadPicture(f)
        Else
            MoverC lst(i), 0, T0 - b.Top
        End If
        b.Left = x: b.Width = bw
        If Not pt Is Nothing Then
            pt.Left = x: pt.Width = bw
            If bw < 110 Then pt.Font.Size = 14
        End If
        x = x + bw + 10
    Next i
    ' a caixa da descricao nao pode ficar por baixo dos botoes
    If txtDesc.Top + txtDesc.Height > T0 And txtDesc.Top < T0 + ok.Height Then
        If txtDesc.Left + txtDesc.Width > xMin - 12 And xMin - 12 - txtDesc.Left > 60 Then
            txtDesc.Width = xMin - 12 - txtDesc.Left
            Set im = CtlN("fx_txtDesc")
            If Not im Is Nothing Then im.Width = txtDesc.Width + 9
        End If
    End If
End Sub

Private Sub MoverC(ByVal nome As String, ByVal dx As Single, ByVal dy As Single)
    Dim p As Variant, c As Object
    For Each p In Array("", "bx_", "fx_", "pil_", "pit_")
        Set c = CtlN(CStr(p) & nome)
        If Not c Is Nothing Then c.Left = c.Left + dx: c.Top = c.Top + dy
    Next p
End Sub

' poe um controlo (e a sua caixa preta / campo redondo) numa posicao
Private Sub PorC(ByVal nome As String, ByVal L As Single, ByVal T As Single)
    Dim c As Object
    Set c = CtlN(nome)
    If c Is Nothing Then Exit Sub
    MoverC nome, L - c.Left, T - c.Top
End Sub

Private Function ForaDosBlocos(ByVal n As String) As Boolean
    Dim e As Variant
    For Each e In Array("painelDir", "fx_painelDir", "lin", "lin2", "lblBanda", "btnOk", "btnVoltar", "btnCancelar", "lblCreditoh", _
                        "imgEasyCanto", "imgLogo", "imgPrev", "lblInfo", "lblDim", "lblQ", "bx_lblQ", "txtQtd", "fx_txtQtd", "chkRestoQtd", _
                        "fraZ", "lblZ", "imgZ", "lblD", "txtDesc", "fx_txtDesc")
        If n = e Then ForaDosBlocos = True: Exit Function
    Next e
    If Left$(n, 4) = "tit_" Or Left$(n, 5) = "cxBox" Or Left$(n, 5) = "cxCat" Or Left$(n, 4) = "pil_" Or Left$(n, 4) = "pit_" _
       Or Left$(n, 2) = "pb" Or Left$(n, 4) = "btnZ" Or Left$(n, 3) = "imp" Or Left$(n, 6) = "bx_imp" Or Left$(n, 5) = "card_" Then ForaDosBlocos = True
End Function

' Cartao "Bleed imagem": titulo ao centro; tudo numa so coluna (Normal / Dobrar / Sem bleed / Outro mm / Sem miras /
' Afastamento) e por baixo "Rotulos" numa caixa preta de cantos redondos com letras amarelas.
Private Sub ColunaBleed()
    Dim cd As Object, c As Object, L As Single, T As Single, W As Single, H As Single
    Dim x As Single, y As Single, passo As Single, k As Variant, dx As Single, dy As Single, f As String, im As Object
    On Error Resume Next
    Set cd = CtlN("card_bleed")
    If cd Is Nothing Then Exit Sub
    L = cd.Left: T = cd.Top: W = cd.Width - 4: H = cd.Height - 4
    ' linhas espalhadas ate ao fundo do cartao (6 linhas + Rotulos [+ Bleed igual nos restantes])
    passo = (H - 14 - 30 - 6 - 48) / 9   ' 01/12: sempre o lugar do "Bleed igual nos restantes", para os Rotulos ficarem no mesmo sitio em todos os objetos
    If passo < 27 Then passo = 27         ' 01/12: as linhas apertam para tudo caber no cartao
    If passo > 64 Then passo = 64
    ' titulo ao meio
    Set c = CtlN("lblT")
    If Not c Is Nothing Then PorC "lblT", L + (W - c.Width) / 2, T + 12
    y = T + 12 + 36
    ' opcoes do bleed numa coluna (o bloco fica centrado no cartao)
    x = L + (W - 200) / 2
    For Each k In Array("optNormal", "optDobrar", "optZero", "optPers")
        Set c = CtlN(CStr(k))
        If Not c Is Nothing Then
            If k <> "optPers" Then c.Width = 200
            PorC CStr(k), x, y
            y = y + passo
        End If
    Next k
    PorC "txtMm", optPers.Left + optPers.Width + 4, optPers.Top + (optPers.Height - txtMm.Height) / 2
    PorC "lblMm", txtMm.Left + txtMm.Width + 4, txtMm.Top + 3
    ' "Esq. + baixo" com o campo dos mm, por baixo do "Outro"
    optCanto.Caption = "    Esq. + baixo": optCanto.Width = 130: optCanto.WordWrap = False
    PorC "optCanto", x, y
    PorC "txtCanto", optCanto.Left + optCanto.Width + 4, optCanto.Top + (optCanto.Height - txtCanto.Height) / 2
    PorC "lblCantoMm", txtCanto.Left + txtCanto.Width + 4, txtCanto.Top + 3
    y = y + passo
    If Not chkSemMiras Is Nothing Then PorC "chkSemMiras", x, y: y = y + passo
    ' afastamento: a linha toda (Afast. X [ ] Y [ ] mm) desloca-se junta
    Set c = CtlN("lblAfast")
    If Not c Is Nothing Then
        dx = x - c.Left: dy = y - c.Top + 3
        For Each k In Array("lblAfast", "txtAfX", "lblAfY", "txtAfY", "lblAfMm")
            MoverC CStr(k), dx, dy
        Next k
    End If
    y = y + passo + 6 + passo   ' 01/12 16:44: a linha do "Bleed igual nos restantes" fica ANTES dos Rotulos (Rotulos em ultimo)
    ' Rotulos por baixo do afastamento (pedido do Pedro, 27/11), em destaque: caixa preta, cantos redondos, letras amarelas
    ' (01/12 04:54: caixa com o DOBRO da altura, mais larga, letra e quadrado de selecao maiores)
    With chkRot
        .Width = 116: .Height = 38: .WordWrap = False       ' 05:12: um pouco mais pequena; comeca no enfiamento dos quadrados de cima
        .ForeColor = &HC7FF&: .BackStyle = 0: .Font.Bold = True: .Font.Size = 14
    End With
    PorC "chkRot", x, y
    Set im = CtlN("bx_chkRot")
    If im Is Nothing Then
        f = ImagemRedonda(128, 46, 0, 0, 0, 0, 10, &HFBFBFB, &H0&, &H0&)
        If Len(f) > 0 Then Set im = NovaImagem("bx_chkRot", chkRot.Left - 6, chkRot.Top - 4, 128, 46, f)
    Else
        im.Left = chkRot.Left - 6: im.Top = chkRot.Top - 4
    End If
    If Not im Is Nothing Then im.ZOrder 0: chkRot.ZOrder 0: mRotFrente = False   ' o quadrado grande volta a ficar por cima (AtualizarCaixas)
    ' "Bleed igual nos restantes" na ultima linha do cartao
    If chkRestoBleed.Visible Then
        chkRestoBleed.WordWrap = False: chkRestoBleed.Height = 23
        chkRestoBleed.Width = L + W - 8 - x
        PorC "chkRestoBleed", x, y - passo + (passo - 23) / 2
    End If
End Sub

' 01/12 16:44 (Pedro): os Rotulos aparecem em ULTIMO. Ordem no fim do cartao do Bleed: Afastamento,
' "Bleed igual nos restantes", Rotulos. Por ultimo (depois de tudo o que mexe nas posicoes): a caixa preta dos
' Rotulos fica dentro do cartao e o "Bleed igual nos restantes" entre o Afastamento e os Rotulos.
Private Sub RestoBleedFinal()
    Dim cd As Object, im As Object, c As Object, k As Variant, afB As Single, rT As Single, rB As Single, d As Single, t As Single
    On Error Resume Next
    Set cd = CtlN("card_bleed")
    If cd Is Nothing Then Exit Sub
    Set im = CtlN("bx_chkRot")
    rT = chkRot.Top: rB = chkRot.Top + chkRot.Height
    If Not im Is Nothing Then
        If im.Top < rT Then rT = im.Top
        If im.Top + im.Height > rB Then rB = im.Top + im.Height
    End If
    ' a caixa dos Rotulos nunca sai do cartao
    d = rB - (cd.Top + cd.Height - 4 - 8)
    If d > 0 Then MoverC "chkRot", 0, -d: rT = rT - d: rB = rB - d
    If chkRestoBleed Is Nothing Then Exit Sub
    If Not chkRestoBleed.Visible Then Exit Sub
    afB = 0
    For Each k In Array("lblAfast", "txtAfX", "lblAfY", "txtAfY", "lblAfMm", "chkSemMiras")
        Set c = CtlN(CStr(k))
        If Not c Is Nothing Then If c.Top + c.Height > afB Then afB = c.Top + c.Height
    Next k
    chkRestoBleed.WordWrap = False: chkRestoBleed.Height = 23
    chkRestoBleed.Font.Size = TAM_LETRA - 1: chkRestoBleed.Font.Bold = False   ' letra como o "Mesma qtd. nos restantes": o texto cabe todo no cartao
    t = (afB + rT) / 2 - 11.5
    If t < afB + 2 Then
        ' pouco espaco: os Rotulos descem o que puderem
        d = (afB + 2 + 23 + 4) - rT
        If rB + d > cd.Top + cd.Height - 4 - 4 Then d = cd.Top + cd.Height - 4 - 4 - rB
        If d > 0 Then MoverC "chkRot", 0, d: rT = rT + d
        t = afB + 2
    End If
    chkRestoBleed.Left = chkRot.Left
    chkRestoBleed.Width = cd.Left + cd.Width - 4 - 8 - chkRestoBleed.Left
    chkRestoBleed.Top = t
    mRotFrente = False          ' os quadrados grandes voltam a ficar por cima (AtualizarCaixas)
End Sub

' espalha as linhas de um cartao ate ao fundo dele: o titulo fica, as outras linhas ficam em fatias iguais
Private Sub DistribuirCartao(ByVal cartao As String, ByVal titulo As String, Optional ByVal fora As String = "")
    Dim cd As Object, c As Object, n As String, tt As Object, tb As Object
    Dim nm() As String, cy() As Single, k As Long, i As Long, j As Long, ts As String, tf As Single
    Dim a As Single, b As Single, nR As Long, r0 As Long, rT As Single, rB As Single, alvo As Single
    Dim ini() As Long, fim() As Long
    On Error Resume Next
    Set cd = CtlN(cartao): Set tt = CtlN(titulo)
    If cd Is Nothing Or tt Is Nothing Then Exit Sub
    ReDim nm(1 To Me.Controls.Count): ReDim cy(1 To Me.Controls.Count)
    For Each c In Me.Controls
        n = c.Name
        If TypeName(c.Parent) <> "Frame" And n <> titulo And Not ForaDosBlocos(n) And Left$(n, 3) <> "bx_" And Left$(n, 3) <> "fx_" And Left$(n, 3) <> "ed_" Then
            If InStr(";" & fora & ";", ";" & n & ";") > 0 Then
                ' fica de fora (ex.: escondido de proposito)
            ElseIf c.Left >= cd.Left - 2 And c.Left < cd.Left + cd.Width And c.Top > tt.Top + 4 And c.Top < cd.Top + cd.Height Then
                k = k + 1: nm(k) = n: cy(k) = c.Top + c.Height / 2
            End If
        End If
    Next c
    If k = 0 Then Exit Sub
    For i = 1 To k - 1
        For j = i + 1 To k
            If cy(j) < cy(i) Then tf = cy(i): cy(i) = cy(j): cy(j) = tf: ts = nm(i): nm(i) = nm(j): nm(j) = ts
        Next j
    Next i
    ' linhas: itens com o meio a menos de 14 uns dos outros
    ReDim ini(1 To k): ReDim fim(1 To k)
    nR = 1: ini(1) = 1: fim(1) = 1
    For i = 2 To k
        If cy(i) - cy(ini(nR)) > 14 Then nR = nR + 1: ini(nR) = i
        fim(nR) = i
    Next i
    Set tb = CtlN("bx_" & titulo)
    a = tt.Top + tt.Height: If Not tb Is Nothing Then If tb.Top + tb.Height > a Then a = tb.Top + tb.Height
    a = a + 6
    b = cd.Top + cd.Height - 4 - 10
    If b - a < nR * 30 Then Exit Sub                   ' cartao pequeno demais: fica como esta
    For r0 = 1 To nR
        rT = 99999: rB = -99999
        For i = ini(r0) To fim(r0)
            Set c = CtlN(nm(i))
            If c.Top < rT Then rT = c.Top
            If c.Top + c.Height > rB Then rB = c.Top + c.Height
        Next i
        alvo = a + (r0 - 0.5) * (b - a) / nR
        For i = ini(r0) To fim(r0)
            MoverC nm(i), 0, alvo - (rT + rB) / 2
        Next i
    Next r0
End Sub

' "Igual para todos" (vinil e laminacao iguais nos objetos que faltam) no fundo do cartao da Impressao
Private Sub PorIgualTodos()
    Dim cd As Object, t As Single, lim As Single
    On Error Resume Next
    If impResto Is Nothing Then Exit Sub
    If Not impResto.Visible Then Exit Sub
    If NoEditor("G", "impResto") Then Exit Sub    ' o editor ja o pos noutro sitio
    Set cd = CtlN("card_imp")
    If cd Is Nothing Then Exit Sub
    impResto.Height = 23: impResto.Width = cd.Width - 4 - 24
    impResto.Font.Bold = True      ' "Igual para todos" em destaque (tamanho: LetraFinal)
    t = cd.Top + cd.Height - 4 - 12 - impResto.Height
    lim = impBri.Top + impBri.Height + 6
    If impMat.Top + impMat.Height + 6 > lim Then lim = impMat.Top + impMat.Height + 6
    If t < lim Then t = lim
    impResto.Left = cd.Left + 12: impResto.Top = t
End Sub

' placa "Outro": a opcao fica ao lado do DBOND (coluna do Alveolar/Acrilico/Madeira) e por baixo, numa linha so,
' "Material: [nome] [mm] mm" (a caixa dos mm na mesma coluna das outras)
Private Sub PorOutroLinha()
    Dim y As Single, dyR As Single
    On Error Resume Next
    PorC "optOutro", optMad.Left, optDbond.Top
    optOutro.Width = optMad.Width
    dyR = optDbond.Top - optPvc8.Top: If dyR < 24 Then dyR = 34
    y = optDbond.Top + dyR
    PorC "lblOutroN", optDbond.Left, y + 3
    PorC "txtOutroMm", txtMadMm.Left, y
    txtOutroMm.Width = txtMadMm.Width
    PorC "lblOutroMm", CtlN("lblMadMm").Left, y + 3
    PorC "txtOutroNome", lblOutroN.Left + lblOutroN.Width + 4, y
    txtOutroNome.Width = txtMadMm.Left - 8 - txtOutroNome.Left
    Dim im As Object
    Set im = CtlN("fx_txtOutroNome")
    If Not im Is Nothing Then
        im.Width = txtOutroNome.Width + 9
        Dim f As String
        f = ImagemRedonda(im.Width, im.Height, 1, 1, 3, 3, 5, &HE4E4E4, &HFFFFFF, &HFFFFFF)
        If Len(f) > 0 Then im.Picture = LoadPicture(f)
    End If
End Sub

' a mesma letra em todas as opcoes, textos e campos dos cartoes (o corte tinha outro tamanho);
' "Rotulos", "Sem miras" e "Igual para todos" a negrito. O que o editor mudou na letra fica como o editor pos.
' Corte (01/12, Pedro): em cima Roland e GraphTech, por baixo CNC e Laser, em duas colunas.
' O editor nao manda nestas quatro caixas (o Pedro pediu esta arrumacao).
Private Sub DestDuasLinhas()
    Dim cd As Object, c As Object, n As String, t As Single, L0 As Single, R0 As Single, v As Variant
    On Error Resume Next
    If optDGraph Is Nothing Then Exit Sub
    Set cd = CtlN("card_corte")
    If cd Is Nothing Then Exit Sub
    t = optDPlot.Top: L0 = 99999
    For Each v In Array("optDCnc", "optDPlot", "optDLaser", "optDGraph")
        Set c = CtlN(CStr(v))
        If c.Top < t Then t = c.Top
        If c.Left < L0 Then L0 = c.Left
    Next v
    ' o que esta por baixo da linha dos destinos, dentro do cartao, desce para dar lugar a linha nova
    For Each c In Me.Controls
        n = c.Name
        If TypeName(c.Parent) <> "Frame" And Not ForaDosBlocos(n) And Left$(n, 3) <> "bx_" And Left$(n, 3) <> "fx_" And Left$(n, 3) <> "ed_" _
           And n <> "optDCnc" And n <> "optDPlot" And n <> "optDLaser" And n <> "optDGraph" And n <> "card_corte" And n <> "chkRestoBleed" Then
            If c.Left >= cd.Left - 2 And c.Left < cd.Left + cd.Width And c.Top > t + 5 And c.Top < cd.Top + cd.Height Then MoverC n, 0, 18
        End If
    Next c
    R0 = cd.Left + cd.Width - 12
    PorC "optDPlot", L0, t
    PorC "optDGraph", L0 + (R0 - L0) / 2, t
    PorC "optDCnc", L0, t + 18
    PorC "optDLaser", L0 + (R0 - L0) / 2, t + 18
End Sub

' Depois da letra final: as quatro caixas com a largura certa para o texto, em duas colunas.
Private Sub PorGraphTech()
    Dim v As Variant, c As Object, cd As Object, L0 As Single, R0 As Single, hh As Single
    On Error Resume Next
    If optDGraph Is Nothing Then Exit Sub
    Set cd = CtlN("card_corte")
    If cd Is Nothing Then Exit Sub
    L0 = optDPlot.Left: If optDCnc.Left < L0 Then L0 = optDCnc.Left
    R0 = cd.Left + cd.Width - 12: hh = optDPlot.Height
    For Each v In Array("optDCnc", "optDPlot", "optDLaser", "optDGraph")
        Set c = CtlN(CStr(v))
        c.WordWrap = False: c.AutoSize = True: c.AutoSize = False: c.Height = hh
        If c.Width > (R0 - L0) / 2 - 4 Then c.Width = (R0 - L0) / 2 - 4
    Next v
    PorC "optDPlot", L0, optDPlot.Top
    PorC "optDCnc", L0, optDCnc.Top
    PorC "optDGraph", L0 + (R0 - L0) / 2, optDPlot.Top
    PorC "optDLaser", L0 + (R0 - L0) / 2, optDCnc.Top
End Sub

Private Sub LetraFinal()
    Dim c As Object, n As String, ok As Boolean
    On Error Resume Next
    For Each c In Me.Controls
        n = c.Name: ok = False
        Select Case TypeName(c)
        Case "CheckBox", "OptionButton"
            ok = True
        Case "TextBox", "ComboBox"
            ok = (n <> "txtQtd" And n <> "txtDesc")
        Case "Label"
            ok = (Left$(n, 2) <> "cx" And Left$(n, 4) <> "tit_" And Left$(n, 3) <> "pil" And Left$(n, 3) <> "pit" And Left$(n, 3) <> "bx_" _
                  And Left$(n, 3) <> "ed_" And CtlN("bx_" & n) Is Nothing And Left$(n, 5) <> "card_" And Left$(n, 6) <> "painel" _
                  And n <> "lblInfo" And n <> "lblDim" And n <> "lblCreditoh" And n <> "lblQ" And n <> "lblBanda" And n <> "lblD" _
                  And c.Height > 3 And c.Height <= 26 And Len(c.Caption) > 0)
        End Select
        If ok And n <> "chkRestoQtd" Then
            If Not NoEditor("F", n) Then
                c.Font.Name = "Segoe UI": c.Font.Size = TAM_LETRA + 0.5
                c.Font.Bold = (n = "chkRot" Or n = "chkSemMiras" Or n = "impResto")
            End If
        End If
    Next c
End Sub

' o editor guardou a posicao (tipo "G") ou a letra (tipo "F") deste item? (le o layout.ini aqui mesmo: nao depende de funcoes novas do EditorLayout,
' que nem sempre e substituido ao mesmo tempo que esta janela)
Private Function NoEditor(ByVal tipo As String, ByVal nome As String) As Boolean
    Static lido As Boolean, txt As String
    Dim f As Integer, ln As String, pasta As String
    On Error Resume Next
    If Not lido Then
        lido = True
        If Len(Dir("C:\EASY\Dados\", vbDirectory)) > 0 Then pasta = "C:\EASY\Dados" Else pasta = Environ("USERPROFILE") & "\OneDrive\Claude Point Pear"
        If Len(Dir(pasta & "\layout.ini")) > 0 Then
            f = FreeFile
            Open pasta & "\layout.ini" For Input As #f
            Do While Not EOF(f)
                Line Input #f, ln
                If Left$(ln, 2) = "F|" Or Left$(ln, 2) = "G|" Then txt = txt & "|" & ln & "|"
            Loop
            Close #f
        End If
    End If
    NoEditor = (InStr(1, txt, "|" & tipo & "|" & Me.Name & "|" & nome & "|", vbTextCompare) > 0)
End Function

' a caixa redonda (fx_cboCor) a volta da lista da cor
Private Sub AlinharCor()
    Dim im As Object
    On Error Resume Next
    Set im = CtlN("fx_cboCor")
    If im Is Nothing Then Exit Sub
    im.Left = cboCor.Left - (im.Width - cboCor.Width) / 2
    im.Top = cboCor.Top - (im.Height - cboCor.Height) / 2
End Sub

' cartao: retangulo de cantos redondos com sombra (mesmo desenho dos paineis antigos)
Private Sub PorCartao(ByVal nome As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single)
    Const FUNDO As Long = &HE4E4E4, CARTAO_C As Long = &HFBFBFB
    Dim f As String, im As MSForms.Image
    On Error Resume Next
    f = ImagemRedonda(w + 4, h + 4, 0, 0, 4, 4, 9, FUNDO, CARTAO_C, CARTAO_C)
    If Len(f) = 0 Then Exit Sub
    Set im = NovaImagem(nome, L, T, w + 4, h + 4, f)
    If Not im Is Nothing Then im.ZOrder 1
End Sub

Private Sub LayoutNovo()
    Const G As Single = 14, M As Single = 12
    Dim pn As Object, c As Object, n As String, pL As Single, pW As Single, pT As Single, pB As Single
    Dim yBl As Single, yPl As Single, yCo As Single, yD As Single, rowG As Single, yP As Single, col2 As Single, hw As Single
    Dim colB As New Collection, colP As New Collection, colC As New Collection, k As Variant
    Dim hBl As Single, hPl As Single, hCo As Single, hImp As Single, h1 As Single, h2 As Single
    Dim L0 As Single, T0 As Single, pwN As Single, phN As Single, X1 As Single, X2 As Single, dH As Single, R1 As Single, R2 As Single, yEnd As Single
    Dim dx As Single, dy As Single, gL As Single, gR As Single, gT As Single, gB As Single, novoW As Single, novoH As Single, dW As Single
    Dim im As Object, f As String, yBt As Single, pfx As Variant
    If mLayNovo Then Exit Sub
    mLayNovo = True
    On Error Resume Next
    Set pn = CtlN("painelDir")
    If pn Is Nothing Then Exit Sub
    pL = pn.Left: pW = pn.Width: pT = pn.Top: pB = pn.Top + pn.Height
    Set c = CtlN("fx_painelDir")
    If Not c Is Nothing Then pT = c.Top: pB = c.Top + c.Height
    yBl = TopoEtq("lblT"): yPl = TopoEtq("lblPl"): yCo = TopoEtq("lblCorte"): yD = CtlN("lblD").Top
    If yPl <= yBl Or yCo <= yPl Or yD <= yCo Then Exit Sub        ' janela diferente do esperado: fica como estava

    ' ---- 1) bleed em 2 x 2: Normal | Dobrar / Sem bleed | Outro mm ----
    rowG = optDobrar.Top - optNormal.Top: If rowG < 15 Then rowG = 30
    yP = optPers.Top
    hw = pW / 2 - 14
    col2 = optNormal.Left + pW / 2 - 6
    optNormal.Caption = "    Normal " & mNormal & " mm": optNormal.Width = hw
    optDobrar.Caption = "    Dobrar " & mDobrar & " mm": optDobrar.Width = hw
    PorC "optDobrar", col2, optNormal.Top
    optZero.Caption = "    Sem bleed": optZero.Width = hw
    PorC "optZero", optNormal.Left, optNormal.Top + rowG
    optPers.Caption = "    Outro": optPers.Width = 84
    PorC "optPers", col2, optNormal.Top + rowG
    PorC "txtMm", col2 + 88, optPers.Top + (optPers.Height - txtMm.Height) / 2
    PorC "lblMm", txtMm.Left + txtMm.Width + 4, txtMm.Top + 3
    For Each c In Me.Controls
        n = c.Name
        If Not ForaDosBlocos(n) And n <> "optNormal" And n <> "optDobrar" And n <> "optZero" And n <> "optPers" And n <> "txtMm" And n <> "fx_txtMm" And n <> "lblMm" Then
            If c.Left >= pL - 6 And c.Left < pL + pW And c.Top > yP + 2 And c.Top < yPl - 3 Then c.Top = c.Top - rowG
        End If
    Next c

    ' ---- 2) blocos ----
    For Each c In Me.Controls
        n = c.Name
        If Not ForaDosBlocos(n) And n <> "optZero" Then
            If c.Left >= pL - 6 And c.Left < pL + pW And c.Top >= pT - 6 And c.Top < pB Then
                If c.Top < yPl - 3 Then
                    colB.Add n
                ElseIf c.Top < yCo - 3 Then
                    colP.Add n
                ElseIf c.Top < yD - 3 Then
                    colC.Add n
                End If
            End If
        End If
    Next c
    colB.Add "optZero"
    hBl = yPl - rowG - yBl: hPl = yCo - yPl: hCo = yD - yCo

    ' ---- 3) medidas da janela nova (margens maiores a direita e em baixo; preview maior) ----
    L0 = imgPrev.Left + 6: T0 = pT + 4
    pwN = imgPrev.Width * 0.7
    X1 = L0 + pwN + G + 4: X2 = X1 + pW + G
    R1 = T0
    hImp = PorImpressao(X1 + M, R1 + M, pW - 2 * M)
    h1 = hBl: If hImp > h1 Then h1 = hImp
    R2 = R1 + h1 + 2 * M + G
    h2 = hPl: If hCo > h2 Then h2 = hCo
    yEnd = R2 + h2 + 2 * M

    ' ---- 4) deslocar os blocos para os cartoes ----
    dx = X2 - pL: dy = (R1 + M) - yBl
    For Each k In colB: Set c = CtlN(CStr(k)): c.Left = c.Left + dx: c.Top = c.Top + dy: Next k
    dx = X1 - pL: dy = (R2 + M) - yPl
    For Each k In colP: Set c = CtlN(CStr(k)): c.Left = c.Left + dx: c.Top = c.Top + dy: Next k
    dx = X2 - pL: dy = (R2 + M) - yCo
    For Each k In colC: Set c = CtlN(CStr(k)): c.Left = c.Left + dx: c.Top = c.Top + dy: Next k
    ' "Rotulos" no canto de cima a direita do cartao do Bleed; "Contorno plano" com o texto inteiro
    With chkRot
        .Font.Size = TAM_LETRA + 0.5: .WordWrap = False: .Width = 120: .Height = 23
        .Left = X2 + pW - M - .Width: .Top = R1 + M
    End With
    Set c = CtlN("chkContPrint"): If Not c Is Nothing Then c.WordWrap = False: c.Width = 170

    ' cartoes separados (cantos redondos e sombra) em vez do painel branco unico
    pn.Visible = False
    Set c = CtlN("fx_painelDir"): If Not c Is Nothing Then c.Visible = False
    Set c = CtlN("lin"): If Not c Is Nothing Then c.Visible = False
    Set c = CtlN("lin2"): If Not c Is Nothing Then c.Visible = False
    PorCartao "card_imp", X1, R1, pW, h1 + 2 * M
    PorCartao "card_bleed", X2, R1, pW, h1 + 2 * M
    PorCartao "card_placas", X1, R2, pW, h2 + 2 * M
    PorCartao "card_corte", X2, R2, pW, h2 + 2 * M

    ' ---- 5) coluna da esquerda: preview ao alto e o resto por baixo ----
    phN = (yEnd - T0) * 0.62
    If phN < pwN * 1.3 Then phN = pwN * 1.3
    imgPrev.Left = L0: imgPrev.Top = T0: imgPrev.Width = pwN: imgPrev.Height = phN
    lblInfo.Left = L0: lblInfo.Width = pwN: lblInfo.Top = T0 + phN + 4
    Set c = CtlN("lblDim")
    If Not c Is Nothing Then c.Left = L0: c.Width = pwN: c.Top = lblInfo.Top + 22
    ' quantidade: caixa amarela mais pequena, centrada por baixo
    txtQtd.Width = 58: txtQtd.Height = 28: txtQtd.Font.Size = 15
    Set c = CtlN("lblQ"): Set im = CtlN("bx_lblQ")
    If Not im Is Nothing Then txtQtd.Left = im.Left + im.Width + 8: txtQtd.Top = im.Top + (im.Height - txtQtd.Height) / 2
    Set im = CtlN("fx_txtQtd")
    If Not im Is Nothing Then im.Left = txtQtd.Left - 6: im.Top = txtQtd.Top - 6: im.Width = txtQtd.Width + 12: im.Height = txtQtd.Height + 12
    gL = 99999: gR = -99999: gT = 99999: gB = -99999
    For Each k In Array("lblQ", "bx_lblQ", "txtQtd", "fx_txtQtd")
        Set c = CtlN(CStr(k))
        If Not c Is Nothing Then
            If c.Left < gL Then gL = c.Left
            If c.Left + c.Width > gR Then gR = c.Left + c.Width
            If c.Top < gT Then gT = c.Top
            If c.Top + c.Height > gB Then gB = c.Top + c.Height
        End If
    Next k
    dx = (L0 + pwN / 2) - (gL + gR) / 2
    dy = (lblInfo.Top + 50) - gT
    For Each k In Array("lblQ", "bx_lblQ", "txtQtd", "fx_txtQtd")
        Set c = CtlN(CStr(k)): If Not c Is Nothing Then c.Left = c.Left + dx: c.Top = c.Top + dy
    Next k
    gB = gB + dy
    With chkRestoQtd
        .Caption = "    Mesma qtd. nos restantes"
        .WordWrap = False: .Font.Size = TAM_LETRA - 1: .Width = pwN + 10: .Height = 23
        .Left = L0: .Top = gB + 8
    End With
    ' logotipo Point Pear (fica deste tamanho)
    Set c = CtlN("imgLogo")
    If Not c Is Nothing Then
        c.Width = c.Width * 0.45: c.Height = c.Height * 0.45
        c.Left = L0 + (pwN - c.Width) / 2: c.Top = chkRestoQtd.Top + chkRestoQtd.Height + 12
    End If

    ' ---- 6) linha de baixo: Descricao (uma linha) e os botoes a direita; EASY e copyright a esquerda ----
    yBt = yEnd + G + 6
    gR = -99999: gT = 99999: gL = 99999
    For Each k In Array("btnVoltar", "btnOk", "btnCancelar")
        For Each pfx In Array("pil_", "")
            Set c = CtlN(CStr(pfx) & CStr(k))
            If Not c Is Nothing Then
                If c.Visible Or Len(pfx) = 0 Then
                    If c.Left + c.Width > gR Then gR = c.Left + c.Width
                    If c.Top < gT Then gT = c.Top
                End If
            End If
        Next pfx
    Next k
    dx = (X2 + pW) - gR: dy = yBt - gT
    For Each k In Array("btnVoltar", "btnOk", "btnCancelar")
        MoverC CStr(k), dx, dy
        Set c = CtlN("pil_" & CStr(k))
        If Not c Is Nothing Then If c.Visible And c.Left < gL Then gL = c.Left
    Next k
    If gL > 90000 Then gL = X2 + pW - 240
    With CtlN("lblD")
        .Caption = "Descri" & ChrW(231) & ChrW(227) & "o:": .WordWrap = False: .Width = 80: .Height = 20
        .Left = X1: .Top = yBt + 8
    End With
    txtDesc.MultiLine = False: txtDesc.ScrollBars = 0
    txtDesc.Left = X1 + 84: txtDesc.Top = yBt + 4: txtDesc.Height = 26: txtDesc.Width = gL - G - (X1 + 84)
    Set im = CtlN("fx_txtDesc")
    If Not im Is Nothing Then
        im.Left = txtDesc.Left - 4: im.Top = txtDesc.Top - 3: im.Width = txtDesc.Width + 9: im.Height = txtDesc.Height + 8
        f = ImagemRedonda(im.Width, im.Height, 1, 1, 3, 3, 5, &HE4E4E4, &HFFFFFF, &HFFFFFF)
        If Len(f) > 0 Then im.Picture = LoadPicture(f)
    End If
    Set c = CtlN("imgEasyCanto")
    If Not c Is Nothing Then
        c.Width = c.Width * 0.7: c.Height = c.Height * 0.7
        c.Left = L0: c.Top = yBt + 34 - c.Height
    End If
    Set c = CtlN("lblCreditoh")
    If Not c Is Nothing Then
        c.Left = L0 + 60: c.Top = yBt + 34 - c.Height: c.Width = X1 - L0 - 64
        c.WordWrap = True: c.Height = 30: c.Top = yBt + 34 - 30
    End If

    ' ---- 7) tamanho da janela, barra amarela e recorte ----
    novoW = X2 + pW + L0 + 18          ' mais margem a direita
    novoH = yBt + 34 + 26              ' e em baixo
    dW = novoW - Me.InsideWidth
    Me.Width = Me.Width + dW * Me.Zoom / 100
    Me.Height = Me.Height + (novoH - Me.InsideHeight) * Me.Zoom / 100
    Set c = CtlN("tit_fundo"): If Not c Is Nothing Then c.Width = c.Width + dW
    Set c = CtlN("tit_barra"): If Not c Is Nothing Then c.Width = c.Width + dW
    Set c = CtlN("tit_x"): If Not c Is Nothing Then c.Left = c.Left + dW
    SangriaMiras.RefazerRegiao Me
    LetraIgual
End Sub

' a mesma letra (Segoe UI, mesmo tamanho) em todas as opcoes e textos dos cartoes
Private Sub LetraIgual()
    Dim c As Object, n As String
    On Error Resume Next
    For Each c In Me.Controls
        n = c.Name
        Select Case TypeName(c)
        Case "CheckBox", "OptionButton"
            If Left$(n, 8) <> "chkResto" Then c.Font.Name = "Segoe UI": c.Font.Size = TAM_LETRA + 0.5: c.Font.Bold = False
        Case "Label"
            If Left$(n, 2) <> "cx" And Left$(n, 4) <> "tit_" And Left$(n, 3) <> "pil" And Left$(n, 3) <> "pit" And CtlN("bx_" & n) Is Nothing _
               And n <> "lblInfo" And n <> "lblDim" And n <> "lblCreditoh" And n <> "lblQ" And n <> "lblBanda" And Left$(n, 6) <> "painel" _
               And c.Height > 3 And c.Height <= 26 And Len(c.Caption) > 0 Then
                c.Font.Name = "Segoe UI": c.Font.Size = TAM_LETRA
            End If
        End Select
    Next c
End Sub

' Impressao: Vinil (2 colunas), Lonas e outros, Laminacao, no cartao de cima a esquerda. Devolve a altura ocupada.
Private Function PorImpressao(ByVal L As Single, ByVal T As Single, ByVal w As Single) As Single
    Dim c2 As Single, y As Single, lb As Object, n As Variant
    On Error Resume Next
    c2 = L + w / 2
    Set lb = CtlN("impT")
    If Not lb Is Nothing Then PorC "impT", L + (w - lb.Width) / 2, T
    y = T + 30
    PorC "impVin", L, y: y = y + 24
    PorC "impMono", L, y: PorC "impPoli", c2, y: y = y + 28
    PorC "impCast", L, y: PorC "impFosco", c2, y: y = y + 28
    PorC "impTransp", L, y: PorC "impEsp", c2, y: y = y + 28
    PorC "impMicro", L, y: y = y + 34
    PorC "impOut", L, y: y = y + 24
    PorC "impLona", L, y: PorC "impRoll", c2, y: y = y + 28
    PorC "impVulc", L + 16, y: PorC "impIlhos", c2, y: y = y + 28
    PorC "impTec", L, y: y = y + 34
    PorC "impLam", L, y: y = y + 24
    PorC "impBri", L, y: PorC "impMat", c2, y: y = y + 28
    For Each n In Array("impMono", "impPoli", "impCast", "impFosco", "impTransp", "impEsp", "impMicro", "impLona", "impRoll", "impVulc", "impIlhos", "impTec", "impBri", "impMat")
        Me.Controls(CStr(n)).Width = w / 2 - 6
    Next n
    Me.Controls("impVulc").Width = w / 2 - 22
    PorImpressao = y - T
End Function

' ===================== PAINELIZACAO (12/12, Pedro) =====================
' Objetos maiores que 1,55 m: botao amarelo "Painelizacao" por cima dos Rotulos (cartao do Bleed). Abre o menu dos
' paineis por cima da janela Objeto (mesmo design EASY). O resultado fica em PainelCfg; o SangriaMiras corta o objeto.

Private Function PnzTexto() As String
    PnzTexto = "Paineliza" & ChrW(231) & ChrW(227) & "o"
End Function

Private Sub PnzMedida(ByRef w As Double, ByRef h As Double)
    Dim t As String, p() As String
    w = 0: h = 0
    On Error Resume Next
    t = LCase$(Replace(mDimTxt, "mm", ""))
    t = Replace(t, ",", ".")
    p = Split(t, "x")
    If UBound(p) >= 1 Then w = Val(Trim$(p(0))): h = Val(Trim$(p(1)))
End Sub

Private Function PnzMostrar() As Boolean
    Dim w As Double, h As Double
    PnzMedida w, h
    PnzMostrar = (w > PNZ_LIMITE Or h > PNZ_LIMITE)
End Function

Public Sub ExtrasPainel(ByVal cfg As String)
    PainelCfg = cfg
    PnzLegenda
End Sub

Private Sub PnzLegenda()
    Dim n As Long, p() As String
    On Error Resume Next
    If pbPainel Is Nothing Then Exit Sub
    If Len(PainelCfg) = 0 Then
        pbPainel.Caption = PnzTexto()
    Else
        p = Split(PainelCfg, "|")
        n = Len(Replace(p(14), "0", ""))
        pbPainel.Caption = PnzTexto() & " (" & n & ")"
    End If
End Sub

' Rotulos mais pequeno e, por cima, o botao amarelo Painelizacao (so quando o objeto passa de 1,55 m)
Private Sub PainelRedondo(ByVal cd As Object)
    Dim bxr As Object, im As Object, f As String, w As Single, h As Single, yc As Single, L0 As Single, T0 As Single
    On Error Resume Next
    Set bxr = CtlN("bx_chkRot")
    If bxr Is Nothing Then Exit Sub
    If Not PnzMostrar() Then Exit Sub
    yc = bxr.Top + bxr.Height / 2
    w = bxr.Width: h = bxr.Height
    ' Rotulos desce meio botao; o Painelizacao fica por cima
    bxr.Top = yc + 2: chkRot.Top = chkRot.Top + (yc + 2 - (yc - h / 2))
    L0 = bxr.Left: T0 = yc - 10 - h      ' 12/12 02:01 (Pedro): um bocadinho mais para cima
    Set im = CtlN("pil_pnz")
    If im Is Nothing Then
        f = ImagemRedonda(w, h, 0, 0, 0, 0, h / 2, &HFBFBFB, &HC7FF&, &HC7FF&)
        If Len(f) = 0 Then Exit Sub
        Set im = NovaImagem("pil_pnz", L0, T0, w, h, f)
        If im Is Nothing Then Exit Sub
    End If
    PnzPosEditor L0, T0       ' 12/12 02:14 (Pedro): o que ele mexer no editor (Ctrl+E) fica gravado
    im.Left = L0: im.Top = T0: im.Width = w: im.Height = h
    If pbPainel Is Nothing Then Set pbPainel = Me.Controls.Add("Forms.Label.1", "pit_pnz", True)
    With pbPainel
        .TextAlign = fmTextAlignCenter: .BackStyle = 0: .ForeColor = &H0&
        .Font.Name = "Segoe UI": .Font.Bold = True: .Font.Size = TAM_LETRA + 0.5
        .Left = L0: .Width = w: .Height = .Font.Size * 1.45
        .Top = T0 + h / 2 - .Font.Size * 0.74
        .ControlTipText = "Objeto maior que 1,55 m: dividir em pain" & ChrW(233) & "is"
    End With
    PnzLegenda
    ' 12/12 02:13: a posicao guardada no editor punha o botao no cartao da Impressao (outra escala) - fica so a do codigo
    im.ZOrder 0: pbPainel.ZOrder 0
End Sub

' O editor (Ctrl+E) grava posicoes ABSOLUTAS (layout.ini), mas o cartao do Bleed muda de sitio conforme o objeto
' (tamanho do preview) - por isso a posicao gravada punha o botao no cartao da Impressao. Aqui a mudanca feita no
' editor passa a ser um DESVIO em relacao ao sitio do codigo: C:\EASY\Dados\pnz_pos.txt = "dx|dy|gL|gT|defL|defT"
' (gL/gT = ultima posicao do editor ja contada; defL/defT = onde o botao ficou da ultima vez que a janela abriu).
Private Sub PnzPosEditor(ByRef L0 As Single, ByRef T0 As Single)
    Dim fic As String, lay As String, f As Integer, ln As String, q() As String, v() As String
    Dim gL As Single, gT As Single, temG As Boolean, dx As Single, dy As Single, oL As Single, oT As Single, dL As Single, dT As Single
    On Error Resume Next
    fic = "C:\EASY\Dados\pnz_pos.txt"
    lay = "C:\EASY\Dados\layout.ini"
    If Len(Dir(lay)) = 0 Then lay = Environ("USERPROFILE") & "\OneDrive\Claude Point Pear\layout.ini"
    If Len(Dir(lay)) > 0 Then
        f = FreeFile
        Open lay For Input As #f
        Do While Not EOF(f)
            Line Input #f, ln
            q = Split(ln, "|")
            If UBound(q) >= 6 Then
                If q(0) = "G" And q(1) = "frmSangria" And q(2) = "pil_pnz" Then gL = Val(q(3)): gT = Val(q(4)): temG = True
            End If
        Loop
        Close #f
    End If
    oL = -99999: oT = -99999: dL = -99999: dT = -99999
    If Len(Dir(fic)) > 0 Then
        f = FreeFile
        Open fic For Input As #f
        Line Input #f, ln
        Close #f
        v = Split(ln, "|")
        If UBound(v) >= 5 Then dx = Val(v(0)): dy = Val(v(1)): oL = Val(v(2)): oT = Val(v(3)): dL = Val(v(4)): dT = Val(v(5))
    End If
    If temG Then
        If Abs(gL - oL) > 0.5 Or Abs(gT - oT) > 0.5 Then
            ' mexido no editor desde a ultima vez: o desvio conta a partir do sitio do codigo dessa vez
            If dL > -99999 Then dx = dx + (gL - dL): dy = dy + (gT - dT)
            oL = gL: oT = gT
        End If
    End If
    f = FreeFile
    Open fic For Output As #f
    Print #f, PnzNumTxt(dx) & "|" & PnzNumTxt(dy) & "|" & PnzNumTxt(oL) & "|" & PnzNumTxt(oT) & "|" & PnzNumTxt(L0 + dx) & "|" & PnzNumTxt(T0 + dy)
    Close #f
    L0 = L0 + dx: T0 = T0 + dy
End Sub

Private Function PnzNumTxt(ByVal v As Double) As String
    PnzNumTxt = Replace(CStr(Round(v, 2)), ",", ".")
End Function

Private Sub pbPainel_Click()
    PnzAbrir
End Sub

' ---------- o menu dos paineis (por cima da janela Objeto) ----------
Private Function PzCartao(ByVal nome As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single) As MSForms.Image
    Dim f As String, im As MSForms.Image
    On Error Resume Next
    f = ImagemRedonda(w + 4, h + 4, 0, 0, 4, 4, 9, &HE4E4E4, &HFBFBFB, &HFBFBFB)
    Set im = pnzFr.Controls.Add("Forms.Image.1", nome, True)
    im.Left = L: im.Top = T: im.Width = w + 4: im.Height = h + 4
    im.BorderStyle = 0: im.BackStyle = 0: im.SpecialEffect = 0: im.PictureSizeMode = 1
    If Len(f) > 0 Then im.Picture = LoadPicture(f)
    Set PzCartao = im
End Function

Private Function PzEtq(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, Optional ByVal neg As Boolean = False) As MSForms.Label
    Dim lb As MSForms.Label
    Set lb = pnzFr.Controls.Add("Forms.Label.1", nome, True)
    lb.Caption = cap: lb.BackStyle = 0: lb.WordWrap = False
    lb.Font.Name = "Segoe UI": lb.Font.Size = TAM_LETRA + 0.5: lb.Font.Bold = neg
    lb.ForeColor = &H1A1A1A
    lb.Left = L: lb.Width = w: lb.Height = lb.Font.Size * 1.5: lb.Top = T - lb.Height / 2
    Set PzEtq = lb
End Function

Private Function PzTitulo(ByVal nome As String, ByVal cap As String, ByVal cx As Single, ByVal T As Single) As MSForms.Label
    Dim f As String, im As MSForms.Image, lb As MSForms.Label, w As Single, h As Single
    On Error Resume Next
    h = 28: w = Len(cap) * 9 + 40
    f = ImagemRedonda(w, h, 0, 0, 0, 0, 9, &HFBFBFB, &H0&, &H0&)
    Set im = pnzFr.Controls.Add("Forms.Image.1", "bx_" & nome, True)
    im.Left = cx - w / 2: im.Top = T: im.Width = w: im.Height = h
    im.BorderStyle = 0: im.BackStyle = 0: im.PictureSizeMode = 1
    If Len(f) > 0 Then im.Picture = LoadPicture(f)
    Set lb = pnzFr.Controls.Add("Forms.Label.1", nome, True)
    lb.Caption = cap: lb.BackStyle = 0: lb.TextAlign = fmTextAlignCenter
    lb.Font.Name = "Segoe UI": lb.Font.Size = TAM_LETRA + 0.5: lb.Font.Bold = True: lb.ForeColor = &HC7FF&
    lb.Left = im.Left: lb.Width = w: lb.Height = lb.Font.Size * 1.45: lb.Top = T + h / 2 - lb.Font.Size * 0.74
    Set PzTitulo = lb
End Function

Private Function PzTxt(ByVal nome As String, ByVal L As Single, ByVal yc As Single, ByVal w As Single, ByVal txt As String) As MSForms.TextBox
    Dim tb As MSForms.TextBox
    Set tb = pnzFr.Controls.Add("Forms.TextBox.1", nome, True)
    tb.Left = L: tb.Width = w: tb.Height = 24: tb.Top = yc - 12
    tb.Text = txt: tb.TextAlign = fmTextAlignCenter
    tb.Font.Name = "Segoe UI": tb.Font.Size = TAM_LETRA + 0.5
    tb.BackColor = &HFFFFFF: tb.ForeColor = &H1A1A1A: tb.BorderStyle = 1: tb.BorderColor = &HC8C8C8
    tb.SpecialEffect = 0
    Set PzTxt = tb
End Function

Private Function PzChk(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal yc As Single, ByVal w As Single, ByVal v As Boolean) As MSForms.CheckBox
    Dim c As MSForms.CheckBox
    Set c = pnzFr.Controls.Add("Forms.CheckBox.1", nome, True)
    c.Caption = cap: c.BackStyle = 0: c.WordWrap = False
    c.Font.Name = "Segoe UI": c.Font.Size = TAM_LETRA + 0.5: c.ForeColor = &H1A1A1A
    c.Left = L: c.Width = w: c.Height = 23: c.Top = yc - 11.5: c.Value = v
    c.SpecialEffect = 0
    Set PzChk = c
End Function

Private Function PzOpt(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal yc As Single, ByVal w As Single, ByVal v As Boolean, ByVal grupo As String) As MSForms.OptionButton
    Dim c As MSForms.OptionButton
    Set c = pnzFr.Controls.Add("Forms.OptionButton.1", nome, True)
    c.Caption = cap: c.BackStyle = 0: c.WordWrap = False: c.GroupName = grupo
    c.Font.Name = "Segoe UI": c.Font.Size = TAM_LETRA + 0.5: c.ForeColor = &H1A1A1A
    c.Left = L: c.Width = w: c.Height = 23: c.Top = yc - 11.5: c.Value = v
    c.SpecialEffect = 0
    Set PzOpt = c
End Function

Private Function PzBotao(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single, ByVal fundo As Long, ByVal letra As Long) As MSForms.Label
    Dim f As String, im As MSForms.Image, lb As MSForms.Label
    On Error Resume Next
    f = ImagemRedonda(w, h, 0, 0, 0, 0, 12, &HE4E4E4, fundo, fundo)
    Set im = pnzFr.Controls.Add("Forms.Image.1", "pil_" & nome, True)
    im.Left = L: im.Top = T: im.Width = w: im.Height = h
    im.BorderStyle = 0: im.BackStyle = 0: im.PictureSizeMode = 1
    If Len(f) > 0 Then im.Picture = LoadPicture(f)
    Set lb = pnzFr.Controls.Add("Forms.Label.1", nome, True)
    lb.Caption = cap: lb.BackStyle = 0: lb.TextAlign = fmTextAlignCenter
    lb.Font.Name = "Segoe UI": lb.Font.Size = TAM_LETRA + 1.5: lb.Font.Bold = True: lb.ForeColor = letra
    lb.Left = L: lb.Width = w: lb.Height = lb.Font.Size * 1.45: lb.Top = T + h / 2 - lb.Font.Size * 0.74
    Set PzBotao = lb
End Function

Private Sub PnzAbrir()
    Dim FW As Single, FH As Single, M As Single, LW As Single, RX As Single, RW As Single, rh As Single
    Dim y As Single, c1 As Single, c2 As Single, hC1 As Single, hC2 As Single, hP As Single, hL As Single, yB As Single
    Dim p() As String, temCfg As Boolean, w As Double, h As Double, im As Object
    On Error Resume Next
    If Not pnzFr Is Nothing Then Exit Sub
    PnzMedida w, h
    mPnzBusy = True
    FW = Me.InsideWidth: FH = Me.InsideHeight - BANDA
    Set pnzFr = Me.Controls.Add("Forms.Frame.1", "pnzFr", True)
    With pnzFr
        .Caption = "": .BorderStyle = 0: .SpecialEffect = 0: .BackColor = &HE4E4E4
        .Left = 0: .Top = BANDA: .Width = FW: .Height = FH
        .ZOrder 0
    End With
    Set im = CtlN("tit_barra"): If Not im Is Nothing Then im.Caption = "Objeto  " & ChrW(183) & "  " & PnzTexto()

    temCfg = (Len(PainelCfg) > 0)
    If temCfg Then p = Split(PainelCfg, "|")
    M = 16: LW = FW * 0.42: If LW > 420 Then LW = 420
    RX = M + LW + 14: RW = FW - RX - M
    rh = (FH - 2 * M - 14 - 60 - 2 * 52) / 15: If rh > 30 Then rh = 30
    If rh < 22 Then rh = 22
    c1 = M + 18: c2 = c1 + 150

    ' ---- PAINEIS ----  (12/12 02:37, Pedro: as duas maneiras mais claras, cada uma com a sua caixa na mesma linha)
    hC1 = 46 + 4 * rh + 8
    PzCartao "pzK1", M, M, LW, hC1
    PzTitulo "pzT1", "PAIN" & ChrW(201) & "IS", M + LW / 2, M + 10
    y = M + 46 + rh / 2
    Set pzOptA = PzOpt("pzOptA", "Medida do painel", c1, y, 160, True, "pzModo")
    Set pzMax = PzTxt("pzMax", c2 + 20, y, 70, CStr(PNZ_MAX)): PzEtq "pzE1b", "mm  (todos iguais)", c2 + 96, y, 150: y = y + rh
    Set pzOptP = PzOpt("pzOptP", "Dividir em", c1, y, 160, False, "pzModo")
    Set pzCols = PzTxt("pzCols", c2 + 20, y, 70, "1"): PzEtq "pzE2b", "pain" & ChrW(233) & "is iguais", c2 + 96, y, 150: y = y + rh
    Set pzRows = PzTxt("pzRows", c2 + 20, y, 70, "1"): pzRows.Visible = False      ' a quantidade vai sempre em pzCols
    PzEtq "pzE0", "Pain" & ChrW(233) & "is", c1, y, 145
    Set pzAlto = PzOpt("pzAlto", "Ao alto", c2 + 20, y, 95, True, "pzSent")
    Set pzDeit = PzOpt("pzDeit", "Deitados", c2 + 125, y, 110, False, "pzSent"): y = y + rh
    Set pzIgual = PzChk("pzIgual", "", c1, y, 10, False): pzIgual.Visible = False
    Set pzPw = PzTxt("pzPw", c1, y, 10, ""): pzPw.Visible = False
    Set pzPh = PzTxt("pzPh", c1, y, 10, ""): pzPh.Visible = False
    Set pzRodar = PzChk("pzRodar", "Rodar 180" & ChrW(176) & " pain" & ChrW(233) & "is alternados", c1, y, LW - 40, False)

    ' ---- SOBREPOSICAO E MARCAS ----
    y = M + hC1 + 14
    hC2 = 46 + 10 * rh + 8
    PzCartao "pzK2", M, y, LW, hC2
    PzTitulo "pzT2", "SOBREPOSI" & ChrW(199) & ChrW(195) & "O E MARCAS", M + LW / 2, y + 10
    y = y + 46 + rh / 2
    PzEtq "pzE5", "Sobreposi" & ChrW(231) & ChrW(227) & "o", c1, y, 145
    Set pzSob = PzTxt("pzSob", c2, y, 70, "20"): PzEtq "pzE5b", "mm", c2 + 76, y, 30: y = y + rh
    ' 12/12 02:40 (Pedro): o bleed da janela Objeto fica a volta toda MENOS na sobreposicao; ai no maximo 3 mm
    PzEtq "pzE5c", "Bleed na sobrep.", c1, y, 145
    Set pzBlSob = PzTxt("pzBlSob", c2, y, 70, "0"): PzEtq "pzE5d", "mm  (m" & ChrW(225) & "x. 3)", c2 + 76, y, 120: y = y + rh
    Set pzMarcas = PzChk("pzMarcas", "Marcas de corte", c1, y, LW - 40, True): y = y + rh
    Set pzGuia = PzChk("pzGuia", "Guia de sobreposi" & ChrW(231) & ChrW(227) & "o", c1, y, LW - 40, True): y = y + rh
    Set pzLinhas = PzChk("pzLinhas", "Linhas de acabamento", c1, y, LW - 40, False): y = y + rh
    Set pzGuiaM = PzChk("pzGuiaM", "Guia de marcas de sobreposi" & ChrW(231) & ChrW(227) & "o", c1, y, LW - 40, False): y = y + rh
    Set pzNum = PzChk("pzNum", "Numerar pain" & ChrW(233) & "is (F1-C1, F1-C2...)", c1, y, LW - 40, True): y = y + rh
    PzEtq "pzE6", "Tamanho da marca", c1, y, 145
    Set pzGrande = PzOpt("pzGrande", "Grande", c2, y, 90, True, "pzMarca")
    Set pzPeq = PzOpt("pzPeq", "Pequeno", c2 + 100, y, 100, False, "pzMarca"): y = y + rh
    PzEtq "pzE7", "Cor da marca", c1, y, 145
    Set pzCor = pnzFr.Controls.Add("Forms.ComboBox.1", "pzCor", True)
    With pzCor
        .Left = c2: .Width = 130: .Height = 24: .Top = y - 12: .Style = fmStyleDropDownList
        .Font.Name = "Segoe UI": .Font.Size = TAM_LETRA + 0.5
        .AddItem "Preto": .AddItem "Magenta": .AddItem "Cyan": .AddItem "Registo": .ListIndex = 0
        .BorderStyle = 1: .BorderColor = &HC8C8C8: .SpecialEffect = 0
    End With

    ' ---- PREVIEW ----
    yB = FH - M - 46
    hP = (yB - 14 - M - 14) * 0.55
    hL = (yB - 14 - M - 14) - hP
    PzCartao "pzK3", RX, M, RW, hP
    Set pzTitPrev = PzTitulo("pzT3", "PREVIEW  " & ChrW(183) & "  " & Format(w, "0") & " x " & Format(h, "0") & " mm", RX + RW / 2, M + 10)
    Set pzImg = pnzFr.Controls.Add("Forms.Image.1", "pzImg", True)
    pzImg.BorderStyle = 0: pzImg.BackStyle = 0: pzImg.PictureSizeMode = 1
    If Len(mPnzPrev) > 0 Then pzImg.Picture = LoadPicture(mPnzPrev)
    pzImg.Tag = RX + 24 & "|" & M + 50 & "|" & RW - 44 & "|" & hP - 76
    Set pzZoomB = PzBotao("pzZoomB", "Zoom", RX + RW - 20 - 90, M + 10, 90, 30, &H0&, &HC7FF&)   ' 12/12: ver as miras
    Set pzAviso = PzEtq("pzAviso", "", RX + 20, M + hP - 14, RW - 36)
    pzAviso.TextAlign = fmTextAlignCenter: pzAviso.Font.Size = TAM_LETRA - 0.5: pzAviso.ForeColor = &H1A1A1A
    pzAviso.WordWrap = True: pzAviso.Height = 40: pzAviso.Top = M + hP - 46

    ' ---- LISTA ----
    PzCartao "pzK4", RX, M + hP + 14, RW, hL
    Set pzTitLst = PzTitulo("pzT4", "LISTA DE PAIN" & ChrW(201) & "IS", RX + RW / 2, M + hP + 24)
    Set pzLst = pnzFr.Controls.Add("Forms.ListBox.1", "pzLst", True)
    With pzLst
        .Left = RX + 18: .Top = M + hP + 14 + 48 + 22: .Width = RW - 32: .Height = hL - 62 - 22
        .Font.Name = "Segoe UI": .Font.Size = TAM_LETRA + 0.5
        .ColumnCount = 4: .ColumnHeads = False
        .ColumnWidths = CStr(Int(.Width * 0.2)) & ";" & CStr(Int(.Width * 0.25)) & ";" & CStr(Int(.Width * 0.35)) & ";" & CStr(Int(.Width * 0.15))
        .BorderStyle = 1: .BorderColor = &HC8C8C8: .SpecialEffect = 0
        .ControlTipText = "Clique num painel para o imprimir ou n" & ChrW(227) & "o"
    End With
    ' 12/12 02:17 (Pedro): titulos das colunas (1330 e a LARGURA, 1497 a ALTURA)
    Dim lbH As MSForms.Label, xH As Single
    xH = pzLst.Left + 4
    Set lbH = PzEtq("pzH1", "Imprimir", xH, pzLst.Top - 11, pzLst.Width * 0.2, True): xH = xH + Int(pzLst.Width * 0.2)
    Set lbH = PzEtq("pzH2", "Painel", xH, pzLst.Top - 11, pzLst.Width * 0.25, True): xH = xH + Int(pzLst.Width * 0.25)
    Set lbH = PzEtq("pzH3", "Largura x Altura (mm)", xH, pzLst.Top - 11, pzLst.Width * 0.35, True): xH = xH + Int(pzLst.Width * 0.35)
    Set lbH = PzEtq("pzH4", "Rodar", xH, pzLst.Top - 11, pzLst.Width * 0.15, True)

    ' ---- BOTOES ----
    Set pzCanc = PzBotao("pzCanc", "Cancelar", FW - M - 2 * 150 - 10, yB + 4, 150, 40, &H0&, &HC7FF&)
    Set pzOk = PzBotao("pzOk", "Aplicar", FW - M - 150, yB + 4, 150, 40, &HC7FF&, &H0&)

    ' valores guardados
    If temCfg Then
        pzCols.Text = p(0): pzRows.Text = p(1): pzSob.Text = p(2): pzMax.Text = p(3)
        If Val(p(4)) > 0 Then pzPw.Text = p(4)
        If Val(p(5)) > 0 Then pzPh.Text = p(5)
        pzIgual.Value = False
        pzRodar.Value = (p(6) = "1"): pzMarcas.Value = (p(7) = "1"): pzGuia.Value = (p(8) = "1")
        pzLinhas.Value = (p(9) = "1"): pzGuiaM.Value = (p(10) = "1"): pzNum.Value = (p(11) = "1")
        pzGrande.Value = (p(12) = "1"): pzPeq.Value = (p(12) <> "1")
        pzCor.Value = p(13)
        mPnzMask = p(14)
        pzOptP.Value = (p(15) = "P"): pzOptA.Value = (p(15) <> "P")
        If UBound(p) >= 16 Then pzDeit.Value = (p(16) = "H"): pzAlto.Value = (p(16) <> "H")
        If UBound(p) >= 16 Then If p(16) = "H" Then pzCols.Text = p(1)
        If UBound(p) >= 17 Then pzBlSob.Text = p(17)
    Else
        mPnzMask = ""
    End If
    PzCaixas      ' 12/12 02:20: quadrados grandes como os do Bleed
    mPnzBusy = False
    PnzRecalc
End Sub

' faixas (posicao:tamanho) de uma medida total dividida em n paineis com sobreposicao
Private Sub PnzCalc(ByRef cols As Long, ByRef rows As Long, ByRef fx As String, ByRef fy As String)
    Dim w As Double, h As Double, sob As Double, mx As Double, pw As Double, ph As Double
    PnzMedida w, h
    sob = Val(Replace(pzSob.Text, ",", ".")): If sob < 0 Then sob = 0
    mx = Val(Replace(pzMax.Text, ",", ".")): If mx < sob + 50 Then mx = PNZ_MAX
    pw = 0: ph = 0
    If pzIgual.Value Then pw = Val(Replace(pzPw.Text, ",", ".")): ph = Val(Replace(pzPh.Text, ",", "."))
    If pw > 0 And pw <= sob Then pw = 0
    If ph > 0 And ph <= sob Then ph = 0
    If pzOptP.Value Then
        If pzDeit.Value Then rows = Val(pzCols.Text): cols = 1 Else cols = Val(pzCols.Text): rows = 1
    ElseIf pw > 0 Or ph > 0 Then
        cols = 1: rows = 1
    Else
        ' automatico (Pedro 12/12 02:06): ao alto = paineis em pe, cortes ao longo da largura; deitados = cortes ao
        ' longo da altura. Quantos paineis cabem com a largura maxima e todos com a MESMA medida.
        ' Ex.: parede 14000 x 1400, ao alto, max. 1300, sob. 20 -> 11 paineis de 1291 x 1400.
        cols = 1: rows = 1
        ' 12/12 02:36 (Pedro): "disse 1300 e nao aparece isso" - escolhe o numero de paineis cuja medida (todos iguais)
        ' fica MAIS PERTO da medida que ele escreveu (antes: nunca acima, e dava 1068 em vez de 1330 para 5260 mm)
        If pzDeit.Value Then
            rows = PnzMelhorN(h, mx, sob)
        Else
            cols = PnzMelhorN(w, mx, sob)
        End If
    End If
    If cols < 1 Then cols = 1
    If rows < 1 Then rows = 1
    If cols > 30 Then cols = 30
    If rows > 30 Then rows = 30
    fx = SangriaMiras.PnzFaixas(w, cols, sob, pw)
    fy = SangriaMiras.PnzFaixas(h, rows, sob, ph)
    cols = UBound(Split(fx, ";")) + 1: rows = UBound(Split(fy, ";")) + 1
End Sub

Private Sub PnzRecalc()
    Dim cols As Long, rows As Long, fx As String, fy As String, ax() As String, ay() As String
    Dim w As Double, h As Double, k As Double, L As Single, T As Single, aw As Single, ah As Single, iw As Single, ih As Single
    Dim r As Long, c As Long, n As Long, i As Long, lb As MSForms.Label, a() As String, b() As String, nm As String
    Dim rod As String, impr As String
    If mPnzBusy Or pnzFr Is Nothing Then Exit Sub
    On Error Resume Next
    mPnzBusy = True
    PnzCalc cols, rows, fx, fy
    If pzOptA.Value Then pzCols.Text = CStr(IIf(pzDeit.Value, rows, cols)): pzRows.Text = CStr(rows)
    pzCols.ForeColor = IIf(pzOptP.Value, &H1A1A1A, &H909090): pzMax.ForeColor = IIf(pzOptA.Value, &H1A1A1A, &H909090)
    pzPw.Enabled = pzIgual.Value: pzPh.Enabled = pzIgual.Value
    ax = Split(fx, ";"): ay = Split(fy, ";")
    n = cols * rows
    If Len(mPnzMask) <> n Then mPnzMask = String$(n, "1")
    ' preview: imagem do objeto e os paineis por cima
    PnzMedida w, h
    a = Split(pzImg.Tag, "|")
    L = Val(a(0)): T = Val(a(1)): aw = Val(a(2)): ah = Val(a(3))
    k = 0
    If w > 0 And h > 0 Then
        k = aw / w
        If h * k > ah Then k = ah / h
    End If
    iw = w * k: ih = h * k
    pzImg.Left = L + (aw - iw) / 2: pzImg.Top = T + (ah - ih) / 2: pzImg.Width = iw: pzImg.Height = ih
    For i = pnzFr.Controls.Count - 1 To 0 Step -1
        nm = pnzFr.Controls(i).Name
        If Left$(nm, 5) = "pzRet" Then pnzFr.Controls.Remove nm
    Next i
    pzLst.Clear
    i = 0
    For r = 1 To rows
        For c = 1 To cols
            i = i + 1
            a = Split(ax(c - 1), ":"): b = Split(ay(r - 1), ":")
            Set lb = pnzFr.Controls.Add("Forms.Label.1", "pzRet" & i, True)
            lb.BackStyle = 0: lb.BorderStyle = 1: lb.BorderColor = &H7E00E6
            lb.Left = pzImg.Left + Val(a(0)) * k: lb.Width = Val(a(1)) * k
            lb.Top = pzImg.Top + Val(b(0)) * k: lb.Height = Val(b(1)) * k
            lb.Caption = "F" & r & "-C" & c: lb.TextAlign = fmTextAlignCenter
            lb.Font.Name = "Segoe UI": lb.Font.Bold = True: lb.Font.Size = TAM_LETRA + 0.5
            If Mid$(mPnzMask, i, 1) = "0" Then lb.ForeColor = &HA0A0A0: lb.BorderColor = &HA0A0A0 Else lb.ForeColor = &H0&
            lb.ZOrder 0
            If Mid$(mPnzMask, i, 1) = "1" Then impr = "Sim" Else impr = "N" & ChrW(227) & "o"
            If pzRodar.Value And (i Mod 2 = 0) Then rod = "Sim" Else rod = "N" & ChrW(227) & "o"
            pzLst.AddItem impr
            pzLst.List(pzLst.ListCount - 1, 1) = "F" & r & "-C" & c
            pzLst.List(pzLst.ListCount - 1, 2) = Format(Val(a(1)), "0") & " x " & Format(Val(b(1)), "0")
            pzLst.List(pzLst.ListCount - 1, 3) = rod
        Next c
    Next r
    mPnzN = n
    pzTitLst.Caption = "LISTA DE PAIN" & ChrW(201) & "IS (" & n & ")"
    a = Split(ax(0), ":"): b = Split(ay(0), ":")
    If n = 1 Then
        pzAviso.Caption = "Cabe na largura m" & ChrW(225) & "xima sem pain" & ChrW(233) & "is."
    Else
        pzAviso.Caption = IIf(pzDeit.Value, "Deitados: ", "Ao alto: ") & n & " pain" & ChrW(233) & "is de " & _
            Format(Val(a(1)), "0") & " x " & Format(Val(b(1)), "0") & " mm (sobreposi" & ChrW(231) & ChrW(227) & "o " & pzSob.Text & " mm)" & _
            vbCrLf & PnzSugestoes(IIf(pzDeit.Value, h, w), IIf(pzDeit.Value, rows, cols), Val(Replace(pzSob.Text, ",", ".")))
    End If
    PzSyncCx
    mPnzBusy = False
End Sub

' 12/12 02:27 (Pedro): aconselhar outras medidas iguais (um painel a menos / a mais), para ele escolher
Private Function PnzSugestoes(ByVal total As Double, ByVal n As Long, ByVal sob As Double) As String
    Dim t As String, nn As Long
    For nn = n - 1 To n + 1 Step 2
        If nn >= 2 Then t = t & IIf(Len(t) > 0, "   " & ChrW(183) & "   ", "") & nn & " de " & Format((total + (nn - 1) * sob) / nn, "0") & " mm"
    Next nn
    If Len(t) > 0 Then PnzSugestoes = "Outras medidas iguais: " & t
End Function

' numero de paineis iguais com a medida mais perto da pedida (sem passar de 1520 mm: rolo de 1,58 m com miras)
Private Function PnzMelhorN(ByVal total As Double, ByVal alvo As Double, ByVal sob As Double) As Long
    Dim n As Long, best As Long, d As Double, bd As Double, wd As Double
    best = 1: bd = 1E+30
    For n = 1 To 40
        wd = (total + (n - 1) * sob) / n
        If wd <= 1520 Or n = 40 Then
            d = Abs(wd - alvo)
            If d < bd Then bd = d: best = n
        End If
    Next n
    PnzMelhorN = best
End Function

Private Function PnzBlSobVal() As String
    Dim v As Double
    On Error Resume Next
    v = Val(Replace(pzBlSob.Text, ",", "."))
    If v < 0 Then v = 0
    If v > 3 Then v = 3
    PnzBlSobVal = Replace(CStr(v), ",", ".")
End Function

Private Sub pzOptA_Click(): PnzRecalc: End Sub
Private Sub pzOptP_Click(): PnzRecalc: End Sub
Private Sub pzAlto_Click(): PnzRecalc: End Sub
Private Sub pzDeit_Click(): PnzRecalc: End Sub
' 12/12 02:36 (Pedro): escrever a medida passa logo para "Pela medida"; escrever colunas/filas passa para "Dividir"
Private Sub pzRows_Change()
    If mPnzBusy Then Exit Sub
    If Not pzOptP.Value Then pzOptP.Value = True Else PnzRecalc
End Sub
Private Sub pzCols_Change()
    If mPnzBusy Then Exit Sub
    If Not pzOptP.Value Then pzOptP.Value = True Else PnzRecalc
End Sub
Private Sub pzMax_Change()
    If mPnzBusy Then Exit Sub
    If Not pzOptA.Value Then pzOptA.Value = True Else PnzRecalc
End Sub
Private Sub pzSob_Change(): PnzRecalc: End Sub
Private Sub pzIgual_Click(): PnzRecalc: End Sub
Private Sub pzPw_Change(): PnzRecalc: End Sub
Private Sub pzPh_Change(): PnzRecalc: End Sub
Private Sub pzRodar_Click(): PnzRecalc: End Sub

Private Sub pzLst_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    Dim i As Long
    On Error Resume Next
    If mPnzBusy Then Exit Sub
    i = pzLst.ListIndex + 1
    If i < 1 Or i > Len(mPnzMask) Then Exit Sub
    If Mid$(mPnzMask, i, 1) = "1" Then Mid$(mPnzMask, i, 1) = "0" Else Mid$(mPnzMask, i, 1) = "1"
    PnzRecalc
    pzLst.ListIndex = i - 1
End Sub

Private Sub pzCanc_Click()
    PnzFechar
End Sub

Private Sub pzOk_Click()
    Dim cols As Long, rows As Long, fx As String, fy As String, cfg As String, pw As String, ph As String
    On Error Resume Next
    PnzCalc cols, rows, fx, fy
    If cols * rows <= 1 Or InStr(mPnzMask, "1") = 0 Then
        PainelCfg = ""
    Else
        pw = "0": ph = "0"
        If pzIgual.Value Then pw = CStr(Val(Replace(pzPw.Text, ",", "."))): ph = CStr(Val(Replace(pzPh.Text, ",", ".")))
        cfg = cols & "|" & rows & "|" & Val(Replace(pzSob.Text, ",", ".")) & "|" & Val(Replace(pzMax.Text, ",", ".")) & "|" & pw & "|" & ph & "|" & _
              IIf(pzRodar.Value, "1", "0") & "|" & IIf(pzMarcas.Value, "1", "0") & "|" & IIf(pzGuia.Value, "1", "0") & "|" & _
              IIf(pzLinhas.Value, "1", "0") & "|" & IIf(pzGuiaM.Value, "1", "0") & "|" & IIf(pzNum.Value, "1", "0") & "|" & _
              IIf(pzGrande.Value, "1", "0") & "|" & pzCor.Value & "|" & mPnzMask & "|" & IIf(pzOptP.Value, "P", "A") & "|" & IIf(pzDeit.Value, "H", "V") & "|" & PnzBlSobVal()
        PainelCfg = cfg
    End If
    PnzFechar
    PnzLegenda
End Sub

Private Sub PnzFechar()
    Dim im As Object
    On Error Resume Next
    Set pzOptA = Nothing: Set pzOptP = Nothing: Set pzAlto = Nothing: Set pzDeit = Nothing: Set pzRows = Nothing: Set pzCols = Nothing: Set pzMax = Nothing
    Set pzIgual = Nothing: Set pzPw = Nothing: Set pzPh = Nothing: Set pzRodar = Nothing: Set pzSob = Nothing
    Set pzBlSob = Nothing
    Set pzLst = Nothing: Set pzOk = Nothing: Set pzCanc = Nothing: Set pzImg = Nothing: Set pzZoomB = Nothing: Set pzZoomX = Nothing: Set pzZc = Nothing
    Dim iq As Long
    For iq = 1 To 16: Set mPzA(iq) = Nothing: Set mPzB(iq) = Nothing: Next iq
    mPzN = 0
    Set pzQ1 = Nothing: Set pzQ2 = Nothing: Set pzQ3 = Nothing: Set pzQ4 = Nothing: Set pzQ5 = Nothing: Set pzQ6 = Nothing: Set pzQ7 = Nothing: Set pzQ8 = Nothing
    Set pzQ9 = Nothing: Set pzQ10 = Nothing: Set pzQ11 = Nothing: Set pzQ12 = Nothing: Set pzQ13 = Nothing: Set pzQ14 = Nothing: Set pzQ15 = Nothing: Set pzQ16 = Nothing
    Me.Controls.Remove "pnzFr"
    Set pnzFr = Nothing
    Set im = CtlN("tit_barra"): If Not im Is Nothing Then im.Caption = "Objeto"
End Sub

' ---------- 12/12 02:20 (Pedro): quadrados grandes iguais aos do Bleed, no menu dos paineis ----------
Private Sub PzCaixas()
    Const S As Single = 20
    Dim c As Object, bx As MSForms.Label, ct As MSForms.Label, n As Long
    On Error Resume Next
    mPzN = 0
    For Each c In pnzFr.Controls
        If (TypeName(c) = "CheckBox" Or TypeName(c) = "OptionButton") And c.Visible Then
            If n < 16 Then
                n = n + 1
                Set mPzA(n) = c
                c.Caption = "     " & LTrim$(c.Caption)
                Set bx = pnzFr.Controls.Add("Forms.Label.1", "pzQb" & n, True)
                bx.Left = c.Left: bx.Top = c.Top + (c.Height - S) / 2: bx.Width = S: bx.Height = S
                bx.BackStyle = 1: bx.BackColor = &HFFFFFF
                bx.BorderStyle = 1: bx.BorderColor = &H808080: bx.SpecialEffect = 0
                bx.Font.Name = "Segoe UI Symbol": bx.Font.Size = 14: bx.TextAlign = 2: bx.Caption = ""
                Set mPzB(n) = bx
                Set ct = pnzFr.Controls.Add("Forms.Label.1", "pzQc" & n, True)
                ct.Left = c.Left: ct.Top = c.Top: ct.Width = c.Width: ct.Height = c.Height
                ct.BackStyle = 0: ct.BorderStyle = 0: ct.Caption = ""
                bx.ZOrder 0: ct.ZOrder 0
                Select Case n
                Case 1: Set pzQ1 = ct
                Case 2: Set pzQ2 = ct
                Case 3: Set pzQ3 = ct
                Case 4: Set pzQ4 = ct
                Case 5: Set pzQ5 = ct
                Case 6: Set pzQ6 = ct
                Case 7: Set pzQ7 = ct
                Case 8: Set pzQ8 = ct
                Case 9: Set pzQ9 = ct
                Case 10: Set pzQ10 = ct
                Case 11: Set pzQ11 = ct
                Case 12: Set pzQ12 = ct
                Case 13: Set pzQ13 = ct
                Case 14: Set pzQ14 = ct
                Case 15: Set pzQ15 = ct
                Case 16: Set pzQ16 = ct
                End Select
            End If
        End If
    Next c
    mPzN = n
    PzSyncCx
End Sub

Private Sub PzSyncCx()
    Dim i As Long, a As Object, cap As String
    On Error Resume Next
    For i = 1 To mPzN
        Set a = mPzA(i)
        If a.Value Then
            If TypeName(a) = "OptionButton" Then cap = ChrW(&H25CF) Else cap = ChrW(&H2713)
        Else
            cap = ""
        End If
        If mPzB(i).Caption <> cap Then mPzB(i).Caption = cap
        If a.Enabled Then mPzB(i).ForeColor = &H1A1A1A: mPzB(i).BackColor = &HFFFFFF Else mPzB(i).ForeColor = &HA0A0A0: mPzB(i).BackColor = &HE8E8E8
    Next i
End Sub

Private Sub PzClicar(ByVal i As Long)
    Dim a As Object
    On Error Resume Next
    Set a = mPzA(i)
    If a Is Nothing Then Exit Sub
    If Not a.Enabled Then Exit Sub
    If TypeName(a) = "OptionButton" Then a.Value = True Else a.Value = Not a.Value
    PnzRecalc
    PzSyncCx
End Sub

Private Sub pzQ1_Click(): PzClicar 1: End Sub
Private Sub pzQ2_Click(): PzClicar 2: End Sub
Private Sub pzQ3_Click(): PzClicar 3: End Sub
Private Sub pzQ4_Click(): PzClicar 4: End Sub
Private Sub pzQ5_Click(): PzClicar 5: End Sub
Private Sub pzQ6_Click(): PzClicar 6: End Sub
Private Sub pzQ7_Click(): PzClicar 7: End Sub
Private Sub pzQ8_Click(): PzClicar 8: End Sub
Private Sub pzQ9_Click(): PzClicar 9: End Sub
Private Sub pzQ10_Click(): PzClicar 10: End Sub
Private Sub pzQ11_Click(): PzClicar 11: End Sub
Private Sub pzQ12_Click(): PzClicar 12: End Sub
Private Sub pzQ13_Click(): PzClicar 13: End Sub
Private Sub pzQ14_Click(): PzClicar 14: End Sub
Private Sub pzQ15_Click(): PzClicar 15: End Sub
Private Sub pzQ16_Click(): PzClicar 16: End Sub

' ---------- 12/12 02:20 (Pedro): ZOOM do preview - paineis separados, com as miras, como vao sair ----------
Private Sub pzZoomB_Click()
    PzZoomAbrir
End Sub

Private Sub pzZoomX_Click()
    On Error Resume Next
    Set pzZoomX = Nothing: Set pzZoomMais = Nothing: Set pzZoomMenos = Nothing: Set pzZoomL = Nothing: Set pzZc = Nothing
    pnzFr.Controls.Remove "pzZf"
End Sub

Private Function PzLinha(ByVal zf As Object, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single, ByVal cor As Long) As MSForms.Label
    Dim lb As MSForms.Label
    Set lb = zf.Controls.Add("Forms.Label.1")
    lb.Caption = "": lb.BorderStyle = 0: lb.BackStyle = 1: lb.BackColor = cor: lb.Enabled = False
    If w < 0.75 Then w = 0.75
    If h < 0.75 Then h = 0.75
    lb.Left = L: lb.Top = T: lb.Width = w: lb.Height = h
    Set PzLinha = lb
End Function

Private Sub PzZoomAbrir()
    Dim zf As MSForms.Frame, FW As Single, FH As Single, im As MSForms.Image, lb As MSForms.Label
    On Error Resume Next
    If pnzFr Is Nothing Then Exit Sub
    pnzFr.Controls.Remove "pzZf"
    mPzZ = 1
    FW = pnzFr.InsideWidth: FH = pnzFr.InsideHeight
    Set zf = pnzFr.Controls.Add("Forms.Frame.1", "pzZf", True)
    zf.Caption = "": zf.BorderStyle = 0: zf.SpecialEffect = 0: zf.BackColor = &HE4E4E4
    zf.Left = 0: zf.Top = 0: zf.Width = FW: zf.Height = FH
    zf.ZOrder 0
    Set im = zf.Controls.Add("Forms.Image.1", "pzZk", True)
    im.BorderStyle = 0: im.BackStyle = 0: im.PictureSizeMode = 1
    im.Left = 16: im.Top = 16: im.Width = FW - 32: im.Height = FH - 32
    im.Picture = LoadPicture(ImagemRedonda(FW - 32, FH - 32, 0, 0, 4, 4, 9, &HE4E4E4, &HFBFBFB, &HFBFBFB))
    Set lb = zf.Controls.Add("Forms.Label.1", "pzZt", True)
    lb.BackStyle = 0: lb.Font.Name = "Segoe UI": lb.Font.Size = TAM_LETRA + 0.5
    lb.Left = 36: lb.Width = FW - 36 - 3 * 170: lb.Height = 22: lb.Top = FH - 16 - 40
    Set pzZoomL = lb
    Set pzZoomMenos = PzBotaoEm(zf, "pzZm", ChrW(8722) & "  Afastar", FW - 36 - 3 * 150 - 20, FH - 16 - 52, 150, 40, &H0&, &HC7FF&)
    Set pzZoomMais = PzBotaoEm(zf, "pzZp", "+  Aproximar", FW - 36 - 2 * 150 - 10, FH - 16 - 52, 150, 40, &H0&, &HC7FF&)
    Set pzZoomX = PzBotaoEm(zf, "pzZx", "Voltar", FW - 36 - 150, FH - 16 - 52, 150, 40, &HC7FF&, &H0&)
    PzZoomDesenhar
End Sub

' arrastar a imagem com o rato (pan): a posicao do rato no ecra, convertida em pontos da janela
Private Sub pzZc_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    If Button <> 1 Then Exit Sub
    GetCursorPosPZ mPzP0
    mPzSL = pzZc.ScrollLeft: mPzST = pzZc.ScrollTop
    mPzArr = True
End Sub

Private Sub pzZc_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim pt As PONTO_MR, f As Single
    On Error Resume Next
    If Not mPzArr Or Button <> 1 Then Exit Sub
    GetCursorPosPZ pt
    f = 0.75 / (Me.Zoom / 100): If f <= 0 Then f = 0.75
    pzZc.ScrollLeft = mPzSL - (pt.x - mPzP0.x) * f
    pzZc.ScrollTop = mPzST - (pt.y - mPzP0.y) * f
End Sub

Private Sub pzZc_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mPzArr = False
End Sub

Private Sub pzZoomMais_Click()
    If mPzZ < 16 Then mPzZ = mPzZ * 2: PzZoomDesenhar
End Sub

Private Sub pzZoomMenos_Click()
    If mPzZ > 1 Then mPzZ = mPzZ / 2: PzZoomDesenhar
End Sub

' desenha os paineis separados (como vao sair) dentro de uma caixa com barras de deslocar; mPzZ = aproximacao
Private Sub PzZoomDesenhar()
    Dim zf As Object, zc As MSForms.Frame, FW As Single, FH As Single, cols As Long, rows As Long, fx As String, fy As String
    Dim ax() As String, ay() As String, a() As String, b() As String, w As Double, h As Double, sob As Double
    Dim mk As Double, O As Double, totW As Double, totH As Double, k As Double, aw As Single, ah As Single
    Dim x0 As Single, y0 As Single, r As Long, c As Long, i As Long, px As Single, py As Single, pw As Single, ph As Single
    Dim fr As MSForms.Frame, im As MSForms.Image, lb As MSForms.Label, cor As Long, m As Single, ox As Single, oy As Single
    Dim colX() As Double, rowY() As Double, gap As Double
    On Error Resume Next
    Set zf = pnzFr.Controls("pzZf")
    If zf Is Nothing Then Exit Sub
    zf.Controls.Remove "pzZc"
    PnzCalc cols, rows, fx, fy
    ax = Split(fx, ";"): ay = Split(fy, ";")
    PnzMedida w, h
    sob = Val(Replace(pzSob.Text, ",", "."))
    If pzGrande.Value Then mk = 15 Else mk = 8
    O = 2
    m = 0: If pzMarcas.Value Or pzGuiaM.Value Then m = O + mk
    gap = 30
    Select Case LCase$(pzCor.Value)
        Case "magenta": cor = &HFF00FF
        Case "cyan": cor = &HFFFF00
        Case Else: cor = &H0&
    End Select
    FW = zf.InsideWidth: FH = zf.InsideHeight
    aw = FW - 72: ah = FH - 36 - 80
    Set zc = zf.Controls.Add("Forms.Frame.1", "pzZc", True)
    zc.Caption = "": zc.BorderStyle = 0: zc.SpecialEffect = 0: zc.BackColor = &HFBFBFB
    zc.Left = 36: zc.Top = 30: zc.Width = aw: zc.Height = ah
    zc.MousePointer = fmMousePointerSizeAll
    Set pzZc = zc
    ReDim colX(1 To cols): ReDim rowY(1 To rows)
    totW = 0
    For c = 1 To cols
        a = Split(ax(c - 1), ":")
        colX(c) = totW + m
        totW = totW + Val(a(1)) + 2 * m + IIf(c < cols, gap, 0)
    Next c
    totH = 0
    For r = 1 To rows
        b = Split(ay(r - 1), ":")
        rowY(r) = totH + m
        totH = totH + Val(b(1)) + 2 * m + IIf(pzNum.Value, 30, 0) + IIf(r < rows, gap, 0)
    Next r
    If totW <= 0 Or totH <= 0 Then Exit Sub
    k = (aw - 40) / totW: If totH * k > ah - 40 Then k = (ah - 40) / totH
    k = k * mPzZ
    If mPzZ > 1 Then
        zc.ScrollBars = fmScrollBarsBoth
        zc.ScrollWidth = totW * k + 40: zc.ScrollHeight = totH * k + 40
        ox = 20: oy = 20
    Else
        zc.ScrollBars = fmScrollBarsNone
        ox = (aw - totW * k) / 2: oy = (ah - totH * k) / 2
    End If
    i = 0
    For r = 1 To rows
        For c = 1 To cols
            i = i + 1
            a = Split(ax(c - 1), ":"): b = Split(ay(r - 1), ":")
            px = Val(a(0)): py = Val(b(0)): pw = Val(a(1)): ph = Val(b(1))
            x0 = ox + colX(c) * k: y0 = oy + rowY(r) * k
            If Mid$(mPnzMask, i, 1) <> "0" Then
                Set fr = zc.Controls.Add("Forms.Frame.1", "pzZp" & i, True)
                fr.Caption = "": fr.BorderStyle = 0: fr.SpecialEffect = 0: fr.BackColor = &HFFFFFF
                fr.Left = x0: fr.Top = y0: fr.Width = pw * k: fr.Height = ph * k
                fr.Enabled = False         ' o rato passa para a caixa de baixo (arrastar)
                Set im = fr.Controls.Add("Forms.Image.1", "pzZi" & i, True)
                im.BorderStyle = 0: im.BackStyle = 0: im.PictureSizeMode = 1
                im.Picture = LoadPicture(mPnzPrev)
                im.Left = -px * k: im.Top = -py * k: im.Width = w * k: im.Height = h * k
                If pzLinhas.Value Then
                    PzLinha zc, x0, y0, pw * k, 1, cor: PzLinha zc, x0, y0 + ph * k - 1, pw * k, 1, cor
                    PzLinha zc, x0, y0, 1, ph * k, cor: PzLinha zc, x0 + pw * k - 1, y0, 1, ph * k, cor
                End If
                If pzMarcas.Value Then
                    PzLinha zc, x0 - (O + mk) * k, y0, mk * k, 1, cor
                    PzLinha zc, x0 + (pw + O) * k, y0, mk * k, 1, cor
                    PzLinha zc, x0 - (O + mk) * k, y0 + ph * k, mk * k, 1, cor
                    PzLinha zc, x0 + (pw + O) * k, y0 + ph * k, mk * k, 1, cor
                    PzLinha zc, x0, y0 - (O + mk) * k, 1, mk * k, cor
                    PzLinha zc, x0 + pw * k, y0 - (O + mk) * k, 1, mk * k, cor
                    PzLinha zc, x0, y0 + (ph + O) * k, 1, mk * k, cor
                    PzLinha zc, x0 + pw * k, y0 + (ph + O) * k, 1, mk * k, cor
                End If
                If pzGuia.Value And sob > 0 Then
                    If c > 1 Then PzLinha zc, x0 + sob * k, y0, 1, ph * k, &H7E00E6
                    If c < cols Then PzLinha zc, x0 + (pw - sob) * k, y0, 1, ph * k, &H7E00E6
                    If r > 1 Then PzLinha zc, x0, y0 + sob * k, pw * k, 1, &H7E00E6
                    If r < rows Then PzLinha zc, x0, y0 + (ph - sob) * k, pw * k, 1, &H7E00E6
                End If
                If pzGuiaM.Value And sob > 0 Then
                    If c > 1 Then PzLinha zc, x0 + sob * k, y0 - (O + mk) * k, 1, mk * k, cor: PzLinha zc, x0 + sob * k, y0 + (ph + O) * k, 1, mk * k, cor
                    If c < cols Then PzLinha zc, x0 + (pw - sob) * k, y0 - (O + mk) * k, 1, mk * k, cor: PzLinha zc, x0 + (pw - sob) * k, y0 + (ph + O) * k, 1, mk * k, cor
                End If
                If pzNum.Value Then
                    Set lb = zc.Controls.Add("Forms.Label.1")
                    lb.BackStyle = 0: lb.Caption = "F" & r & "-C" & c & "   " & Format(pw, "0") & " x " & Format(ph, "0") & " mm"
                    lb.Font.Name = "Segoe UI": lb.Font.Size = TAM_LETRA - 1.5: lb.Font.Bold = True: lb.ForeColor = &H1A1A1A
                    lb.Left = x0: lb.Width = 220: lb.Height = 16
                    lb.Top = y0 + (ph + m) * k + 2
                End If
            End If
        Next c
    Next r
    If Not pzZoomL Is Nothing Then pzZoomL.Caption = "Pain" & ChrW(233) & "is como v" & ChrW(227) & "o sair  " & ChrW(183) & "  miras de " & Format(mk, "0") & " mm  " & ChrW(183) & "  zoom " & mPzZ & "x  " & ChrW(183) & "  arraste com o rato para mover"
End Sub

Private Function PzBotaoEm(ByVal ct As Object, ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single, ByVal fundo As Long, ByVal letra As Long) As MSForms.Label
    Dim f As String, im As MSForms.Image, lb As MSForms.Label
    On Error Resume Next
    f = ImagemRedonda(w, h, 0, 0, 0, 0, 12, &HFBFBFB, fundo, fundo)
    Set im = ct.Controls.Add("Forms.Image.1", "pil_" & nome, True)
    im.Left = L: im.Top = T: im.Width = w: im.Height = h
    im.BorderStyle = 0: im.BackStyle = 0: im.PictureSizeMode = 1
    If Len(f) > 0 Then im.Picture = LoadPicture(f)
    Set lb = ct.Controls.Add("Forms.Label.1", nome, True)
    lb.Caption = cap: lb.BackStyle = 0: lb.TextAlign = fmTextAlignCenter
    lb.Font.Name = "Segoe UI": lb.Font.Size = TAM_LETRA + 1.5: lb.Font.Bold = True: lb.ForeColor = letra
    lb.Left = L: lb.Width = w: lb.Height = lb.Font.Size * 1.45: lb.Top = T + h / 2 - lb.Font.Size * 0.74
    Set PzBotaoEm = lb
End Function
