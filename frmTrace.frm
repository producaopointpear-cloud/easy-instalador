VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmTrace 
   Caption         =   "Trace"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   StartUpPosition =   0  'Manual
End
Attribute VB_Name = "frmTrace"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'==========================================================================
' Janela do Trace: o preview e feito no proprio Corel (linha magenta + quadrados azuis nos nos).
' Mover o controlo: menos nos <-> mais nos. Aplicar usa esta tolerancia no contorno.
'==========================================================================
Private Const TOLMAX As Double = 3        ' mm: poucos nos
Private Const TOLMIN As Double = 0.05     ' mm: muitos nos
Private Const PASSOS As Long = 40
Private Const FUNDO_JAN As Long = &HE4E4E4     ' fundo igual as outras janelas
Private Const ZOOM_JAN As Single = 100         ' 100: com 78 a janela ficava mais estreita que o conteudo (o Corel desenha-o a 100%) e cortava o lado direito

Private WithEvents sbNos As MSForms.ScrollBar
Private WithEvents btnMenos As MSForms.Label
Private WithEvents btnMais As MSForms.Label
Private WithEvents btnOk As MSForms.Label
Private WithEvents btnCancelar As MSForms.Label
Private WithEvents btnEditar As MSForms.Label
Private WithEvents btnReduzir As MSForms.Label
Private WithEvents btnCurva As MSForms.Label
Private WithEvents btnReta As MSForms.Label
Private WithEvents btnSuave As MSForms.Label
Private WithEvents btnSimetrico As MSForms.Label
Private WithEvents btnBico As MSForms.Label
Private WithEvents mTitF As MSForms.Label
Private WithEvents mTit As MSForms.Label
Private WithEvents mTitX As MSForms.Label
Private mEstilo As Boolean
Private mHCont As Single      ' altura do conteudo (unidades dos controlos), para acertar a altura da janela
Private WithEvents txtDist As MSForms.TextBox
Private lblNos As MSForms.Label, lblTol As MSForms.Label, lblEstado As MSForms.Label

Private mSrc As Shape
Private mPedirDist As Boolean
Private mAtivou As Boolean, mBusy As Boolean, mPronto As Boolean, mModoVer As Boolean

Public Aceite As Boolean
Public Cancelou As Boolean    ' so o botao Cancelar poe isto a True (o X fecha sem desfazer nada)
Private mRed As Long          ' quantas vezes se carregou em "Reduzir nos" na edicao manual
Public Manual As Boolean      ' True: o utilizador vai editar/editou os nos a mao (a curva do Corel e o contorno final)
Public Lead As Double
Public Tol As Double

Private Function Etiq(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal T As Single, _
                      ByVal w As Single, ByVal h As Single, ByVal tam As Single, ByVal neg As Boolean) As MSForms.Label
    Dim lb As MSForms.Label
    Set lb = Me.Controls.Add("Forms.Label.1", nome, True)
    lb.Left = L: lb.Top = T: lb.Width = w: lb.Height = h: lb.Caption = cap
    lb.Font.Name = "Segoe UI": lb.Font.Size = tam: lb.Font.Bold = neg: lb.WordWrap = True
    Set Etiq = lb
End Function

' Botao: retangulo amarelo arredondado com sombra, SEM friso, e o texto preto por cima (igual as outras janelas)
Private Function Botao(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal T As Single, ByVal w As Single) As MSForms.Label
    Const H As Single = 24
    Const AMARELO As Long = &HC7FF&
    Dim b As MSForms.Label, im As MSForms.Image, f As String
    On Error Resume Next
    f = ImagemRedonda(w + 4, H + 4, 0, 0, 4, 4, 7, FUNDO_JAN, AMARELO, AMARELO)
    If Len(f) > 0 Then Set im = NovaImagem("fx_" & nome, L, T, w + 4, H + 4, f)
    Set b = Me.Controls.Add("Forms.Label.1", nome, True)
    b.Left = L: b.Top = T + 4: b.Width = w: b.Height = H - 7
    b.Caption = cap
    b.Font.Name = "Segoe UI": b.Font.Size = 9: b.Font.Bold = True
    b.ForeColor = &H0&: b.TextAlign = fmTextAlignCenter
    b.BorderStyle = 0: b.SpecialEffect = 0
    If im Is Nothing Then
        b.BackStyle = 1: b.BackColor = AMARELO
    Else
        b.BackStyle = 0
    End If
    Set Botao = b
End Function

' Faixa amarela pequena no topo, com o titulo a preto e a cruz (a barra do Windows e escondida por BarraCortar)
Private Sub BarraPropria(ByVal titulo As String)
    Const BH As Single = 20
    Const LW As Single = 330
    Dim c As Object, lf As MSForms.Label, lb As MSForms.Label, lx As MSForms.Label
    On Error Resume Next
    For Each c In Me.Controls
        c.Top = c.Top + BH + 2
    Next c
    Set lf = Me.Controls.Add("Forms.Label.1", "tit_fundo", True)
    lf.Left = 0: lf.Top = 0: lf.Width = LW: lf.Height = BH
    lf.BackStyle = 1: lf.BackColor = &HC7FF&: lf.BorderStyle = 0: lf.SpecialEffect = 0: lf.Caption = ""
    Set lb = Me.Controls.Add("Forms.Label.1", "tit_barra", True)
    lb.Left = 8: lb.Top = 3: lb.Width = LW - 36: lb.Height = 15
    lb.BackStyle = 0: lb.ForeColor = &H0&: lb.Caption = titulo
    lb.Font.Name = "Segoe UI": lb.Font.Size = 8: lb.Font.Bold = True
    Set lx = Me.Controls.Add("Forms.Label.1", "tit_x", True)
    lx.Left = LW - 26: lx.Top = 2: lx.Width = 18: lx.Height = 16
    lx.BackStyle = 0: lx.ForeColor = &H0&: lx.Caption = ChrW(&H2715)
    lx.Font.Name = "Segoe UI Symbol": lx.Font.Size = 9: lx.Font.Bold = True
    lx.TextAlign = 2: lx.ControlTipText = "Fechar"
    Set mTitF = lf: Set mTit = lb: Set mTitX = lx
    lb.ZOrder 0: lx.ZOrder 0
End Sub

' tamanho final da janela (pequena) a partir da altura do conteudo, em unidades dos controlos.
' A altura certa so se consegue com a janela ja aberta (InsideHeight), por isso repete-se em EstiloJanela.
Private Sub Tamanho(ByVal hConteudo As Single)
    On Error Resume Next
    mHCont = hConteudo
    Me.BackColor = FUNDO_JAN
    Me.Zoom = ZOOM_JAN
    Me.Width = 330 * ZOOM_JAN / 100 + 12
    Me.Height = hConteudo * ZOOM_JAN / 100 + 40
    Acertar
End Sub

Private Sub Acertar()
    On Error Resume Next
    If mHCont <= 0 Then Exit Sub
    If Me.InsideHeight > 20 Then Me.Height = Me.Height - Me.InsideHeight + mHCont * ZOOM_JAN / 100 + 70
    If Me.InsideWidth > 20 Then Me.Width = Me.Width - Me.InsideWidth + 330 * ZOOM_JAN / 100
End Sub

' --- barra de titulo propria: arrastar e fechar ---
Private Sub mTitF_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then SangriaMiras.BarraArrastar Me
End Sub
Private Sub mTit_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then SangriaMiras.BarraArrastar Me
End Sub
Private Sub mTitX_Click()
    SangriaMiras.BarraFechar Me
End Sub

Private Function TolDe(ByVal p As Long) As Double
    TolDe = Round(TOLMAX * (TOLMIN / TOLMAX) ^ (p / PASSOS), 2)
    If TolDe < TOLMIN Then TolDe = TOLMIN
End Function

Private Function PosDe(ByVal t As Double) As Long
    Dim p As Double
    If t < TOLMIN Then t = TOLMIN
    If t > TOLMAX Then t = TOLMAX
    p = PASSOS * Log(t / TOLMAX) / Log(TOLMIN / TOLMAX)
    PosDe = CLng(p)
    If PosDe < 0 Then PosDe = 0
    If PosDe > PASSOS Then PosDe = PASSOS
End Function

Public Sub Preparar(ByVal src As Shape, ByVal pLead As Double, ByVal pTol As Double, ByVal pedirDist As Boolean)
    Dim y As Single, nos As String, tolr As String, dist As String
    nos = "n" & ChrW(243) & "s": tolr = "Toler" & ChrW(226) & "ncia": dist = "Dist" & ChrW(226) & "ncia"
    Set mSrc = src: mPedirDist = pedirDist: Lead = pLead: Tol = pTol
    If Tol <= 0 Then Tol = 0.35
    Me.Caption = "Trace - contorno da imagem"
    Me.StartUpPosition = 0

    Etiq "lblTit", "Contorno autom" & ChrW(225) & "tico da imagem", 14, 8, 280, 20, 11, True
    Set lblNos = Etiq("lblNos", "N" & ChrW(243) & "s: -", 14, 30, 280, 28, 18, True)
    Set lblTol = Etiq("lblTol", tolr & ": " & Tol & " mm", 14, 62, 280, 18, 9, False)

    Set sbNos = Me.Controls.Add("Forms.ScrollBar.1", "sbNos", True)
    sbNos.Left = 14: sbNos.Top = 86: sbNos.Width = 270: sbNos.Height = 20
    sbNos.Min = 0: sbNos.Max = PASSOS: sbNos.SmallChange = 1: sbNos.LargeChange = 4
    mBusy = True
    sbNos.Value = PosDe(Tol)
    mBusy = False
    Etiq "lblMenos", "menos " & nos, 14, 108, 100, 16, 8, False
    Dim lbm As MSForms.Label
    Set lbm = Etiq("lblMais", "mais " & nos, 184, 108, 100, 16, 8, False)
    lbm.TextAlign = fmTextAlignRight

    Set btnMenos = Botao("btnMenos", "- " & nos, 14, 130, 90)
    Set btnMais = Botao("btnMais", "+ " & nos, 194, 130, 90)
    Set btnEditar = Botao("btnEditar", "Editar n" & ChrW(243) & "s " & ChrW(224) & " m" & ChrW(227) & "o", 14, 164, 130)
    Set btnReduzir = Botao("btnReduzir", "Reduzir n" & ChrW(243) & "s", 154, 164, 130)
    Set btnCurva = Botao("btnCurva", "Curva", 14, 198, 130)
    Set btnReta = Botao("btnReta", "Reta", 154, 198, 130)
    btnCurva.ControlTipText = "Passa o segmento a curva (clique depois no segmento). Fica cinzento se o segmento escolhido j" & ChrW(225) & " for curva."
    btnReta.ControlTipText = "Passa o segmento a reta (clique depois no segmento). Fica cinzento se o segmento escolhido j" & ChrW(225) & " for reta."
    Set btnSuave = Botao("btnSuave", "N" & ChrW(243) & " suave", 14, 232, 84)
    Set btnSimetrico = Botao("btnSimetrico", "Sim" & ChrW(233) & "trico", 107, 232, 84)
    Set btnBico = Botao("btnBico", "Em bico", 200, 232, 84)
    btnSuave.ControlTipText = "Smooth: a curva passa pelo n" & ChrW(243) & " sem canto (clique no n" & ChrW(243) & ")"
    btnSimetrico.ControlTipText = "Symmetrical: suave e com as duas alavancas iguais (clique no n" & ChrW(243) & ")"
    btnBico.ControlTipText = "Cusp: o n" & ChrW(243) & " pode fazer canto (clique no n" & ChrW(243) & ")"
    y = 266
    If pedirDist Then
        Etiq "lblDist", dist & " (mm):", 14, y + 3, 100, 18, 10, False
        Set txtDist = Me.Controls.Add("Forms.TextBox.1", "txtDist", True)
        txtDist.Left = 120: txtDist.Top = y: txtDist.Width = 60: txtDist.Height = 22
        txtDist.Font.Name = "Segoe UI": txtDist.Font.Size = 10
        txtDist.Text = Replace(CStr(Lead), ",", ".")
        txtDist.ControlTipText = "Dist" & ChrW(226) & "ncia da linha " & ChrW(224) & " imagem (positivo = para fora, negativo = para dentro)"
        y = y + 30
    End If
    Set lblEstado = Etiq("lblEstado", "", 14, y, 280, 44, 8, False)
    y = y + 50
    Set btnOk = Botao("btnOk", "Aplicar", 40, y, 100)
    Set btnCancelar = Botao("btnCancelar", "Cancelar", 160, y, 100)
    BarraPropria "TRACE"
    Tamanho y + 26 + 34
    mPronto = True
End Sub

Private Sub MostrarTol()
    On Error Resume Next
    lblTol.Caption = "Toler" & ChrW(226) & "ncia: " & TolDe(sbNos.Value) & " mm"
End Sub

Private Sub LerDist()
    If mPedirDist Then Lead = Val(Replace(Trim$(txtDist.Text), ",", "."))
End Sub

' recalcula o contorno e redesenha o preview no Corel
Private Sub Calcular()
    Dim n As Long, erro As String
    If mBusy Or Not mPronto Then Exit Sub
    mBusy = True
    On Error Resume Next
    lblEstado.Caption = "A calcular...": Me.Repaint
    Tol = TolDe(sbNos.Value)
    LerDist
    TraceContorno.PreviewDesenhar mSrc, Lead, Tol, n, erro
    If Len(erro) = 0 Then
        lblNos.Caption = "N" & ChrW(243) & "s: " & n
        lblEstado.Caption = "Linha magenta = contorno; quadrados azuis = n" & ChrW(243) & "s. Amplie e mova a vista com a roda do rato no próprio Corel; aqui só ajusta o número de n" & ChrW(243) & "s."
    ElseIf erro = "NOTRANSP" Then
        lblNos.Caption = "N" & ChrW(243) & "s: -"
        lblEstado.Caption = "A imagem n" & ChrW(227) & "o tem transpar" & ChrW(234) & "ncia: o corte fica o ret" & ChrW(226) & "ngulo da imagem."
    Else
        lblNos.Caption = "N" & ChrW(243) & "s: -"
        lblEstado.Caption = "Erro: " & erro
    End If
    mBusy = False
End Sub

Private Sub UserForm_Activate()
    EstiloJanela
    If mAtivou Then Exit Sub
    mAtivou = True
    TraceContorno.PrepararVista mSrc
    Calcular
End Sub

' barra do Windows escondida, janela SEMPRE dentro do monitor (ao lado direito, dentro do Corel) e cantos redondos
Private Sub EstiloJanela()
    On Error Resume Next
    If mEstilo Then Exit Sub
    mEstilo = True
    Acertar
    EditorLayout.Aplicar Me          ' Ctrl+E: editor de janelas (posicoes, tamanhos e cores guardados no layout.ini)
    SangriaMiras.BarraAzul Me.Caption
    SangriaMiras.CentrarJanela Me.Caption, 2
    SangriaMiras.BarraCortar Me
End Sub

Private Sub sbNos_Scroll()
    MostrarTol
End Sub

Private Sub sbNos_Change()
    MostrarTol
    SairManual
    Calcular
End Sub

Private Sub btnMenos_Click()
    Dim v As Long, eraManual As Boolean
    eraManual = Manual
    SairManual                       ' na edicao manual: volta ao contorno automatico
    v = sbNos.Value - 2: If v < sbNos.Min Then v = sbNos.Min
    If v <> sbNos.Value Then sbNos.Value = v Else If eraManual Then Calcular
End Sub

Private Sub btnMais_Click()
    Dim v As Long, eraManual As Boolean
    eraManual = Manual
    SairManual                       ' na edicao manual: volta ao contorno automatico
    v = sbNos.Value + 2: If v > sbNos.Max Then v = sbNos.Max
    If v <> sbNos.Value Then sbNos.Value = v Else If eraManual Then Calcular
End Sub

Private Sub txtDist_AfterUpdate()
    SairManual
    Calcular
End Sub

' edicao manual: a linha magenta fica selecionada; com a ferramenta Shape (F10) do Corel edita-se os nos e carrega-se em Aplicar
' "Editar nos a mao" funciona sempre (tambem a 2.a, 3.a... vez): volta a selecionar a linha e a ferramenta Forma,
' sem perder o que ja foi mexido a mao
Private Sub btnEditar_Click()
    EntrarManual
End Sub

Private Function EntrarManual() As Boolean
    If TraceContorno.EditarNosAMao() Then
        If Not Manual Then mRed = 0
        Manual = True
        lblNos.Caption = "N" & ChrW(243) & "s: manual"
        lblEstado.Caption = "Edi" & ChrW(231) & ChrW(227) & "o manual: mexa nos n" & ChrW(243) & "s com a Forma (F10). Para mudar um segmento, selecione o n" & ChrW(243) & " no fim dele e use Reta/Curva. - n" & ChrW(243) & "s / + n" & ChrW(243) & "s voltam ao autom" & ChrW(225) & "tico. Depois Aplicar."
        EntrarManual = True
    Else
        lblEstado.Caption = "N" & ChrW(227) & "o consegui preparar a edi" & ChrW(231) & ChrW(227) & "o manual."
    End If
End Function

' "Reduzir nos" do Corel (cada clique reduz mais)
Private Sub btnReduzir_Click()
    Dim n As Long
    If Not Manual Then
        If Not EntrarManual() Then Exit Sub
    End If
    mRed = mRed + 1
    n = TraceContorno.ReduzirNos(mRed)
    If n >= 0 Then lblNos.Caption = "N" & ChrW(243) & "s: " & n & " (manual)" Else lblEstado.Caption = "N" & ChrW(227) & "o consegui reduzir os n" & ChrW(243) & "s."
End Sub

Private Sub btnSuave_Click(): MudarTipoNo 1: End Sub
Private Sub btnSimetrico_Click(): MudarTipoNo 2: End Sub
Private Sub btnBico_Click(): MudarTipoNo 3: End Sub

Private Sub MudarTipoNo(ByVal tipo As Long)
    Dim n As Long, nome As String
    nome = Choose(tipo, "suave", "sim" & ChrW(233) & "trico", "em bico")
    If Not Manual Then
        If Not EntrarManual() Then Exit Sub
        TraceContorno.SelecionarNenhumNo
    End If
    lblEstado.Caption = "Clique no Corel no n" & ChrW(243) & " da linha magenta que quer " & nome & " (Esc cancela). Se j" & ChrW(225) & " escolheu n" & ChrW(243) & "s com a Forma, mudam esses."
    Me.Repaint
    DoEvents
    n = TraceContorno.MudarNo(tipo)
    If n > 0 Then
        lblEstado.Caption = IIf(n = 1, "O n" & ChrW(243) & " ficou ", n & " n" & ChrW(243) & "s ficaram ") & nome & "."
    ElseIf n = 0 Then
        lblEstado.Caption = "Nada mudou (cancelado ou o clique ficou longe da linha)."
    Else
        lblEstado.Caption = "N" & ChrW(227) & "o consegui mudar o n" & ChrW(243) & "."
    End If
End Sub

' chamado de 0,3 em 0,3 s enquanto a janela esta aberta: Curva fica cinzento se o segmento escolhido ja e curva,
' Reta fica cinzento se ja e reta (sem nada escolhido os dois ficam ativos: escolhe-se o segmento com um clique)
Public Sub Vigiar()
    Dim e As Long, c As Boolean, r As Boolean
    On Error Resume Next
    If btnCurva Is Nothing Or btnReta Is Nothing Then Exit Sub
    If Manual Then e = TraceContorno.EstadoSegmentos() Else e = 0
    c = (e <> 2): r = (e <> 1)
    If btnCurva.Enabled <> c Then btnCurva.Enabled = c
    If btnReta.Enabled <> r Then btnReta.Enabled = r
End Sub

Private Sub btnCurva_Click(): If btnCurva.Enabled Then MudarSeg True
End Sub
Private Sub btnReta_Click(): If btnReta.Enabled Then MudarSeg False
End Sub

Private Sub MudarSeg(ByVal curva As Boolean)
    Dim n As Long
    If Not Manual Then
        If Not EntrarManual() Then Exit Sub
        TraceContorno.SelecionarNenhumNo         ' o "Editar" seleciona a linha toda: aqui escolhe-se so um segmento
    End If
    ' nos escolhidos com a Forma? muda esses. Senao: clique no segmento que quer mudar
    n = TraceContorno.MudarSegmentos(curva)
    If n <= 0 Then
        lblEstado.Caption = "Clique no Corel no segmento da linha magenta que quer em " & IIf(curva, "curva", "reta") & " (Esc cancela)."
        Me.Repaint
        DoEvents
        n = TraceContorno.MudarSegmentoClique(curva)
    End If
    If n > 0 Then
        lblEstado.Caption = IIf(n = 1, "O segmento passou", n & " segmentos passaram") & " a " & IIf(curva, "curva: puxe as alavancas azuis com a Forma para a curvar.", "reta.")
    ElseIf n = -2 Then
        lblEstado.Caption = "Esse segmento j" & ChrW(225) & " " & ChrW(233) & " " & IIf(curva, "curva", "reta") & "."
    ElseIf n = 0 Then
        lblEstado.Caption = "Nada mudou (cancelado ou o clique ficou longe da linha). Carregue outra vez no bot" & ChrW(227) & "o e clique em cima da linha."
    Else
        lblEstado.Caption = "N" & ChrW(227) & "o consegui mudar o segmento."
    End If
End Sub

' mexer nos nos (- / + / barra) durante a edicao manual: volta ao contorno automatico
Private Sub SairManual()
    If Not Manual Then Exit Sub
    Manual = False: mRed = 0
    TraceContorno.SairManual
End Sub

Private Sub btnOk_Click()
    If mModoVer Then Aceite = True: Me.Hide: Exit Sub
    Tol = TolDe(sbNos.Value)
    LerDist
    Aceite = True
    Me.Hide
End Sub

Public Sub PrepararVer()
    mModoVer = True: mAtivou = True: mPronto = True
    Me.Caption = "Vista no Corel"
    Me.StartUpPosition = 0
    Etiq "lblVerV", "A vista est" & ChrW(225) & " no Corel: roda do rato = zoom; arraste para mover.", 14, 8, 290, 32, 9, False
    Set btnOk = Botao("btnOkV", "Voltar " & ChrW(224) & " ficha", 14, 44, 150)
    BarraPropria "VISTA NO COREL"
    Tamanho 104
End Sub

Private Sub btnCancelar_Click()
    Aceite = False
    Cancelou = True
    Me.Hide
End Sub

' Preview com edicao: a janela da ficha esconde-se, o desenho fica no Corel para editar
' e esta janela pequena fica em baixo com OK (guarda) e Cancelar (desfaz).
Public Sub PrepararEditar()
    mModoVer = True: mAtivou = True: mPronto = True
    Aceite = True: Cancelou = False
    Me.Caption = "Editar no Corel"
    Me.StartUpPosition = 0
    Etiq "lblVerE", "Edite no Corel. OK guarda; Cancelar volta.", 14, 8, 290, 18, 9, False
    Set btnOk = Botao("btnOkE", "OK", 14, 30, 100)
    Set btnCancelar = Botao("btnCancelarE", "Cancelar", 124, 30, 100)
    BarraPropria "EDITAR"
    Tamanho 90
End Sub

' --- editor de janelas (Ctrl+E), igual as outras janelas ---
Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    EditorLayout.FormTecla Me, KeyCode, Shift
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
    EditorLayout.GuardarSeLigado Me   ' editor de janelas ligado: guarda antes de fechar
    If CloseMode = vbFormControlMenu Then Aceite = False: Cancel = True: Me.Hide
End Sub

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
