Attribute VB_Name = "CEdit"
Option Explicit
' Um item do editor: liga os eventos do rato (ver EditorLayout)
Private WithEvents mL As MSForms.Label
Private WithEvents mT As MSForms.TextBox
Private WithEvents mC As MSForms.ComboBox
Private WithEvents mB As MSForms.CommandButton
Private WithEvents mI As MSForms.Image
Private WithEvents mF As MSForms.Frame
Private WithEvents mK As MSForms.CheckBox
Private WithEvents mO As MSForms.OptionButton
Private WithEvents mS As MSForms.ListBox
Private mCtl As Object, mOv As Object
Private mMq As Boolean, mLastX As Single, mLastY As Single
Private mX As Single, mY As Single, mDrag As Boolean
Private mRW As Boolean, mRH As Boolean, mRL As Boolean, mRT As Boolean
Private mAc As String                               ' se nao vazio, este item e um botao da barra do editor
Private mPega As String                             ' se nao vazio, esta e uma pega de um cartao: R, B, L, T ou C (canto)

Public Property Get Ctl() As Object
    Set Ctl = mCtl
End Property
Public Property Get Ov() As Object
    Set Ov = mOv
End Property

Public Sub LigarBotao(ByVal lb As Object, ByVal acao As String)
    Set mCtl = lb
    Set mOv = lb
    mAc = acao
    On Error Resume Next
    Set mL = lb
End Sub

' pega de um cartao (EditorLayout.CriarPegas): c = o cartao, ov = a caixa do editor do cartao, lb = a pega
Public Sub LigarPega(ByVal c As Object, ByVal ov As Object, ByVal lb As Object, ByVal lado As String)
    Set mCtl = c
    Set mOv = ov
    mPega = lado
    On Error Resume Next
    Set mL = lb
End Sub

' arrastar uma pega: a pega anda com a borda, por isso o ponto de partida (mX, mY) nao muda
Private Sub PegaMexer(ByVal B As Integer, ByVal X As Single, ByVal Y As Single)
    Dim dx As Single, dy As Single
    If Not mDrag Then Exit Sub
    If B <> 1 Then mDrag = False: Exit Sub
    dx = X - mX: dy = Y - mY
    If dx = 0 And dy = 0 Then Exit Sub
    Select Case mPega
    Case "R": EditorLayout.Mover mCtl, mOv, 0, 0, dx, 0
    Case "B": EditorLayout.Mover mCtl, mOv, 0, 0, 0, dy
    Case "L": EditorLayout.Mover mCtl, mOv, dx, 0, -dx, 0
    Case "T": EditorLayout.Mover mCtl, mOv, 0, dy, 0, -dy
    Case "C": EditorLayout.Mover mCtl, mOv, 0, 0, dx, dy
    End Select
End Sub

Public Sub Ligar(ByVal c As Object, ByVal ov As Object)
    Set mCtl = c
    Set mOv = ov
    On Error Resume Next
    If ov Is Nothing Then
        Set mF = c
    Else
        Set mL = ov
    End If
End Sub


' zona de redimensionar: bordas direita/baixo/esquerda/cima e cantos (sem precisar de Shift)
Private Sub Zona(ByVal X As Single, ByVal Y As Single, ByRef rw As Boolean, ByRef rh As Boolean, ByRef rl As Boolean, ByRef rt As Boolean)
    Dim w As Single, h As Single, z As Single
    On Error Resume Next
    w = mCtl.Width: h = mCtl.Height
    z = 9
    If w < 30 Then z = w / 3
    rw = (X >= w - z)
    rl = (X <= z / 2) And Not rw
    z = 9
    If h < 30 Then z = h / 3
    rh = (Y >= h - z)
    rt = (Y <= z / 2) And Not rh
End Sub

Private Sub Cursor(ByVal rw As Boolean, ByVal rh As Boolean, ByVal rl As Boolean, ByVal rt As Boolean)
    Dim m As Long
    On Error Resume Next
    m = 0
    If (rw And rh) Or (rl And rt) Then
        m = 8
    ElseIf (rw And rt) Or (rl And rh) Then
        m = 6
    ElseIf rw Or rl Then
        m = 9
    ElseIf rh Or rt Then
        m = 7
    End If
    If Not mOv Is Nothing Then mOv.MousePointer = m Else mF.MousePointer = m
End Sub

Private Sub Baixo(ByVal B As Integer, ByVal S As Integer, ByVal X As Single, ByVal Y As Single)
    If B = 1 Then
        EditorLayout.GuardarDesfazer
        If (S And 2) <> 0 Then                      ' Ctrl: marcar / desmarcar
            mDrag = False
            EditorLayout.AlternarSel Me
            Exit Sub
        End If
        If Left$(mCtl.Name, 6) = "painel" And (S And 4) = 0 And Not mOv Is Nothing Then   ' painel: janela de selecao (Alt move o painel)
            mMq = True: mDrag = False
            EditorLayout.MqIni mCtl.Left + X, mCtl.Top + Y
            Exit Sub
        End If
        If Not EditorLayout.EstaSel(mCtl.Name) Then EditorLayout.LimparSel
        mX = X: mY = Y: mDrag = True
        Zona X, Y, mRW, mRH, mRL, mRT
        If (S And 1) <> 0 Then mRW = True: mRH = True: mRL = False: mRT = False
    ElseIf B = 2 Then
        mDrag = False
        EditorLayout.CoresDe mCtl
    End If
End Sub

Private Sub Mexer(ByVal B As Integer, ByVal S As Integer, ByVal X As Single, ByVal Y As Single)
    Dim dx As Single, dy As Single, rw As Boolean, rh As Boolean, rl As Boolean, rt As Boolean, dl As Single, dtt As Single, dw As Single, dh As Single
    If mMq Then
        mLastX = X: mLastY = Y
        If B = 1 Then EditorLayout.MqMov mCtl.Left + X, mCtl.Top + Y
        Exit Sub
    End If
    If Not mDrag Then
        Zona X, Y, rw, rh, rl, rt
        Cursor rw, rh, rl, rt
        Exit Sub
    End If
    If B <> 1 Then mDrag = False: Exit Sub
    dx = X - mX: dy = Y - mY
    If mRW Or mRH Or mRL Or mRT Then
        dl = 0: dtt = 0: dw = 0: dh = 0
        If mRW Then dw = dx
        If mRH Then dh = dy
        If mRL Then dl = dx: dw = -dx
        If mRT Then dtt = dy: dh = -dy
        EditorLayout.Mover mCtl, mOv, dl, dtt, dw, dh
        If mRW Then mX = X
        If mRH Then mY = Y
    ElseIf EditorLayout.EstaSel(mCtl.Name) Then
        EditorLayout.MoverSel dx, dy
    Else
        EditorLayout.Mover mCtl, mOv, dx, dy, 0, 0
    End If
End Sub

Private Sub Cima()
    If mMq Then
        mMq = False
        EditorLayout.MqFim mCtl.Left + mLastX, mCtl.Top + mLastY
        Exit Sub
    End If
    If mDrag Then
        mDrag = False
        If EditorLayout.EstaSel(mCtl.Name) Then EditorLayout.ArredondarSel Else EditorLayout.Arredondar mCtl, mOv
    End If
End Sub

Private Sub mL_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Len(mPega) > 0 Then
        If Button = 1 Then EditorLayout.GuardarDesfazer: EditorLayout.LimparSel: mX = X: mY = Y: mDrag = True
        Exit Sub
    End If
    If Len(mAc) > 0 Then
        If Button = 1 Then EditorLayout.Acao mAc
        Exit Sub
    End If
    Baixo Button, Shift, X, Y
End Sub
Private Sub mL_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Len(mPega) > 0 Then PegaMexer Button, X, Y: Exit Sub
    If Len(mAc) > 0 Then Exit Sub
    Mexer Button, Shift, X, Y
End Sub
Private Sub mL_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Len(mPega) > 0 Then
        If mDrag Then mDrag = False: EditorLayout.Arredondar mCtl, mOv
        Exit Sub
    End If
    If Len(mAc) > 0 Then Exit Sub
    Cima
End Sub

Private Sub mT_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Baixo Button, Shift, X, Y
End Sub
Private Sub mT_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Mexer Button, Shift, X, Y
End Sub
Private Sub mT_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Cima
End Sub

Private Sub mC_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Baixo Button, Shift, X, Y
End Sub
Private Sub mC_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Mexer Button, Shift, X, Y
End Sub
Private Sub mC_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Cima
End Sub

Private Sub mB_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Baixo Button, Shift, X, Y
End Sub
Private Sub mB_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Mexer Button, Shift, X, Y
End Sub
Private Sub mB_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Cima
End Sub

Private Sub mI_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Baixo Button, Shift, X, Y
End Sub
Private Sub mI_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Mexer Button, Shift, X, Y
End Sub
Private Sub mI_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Cima
End Sub

Private Sub mF_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Baixo Button, Shift, X, Y
End Sub
Private Sub mF_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Mexer Button, Shift, X, Y
End Sub
Private Sub mF_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Cima
End Sub

Private Sub mK_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Baixo Button, Shift, X, Y
End Sub
Private Sub mK_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Mexer Button, Shift, X, Y
End Sub
Private Sub mK_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Cima
End Sub

Private Sub mO_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Baixo Button, Shift, X, Y
End Sub
Private Sub mO_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Mexer Button, Shift, X, Y
End Sub
Private Sub mO_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Cima
End Sub

Private Sub mS_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Baixo Button, Shift, X, Y
End Sub
Private Sub mS_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Mexer Button, Shift, X, Y
End Sub
Private Sub mS_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Cima
End Sub

