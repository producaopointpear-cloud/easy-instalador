Attribute VB_Name = "EditorLayout"
' Editor de janelas (todas as janelas do SERVICO).
'   Ctrl+E (em qualquer parte da janela) . liga o editor (dentro do editor, Ctrl+Z = desfazer; botao direito no fundo = guardar e sair)
'   Arrastar um item ..................... move
'   Arrastar a borda direita/de baixo/canto de um item .... muda o tamanho
'   Botao direito num item ............... muda a cor de fundo e do texto
'   Shift + arrastar o fundo ............. muda o tamanho da janela
'   Ctrl + botao direito no fundo ........ muda a cor da janela
' As alteracoes ficam em OneDrive\Claude Point Pear\layout.ini (apagar esse ficheiro volta ao original).
Option Explicit

Private mOn As Boolean
Private mForm As Object
Private mEd As Collection
Private mSnap As Object
Private mSnapF As Object
Private mOv As Object
Private mPg As Collection, mPgP As Object                 ' pegas dos cartoes (card_*): bordas para esticar/encolher, sempre por cima
Private mW0 As Single, mH0 As Single
Private mFw As Object, mFh As Object, mLast As Object
Private mWinDrag As Boolean, mWX As Single, mWY As Single
Private mWTmr As LongPtr, mWForm As Object, mWZ As Boolean, mWMiss As Long
Private mSel As Object                                   ' itens marcados (nome -> CEdit)
Private mPan As Boolean, mPX As Single, mPY As Single
Private mMq As Object, mMqOn As Boolean, mMqX As Single, mMqY As Single   ' janela de selecao
Private mTb As Collection                                ' botoes da barra do editor
Private mGrade As Boolean, mGN As Long, mZ0 As Single   ' grelha ligada, n.o de linhas da grelha, zoom original
Private Const PASSO As Single = 5                        ' com a grelha ligada os itens encaixam de 5 em 5
Private Const NBT As Long = 18
Private mTbL(1 To 18) As Single
Private mFe As Object                                         ' itens com letra guardada no editor (form|item)
Private mGe As Object                                         ' itens com posicao guardada no editor (form|item)
Private mDel As Collection, mOc As Object                      ' itens apagados nesta sessao / todos os apagados (form|item)
Private mUndo As Collection, mZd As Boolean                          ' posicao original (Left) dos botoes da barra
Private mTmr As LongPtr, mSpDown As Boolean, mLX As Long, mLY As Long, mTick As Long, mPPP As Double
Private Type POINTAPI
    X As Long
    Y As Long
End Type
Private Type RECT2
    L As Long
    T As Long
    R As Long
    B As Long
End Type
Private Type MSLLHOOK
    PX As Long
    PY As Long
    mouseData As Long
    flags As Long
    time As Long
    extra As LongPtr
End Type
Private Declare PtrSafe Function SetWindowsHookExA Lib "user32" (ByVal id As Long, ByVal fn As LongPtr, ByVal hm As LongPtr, ByVal tid As Long) As LongPtr
Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" (ByVal h As LongPtr) As Long
Private Declare PtrSafe Function CallNextHookEx Lib "user32" (ByVal h As LongPtr, ByVal n As Long, ByVal w As LongPtr, ByVal l As LongPtr) As LongPtr
Private Declare PtrSafe Sub CopyMemoryEd Lib "kernel32" Alias "RtlMoveMemory" (d As Any, ByVal s As LongPtr, ByVal n As LongPtr)
Private Declare PtrSafe Function GetModuleHandleA Lib "kernel32" (ByVal n As String) As LongPtr
Private mHook As LongPtr, mWheel As Long
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal k As Long) As Integer
Private Declare PtrSafe Function GetCursorPos Lib "user32" (p As POINTAPI) As Long
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal c As String, ByVal t As String) As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal h As LongPtr, p As RECT2) As Long
Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal h As LongPtr, ByVal id As LongPtr, ByVal ms As Long, ByVal f As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal h As LongPtr, ByVal id As LongPtr) As Long

Private Function Fich() As String
    Fich = PastaEasy() & "\layout.ini"
End Function

' pasta de origem das atualizacoes (1.a linha de origem.txt): la se partilha o layout.ini entre os PCs
Private Function PastaPartilha() As String
    Dim f As Integer, ln As String, p As String
    On Error Resume Next
    p = PastaEasy() & "\origem.txt"
    If Len(Dir(p)) = 0 Then Exit Function
    f = FreeFile
    Open p For Input As #f
    Line Input #f, ln
    Close #f
    ln = Trim$(ln)
    If Len(ln) = 0 Then Exit Function
    If Right$(ln, 1) <> "\" Then ln = ln & "\"
    If Len(Dir(ln & "SangriaMiras.bas")) > 0 Then PastaPartilha = ln
End Function

Private Function Fmt(ByVal v As Double) As String
    Fmt = Replace(CStr(Round(v, 1)), ",", ".")
End Function

Private Function Linhas() As Collection
    Dim r As New Collection, f As Integer, ln As String
    On Error Resume Next
    If Len(Dir(Fich())) > 0 Then
        f = FreeFile
        Open Fich() For Input As #f
        Do While Not EOF(f)
            Line Input #f, ln
            If Len(Trim$(ln)) > 0 Then r.Add ln
        Loop
        Close #f
    End If
    Set Linhas = r
End Function

' cor guardada para um item ("back" ou "fore"); se nao houver devolve o padrao
Public Function CorSalva(ByVal frm As String, ByVal ctl As String, ByVal qual As String, ByVal padrao As Long) As Long
    Dim ln As Variant, p() As String
    On Error Resume Next
    CorSalva = padrao
    For Each ln In Linhas()
        p = Split(CStr(ln), "|")
        If UBound(p) >= 4 Then
            If p(0) = "C" And p(1) = frm And p(2) = ctl Then
                If qual = "back" And p(3) <> "-1" Then CorSalva = CLng(p(3))
                If qual = "fore" And p(4) <> "-1" Then CorSalva = CLng(p(4))
            End If
        End If
    Next
End Function

Private Sub Recolher(ByVal cs As Object, ByVal pai As Object, ByVal d As Object, ByVal dp As Object)
    Dim c As Object
    On Error Resume Next
    For Each c In cs
        If Left$(c.Name, 3) <> "ed_" Then
            Set d(c.Name) = c
            Set dp(c.Name) = c.Parent
            If Not dp.Exists(c.Name) Then Set dp(c.Name) = pai
            If TypeName(c) = "Frame" Then Recolher c.Controls, c, d, dp
        End If
    Next
End Sub

Private Function Geo(ByVal c As Object) As String
    Dim b As Long, f As Long
    On Error Resume Next
    b = -1: f = -1
    b = c.BackColor
    f = c.ForeColor
    Geo = Fmt(c.Left) & "|" & Fmt(c.Top) & "|" & Fmt(c.Width) & "|" & Fmt(c.Height) & "|" & b & "|" & f
End Function

' tamanho e negrito da letra de um item ("tam|1" ou "tam|0"; vazio se o item nao tem letra)
Private Function FontDe(ByVal c As Object) As String
    Dim t As Double, b As Boolean
    On Error GoTo Sem
    t = c.Font.Size: b = c.Font.Bold
    FontDe = Fmt(t) & "|" & IIf(b, "1", "0")
    Exit Function
Sem:
    FontDe = ""
End Function

Private Sub IniciarDic()
    If mFw Is Nothing Then Set mFw = CreateObject("Scripting.Dictionary")
    If mFh Is Nothing Then Set mFh = CreateObject("Scripting.Dictionary")
    If mLast Is Nothing Then Set mLast = CreateObject("Scripting.Dictionary")
End Sub

' chamado no UserForm_Activate de cada janela: aplica o que esta guardado em layout.ini
' item apagado no editor? (as janelas consultam, para os quadrados grandes nao reaparecerem)
Public Function Oculto(ByVal frm As String, ByVal nome As String) As Boolean
    On Error Resume Next
    If mOc Is Nothing Then Exit Function
    Oculto = mOc.Exists(frm & "|" & nome)
End Function

' o editor guardou a posicao deste item? (as janelas so arrumam em codigo o que o editor nao mexeu)
Public Function TemPos(ByVal frm As String, ByVal nome As String) As Boolean
    On Error Resume Next
    If mGe Is Nothing Then Exit Function
    TemPos = mGe.Exists(frm & "|" & nome)
End Function

' o editor guardou a letra (tamanho/negrito) deste item?
Public Function TemFonte(ByVal frm As String, ByVal nome As String) As Boolean
    On Error Resume Next
    If mFe Is Nothing Then Exit Function
    TemFonte = mFe.Exists(frm & "|" & nome)
End Function

' ---------- Janela de aviso / pergunta do EASY (em vez do MsgBox do Windows) ----------
' Aviso("texto")                          -> janela com OK; devolve "OK" (ou "" se fechou na cruz)
' Aviso("texto", "TITULO", "Sim|Não")     -> devolve "Sim", "Não" ou ""
' Aviso("texto", "TITULO", "OK|Cancelar") -> devolve "OK", "Cancelar" ou ""
' A janela (frmAviso) e chamada pelo NOME (UserForms.Add): se ainda nao estiver instalada neste PC, mostra o
' MsgBox do Windows - nunca da erro de compilacao.
Public Function Aviso(ByVal texto As String, Optional ByVal titulo As String = "EASY PRINT", Optional ByVal botoes As String = "OK") As String
    Dim f As Object, b() As String, r As VbMsgBoxResult, est As VbMsgBoxStyle
    On Error GoTo SemJanela
    Set f = VBA.UserForms.Add("frmAviso")
    f.Preparar texto, titulo, botoes
    f.Show
    Aviso = f.Resposta
    Unload f
    Exit Function
SemJanela:
    On Error Resume Next
    If Not f Is Nothing Then Unload f
    b = Split(Replace(IIf(Len(botoes) = 0, "OK", botoes), "*", ""), "|")
    est = vbOKOnly
    If UBound(b) >= 1 Then
        If LCase$(b(0)) = "sim" Then est = vbYesNo Else est = vbOKCancel
    End If
    r = MsgBox(texto, est Or IIf(UBound(b) >= 1, vbQuestion, vbInformation), titulo)
    Select Case r
    Case vbYes, vbOK: Aviso = b(0)
    Case vbNo, vbCancel: If UBound(b) >= 1 Then Aviso = b(1)
    End Select
End Function

' Igual ao MsgBox do VBA (mesmos argumentos e mesmo resultado: vbOK, vbYes, vbNo, vbCancel...), mas com a janela do
' EASY. Para trocar um MsgBox basta escrever EditorLayout.EasyMsg no lugar de MsgBox (nas janelas e modulos do EASY).
Public Function EasyMsg(ByVal Prompt As String, Optional ByVal Buttons As Long = 0, Optional ByVal Title As String = "") As VbMsgBoxResult
    Dim b() As String, txt As String, r As String, d As Long, i As Long
    On Error Resume Next
    Select Case Buttons And 7
    Case 1: txt = "OK|Cancelar"
    Case 2: txt = "Anular|Repetir|Ignorar"
    Case 3: txt = "Sim|N" & ChrW(227) & "o|Cancelar"
    Case 4: txt = "Sim|N" & ChrW(227) & "o"
    Case 5: txt = "Repetir|Cancelar"
    Case Else: txt = "OK"
    End Select
    b = Split(txt, "|")
    d = (Buttons And &H300) \ &H100                ' vbDefaultButton2/3: o Enter vai para esse botao
    If d > 0 And d <= UBound(b) Then b(d) = "*" & b(d): txt = Join(b, "|")
    If Len(Trim$(Title)) = 0 Then Title = "EASY PRINT"
    r = Aviso(Prompt, Title, txt)
    Select Case r
    Case "OK": EasyMsg = vbOK
    Case "Sim": EasyMsg = vbYes
    Case "N" & ChrW(227) & "o": EasyMsg = vbNo
    Case "Cancelar": EasyMsg = vbCancel
    Case "Anular": EasyMsg = vbAbort
    Case "Repetir": EasyMsg = vbRetry
    Case "Ignorar": EasyMsg = vbIgnore
    Case Else                                       ' fechou na cruz / Esc: como no Windows
        If InStr(txt, "Cancelar") > 0 Then
            EasyMsg = vbCancel
        ElseIf InStr(txt, "Sim") > 0 Then
            EasyMsg = vbNo
        Else
            EasyMsg = vbOK
        End If
    End Select
End Function

Public Sub Aplicar(ByVal frm As Object)
    Dim d As Object, dp As Object, ln As Variant, p() As String, c As Object
    Dim fw As Double, fh As Double, nm As String
    On Error Resume Next
    If mOn And frm.Name = "frmAviso" Then If Not (mForm Is frm) Then Exit Sub   ' aviso por cima do editor ligado noutra janela: nao mexe no editor
    If mOn Then Terminar True    ' editor ainda ligado noutra janela (ex.: abriu-se uma ficha): guarda, nao deita fora
    VigiarTeclas frm            ' Ctrl+Z nesta janela abre o editor
    IniciarDic
    Set d = CreateObject("Scripting.Dictionary")
    Set dp = CreateObject("Scripting.Dictionary")
    Recolher frm.Controls, frm, d, dp
    nm = frm.Name
    Set mOc = CreateObject("Scripting.Dictionary")
    Set mGe = CreateObject("Scripting.Dictionary")
    Set mFe = CreateObject("Scripting.Dictionary")
    For Each ln In Linhas()
        p = Split(CStr(ln), "|")
        If UBound(p) >= 2 Then
            If p(0) = "X" Then mOc(p(1) & "|" & p(2)) = 1
            If p(0) = "G" Then mGe(p(1) & "|" & p(2)) = 1
            If p(0) = "F" Then mFe(p(1) & "|" & p(2)) = 1
        End If
    Next
    fw = 1: fh = 1
    For Each ln In Linhas()
        p = Split(CStr(ln), "|")
        If UBound(p) >= 3 Then
            If p(1) = nm Then
                Select Case p(0)
                Case "G"
                    If UBound(p) >= 6 And d.Exists(p(2)) And Left$(p(2), 5) <> "cxBox" And Left$(p(2), 5) <> "cxCat" Then   ' os quadrados grandes seguem o controlo, nao tem posicao propria
                        Set c = d(p(2))
                        c.Left = Val(p(3)): c.Top = Val(p(4))
                        c.Width = Val(p(5)): c.Height = Val(p(6))
                    End If
                Case "X"
                    If d.Exists(p(2)) Then
                        d(p(2)).Visible = False
                        If d.Exists("fx_" & p(2)) Then d("fx_" & p(2)).Visible = False
                    End If
                Case "C"
                    If UBound(p) >= 4 Then
                        If p(2) = "_janela" Then
                            If p(3) <> "-1" Then frm.BackColor = CLng(p(3))
                        ElseIf d.Exists(p(2)) Then
                            Set c = d(p(2))
                            If p(3) <> "-1" Then
                                If TypeName(c) = "Label" Then
                                    If c.BackStyle = 0 Then
                                        If Not d.Exists("fx_" & p(2)) Then
                                            c.BackStyle = 1
                                            c.BackColor = CLng(p(3))
                                        End If
                                    Else
                                        c.BackColor = CLng(p(3))
                                    End If
                                Else
                                    c.BackColor = CLng(p(3))
                                End If
                            End If
                            If p(4) <> "-1" Then c.ForeColor = CLng(p(4))
                        End If
                    End If
                Case "F"
                    If UBound(p) >= 4 And d.Exists(p(2)) Then
                        Set c = d(p(2))
                        c.Font.Size = Val(p(3))
                        c.Font.Bold = (p(4) = "1")
                    End If
                Case "J"
                    fw = Val(p(2)): fh = Val(p(3))
                End Select
            End If
        End If
    Next
    ' tamanho da janela: fator sobre o tamanho normal (so uma vez por abertura)
    mFw(nm) = fw: mFh(nm) = fh
    If fw <> 1 Or fh <> 1 Then
        If mLast.Exists(nm & "W") Then
            If Abs(frm.Width - mLast(nm & "W")) < 0.5 And Abs(frm.Height - mLast(nm & "H")) < 0.5 Then Exit Sub
        End If
        frm.Width = frm.Width * fw
        frm.Height = frm.Height * fh
        mLast(nm & "W") = frm.Width
        mLast(nm & "H") = frm.Height
    End If
End Sub

' 05/12: volta a por SO estes controlos (nomes separados por |) onde o editor os gravou - para janelas que os
' reposicionam em codigo depois do Aplicar (ex.: Rotulos no frmSangria)
Public Sub AplicarSo(ByVal frm As Object, ByVal nomes As String)
    Dim ln As Variant, p() As String, c As Object
    On Error Resume Next
    nomes = "|" & nomes & "|"
    For Each ln In Linhas()
        p = Split(CStr(ln), "|")
        If UBound(p) >= 6 Then
            If p(0) = "G" And p(1) = frm.Name And InStr(nomes, "|" & p(2) & "|") > 0 Then
                Set c = Nothing: Set c = frm.Controls(p(2))
                If Not c Is Nothing Then c.Left = Val(p(3)): c.Top = Val(p(4)): c.Width = Val(p(5)): c.Height = Val(p(6))
            End If
        End If
    Next
End Sub

' eventos do fundo da janela
' Vigia do Ctrl+E (E de Editar): o KeyDown da janela so dispara quando nenhum campo tem o foco, por isso o atalho e lido
' por um relogio enquanto a janela esta a frente. Nao se usa Ctrl+Z nem Ctrl+X para abrir: dentro do editor o Ctrl+Z
' e o DESFAZER, e nas caixas de texto o Ctrl+X/C/V sao o cortar, copiar e colar.

Public Sub VigiarTeclas(ByVal frm As Object)
    On Error Resume Next
    If Not PodeEditar() Then Exit Sub     ' so no GRAPHICPRODUCER e na PRODUCAO
    Set mWForm = frm
    mWMiss = 0
    If mWTmr = 0 Then mWTmr = SetTimer(0, 0, 120, AddressOf TimerVig)
End Sub

Public Sub PararVigia()
    On Error Resume Next
    If mWTmr <> 0 Then KillTimer 0, mWTmr
    mWTmr = 0
    Set mWForm = Nothing
End Sub

Public Sub TimerVig(ByVal hw As LongPtr, ByVal m As Long, ByVal id As LongPtr, ByVal t As Long)
    Dim h As LongPtr, cap As String
    On Error GoTo Fim
    If mOn Then Exit Sub
    If mWForm Is Nothing Then PararVigia: Exit Sub
    cap = mWForm.Caption
    h = FindWindowA("ThunderDFrame", cap)
    If h = 0 Then
        mWMiss = mWMiss + 1
        If mWMiss > 80 Then PararVigia
        Exit Sub
    End If
    mWMiss = 0
    If GetForegroundWindow() <> h Then mWZ = False: Exit Sub
    If GetAsyncKeyState(&H11) < 0 And GetAsyncKeyState(&H45) < 0 Then      ' Ctrl + E
        If Not mWZ Then mWZ = True: Iniciar mWForm
    Else
        mWZ = False
    End If
    Exit Sub
Fim:
    PararVigia
End Sub

' Ctrl+E na janela: liga o editor de janelas; com o editor ligado, guarda e sai.
Public Sub FormTecla(ByVal frm As Object, ByVal KeyCode As Integer, ByVal S As Integer)
    On Error Resume Next
    If mOn And frm.Name = "frmAviso" Then If Not (mForm Is frm) Then Exit Sub   ' aviso por cima do editor ligado noutra janela: nao mexe no editor
    If KeyCode <> 69 Then Exit Sub                 ' tecla E
    If (S And 2) = 0 Then Exit Sub                 ' sem Ctrl
    If Not PodeEditar() Then Exit Sub              ' nos outros PCs o Ctrl+E nao faz nada
    If mOn Then
        If Not (mForm Is frm) Then Terminar True   ' guarda o que se fez na outra janela
    End If
    If mOn Then Terminar Else Iniciar frm
End Sub

Public Sub FormMouse(ByVal frm As Object, ByVal ev As Long, ByVal B As Integer, ByVal S As Integer, ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    If mOn And frm.Name = "frmAviso" Then If Not (mForm Is frm) Then Exit Sub   ' aviso por cima do editor ligado noutra janela: nao mexe no editor
    If mOn Then
        If Not (mForm Is frm) Then Terminar True   ' guarda o que se fez na outra janela
    End If
    Select Case ev
    Case 0
        If B = 2 Then
            If Not mOn Then
                ' botao direito ja nao liga o editor (abria-se sem querer): e o Ctrl+Z que liga
            ElseIf (S And 2) <> 0 Then
                CorJanela frm
            Else
                Terminar
            End If
        ElseIf B = 1 And mOn And (S And 4) <> 0 Then
            mPan = True: mPX = X: mPY = Y
        ElseIf B = 1 And mOn And (S And 1) <> 0 Then
            mWinDrag = True: mWX = X: mWY = Y
        ElseIf B = 1 And mOn Then
            MqIni X, Y
        End If
    Case 1
        If mPan And B = 1 Then
            frm.ScrollLeft = frm.ScrollLeft + (mPX - X)
            frm.ScrollTop = frm.ScrollTop + (mPY - Y)
        ElseIf mMqOn Then
            If B = 1 Then MqMov X, Y Else MqFim X, Y
        ElseIf mWinDrag And B = 1 Then
            frm.Width = frm.Width + (X - mWX)
            frm.Height = frm.Height + (Y - mWY)
            mWX = X: mWY = Y
        Else
            mWinDrag = False
        End If
    Case 2
        mWinDrag = False
        mPan = False
        If mMqOn Then MqFim X, Y
    End Select
End Sub

' ---------- selecao de varios itens: janela de selecao + Ctrl+clique ----------
Private Sub IniciarSel()
    If mSel Is Nothing Then Set mSel = CreateObject("Scripting.Dictionary")
End Sub

Public Function EstaSel(ByVal nome As String) As Boolean
    On Error Resume Next
    IniciarSel
    EstaSel = mSel.Exists(nome)
End Function

Public Sub LimparSel()
    Dim k As Variant, e As Object
    On Error Resume Next
    IniciarSel
    For Each k In mSel.Keys
        Set e = mSel(k)
        e.Ov.BorderColor = &HC0&
    Next
    Set mSel = CreateObject("Scripting.Dictionary")
End Sub

Private Sub Marcar(ByVal e As Object)
    On Error Resume Next
    IniciarSel
    Set mSel(e.Ctl.Name) = e
    e.Ov.BorderColor = &HFF0000
End Sub

Public Sub AlternarSel(ByVal e As Object)
    On Error Resume Next
    IniciarSel
    If mSel.Exists(e.Ctl.Name) Then
        e.Ov.BorderColor = &HC0&
        mSel.Remove e.Ctl.Name
    Else
        Marcar e
    End If
End Sub

Public Sub MoverSel(ByVal dl As Single, ByVal dt As Single)
    Dim k As Variant, e As Object
    On Error Resume Next
    For Each k In mSel.Keys
        Set e = mSel(k)
        Mover e.Ctl, e.Ov, dl, dt, 0, 0
    Next
End Sub

Public Sub ArredondarSel()
    Dim k As Variant, e As Object
    On Error Resume Next
    For Each k In mSel.Keys
        Set e = mSel(k)
        Arredondar e.Ctl, e.Ov
    Next
End Sub

Public Sub MqIni(ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    LimparSel
    mForm.Controls.Remove "ed_mq"
    Set mMq = mForm.Controls.Add("Forms.Label.1", "ed_mq", True)
    mMq.Left = X: mMq.Top = Y: mMq.Width = 1: mMq.Height = 1
    mMq.Caption = "": mMq.BackStyle = 0: mMq.BorderStyle = 1: mMq.BorderColor = &HFF0000
    mMq.ZOrder 0
    mMqX = X: mMqY = Y: mMqOn = True
End Sub

Public Sub MqMov(ByVal X As Single, ByVal Y As Single)
    On Error Resume Next
    If Not mMqOn Then Exit Sub
    mMq.Left = IIf(X < mMqX, X, mMqX): mMq.Top = IIf(Y < mMqY, Y, mMqY)
    mMq.Width = Abs(X - mMqX) + 1: mMq.Height = Abs(Y - mMqY) + 1
End Sub

' fim da janela: marca os itens que ficam inteiros dentro dela (paineis nao contam)
Public Sub MqFim(ByVal X As Single, ByVal Y As Single)
    Dim e As Object, c As Object, x1 As Single, y1 As Single, x2 As Single, y2 As Single
    On Error Resume Next
    If Not mMqOn Then Exit Sub
    MqMov X, Y
    x1 = mMq.Left: y1 = mMq.Top: x2 = x1 + mMq.Width: y2 = y1 + mMq.Height
    mMqOn = False
    mForm.Controls.Remove "ed_mq"
    Set mMq = Nothing
    If Abs(x2 - x1) < 4 And Abs(y2 - y1) < 4 Then Exit Sub   ' so um clique: fica sem nada marcado
    For Each e In mEd
        Set c = e.Ctl
        If Left$(c.Name, 6) <> "painel" And Not e.Ov Is Nothing Then
            If c.Left >= x1 And c.Top >= y1 And c.Left + c.Width <= x2 And c.Top + c.Height <= y2 Then Marcar e
        End If
    Next
End Sub

Private Sub Iniciar(ByVal frm As Object)
    Dim d As Object, dp As Object, k As Variant, c As Object, e As CEdit, ov As Object
    Dim nm() As String, ar() As Double, n As Long, i As Long, j As Long, t As String, ta As Double
    On Error Resume Next
    If Not PodeEditar() Then Exit Sub     ' nos outros PCs nao acontece nada (sem aviso: ninguem deve saber que ha editor)
    Set mForm = frm
    IniciarDic
    Set d = CreateObject("Scripting.Dictionary")
    Set dp = CreateObject("Scripting.Dictionary")
    Recolher frm.Controls, frm, d, dp
    Set mSnap = CreateObject("Scripting.Dictionary")
    Set mSnapF = CreateObject("Scripting.Dictionary")
    Set mOv = CreateObject("Scripting.Dictionary")
    For Each k In d.Keys
        mSnap(CStr(k)) = Geo(d(k))
        mSnapF(CStr(k)) = FontDe(d(k))
    Next
    mW0 = frm.Width: mH0 = frm.Height: mZ0 = frm.Zoom
    mSnap("_janela") = CStr(frm.BackColor)
    n = d.Count
    If n = 0 Then Exit Sub
    ReDim nm(1 To n): ReDim ar(1 To n)
    i = 0
    For Each k In d.Keys
        i = i + 1
        nm(i) = CStr(k)
        ar(i) = d(k).Width * d(k).Height
    Next
    For i = 1 To n - 1
        For j = i + 1 To n
            If ar(j) > ar(i) Then
                ta = ar(i): ar(i) = ar(j): ar(j) = ta
                t = nm(i): nm(i) = nm(j): nm(j) = t
            End If
        Next j
    Next i
    Set mEd = New Collection
    For i = 1 To n
        Set c = d(nm(i))
        If Left$(nm(i), 3) <> "fx_" And Left$(nm(i), 4) <> "tit_" And Left$(nm(i), 5) <> "cxBox" And Left$(nm(i), 5) <> "cxCat" And c.Visible Then
            Set e = New CEdit
            If TypeName(c) = "Frame" Then
                e.Ligar c, Nothing
            Else
                Set ov = dp(nm(i)).Controls.Add("Forms.Label.1", "ed_" & nm(i), True)
                ov.Left = c.Left: ov.Top = c.Top: ov.Width = c.Width: ov.Height = c.Height
                ov.Caption = "": ov.BackStyle = 0
                ov.BorderStyle = 1: ov.BorderColor = &HC0&
                ov.ControlTipText = nm(i)
                ov.ZOrder 0
                Set mOv(nm(i)) = dp(nm(i))
                e.Ligar c, ov
            End If
            mEd.Add e
        End If
    Next
    CriarPegas d, dp
    mOn = True
    mGrade = False
    Set mDel = New Collection
    Set mUndo = New Collection
    CriarBarraEd
    IniciarTeclas
    EasyMsg "MODO EDITOR LIGADO" & vbCrLf & vbCrLf & _
        "- TECLAS: RODA do rato = zoom; botao do MEIO do rato premido e a mexer = pano (agarrar e arrastar a folha)" & vbCrLf & _
        "- BARRA no topo: Z- / Z+ (zoom), Grelha (liga a grelha e encaixa de 5 em 5), Esq / Topo (alinha os marcados), setas (1 em 1 nos marcados)" & vbCrLf & _
        "- Arrastar um item: mover" & vbCrLf & _
        "- Arrastar no fundo (ou dentro de um painel): JANELA DE SELE" & ChrW(199) & ChrW(195) & "O, marca varios itens; arrastar um deles move todos" & vbCrLf & _
        "- Ctrl + clique num item: marcar / desmarcar" & vbCrLf & _
        "- Alt + arrastar um painel: mover o painel" & vbCrLf & _
        "- Arrastar a BORDA direita, de baixo ou o CANTO: aumentar/diminuir (o cursor muda)" & vbCrLf & _
        "- CART" & ChrW(213) & "ES (Impress" & ChrW(227) & "o, Bleed, Placas, Corte): arrastar as bordas ou o quadrado LARANJA no canto" & vbCrLf & _
        "- Bot" & ChrW(227) & "o direito num item: cores e tamanho/negrito da letra" & vbCrLf & _
        "- Shift + arrastar o fundo: tamanho da janela" & vbCrLf & _
        "- Ctrl + bot" & ChrW(227) & "o direito no fundo: cor da janela" & vbCrLf & _
        "- Bot" & ChrW(227) & "o direito no fundo: GUARDAR e sair", vbInformation, "Editor"
End Sub

' tira as caixas do editor sem guardar
Private Sub Descartar()
    Dim k As Variant
    On Error Resume Next
    Set mEd = Nothing
    PararTeclas
    RemoverBarraEd
    If Not mOv Is Nothing Then
        For Each k In mOv.Keys
            mOv(k).Controls.Remove "ed_" & CStr(k)
        Next
    End If
    Set mOv = Nothing
    RemoverPegas
    Set mSel = Nothing
    mForm.Controls.Remove "ed_mq"
    Set mMq = Nothing
    mMqOn = False
    mOn = False
    mWinDrag = False
    mForm.ScrollLeft = 0: mForm.ScrollTop = 0
    mForm.KeepScrollBarsVisible = 0
    mForm.ScrollBars = 0
    If mZ0 > 0 Then
        mForm.Zoom = mZ0
        mForm.Width = mW0: mForm.Height = mH0
    End If
End Sub

Private Sub Terminar(Optional ByVal calado As Boolean = False)
    Dim d As Object, dp As Object, k As Variant, q() As String, o() As String, nome As String
    Dim novos As New Collection, chaves As Object, saida As New Collection, ln As Variant, p() As String
    Dim g As String, b As Long, f As Long, nAlt As Long, fw As Double, fh As Double, f1 As Integer, ddx As Single
    On Error Resume Next
    Descartar
    nome = mForm.Name
    Set d = CreateObject("Scripting.Dictionary")
    Set dp = CreateObject("Scripting.Dictionary")
    Recolher mForm.Controls, mForm, d, dp
    ddx = 0                       ' 05/12: janela que cresceu para a esquerda (linha D|janela|dx): grava as posicoes sem esse deslocamento
    For Each ln In Linhas()
        p = Split(CStr(ln), "|")
        If UBound(p) >= 2 Then If p(0) = "D" And p(1) = nome Then ddx = Val(p(2))
    Next
    For Each k In d.Keys
        If mSnap.Exists(CStr(k)) Then
            g = Geo(d(k))
            q = Split(g, "|")
            o = Split(mSnap(CStr(k)), "|")
            If q(0) <> o(0) Or q(1) <> o(1) Or q(2) <> o(2) Or q(3) <> o(3) Then
                If ddx <> 0 Then If dp(k) Is mForm Then q(0) = Fmt(Val(q(0)) - ddx)
                novos.Add "G|" & nome & "|" & k & "|" & q(0) & "|" & q(1) & "|" & q(2) & "|" & q(3)
                novos.Add "U|" & nome & "|" & k        ' 05/12: posicao do editor aplicada outra vez no fim (janelas que se arrumam em codigo)
                nAlt = nAlt + 1
            End If
            g = FontDe(d(k))
            If Len(g) > 0 And mSnapF.Exists(CStr(k)) Then
                If g <> mSnapF(CStr(k)) Then
                    q = Split(g, "|")
                    novos.Add "F|" & nome & "|" & k & "|" & q(0) & "|" & q(1)
                    nAlt = nAlt + 1
                End If
            End If
            q = Split(Geo(d(k)), "|")
            If q(4) <> o(4) Or q(5) <> o(5) Then
                b = CorSalva(nome, CStr(k), "back", -1)
                f = CorSalva(nome, CStr(k), "fore", -1)
                If q(4) <> o(4) Then b = CLng(q(4))
                If q(5) <> o(5) Then f = CLng(q(5))
                novos.Add "C|" & nome & "|" & k & "|" & b & "|" & f
                nAlt = nAlt + 1
            End If
        End If
    Next
    If Not mDel Is Nothing Then
        For Each k In mDel
            novos.Add "X|" & nome & "|" & k & "|1"
            nAlt = nAlt + 1
        Next
    End If
    If CStr(mForm.BackColor) <> mSnap("_janela") Then
        novos.Add "C|" & nome & "|_janela|" & mForm.BackColor & "|-1"
        nAlt = nAlt + 1
    End If
    If Abs(mForm.Width - mW0) > 0.5 Or Abs(mForm.Height - mH0) > 0.5 Then
        fw = 1: fh = 1
        If mFw.Exists(nome) Then fw = mFw(nome)
        If mFh.Exists(nome) Then fh = mFh(nome)
        fw = fw * mForm.Width / mW0
        fh = fh * mForm.Height / mH0
        novos.Add "J|" & nome & "|" & Replace(CStr(Round(fw, 4)), ",", ".") & "|" & Replace(CStr(Round(fh, 4)), ",", ".")
        mFw(nome) = fw: mFh(nome) = fh
        mLast(nome & "W") = mForm.Width: mLast(nome & "H") = mForm.Height
        nAlt = nAlt + 1
    End If
    ' junta ao ficheiro: tira as linhas antigas dos mesmos itens
    Set chaves = CreateObject("Scripting.Dictionary")
    For Each ln In novos
        p = Split(CStr(ln), "|")
        If p(0) = "J" Then chaves("J|" & p(1)) = 1 Else chaves(p(0) & "|" & p(1) & "|" & p(2)) = 1
    Next
    For Each ln In Linhas()
        p = Split(CStr(ln), "|")
        If UBound(p) >= 2 Then
            If p(0) = "J" Then
                If Not chaves.Exists("J|" & p(1)) Then saida.Add CStr(ln)
            ElseIf Not chaves.Exists(p(0) & "|" & p(1) & "|" & p(2)) Then
                saida.Add CStr(ln)
            End If
        End If
    Next
    For Each ln In novos
        saida.Add CStr(ln)
    Next
    If nAlt > 0 Then
        f1 = FreeFile
        Open Fich() For Output As #f1
        For Each ln In saida
            Print #f1, CStr(ln)
        Next
        Close #f1
        ' copia para a pasta partilhada, para os outros PCs receberem ao abrir o Corel
        Dim ps As String
        ps = PastaPartilha()
        If Len(ps) > 0 Then FileCopy Fich(), ps & "layout.ini"
        ' e para a pasta que o Sincronizar EASY leva para o GitHub (os outros PCs recebem dai)
        If Len(Dir(PASTA_SINC, vbDirectory)) > 0 Then
            If StrComp(ps, PASTA_SINC, vbTextCompare) <> 0 Then FileCopy Fich(), PASTA_SINC & "layout.ini"
        End If
    End If
    mOn = False
    If Not calado Then EasyMsg "Editor desligado. Alterados: " & nAlt & IIf(nAlt > 0, vbCrLf & "Guardado em layout.ini", ""), vbInformation, "Editor"
End Sub

' chamado ao fechar uma janela (QueryClose): se o editor estiver ligado nessa janela, guarda sem perguntar
Public Sub GuardarSeLigado(ByVal frm As Object)
    On Error Resume Next
    If Not mOn Then Exit Sub
    If mForm Is frm Then Terminar True
End Sub

Private Function ParDe(ByVal nome As String) As Object
    On Error Resume Next
    Set ParDe = mForm.Controls("fx_" & nome)
End Function

' move / redimensiona um item (e o seu par fx_ = sombra do botao)
Public Sub Mover(ByVal c As Object, ByVal ov As Object, ByVal dl As Single, ByVal dt As Single, ByVal dw As Single, ByVal dh As Single)
    Dim fx As Object, g0 As Variant
    On Error Resume Next
    g0 = Array(c.Left, c.Top, c.Width, c.Height)
    c.Left = c.Left + dl: c.Top = c.Top + dt
    If dw <> 0 Or dh <> 0 Then
        If c.Width + dw >= 4 Then c.Width = c.Width + dw
        If c.Height + dh >= 4 Then c.Height = c.Height + dh
    End If
    Set fx = ParDe(c.Name)
    If Not fx Is Nothing Then
        fx.Left = fx.Left + dl: fx.Top = fx.Top + dt
        If dw <> 0 Or dh <> 0 Then fx.Width = c.Width + 5: fx.Height = c.Height + 5
    End If
    If Not ov Is Nothing Then
        ov.Left = c.Left: ov.Top = c.Top: ov.Width = c.Width: ov.Height = c.Height
    End If
    If Left$(c.Name, 5) = "card_" Then PosPegas c
    CaixaSegue c, g0
End Sub

' Os quadrados de selecao grandes (cxBox = quadrado, cxCat = tampa do clique) sao desenhados pela janela por cima de
' cada visto / bolinha e nao sao itens do editor: ao mexer o visto, vao com ele (antes ficavam no sitio antigo).
Private Sub CaixaSegue(ByVal c As Object, ByVal g0 As Variant)
    Dim o As Object, nm As String
    On Error Resume Next
    If TypeName(c) <> "CheckBox" And TypeName(c) <> "OptionButton" Then Exit Sub
    If mForm Is Nothing Then Exit Sub
    For Each o In mForm.Controls
        nm = Left$(o.Name, 5)
        If nm = "cxCat" Then
            If Abs(o.Left - g0(0)) < 0.6 And Abs(o.Top - g0(1)) < 0.6 And Abs(o.Height - g0(3)) < 0.6 Then
                o.Left = c.Left: o.Top = c.Top: o.Width = c.Width: o.Height = c.Height
            End If
        ElseIf nm = "cxBox" Then
            If Abs(o.Left - g0(0)) < 0.6 And Abs(o.Top - (g0(1) + (g0(3) - o.Height) / 2)) < 0.6 Then
                o.Left = c.Left: o.Top = c.Top + (c.Height - o.Height) / 2
            End If
        End If
    Next
End Sub

Public Sub Arredondar(ByVal c As Object, ByVal ov As Object)
    Dim fx As Object, st As Single, l0 As Single, t0 As Single, g0 As Variant
    On Error Resume Next
    g0 = Array(c.Left, c.Top, c.Width, c.Height)
    st = 1
    If mGrade Then st = PASSO
    l0 = c.Left: t0 = c.Top
    c.Left = Round(c.Left / st) * st: c.Top = Round(c.Top / st) * st
    c.Width = Round(c.Width): c.Height = Round(c.Height)
    Set fx = ParDe(c.Name)
    If Not fx Is Nothing Then
        fx.Left = fx.Left + (c.Left - l0): fx.Top = fx.Top + (c.Top - t0)
        fx.Left = Round(fx.Left): fx.Top = Round(fx.Top)
        fx.Width = Round(fx.Width): fx.Height = Round(fx.Height)
    End If
    If Not ov Is Nothing Then
        ov.Left = c.Left: ov.Top = c.Top: ov.Width = c.Width: ov.Height = c.Height
    End If
    If Left$(c.Name, 5) = "card_" Then PosPegas c
    CaixaSegue c, g0
End Sub

' ---------- pegas dos cartoes ----------
' Os cartoes (card_imp, card_bleed, card_placas, card_corte) sao imagens grandes por baixo de tudo: as bordas deles
' ficavam tapadas pelos itens de dentro (ex.: os "mm" das placas, que passam por cima da borda) e nao se conseguia
' esticar/encolher os cartoes de baixo. Cada cartao tem agora pegas proprias por cima de tudo: faixas nas 4 bordas
' e um quadrado laranja no canto de baixo a direita.
Private Sub CriarPegas(ByVal d As Object, ByVal dp As Object)
    Dim k As Variant, c As Object, lado As Variant, lb As Object, e As CEdit, nm As String
    On Error Resume Next
    Set mPg = New Collection
    Set mPgP = CreateObject("Scripting.Dictionary")
    For Each k In d.Keys
        Set c = d(k)
        If Left$(CStr(k), 5) = "card_" And c.Visible Then
            For Each lado In Array("R", "B", "L", "T", "C")
                nm = "ed_p" & lado & "_" & CStr(k)
                Set lb = dp(k).Controls.Add("Forms.Label.1", nm, True)
                lb.Caption = "": lb.BorderStyle = 0
                If lado = "C" Then
                    lb.BackStyle = 1: lb.BackColor = &H80FF&: lb.MousePointer = 8
                    lb.ControlTipText = CStr(k) & ": arrastar para esticar / encolher"
                Else
                    lb.BackStyle = 0
                    lb.MousePointer = IIf(lado = "R" Or lado = "L", 9, 7)
                    lb.ControlTipText = CStr(k) & ": arrastar a borda"
                End If
                Set mPgP(nm) = dp(k)
                Set e = New CEdit
                e.LigarPega c, mForm.Controls("ed_" & CStr(k)), lb, CStr(lado)
                mPg.Add e
            Next lado
            PosPegas c
        End If
    Next
    PegasFrente
End Sub

' poe as pegas de um cartao nas bordas dele
Public Sub PosPegas(ByVal c As Object)
    Dim lado As Variant, lb As Object, L As Single, T As Single, W As Single, H As Single
    On Error Resume Next
    If mPgP Is Nothing Then Exit Sub
    L = c.Left: T = c.Top: W = c.Width: H = c.Height
    For Each lado In Array("R", "B", "L", "T", "C")
        Set lb = Nothing
        Set lb = mPgP("ed_p" & lado & "_" & c.Name).Controls("ed_p" & lado & "_" & c.Name)
        If Not lb Is Nothing Then
            Select Case lado
            Case "R": lb.Left = L + W - 6: lb.Top = T + 12: lb.Width = 8: lb.Height = H - 24
            Case "L": lb.Left = L - 2: lb.Top = T + 12: lb.Width = 8: lb.Height = H - 24
            Case "B": lb.Left = L + 12: lb.Top = T + H - 6: lb.Width = W - 24: lb.Height = 8
            Case "T": lb.Left = L + 12: lb.Top = T - 2: lb.Width = W - 24: lb.Height = 8
            Case "C": lb.Left = L + W - 11: lb.Top = T + H - 11: lb.Width = 11: lb.Height = 11
            End Select
        End If
    Next lado
End Sub

Private Sub PosPegasTodas()
    Dim e As Object
    On Error Resume Next
    If mPg Is Nothing Then Exit Sub
    For Each e In mPg
        PosPegas e.Ctl
    Next
End Sub

' as pegas ficam por cima de todos os itens (e da grelha)
Private Sub PegasFrente()
    Dim k As Variant
    On Error Resume Next
    If mPgP Is Nothing Then Exit Sub
    For Each k In mPgP.Keys
        mPgP(k).Controls(CStr(k)).ZOrder 0
    Next
End Sub

Private Sub RemoverPegas()
    Dim k As Variant
    On Error Resume Next
    If Not mPgP Is Nothing Then
        For Each k In mPgP.Keys
            mPgP(k).Controls.Remove CStr(k)
        Next
    End If
    Set mPg = Nothing
    Set mPgP = Nothing
End Sub

Private Function HexDe(ByVal col As Long) As String
    If col < 0 Then HexDe = "": Exit Function
    HexDe = Right$("0" & Hex(col And &HFF), 2) & Right$("0" & Hex((col \ &H100) And &HFF), 2) & Right$("0" & Hex((col \ &H10000) And &HFF), 2)
End Function

Private Function ParseHex(ByVal s As String) As Long
    Dim r As Long, g As Long, b As Long
    On Error GoTo Erro
    s = Replace(UCase$(Trim$(s)), "#", "")
    If Len(s) <> 6 Then ParseHex = -1: Exit Function
    r = CLng("&H" & Mid$(s, 1, 2))
    g = CLng("&H" & Mid$(s, 3, 2))
    b = CLng("&H" & Mid$(s, 5, 2))
    ParseHex = RGB(r, g, b)
    Exit Function
Erro:
    ParseHex = -1
End Function

' botao direito num item: cor de fundo e cor do texto
Public Sub CoresDe(ByVal c As Object)
    Dim s As String, v As Long, cur As String
    On Error Resume Next
    cur = ""
    cur = HexDe(c.BackColor)
    s = InputBox("Cor de FUNDO de '" & c.Name & "' em RRGGBB (ex.: E85D04 = laranja)." & vbCrLf & "Deixe vazio para n" & ChrW(227) & "o mudar.", "Editor", cur)
    If Len(Trim$(s)) > 0 Then
        v = ParseHex(s)
        If v >= 0 Then
            If TypeName(c) = "Label" Then
                If c.BackStyle = 0 Then
                    If ParDe(c.Name) Is Nothing Then c.BackStyle = 1
                End If
            End If
            c.BackColor = v
            If Not ParDe(c.Name) Is Nothing Then EasyMsg "O fundo deste bot" & ChrW(227) & "o muda quando abrir a janela outra vez.", vbInformation, "Editor"
        End If
    End If
    Dim ft As String, tam As Double, neg As Boolean
    ft = FontDe(c)
    If Len(ft) > 0 Then
        tam = Val(Split(ft, "|")(0)): neg = (Split(ft, "|")(1) = "1")
        s = InputBox("Tamanho da LETRA de '" & c.Name & "' (n" & ChrW(250) & "mero, ex.: 12). Junte B para negrito (12B) ou N para normal." & vbCrLf & "Deixe vazio para n" & ChrW(227) & "o mudar.", "Editor", Fmt(tam) & IIf(neg, "B", ""))
        If Len(Trim$(s)) > 0 Then
            s = UCase$(Trim$(s))
            If Val(s) >= 4 Then c.Font.Size = Val(s)
            If InStr(s, "B") > 0 Then c.Font.Bold = True
            If InStr(s, "N") > 0 Then c.Font.Bold = False
        End If
    End If
    cur = ""
    cur = HexDe(c.ForeColor)
    s = InputBox("Cor do TEXTO de '" & c.Name & "' em RRGGBB." & vbCrLf & "Deixe vazio para n" & ChrW(227) & "o mudar.", "Editor", cur)
    If Len(Trim$(s)) > 0 Then
        v = ParseHex(s)
        If v >= 0 Then c.ForeColor = v
    End If
End Sub

Private Sub CorJanela(ByVal frm As Object)
    Dim s As String, v As Long
    On Error Resume Next
    s = InputBox("Cor da JANELA em RRGGBB (ex.: F0F0F0)." & vbCrLf & "Deixe vazio para n" & ChrW(227) & "o mudar.", "Editor", HexDe(frm.BackColor))
    If Len(Trim$(s)) > 0 Then
        v = ParseHex(s)
        If v >= 0 Then frm.BackColor = v
    End If
End Sub

' ---------- barra do editor: zoom, grelha, alinhar, setas ----------
Private Sub CriarBarraEd()
    Dim defs As Variant, i As Long, p() As String, lb As Object, e As CEdit
    On Error Resume Next
    defs = Array("Z-|Z-", "Z+|Z+", "Grelha|G", "Esq|E", "Topo|T", ChrW(&H25C4) & "|L", ChrW(&H25BA) & "|R", ChrW(&H25B2) & "|U", ChrW(&H25BC) & "|D", "Igual|I", ChrW(&H2190) & "|PL", ChrW(&H2192) & "|PR", ChrW(&H2191) & "|PU", ChrW(&H2193) & "|PD", "<<|Z", "Apagar|A", ChrW(&H2194) & "|CH", ChrW(&H2195) & "|CV")
    Set mTb = New Collection
    For i = 0 To UBound(defs)
        p = Split(CStr(defs(i)), "|")
        Set lb = mForm.Controls.Add("Forms.Label.1", "ed_tb" & (i + 1), True)
        lb.Width = IIf(Len(p(0)) > 3, 40, 22): lb.Height = 18: lb.Top = 4
        If i = 0 Then lb.Left = 6 Else lb.Left = mForm.Controls("ed_tb" & i).Left + mForm.Controls("ed_tb" & i).Width + 3
        lb.Caption = p(0): lb.TextAlign = 2: lb.Font.Size = 9: lb.Font.Bold = True
        lb.BackStyle = 1: lb.BackColor = &HF0F0F0: lb.ForeColor = &H0&
        lb.BorderStyle = 1: lb.BorderColor = &H404040
        lb.ControlTipText = Choose(i + 1, "Diminuir o zoom", "Aumentar o zoom", "Liga / desliga a grelha (encaixa de 5 em 5)", "Alinha os marcados pela esquerda", "Alinha os marcados pelo topo", "Mover os marcados 1 para a esquerda", "Mover os marcados 1 para a direita", "Mover os marcados 1 para cima", "Mover os marcados 1 para baixo", "Mesma largura e altura do primeiro marcado", "Deslocar a vista para a esquerda (com zoom)", "Deslocar a vista para a direita", "Deslocar a vista para cima", "Deslocar a vista para baixo", "Desfazer o ultimo movimento / tamanho (tambem Ctrl+Z)", "APAGAR os itens marcados (ficam escondidos; guardado ao sair)", "Centrar na horizontal: 1 item = no meio da janela; varios = pelo centro do primeiro marcado", "Centrar na vertical: 1 item = no meio da janela; varios = pelo centro do primeiro marcado")
        lb.ZOrder 0
        mTbL(i + 1) = lb.Left
        Set e = New CEdit
        e.LigarBotao lb, CStr(p(1))
        mTb.Add e
    Next
End Sub

Private Sub RemoverBarraEd()
    Dim i As Long
    On Error Resume Next
    If mForm Is Nothing Then Exit Sub
    For i = 1 To NBT
        mForm.Controls.Remove "ed_tb" & i
    Next
    Set mTb = Nothing
    RemoverGrade
End Sub

Private Sub DesenharGrade()
    Dim x As Single, y As Single, lb As Object, w As Single, h As Single, e As Object
    Dim i As Long
    On Error Resume Next
    RemoverGrade
    w = mForm.InsideWidth: h = mForm.InsideHeight
    If w <= 0 Then w = mW0
    If h <= 0 Then h = mH0
    mGN = 0
    For x = 0 To w Step 10
        mGN = mGN + 1
        Set lb = mForm.Controls.Add("Forms.Label.1", "ed_g" & mGN, True)
        lb.Left = x: lb.Top = 0: lb.Width = 1: lb.Height = h: lb.Caption = ""
        lb.BackColor = IIf((x Mod 50) = 0, &HE0A0A0, &HE4E4E4): lb.BorderStyle = 0
    Next
    For y = 0 To h Step 10
        mGN = mGN + 1
        Set lb = mForm.Controls.Add("Forms.Label.1", "ed_g" & mGN, True)
        lb.Left = 0: lb.Top = y: lb.Width = w: lb.Height = 1: lb.Caption = ""
        lb.BackColor = IIf((y Mod 50) = 0, &HE0A0A0, &HE4E4E4): lb.BorderStyle = 0
    Next
    ' os itens do editor ficam por cima da grelha
    For Each e In mEd
        If Not e.Ov Is Nothing Then e.Ov.ZOrder 0
    Next
    PegasFrente
    For i = 1 To NBT
        mForm.Controls("ed_tb" & i).ZOrder 0
    Next
End Sub

Private Sub RemoverGrade()
    Dim i As Long
    On Error Resume Next
    For i = 1 To mGN
        mForm.Controls.Remove "ed_g" & i
    Next
    mGN = 0
End Sub

' acoes dos botoes da barra
Public Sub Acao(ByVal a As String)
    Dim k As Variant, e As Object, m As Single, w As Single, h As Single, primeiro As Boolean, n As Long, fx As Object
    On Error Resume Next
    Select Case a
    Case "E", "T", "I", "L", "R", "U", "D": GuardarDesfazer
    End Select
    Select Case a
    Case "Z": Desfazer
    Case "Z+"
        MudarZoom 1.25
    Case "Z-"
        MudarZoom 0.8
    Case "G"
        mGrade = Not mGrade
        If mGrade Then DesenharGrade Else RemoverGrade
        mForm.Controls("ed_tb3").BackColor = IIf(mGrade, &H80FFFF, &HF0F0F0)
    Case "E", "T"
        IniciarSel
        If mSel.Count < 2 Then Exit Sub
        m = 100000
        For Each k In mSel.Keys
            Set e = mSel(k)
            If a = "E" Then
                If e.Ctl.Left < m Then m = e.Ctl.Left
            Else
                If e.Ctl.Top < m Then m = e.Ctl.Top
            End If
        Next
        For Each k In mSel.Keys
            Set e = mSel(k)
            If a = "E" Then Mover e.Ctl, e.Ov, m - e.Ctl.Left, 0, 0, 0 Else Mover e.Ctl, e.Ov, 0, m - e.Ctl.Top, 0, 0
        Next
    Case "I"
        IniciarSel
        If mSel.Count < 2 Then Exit Sub
        primeiro = True
        For Each k In mSel.Keys
            Set e = mSel(k)
            If primeiro Then
                w = e.Ctl.Width: h = e.Ctl.Height: primeiro = False
            Else
                Mover e.Ctl, e.Ov, 0, 0, w - e.Ctl.Width, h - e.Ctl.Height
            End If
        Next
    Case "A"
        IniciarSel
        If mSel.Count < 1 Then EasyMsg "Marque primeiro o que quer apagar (clique no item; Ctrl + clique para varios).", vbInformation, "Editor": Exit Sub
        If EasyMsg("Apagar " & mSel.Count & " item(ns) marcado(s)?" & vbCrLf & "(Ficam escondidos. Para voltarem, apague a linha 'X|...' correspondente em layout.ini.)", vbYesNo + vbQuestion, "Editor") <> vbYes Then Exit Sub
        For Each k In mSel.Keys
            Set e = mSel(k)
            e.Ctl.Visible = False
            Set fx = Nothing
            Set fx = ParDe(CStr(k))
            If Not fx Is Nothing Then fx.Visible = False
            e.Ov.Visible = False
            mDel.Add CStr(k)
        Next
        Set mSel = CreateObject("Scripting.Dictionary")
    Case "CH", "CV"
        IniciarSel
        If mSel.Count < 1 Then Exit Sub
        GuardarDesfazer
        primeiro = True
        For Each k In mSel.Keys
            Set e = mSel(k)
            If a = "CH" Then
                If primeiro Then
                    If mSel.Count = 1 Then m = (mForm.InsideWidth * 100 / mForm.Zoom) / 2 Else m = e.Ctl.Left + e.Ctl.Width / 2
                    primeiro = False
                End If
                Mover e.Ctl, e.Ov, m - e.Ctl.Width / 2 - e.Ctl.Left, 0, 0, 0
            Else
                If primeiro Then
                    If mSel.Count = 1 Then m = (mForm.InsideHeight * 100 / mForm.Zoom) / 2 Else m = e.Ctl.Top + e.Ctl.Height / 2
                    primeiro = False
                End If
                Mover e.Ctl, e.Ov, 0, m - e.Ctl.Height / 2 - e.Ctl.Top, 0, 0
            End If
        Next
    Case "PL": mForm.ScrollLeft = mForm.ScrollLeft - 60
    Case "PR": mForm.ScrollLeft = mForm.ScrollLeft + 60
    Case "PU": mForm.ScrollTop = mForm.ScrollTop - 60
    Case "PD": mForm.ScrollTop = mForm.ScrollTop + 60
    End Select
    RepoBarra
    Select Case a
    Case "L": MoverSel -1, 0
    Case "R": MoverSel 1, 0
    Case "U": MoverSel 0, -1
    Case "D": MoverSel 0, 1
    End Select
End Sub

' area de deslocamento = ate onde chega o conteudo real (mais uma folga), para se ver sempre o canto inferior direito
Private Sub ExtensaoConteudo()
    Dim c As Object, mx As Single, my As Single, r As Single, b As Single
    On Error Resume Next
    mx = mW0: my = mH0
    For Each c In mForm.Controls
        If Left$(c.Name, 5) <> "ed_tb" Then
            r = 0: b = 0
            r = c.Left + c.Width
            b = c.Top + c.Height
            If r > mx Then mx = r
            If b > my Then my = b
        End If
        Err.Clear
    Next
    mForm.ScrollWidth = mx + 60
    mForm.ScrollHeight = my + 80
End Sub

' ---------- desfazer: guarda a posicao/tamanho de tudo antes de cada alteracao ----------
Private Function FotoGeo() As String
    Dim e As Object, s As String, fx As Object, n As String
    On Error Resume Next
    For Each e In mEd
        n = e.Ctl.Name
        s = s & n & "|" & Fmt(e.Ctl.Left) & "|" & Fmt(e.Ctl.Top) & "|" & Fmt(e.Ctl.Width) & "|" & Fmt(e.Ctl.Height) & ";"
        Set fx = Nothing
        Set fx = ParDe(n)
        If Not fx Is Nothing Then s = s & "fx_" & n & "|" & Fmt(fx.Left) & "|" & Fmt(fx.Top) & "|" & Fmt(fx.Width) & "|" & Fmt(fx.Height) & ";"
    Next
    FotoGeo = s
End Function

Public Sub GuardarDesfazer()
    Dim s As String
    On Error Resume Next
    If mUndo Is Nothing Then Set mUndo = New Collection
    s = FotoGeo()
    If mUndo.Count > 0 Then If mUndo(mUndo.Count) = s Then Exit Sub
    mUndo.Add s
    If mUndo.Count > 200 Then mUndo.Remove 1
End Sub

Public Sub Desfazer()
    Dim s As String, it As Variant, p() As String, c As Object, o As Object, e As Object, cur As String
    On Error Resume Next
    If mUndo Is Nothing Then Exit Sub
    If mUndo.Count = 0 Then Exit Sub
    cur = FotoGeo()
    Do While mUndo.Count > 0 And mUndo(mUndo.Count) = cur      ' ignora fotos iguais ao estado actual
        mUndo.Remove mUndo.Count
    Loop
    If mUndo.Count = 0 Then Exit Sub
    s = mUndo(mUndo.Count)
    mUndo.Remove mUndo.Count
    For Each it In Split(s, ";")
        If Len(it) > 0 Then
            p = Split(CStr(it), "|")
            Set c = Nothing
            Set c = mForm.Controls(p(0))
            If Not c Is Nothing Then
                c.Left = Val(Replace(p(1), ",", ".")): c.Top = Val(Replace(p(2), ",", "."))
                c.Width = Val(Replace(p(3), ",", ".")): c.Height = Val(Replace(p(4), ",", "."))
                Set o = Nothing
                Set o = mForm.Controls("ed_" & p(0))
                If Not o Is Nothing Then o.Left = c.Left: o.Top = c.Top: o.Width = c.Width: o.Height = c.Height
            End If
        End If
    Next
    PosPegasTodas
End Sub

' muda o zoom da janela e o tamanho dela na mesma proporcao (para o conteudo nao ficar cortado)
Private Sub MudarZoom(ByVal f As Double)
    Dim z0 As Double, z1 As Double, r As Double
    On Error Resume Next
    z0 = mForm.Zoom
    z1 = z0 * f
    If z1 > 300 Then z1 = 300
    If z1 < 30 Then z1 = 30
    r = z1 / z0
    mForm.Zoom = z1
    mForm.Width = mW0
    mForm.Height = mH0
    mForm.ScrollBars = 3
    mForm.KeepScrollBarsVisible = 3
    ExtensaoConteudo
    RepoBarra
    ErroZoom "z=" & mForm.Zoom & " w=" & mForm.Width & " h=" & mForm.Height & " sw=" & mForm.ScrollWidth & " err=" & Err.Number & " " & Err.Description
End Sub

Private Sub ErroZoom(ByVal t As String)
    Dim f As Integer
    On Error Resume Next
    f = FreeFile
    Open PastaEasy() & "\editor_log.txt" For Append As #f
    Print #f, Format(Now, "hh:nn:ss") & " zoom: " & t
    Close #f
End Sub

' a barra do editor fica sempre no canto de cima da parte visivel (mesmo com zoom e pano)
Private Sub RepoBarra()
    Dim i As Long, sl As Single, st As Single
    On Error Resume Next
    sl = mForm.ScrollLeft: st = mForm.ScrollTop
    For i = 1 To NBT
        mForm.Controls("ed_tb" & i).Left = mTbL(i) + sl
        mForm.Controls("ed_tb" & i).Top = 4 + st
    Next
End Sub

' teclas durante o editor: ESPACO + rato = pano; + / - = zoom (a roda do rato nao chega aos formularios do VBA)
Private Sub IniciarTeclas()
    Dim h As LongPtr, rc As RECT2
    On Error Resume Next
    h = FindWindowA("ThunderDFrame", mForm.Caption)
    If h <> 0 Then
        GetWindowRect h, rc
        mPPP = (rc.R - rc.L) / mW0
    End If
    If mPPP <= 0 Then mPPP = 1.6
    mSpDown = False: mTick = 0
    If mTmr = 0 Then mTmr = SetTimer(0, 0, 30, AddressOf TimerEd)
    mWheel = 0
    If mHook = 0 Then mHook = SetWindowsHookExA(14, AddressOf MouseProcEd, GetModuleHandleA(vbNullString), 0)   ' roda do rato = zoom
End Sub

Private Sub PararTeclas()
    On Error Resume Next
    If mHook <> 0 Then UnhookWindowsHookEx mHook
    mHook = 0
    If mTmr <> 0 Then KillTimer 0, mTmr
    mTmr = 0
End Sub

Public Sub TimerEd(ByVal hw As LongPtr, ByVal m As Long, ByVal id As LongPtr, ByVal t As Long)
    Dim h As LongPtr, p As POINTAPI, u As Double, z As Double
    On Error Resume Next
    If Not mOn Then PararTeclas: Exit Sub
    h = FindWindowA("ThunderDFrame", mForm.Caption)
    If h = 0 Then Exit Sub
    If GetForegroundWindow() <> h Then mSpDown = False: Exit Sub
    If GetAsyncKeyState(&H11) < 0 And GetAsyncKeyState(&H5A) < 0 Then
        If Not mZd Then mZd = True: Desfazer
    Else
        mZd = False
    End If
    GetCursorPos p
    If GetAsyncKeyState(&H20) < 0 Or GetAsyncKeyState(&H4) < 0 Then      ' espaco ou botao do meio do rato
        If mSpDown Then
            z = mForm.Zoom / mZ0: If z <= 0 Then z = 1
            u = mPPP * z
            mForm.ScrollLeft = mForm.ScrollLeft - (p.X - mLX) / u
            mForm.ScrollTop = mForm.ScrollTop - (p.Y - mLY) / u
        End If
        mSpDown = True: mLX = p.X: mLY = p.Y
    Else
        mSpDown = False
    End If
    If mWheel <> 0 Then
        Dim n As Long, rc As RECT2, z0 As Double, z1 As Double, cx As Double, cy As Double, ax As Double, ay As Double
        n = mWheel \ 120: mWheel = 0
        If n <> 0 Then
            GetWindowRect h, rc
            z0 = mForm.Zoom / mZ0: If z0 <= 0 Then z0 = 1
            ax = (p.X - rc.L) / (mPPP * z0): ay = (p.Y - rc.T) / (mPPP * z0)
            cx = mForm.ScrollLeft + ax: cy = mForm.ScrollTop + ay
            MudarZoom 1.15 ^ n
            z1 = mForm.Zoom / mZ0: If z1 <= 0 Then z1 = 1
            mForm.ScrollLeft = cx - (p.X - rc.L) / (mPPP * z1)
            mForm.ScrollTop = cy - (p.Y - rc.T) / (mPPP * z1)
        End If
    End If
    mTick = mTick + 1
    If mTick Mod 5 = 0 Then
        If GetAsyncKeyState(&H6B) < 0 Or GetAsyncKeyState(&HBB) < 0 Then MudarZoom 1.1
        If GetAsyncKeyState(&H6D) < 0 Or GetAsyncKeyState(&HBD) < 0 Then MudarZoom 0.9
    End If
    RepoBarra
End Sub

' guarda os cliques da roda do rato (so conta; o zoom faz-se no temporizador)
Public Function MouseProcEd(ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Dim ms As MSLLHOOK
    On Error Resume Next
    If nCode = 0 And wParam = &H20A Then
        CopyMemoryEd ms, lParam, LenB(ms)
        mWheel = mWheel + (ms.mouseData \ 65536)
    End If
    MouseProcEd = CallNextHookEx(mHook, nCode, wParam, lParam)
End Function
' v2026-11-24c (declaracoes no topo: o VBA nao aceita Dim/Private a meio do modulo)

' Pasta de dados do plugin: C:\EASY\Dados se existir, senao OneDrive\Claude Point Pear
Private Function PastaEasy() As String
    If Len(Dir("C:\EASY\Dados\", vbDirectory)) > 0 Then PastaEasy = "C:\EASY\Dados" Else PastaEasy = Environ("USERPROFILE") & "\OneDrive\Claude Point Pear"
End Function

' So estes PCs podem mudar as janelas (Ctrl+E). Nos outros o editor nao abre.
Private Function PCS_EDITOR() As String
    PCS_EDITOR = "GRAPHICPRODUCER e PRODUCAO"
End Function

Private Function PodeEditar() As Boolean
    Dim pc As String
    pc = UCase$(Environ$("COMPUTERNAME"))
    PodeEditar = (pc = "GRAPHICPRODUCER" Or pc = "PRODUCAO")
End Function

' pasta do instalador que o Sincronizar EASY leva para o GitHub
Private Function PASTA_SINC() As String
    PASTA_SINC = "C:\EASY\Instalador Servi" & Chr$(231) & "os\"
End Function
