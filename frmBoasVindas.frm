VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmBoasVindas
   Caption         =   "EASY Print"
   ClientHeight    =   3600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4200
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmBoasVindas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Janela de arranque do Corel: logotipo EASY Print + estado da atualizacao. Fecha sozinha (ou ao clicar).
' Os controlos sao criados aqui no codigo (como nos outros forms), por isso nao precisa de .frx.
Private WithEvents mImg As MSForms.Image
Private WithEvents mT2 As MSForms.Label
Private mFim As Boolean
Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal c As String, ByVal t As String) As LongPtr
Private Declare PtrSafe Function GetWindowLongA Lib "user32" (ByVal h As LongPtr, ByVal i As Long) As Long
Private Declare PtrSafe Function SetWindowLongA Lib "user32" (ByVal h As LongPtr, ByVal i As Long, ByVal v As Long) As Long
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal h As LongPtr, ByRef p As Long) As Long
Private Declare PtrSafe Function CreateRoundRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, ByVal w As Long, ByVal hh As Long) As LongPtr
Private Declare PtrSafe Function SetWindowRgn Lib "user32" (ByVal h As LongPtr, ByVal r As LongPtr, ByVal rd As Long) As Long
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal h As LongPtr) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal h As LongPtr, ByVal a As LongPtr, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal hh As Long, ByVal f As Long) As Long

' Aviso de arranque: so o logotipo EASY Print e, por baixo, "Atualizado" a negrito. Sem barra de titulo; fecha sozinho (ou ao clicar).
Public Sub Mostrar(ByVal titulo As String, ByVal subtitulo As String, ByVal logo As String)
    Dim h As LongPtr, st As Long, txt As String, rc(0 To 3) As Long
    On Error Resume Next
    txt = "Atualizado"
    If InStr(1, subtitulo, "poss", vbTextCompare) > 0 Then txt = "Falhou"
    Me.Caption = "EASY Print aviso"
    Me.BackColor = &HF0F0F0
    Me.StartUpPosition = 2
    Me.Width = 134
    Me.Height = 160
    Set mImg = Me.Controls.Add("Forms.Image.1", "imgLogo", True)
    With mImg
        .Left = 4: .Top = 4: .Width = 124: .Height = 105
        .BorderStyle = 0: .BackStyle = 0
        .PictureSizeMode = 3   ' zoom
        If Len(Dir(logo)) > 0 Then .Picture = LoadPicture(logo)
    End With
    Set mT2 = Me.Controls.Add("Forms.Label.1", "lblSub", True)
    With mT2
        .Left = 0: .Top = 112: .Width = 132: .Height = 22
        .Caption = txt: .TextAlign = 2: .BackStyle = 0
        .Font.Size = 14: .Font.Bold = True
        .ForeColor = &H202020
    End With
    Me.Show vbModeless
    h = FindWindowA("ThunderDFrame", Me.Caption)
    If h <> 0 Then
        st = GetWindowLongA(h, -16)
        SetWindowLongA h, -16, st And Not &HC00000     ' tira a barra de titulo e a cruz
        SetWindowPos h, 0, 0, 0, 0, 0, &H27            ' SWP_NOSIZE|NOMOVE|NOZORDER|FRAMECHANGED
        GetWindowRect h, rc(0)
        SetWindowRgn h, CreateRoundRectRgn(0, 0, rc(2) - rc(0) + 1, rc(3) - rc(1) + 1, 36, 36), 1   ' cantos redondos
        ' centra no meio da janela do Corel (no monitor onde o Corel estiver)
        Dim hc As LongPtr, cr(0 To 3) As Long, pw As Long, ph As Long, px As Long, py As Long
        pw = rc(2) - rc(0): ph = rc(3) - rc(1)
        hc = Application.AppWindow.Handle
        If hc <> 0 Then
            If IsIconic(hc) = 0 Then
                GetWindowRect hc, cr(0)
                If (cr(2) - cr(0)) > 300 And (cr(3) - cr(1)) > 200 And cr(0) > -10000 And cr(1) > -10000 Then
                    px = cr(0) + ((cr(2) - cr(0)) - pw) \ 2
                    py = cr(1) + ((cr(3) - cr(1)) - ph) \ 2
                    SetWindowPos h, 0, px, py, 0, 0, &H15            ' SWP_NOSIZE|NOZORDER|NOACTIVATE
                End If
            End If
        End If
    End If
End Sub

' Me.Hide da erro 402 se estiver aberta uma janela modal (ex.: o menu do EASY): ignora o erro, a janela fecha ao fim de uns segundos
Private Sub mImg_Click(): On Error Resume Next: Me.Hide: End Sub
Private Sub mT2_Click(): On Error Resume Next: Me.Hide: End Sub
Private Sub UserForm_Click(): On Error Resume Next: Me.Hide: End Sub
' 05/12 20:55: so impede o X da janela; quando e o CorelDRAW a fechar (ou a atualizacao), deixa fechar - antes
' cancelava sempre e o CorelDRAW nao conseguia fechar enquanto o aviso 'Atualizado' estivesse carregado.
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    On Error Resume Next
    If CloseMode = vbFormControlMenu Then Cancel = 1: Me.Hide
End Sub
