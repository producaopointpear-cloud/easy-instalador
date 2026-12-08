VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmMateriais 
   Caption         =   "UserForm1"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmMateriais.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmMateriais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private WithEvents mTitF As MSForms.Label
Private WithEvents mTit As MSForms.Label
Private WithEvents mTitX As MSForms.Label
Private mEscalada As Boolean, mK As Double
Private mPastaLocal As String   ' pasta do historico deste PC (a pasta comum e a da PRODUCAO, se houver rede)
Private mPicC As Collection   ' imagens ja carregadas (os cartoes do resumo refazem-se a cada clique)

Public Cancelado As Boolean
Public Imprimir As Boolean     ' True = carregou em Print (finaliza e imprime a folha de obra)
Public Voltar As Boolean      ' True = carregou em Anterior (volta ao ultimo objeto)
Public PedirVer As Boolean    ' (nao usado) o preview mostra o rolo no Corel sem esconder a janela
Public Materiais As String   ' uma linha por material (separadas por vbLf)
Public ImpObjetos As String   ' impressao ja escolhida objeto a objeto (janela Objeto)
Public Cliente As String
Public obs As String
Public DescTrabalho As String
Public DataFicha As Date      ' preenchida ao carregar Seguinte (conclusão da ficha)
Public DataEntrega As String
Public Responsavel As String   ' quem faz a ficha (abre sempre em branco)
Private WithEvents txtResp As MSForms.ComboBox
Attribute txtResp.VB_VarHelpID = -1
Private WithEvents txtCliente As MSForms.ComboBox
Attribute txtCliente.VB_VarHelpID = -1
Private txtDescTrab As MSForms.ComboBox
Private WithEvents txtEntrega As MSForms.TextBox
Attribute txtEntrega.VB_VarHelpID = -1
Private WithEvents txtHora As MSForms.TextBox      ' 04/12 (Pedro): hora de entrega (alerta vermelho no Painel 2-3 h antes)
Attribute txtHora.VB_VarHelpID = -1
Private mFmtHora As Boolean
Private mFmtData As Boolean
Private WithEvents pbPrint As MSForms.Label
Private WithEvents pbVoltarM As MSForms.Label
Private WithEvents pbOk As MSForms.Label
Private WithEvents pbSaltar As MSForms.Label

Private WithEvents chkMono As MSForms.CheckBox
Attribute chkMono.VB_VarHelpID = -1
Private WithEvents chkPoli As MSForms.CheckBox
Attribute chkPoli.VB_VarHelpID = -1
Private WithEvents chkCast As MSForms.CheckBox
Attribute chkCast.VB_VarHelpID = -1
Private WithEvents chkFosco As MSForms.CheckBox
Attribute chkFosco.VB_VarHelpID = -1
Private WithEvents chkTransp As MSForms.CheckBox
Attribute chkTransp.VB_VarHelpID = -1
Private WithEvents chkBrilho As MSForms.CheckBox
Attribute chkBrilho.VB_VarHelpID = -1
Private WithEvents chkMate As MSForms.CheckBox
Attribute chkMate.VB_VarHelpID = -1
Private WithEvents chkLonas As MSForms.CheckBox
Attribute chkLonas.VB_VarHelpID = -1
Private WithEvents chkVulc As MSForms.CheckBox
Attribute chkVulc.VB_VarHelpID = -1
Private WithEvents chkIlhos As MSForms.CheckBox
Attribute chkIlhos.VB_VarHelpID = -1
Private chkEsp As MSForms.CheckBox
Private WithEvents chkTecido As MSForms.CheckBox
Attribute chkTecido.VB_VarHelpID = -1
Private WithEvents chkRollup As MSForms.CheckBox
Attribute chkRollup.VB_VarHelpID = -1
Private mBusy As Boolean
Private WithEvents imgPrev As MSForms.Image
Attribute imgPrev.VB_VarHelpID = -1
Private mFx As Boolean
Private WithEvents mt1 As MSForms.Image
Private WithEvents mt2 As MSForms.Image
Private WithEvents mt3 As MSForms.Image
Private WithEvents mt4 As MSForms.Image
Private WithEvents mt5 As MSForms.Image
Private WithEvents mt6 As MSForms.Image
Private WithEvents imgZ As MSForms.Image
Attribute imgZ.VB_VarHelpID = -1
Private fraZ As MSForms.Frame, lblZ As MSForms.Label
Private WithEvents btnZMais As MSForms.CommandButton
Attribute btnZMais.VB_VarHelpID = -1
Private WithEvents btnZMenos As MSForms.CommandButton
Attribute btnZMenos.VB_VarHelpID = -1
Private WithEvents btnZTudo As MSForms.CommandButton
Attribute btnZTudo.VB_VarHelpID = -1
Private WithEvents btnZFechar As MSForms.CommandButton
Attribute btnZFechar.VB_VarHelpID = -1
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
    X As Long
    Y As Long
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
#Else
Private Declare Function PeekMessageMR Lib "user32" Alias "PeekMessageA" (lpMsg As MSG_MR, ByVal hwnd As Long, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Private Declare Sub SleepMR Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#End If
Private mZAberta As Boolean
Private Const RODA_ATIVA As Boolean = False
' quadrados de selecao grandes (desenhados por cima dos normais)
Private WithEvents cx1 As MSForms.Label
Attribute cx1.VB_VarHelpID = -1
Private WithEvents cx2 As MSForms.Label
Attribute cx2.VB_VarHelpID = -1
Private WithEvents cx3 As MSForms.Label
Attribute cx3.VB_VarHelpID = -1
Private WithEvents cx4 As MSForms.Label
Attribute cx4.VB_VarHelpID = -1
Private WithEvents cx5 As MSForms.Label
Attribute cx5.VB_VarHelpID = -1
Private WithEvents cx6 As MSForms.Label
Attribute cx6.VB_VarHelpID = -1
Private WithEvents cx7 As MSForms.Label
Attribute cx7.VB_VarHelpID = -1
Private WithEvents cx8 As MSForms.Label
Attribute cx8.VB_VarHelpID = -1
Private WithEvents cx9 As MSForms.Label
Attribute cx9.VB_VarHelpID = -1
Private WithEvents cx10 As MSForms.Label
Attribute cx10.VB_VarHelpID = -1
Private WithEvents cx11 As MSForms.Label
Attribute cx11.VB_VarHelpID = -1
Private WithEvents cx12 As MSForms.Label
Attribute cx12.VB_VarHelpID = -1
Private WithEvents cx13 As MSForms.Label
Attribute cx13.VB_VarHelpID = -1
Private WithEvents cx14 As MSForms.Label
Attribute cx14.VB_VarHelpID = -1
Private WithEvents cx15 As MSForms.Label
Attribute cx15.VB_VarHelpID = -1
Private WithEvents cx16 As MSForms.Label
Attribute cx16.VB_VarHelpID = -1
Private WithEvents cx17 As MSForms.Label
Attribute cx17.VB_VarHelpID = -1
Private WithEvents cx18 As MSForms.Label
Attribute cx18.VB_VarHelpID = -1
Private WithEvents cx19 As MSForms.Label
Attribute cx19.VB_VarHelpID = -1
Private WithEvents cx20 As MSForms.Label
Attribute cx20.VB_VarHelpID = -1
Private WithEvents cx21 As MSForms.Label
Attribute cx21.VB_VarHelpID = -1
Private WithEvents cx22 As MSForms.Label
Attribute cx22.VB_VarHelpID = -1
Private mAlvo(1 To 22) As Object, mBox(1 To 22) As MSForms.Label, mCat(1 To 22) As MSForms.Label, mNCx As Long, mCxFeito As Boolean
Private Const ESP_X As Single = 1.08, ESP_Y As Single = 1.1
Private lblInfo As MSForms.Label
Private txtObs As MSForms.TextBox
Private WithEvents btnOk As MSForms.CommandButton
Attribute btnOk.VB_VarHelpID = -1
Private WithEvents btnSaltar As MSForms.CommandButton
Attribute btnSaltar.VB_VarHelpID = -1
Private WithEvents btnPrint As MSForms.CommandButton
Private WithEvents btnVoltarM As MSForms.CommandButton
Attribute btnVoltarM.VB_VarHelpID = -1

Private Const ox As Single = 230
Private Const dy As Single = 122          ' espaço no topo para a "Folha de trabalho"
Private Const ZOOM_FORM As Single = 90   ' tamanho de tudo na janela (80 = antigo)
Private Const TAM_LETRA As Single = 12.5  ' tamanho da letra da janela

Private WithEvents mRsSel As MSForms.Label
Private Const RS_W As Single = 87
Private mModoPlanos As Boolean   ' 06/12: janela CONCLUSAO com um preview por plano
Private Const RS_H As Single = 56
Private Const RS_G As Single = 6
Private Const RS_X0 As Single = 10
Private mRsNMat As Long
Private mTemRes As Boolean, mRsCap(1 To 6) As String, mRsVal(1 To 6) As String, mRsApr As Double, mRsEsc As String, mRsPlanos As String, mNumTxt As String
Private mRsLam As String, mRsLamV As Double
Private mRsTot As Double, mRsDesl As Single, mNPl As Long, mPlN(1 To 8) As String, mPlV(1 To 8) As Double

Private Function NovaLbl(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal t As Single, ByVal w As Single, Optional ByVal negrito As Boolean = False) As MSForms.Label
    Dim o As MSForms.Label
    Set o = Me.Controls.Add("Forms.Label.1", nome, True)
    o.Caption = cap: o.Left = L: o.Top = t: o.Width = w: o.Height = 18
    o.Font.Bold = negrito
    Set NovaLbl = o
End Function

' ---------- Aprender o que se escreve (Cliente, Descricao, Responsavel) ----------
' Cada valor usado fica num ficheiro de texto (o mais recente primeiro, sem repetidos, ate 300).
' Partilhado entre computadores: cada PC grava o seu ficheiro (campo_NOMEDOPC.txt) numa pasta comum e le os de todos
' (assim o OneDrive nunca tem dois PCs a gravar o mesmo ficheiro ao mesmo tempo).
' Pasta comum: 1.a linha de C:\MUTOH\historico_pasta.txt; senao a subpasta "historico" da pasta de onde o plugin
' se atualiza (C:\MUTOH\origem.txt, ex.: OneDrive); senao C:\MUTOH\historico\ (so neste PC).
Private Function NovoCombo(ByVal nome As String, ByVal L As Single, ByVal t As Single, ByVal w As Single, ByVal CAMPO As String) As MSForms.ComboBox
    Dim o As MSForms.ComboBox, v As Variant
    Set o = Me.Controls.Add("Forms.ComboBox.1", nome, True)
    o.Left = L: o.Top = t: o.Width = w: o.Height = 23
    o.Style = 0                 ' pode escrever a vontade
    o.MatchEntry = 1            ' completa sozinho com o que ja foi usado
    o.MatchRequired = False
    o.ListRows = 10
    On Error Resume Next
    For Each v In LerHistorico(CAMPO)
        If Len(v) > 0 Then o.AddItem v
    Next
    o.Text = ""
    Set NovoCombo = o
End Function

Private Function PrimeiraLinha(ByVal ficheiro As String) As String
    Dim f As Integer, ln As String
    On Error Resume Next
    If Len(Dir(ficheiro)) = 0 Then Exit Function
    f = FreeFile
    Open ficheiro For Input As #f
    Line Input #f, ln
    Close #f
    PrimeiraLinha = Trim$(ln)
End Function

Private Function PastaExiste(ByVal p As String) As Boolean
    On Error Resume Next
    If Right$(p, 1) = "\" Then p = Left$(p, Len(p) - 1)
    PastaExiste = (Len(p) > 0) And ((GetAttr(p) And vbDirectory) = vbDirectory)
End Function

Private Function PastaHistorico() As String
    Static cache As String
    Dim ln As String, nova As String
    On Error Resume Next
    If Len(cache) > 0 Then PastaHistorico = cache: Exit Function
    ' pasta comum a todos os PCs: OneDrive\Claude Point Pear\Instalador Serviços\historico (ou outra, se houver historico_pasta.txt)
    MkDir PB()
    nova = PB() & "\Instalador Servi" & ChrW(231) & "os"
    MkDir nova
    nova = nova & "\historico"
    MkDir nova
    ln = PrimeiraLinha(PB() & "\historico_pasta.txt")
    If Len(ln) > 0 Then
        If Right$(ln, 1) = "\" Then ln = Left$(ln, Len(ln) - 1)
        MkDir ln
        If PastaExiste(ln) Then nova = ln
    End If
    ' traz o historico das pastas antigas (so copia o que ainda nao existe na pasta comum)
    TrazerHistoricoAntigo nova & "\", PB() & "\historico\"
    If Len(PastaInstaladorOneDrive()) > 0 Then TrazerHistoricoAntigo nova & "\", PastaInstaladorOneDrive() & "historico\"
    TrazerHistoricoAntigo nova & "\", PastaOrigemAntiga()
    mPastaLocal = nova & "\"
    ' 01/12 20:40 (Pedro): clientes, descricoes e responsaveis IGUAIS EM TODOS OS PCs. Desde que o EASY saiu do OneDrive
    ' a pasta acima ficou so neste PC; agora a pasta comum e a pasta partilhada da PRODUCAO (a mesma onde vao os
    ' trabalhos), que todos os PCs do grupo veem. Sem rede: fica a pasta deste PC (e o que se gravar ai continua a aparecer).
    If Len(PrimeiraLinha(PB() & "\historico_pasta.txt")) = 0 Then
        ln = PastaHistRede()
        If Len(ln) > 0 Then
            TrazerHistoricoAntigo ln, mPastaLocal      ' leva o que este PC ja tinha (so os ficheiros que la faltam)
            nova = Left$(ln, Len(ln) - 1)
        End If
    End If
    cache = nova & "\"
    PastaHistorico = cache
End Function

' Pasta do historico na pasta partilhada da PRODUCAO (rede da empresa ou Tailscale), com "\" no fim; "" sem rede
Private Function PastaHistRede() As String
    Dim raiz As Variant, p As String
    On Error Resume Next
    For Each raiz In Array("\\PRODUCAO\PRODUCAO", "\\192.168.1.5\PRODUCAO", "\\192.168.1.8\PRODUCAO", "\\100.69.173.78\PRODUCAO")   ' 02/12: a PRODUCAO mudou de IP
        If PastaExiste(CStr(raiz)) Then
            p = raiz & "\EASY"
            MkDir p
            p = p & "\historico"
            MkDir p
            If PastaExiste(p) Then PastaHistRede = p & "\": Exit Function
        End If
    Next
End Function

' Pasta antiga indicada em PB\origem.txt (com "\" no fim), ou ""
Private Function PastaOrigemAntiga() As String
    Dim o As String
    o = PrimeiraLinha(PB() & "\origem.txt")
    If Len(o) = 0 Then Exit Function
    If Right$(o, 1) <> "\" Then o = o & "\"
    If PastaExiste(o & "historico") Then PastaOrigemAntiga = o & "historico\"
End Function

' Copia os ficheiros .txt de src para dest que ainda nao existem em dest (nunca apaga nem substitui)
Private Sub TrazerHistoricoAntigo(ByVal dest As String, ByVal src As String)
    Dim nomes As New Collection, r As Variant
    On Error Resume Next
    If Len(src) = 0 Then Exit Sub
    If StrComp(src, dest, vbTextCompare) = 0 Then Exit Sub
    If Not PastaExiste(src) Then Exit Sub
    r = Dir(src & "*.txt")
    Do While Len(r) > 0
        nomes.Add CStr(r)
        r = Dir()
    Loop
    For Each r In nomes
        If Len(Dir(dest & r)) = 0 Then FileCopy src & r, dest & r
    Next
End Sub

' Procura no OneDrive deste PC a pasta "Claude Point Pear\Cloud Instalador de Servicos" (com "\" no fim)
Private Function PastaInstaladorOneDrive() As String
    Dim u As String, d As String, raizes As New Collection, r As Variant, sub1 As String
    On Error Resume Next
    u = Environ$("USERPROFILE") & "\"
    d = Dir(u & "OneDrive*", vbDirectory)
    Do While Len(d) > 0
        raizes.Add u & d & "\Claude Point Pear\"
        d = Dir()
    Loop
    For Each r In raizes
        If PastaExiste(CStr(r)) Then
            sub1 = Dir(CStr(r) & "Cloud Instalador de Servi*", vbDirectory)
            If Len(sub1) > 0 Then
                If PastaExiste(CStr(r) & sub1) Then PastaInstaladorOneDrive = CStr(r) & sub1 & "\": Exit Function
            End If
        End If
    Next
End Function

' nome do ficheiro deste PC (sem caracteres invalidos)
Private Function FichPC(ByVal CAMPO As String) As String
    Dim n As String, i As Long, ch As String, r As String
    n = Environ$("COMPUTERNAME")
    If Len(n) = 0 Then n = "PC"
    For i = 1 To Len(n)
        ch = Mid$(n, i, 1)
        If ch Like "[A-Za-z0-9_-]" Then r = r & ch
    Next i
    FichPC = PastaHistorico() & CAMPO & "_" & r & ".txt"
End Function

Private Sub LerFicheiro(ByVal p As String, ByVal c As Collection, ByVal vistos As Object)
    Dim f As Integer, ln As String
    On Error Resume Next
    If Len(Dir(p)) = 0 Then Exit Sub
    f = FreeFile
    Open p For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        ln = Trim$(ln)
        If Len(ln) > 0 Then
            If Not vistos.Exists(UCase$(ln)) Then vistos.Add UCase$(ln), 1: c.Add ln
        End If
    Loop
    Close #f
End Sub

' Junta: primeiro o que este PC usou, depois o dos outros PCs, depois o historico antigo (so deste PC)
Private Function LerHistorico(ByVal CAMPO As String) As Collection
    Dim c As New Collection, vistos As Object, pasta As String, d As String, meu As String
    Dim outros As New Collection, v As Variant
    On Error Resume Next
    Set vistos = CreateObject("Scripting.Dictionary")
    pasta = PastaHistorico()
    meu = FichPC(CAMPO)
    LerFicheiro meu, c, vistos
    ' primeiro a lista de ficheiros (o Dir nao pode ser usado dentro do ciclo)
    d = Dir(pasta & CAMPO & "_*.txt")
    Do While Len(d) > 0
        If StrComp(pasta & d, meu, vbTextCompare) <> 0 Then outros.Add pasta & d
        d = Dir()
    Loop
    For Each v In outros
        LerFicheiro CStr(v), c, vistos
    Next
    LerFicheiro pasta & CAMPO & ".txt", c, vistos
    ' o que este PC gravou na sua pasta (ex.: sem rede) continua a aparecer
    If Len(mPastaLocal) > 0 And StrComp(pasta, mPastaLocal, vbTextCompare) <> 0 Then
        Set outros = New Collection
        d = Dir(mPastaLocal & CAMPO & "_*.txt")
        Do While Len(d) > 0
            outros.Add mPastaLocal & d
            d = Dir()
        Loop
        For Each v In outros
            LerFicheiro CStr(v), c, vistos
        Next
    End If
    If StrComp(pasta, PB() & "\historico\", vbTextCompare) <> 0 Then LerFicheiro PB() & "\historico\" & CAMPO & ".txt", c, vistos
    Set LerHistorico = c
End Function

' Grava so no ficheiro deste PC (o mais recente primeiro, sem repetidos, ate 300)
Private Sub GuardarHistorico(ByVal CAMPO As String, ByVal valor As String)
    Dim antigos As New Collection, vistos As Object, f As Integer, v As Variant, n As Long, p As String
    On Error Resume Next
    valor = Trim$(valor)
    If Len(valor) = 0 Then Exit Sub
    Set vistos = CreateObject("Scripting.Dictionary")
    p = FichPC(CAMPO)
    LerFicheiro p, antigos, vistos
    ' a primeira vez neste PC: leva tambem o historico antigo (so deste PC) para a pasta comum
    If Len(Dir(p)) = 0 Then LerFicheiro PB() & "\historico\" & CAMPO & ".txt", antigos, vistos
    f = FreeFile
    Open p For Output As #f
    Print #f, valor
    n = 1
    For Each v In antigos
        If StrComp(v, valor, vbTextCompare) <> 0 And n < 300 Then Print #f, v: n = n + 1
    Next
    Close #f
End Sub
Private Function NovoTxt(ByVal nome As String, ByVal L As Single, ByVal t As Single, ByVal w As Single) As MSForms.TextBox
    Dim o As MSForms.TextBox
    Set o = Me.Controls.Add("Forms.TextBox.1", nome, True)
    o.Left = L: o.Top = t: o.Width = w: o.Height = 23
    Set NovoTxt = o
End Function

Private Function Chk(ByVal nome As String, ByVal cap As String, ByVal L As Single, ByVal t As Single, ByVal w As Single) As MSForms.CheckBox
    Dim c As MSForms.CheckBox
    Set c = Me.Controls.Add("Forms.CheckBox.1", nome, True)
    c.Caption = cap: c.Left = L: c.Top = t: c.Width = w: c.Height = 20
    Set Chk = c
End Function

Private Function Opt(ByVal nome As String, ByVal cap As String, ByVal grupo As String, ByVal L As Single, ByVal t As Single, ByVal w As Single) As MSForms.CheckBox
    Dim o As MSForms.CheckBox
    Set o = Me.Controls.Add("Forms.CheckBox.1", nome, True)
    o.Caption = cap: o.Left = L: o.Top = t: o.Width = w: o.Height = 20
    Set Opt = o
End Function

Private Sub UserForm_Initialize()
    Dim lbl As MSForms.Label
    Cancelado = True
    Me.Caption = "CONCLUS" & ChrW(195) & "O"
    Me.Width = 690
    Me.Height = 440 + dy

    ' ---------- FOLHA DE TRABALHO (topo) ----------
    ' (sem titulo: os 3 campos ficam distribuidos na faixa de cima)
    Set lbl = NovaLbl("lblCli", "Cliente: *", 12, 21, 150, True)
    Set txtCliente = NovoCombo("txtCliente", 165, 18, 235, "clientes")
    Set lbl = NovaLbl("lblDF", "Data da ficha:", 412, 21, 108, True)
    Set lbl = NovaLbl("lblDFv", Format(Date, "dd/mm/yyyy"), 522, 21, 150)
    lbl.TextAlign = fmTextAlignRight          ' data da ficha encostada à direita (alinhada com o fim das caixas)
    Set lbl = NovaLbl("lblDT", "Descrição: *", 12, 53, 150, True)
    Set txtDescTrab = NovoCombo("txtDescTrab", 165, 50, 535.5, "descricoes")
    Set lbl = NovaLbl("lblDE", "Data de entrega:", 12, 90, 150, True)
    Set txtEntrega = NovoTxt("txtEntrega", 175, 87, 95)
    Set lbl = NovaLbl("lblHora", "Hora:", 285, 90, 50, True)
    Set txtHora = NovoTxt("txtHora", 338, 87, 62)              ' termina ao mesmo nível da caixa do Cliente
    txtHora.ControlTipText = "Hora de entrega (ex.: 1500 = 15:00)"
    Set lbl = NovaLbl("lblResp", "Responsável: *", 412, 85, 108, True)
    Set txtResp = NovoCombo("txtResp", 522, 82, 150, "responsaveis")
    Set lbl = Me.Controls.Add("Forms.Label.1", "linFT", True)
    lbl.Left = 12: lbl.Top = dy - 8: lbl.Width = 660: lbl.Height = 2: lbl.BackColor = &H808080

    Set imgPrev = Me.Controls.Add("Forms.Image.1", "imgPrev", True)
    With imgPrev
        .Left = 12: .Top = 12 + dy: .Width = 210: .Height = 262
        .BorderStyle = fmBorderStyleSingle
        .BackColor = &HFFFFFF
        .PictureSizeMode = fmPictureSizeModeZoom
        .ControlTipText = "Clique para ampliar (clique outra vez para voltar)"
    End With
    Set lblInfo = Me.Controls.Add("Forms.Label.1", "lblInfo", True)
    With lblInfo
        .Left = 12: .Top = 278 + dy: .Width = 210: .Height = 30
        .TextAlign = fmTextAlignCenter
    End With

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblImp", True)
    lbl.Caption = "IMPRESSÃO": lbl.Left = ox + 14: lbl.Top = 8 + dy: lbl.Width = 200: lbl.Height = 20
    lbl.Font.Bold = True: lbl.Font.Size = 12

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblVin", True)
    lbl.Caption = "Vinil": lbl.Left = ox + 14: lbl.Top = 32 + dy: lbl.Width = 190: lbl.Height = 18: lbl.Font.Bold = True
    Set chkMono = Opt("chkMono", "Monomérico", "", ox + 34, 54 + dy, 170)
    Set chkPoli = Opt("chkPoli", "Polimérico", "", ox + 34, 74 + dy, 170)
    Set chkCast = Opt("chkCast", "Cast", "", ox + 34, 94 + dy, 170)
    Set chkFosco = Opt("chkFosco", "Fosco", "", ox + 34, 114 + dy, 170)
    Set chkTransp = Opt("chkTransp", "Transparente", "", ox + 34, 134 + dy, 170)
    Set chkEsp = Chk("chkEsp", "Espelhado", ox + 56, 154 + dy, 140)

    ' coluna da direita: lonas (com vulcanizada / ilhos), tecido e roll-ups
    Set chkLonas = Chk("chkLonas", "Lonas", ox + 224, 32 + dy, 150)
    chkLonas.Font.Bold = True
    Set chkVulc = Chk("chkVulc", "Vulcanizada", ox + 246, 54 + dy, 150)
    Set chkIlhos = Chk("chkIlhos", "Com ilhós", ox + 246, 74 + dy, 150)
    Set chkTecido = Chk("chkTecido", "Tecido", ox + 224, 98 + dy, 150)
    chkTecido.Font.Bold = True
    Set chkRollup = Chk("chkRollup", "Roll-ups", ox + 224, 122 + dy, 150)
    chkRollup.Font.Bold = True

    ' laminacao: por baixo, antes das observacoes
    Set lbl = Me.Controls.Add("Forms.Label.1", "lblLam", True)
    lbl.Caption = "Laminação": lbl.Left = ox + 14: lbl.Top = 184 + dy: lbl.Width = 190: lbl.Height = 18: lbl.Font.Bold = True
    Set chkBrilho = Opt("chkBrilho", "Brilho", "", ox + 34, 206 + dy, 120)
    Set chkMate = Opt("chkMate", "Mate", "", ox + 164, 206 + dy, 120)

    Set lbl = Me.Controls.Add("Forms.Label.1", "lblObs", True)
    lbl.Caption = "Observações (opcional):": lbl.Left = ox + 14: lbl.Top = 244 + dy: lbl.Width = 300: lbl.Height = 18
    Set txtObs = Me.Controls.Add("Forms.TextBox.1", "txtObs", True)
    txtObs.Left = ox + 14: txtObs.Top = 263 + dy: txtObs.Width = 410: txtObs.Height = 73
    txtObs.MultiLine = True: txtObs.EnterKeyBehavior = True

    Set btnOk = Me.Controls.Add("Forms.CommandButton.1", "btnOk", True)
    btnOk.Left = ox + 224: btnOk.Top = 346 + dy: btnOk.Width = 100: btnOk.Height = 28
    btnOk.Caption = "Finalizar": btnOk.Default = True
    Set btnSaltar = Me.Controls.Add("Forms.CommandButton.1", "btnSaltar", True)
    btnSaltar.Left = ox + 330: btnSaltar.Top = 346 + dy: btnSaltar.Width = 94: btnSaltar.Height = 28
    btnSaltar.Caption = "Cancelar": btnSaltar.Cancel = True
    Set btnPrint = Me.Controls.Add("Forms.CommandButton.1", "btnPrint", True)
    btnPrint.Left = 270: btnPrint.Top = 677: btnPrint.Width = 100: btnPrint.Height = 28
    btnPrint.Caption = "Print"
    btnPrint.ControlTipText = "Finaliza e imprime a folha de obra (impressora em impressora.txt)"
    Set btnVoltarM = Me.Controls.Add("Forms.CommandButton.1", "btnVoltarM", True)
    btnVoltarM.Left = ox + 118: btnVoltarM.Top = 346 + dy: btnVoltarM.Width = 100: btnVoltarM.Height = 28
    btnVoltarM.Caption = "Anterior"
    btnVoltarM.ControlTipText = "Volta ao ultimo objeto sem perder nada"

    Painel "painelFT", 6, 4, 678, dy - 14
    Painel "painelImp", ox + 4, dy + 2, 432, 338
    PorLogo 50, 306 + dy, 134, 100
    LetraMaior
    Espacar
    Tema
    AtualizarEstado
End Sub
' Logotipo Point Pear (logo_janela.jpg); se faltar, nao aparece
Private Sub PorLogo(ByVal L As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single)
    Dim im As MSForms.Image
    Set im = Me.Controls.Add("Forms.Image.1", "imgLogo", True)
    im.Left = L: im.Top = t: im.Width = w: im.Height = h
    im.BorderStyle = 0: im.BackStyle = 0
    im.PictureSizeMode = fmPictureSizeModeZoom
    On Error Resume Next
    im.Picture = LoadPicture(PB() & "\logo_janela.jpg")
    If Err.Number <> 0 Then im.Visible = False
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
                c.BackStyle = 1: c.BackColor = CARTAO: c.ForeColor = DESTAQUE: c.BorderStyle = 0: c.Font.Bold = True
            Else
                c.BackStyle = 0
                If c.Font.Bold Or c.Font.Size > TAM_LETRA Then
                    c.ForeColor = DESTAQUE: c.Font.Bold = True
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

Private Function PicDe(ByVal f As String) As StdPicture
    Dim p As StdPicture
    On Error Resume Next
    If mPicC Is Nothing Then Set mPicC = New Collection
    Set p = mPicC(f)
    Err.Clear
    If p Is Nothing Then
        Set p = LoadPicture(f)
        mPicC.Add p, f
    End If
    Set PicDe = p
End Function

Private Function NovaImagem(ByVal nome As String, ByVal L As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, ByVal ficheiro As String) As MSForms.Image
    Dim im As MSForms.Image
    On Error GoTo Erro
    Set im = Me.Controls.Add("Forms.Image.1", nome, True)
    im.Left = L: im.Top = t: im.Width = w: im.Height = h
    im.BorderStyle = 0: im.BackStyle = 0: im.SpecialEffect = 0
    im.PictureSizeMode = 1   ' esticar
    im.Picture = PicDe(ficheiro)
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
    Const s As Double = 2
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
    iw = CLng(w * s): ih = CLng(h * s)
    If iw < 4 Or ih < 4 Then Exit Function
    rowB = ((iw * 3 + 3) \ 4) * 4
    ReDim buf(0 To rowB * ih - 1)
    cx = (mL + (w - mR)) / 2 * s: cy = (mT + (h - mB)) / 2 * s
    hw = ((w - mR) - mL) / 2 * s: hh = ((h - mB) - mT) / 2 * s
    rr = r * s: If rr > hw Then rr = hw
    If rr > hh Then rr = hh
    so = 1.5 * s: bl = 2.5 * s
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
                a = 0.5 - (d + s): If a < 0 Then a = 0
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
Private Function DistRR(ByVal X As Double, ByVal Y As Double, ByVal cx As Double, ByVal cy As Double, _
                        ByVal hw As Double, ByVal hh As Double, ByVal r As Double) As Double
    Dim qx As Double, qy As Double, ox As Double, oy As Double, m As Double
    qx = Abs(X - cx) - (hw - r): qy = Abs(Y - cy) - (hh - r)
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
    If Len(caminho) > 0 Then imgPrev.Picture = LoadPicture(caminho)
    If mModoPlanos Then MontarMateriais: Me.Repaint: Exit Sub     ' 06/12: um bloco por plano (pode ter mudado o numero de planos)
    ' 05/12 19:10 (Pedro): com blocos por material o imgPrev esta escondido - refazer tambem a imagem de cada material
    Dim g As Long, im As Object, f As String
    For g = 1 To 6
        Set im = Nothing
        Set im = Me.Controls("mt_i" & g)
        If Not im Is Nothing Then
            f = ""
            f = SangriaMiras.MatPrevI(g)
            If Len(f) > 0 Then im.Picture = LoadPicture(f)
            Set im = Nothing: Set im = Me.Controls("mt_p" & g)
            If Not im Is Nothing Then im.Caption = SangriaMiras.MatPlanosI(g) & IIf(SangriaMiras.MatPlanosI(g) = 1, " plano", " planos")
            Set im = Nothing: Set im = Me.Controls("mt_d" & g)
            If Not im Is Nothing Then im.Caption = Format(SangriaMiras.MatLargI(g), "0.00") & " x " & Format(SangriaMiras.MatCompI(g), "0.00") & " m"
        End If
    Next g
    Me.Repaint
End Sub

Private Sub imgPrev_Click()
    ' esconde a janela para editar o plano no Corel; a ficha volta com tudo o que estava preenchido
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
Private Sub PorImagemZ(ByVal L As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single)
    Dim iw As Single, ih As Single
    On Error Resume Next
    iw = fraZ.InsideWidth: ih = fraZ.InsideHeight
    If L > 0 Then L = 0
    If t > 0 Then t = 0
    If L < iw - w Then L = iw - w
    If t < ih - h Then t = ih - h
    imgZ.Move L, t, w, h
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
    For Each c In Me.Controls
        c.Left = c.Left * ESP_X: c.Top = c.Top * ESP_Y
        If Left$(c.Name, 6) = "painel" Or c.Height <= 3 Then c.Width = c.Width * ESP_X
        If Left$(c.Name, 6) = "painel" Then c.Height = c.Height * ESP_Y
    Next
End Sub

' ---------- Quadrados de selecao grandes ----------
' Por cima de cada quadradinho normal desenha um quadrado maior (o certo e a bola em Wingdings) e uma
' "tampa" transparente que apanha o clique em todo o controlo e muda o valor do controlo verdadeiro.
Private Sub CaixasGrandes()
    Const s As Single = 20
    Dim c As Object, bx As MSForms.Label, ct As MSForms.Label, n As Long
    On Error Resume Next
    If mCxFeito Then AtualizarCaixas: Exit Sub
    mCxFeito = True
    For Each c In Me.Controls
        If TypeName(c) = "CheckBox" Or TypeName(c) = "OptionButton" Then
            If c.Visible And n < UBound(mAlvo) Then
                n = n + 1
                Set mAlvo(n) = c
                c.Caption = "    " & LTrim$(c.Caption)
                Set bx = Me.Controls.Add("Forms.Label.1", "cxBox" & n, True)
                bx.Left = c.Left: bx.Top = c.Top + (c.Height - s) / 2: bx.Width = s: bx.Height = s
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
                End Select
            End If
        End If
    Next
    mNCx = n
    AtualizarCaixas
End Sub

' desenha o certo / a bola conforme o valor de cada controlo
Private Sub AtualizarCaixas()
    Dim i As Long, a As Object
    On Error Resume Next
    For i = 1 To mNCx
        Set a = mAlvo(i)
        If a.Value Then
            If TypeName(a) = "OptionButton" Then mBox(i).Caption = ChrW(&H25CF) Else mBox(i).Caption = ChrW(&H2713)
        Else
            mBox(i).Caption = ""
        End If
        mBox(i).Visible = a.Visible: mCat(i).Visible = a.Visible
        If a.Enabled Then
            mBox(i).ForeColor = &H1A1A1A: mBox(i).BackColor = &HFFFFFF
        Else
            mBox(i).ForeColor = &HA0A0A0: mBox(i).BackColor = &HE8E8E8
        End If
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

Private Sub Painel(ByVal nome As String, ByVal L As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single)
    Dim p As MSForms.Label
    Set p = Me.Controls.Add("Forms.Label.1", nome, True)
    p.Left = L: p.Top = t: p.Width = w: p.Height = h: p.Caption = ""
End Sub

' Letra maior em todos os controlos (os títulos que já são maiores ficam como estão)
Private Sub LetraMaior()
    Dim c As Object
    On Error Resume Next
    For Each c In Me.Controls
        If c.Font.Size < TAM_LETRA Then c.Font.Size = TAM_LETRA
    Next
End Sub

' Altura extra para a caixa de resumo que o SangriaMiras acrescenta por baixo (lblResumoImp)
Public Function TopoResumo() As Single
    TopoResumo = (402 + dy) * ESP_Y
End Function

' (o 3.º parâmetro já não é usado: as placas escolhem-se na janela do bleed)
Public Sub Preparar(ByVal caminho As String, ByVal info As String, Optional ByVal placa As String = "")
    lblInfo.Caption = info
    If InStr(info, "n.") > 0 Then mNumTxt = Mid$(info, InStr(info, "n.")) Else mNumTxt = info
    On Error Resume Next
    If Len(caminho) > 0 Then imgPrev.Picture = LoadPicture(caminho)
End Sub

Private Sub AtualizarEstado()
    If mBusy Then Exit Sub
    mBusy = True
    chkEsp.Enabled = chkTransp.Value
    If Not chkEsp.Enabled Then chkEsp.Value = False
    chkVulc.Enabled = chkLonas.Value: chkIlhos.Enabled = chkLonas.Value
    If Not chkLonas.Value Then chkVulc.Value = False: chkIlhos.Value = False
    mBusy = False
    MontarResumo
End Sub

' vinil: um tipo de cada vez (clicar outra vez tira-o)
Private Sub ExclVinil(ByVal quem As String)
    If mBusy Then Exit Sub
    mBusy = True
    If quem <> "chkMono" Then chkMono.Value = False
    If quem <> "chkPoli" Then chkPoli.Value = False
    If quem <> "chkCast" Then chkCast.Value = False
    If quem <> "chkFosco" Then chkFosco.Value = False
    If quem <> "chkTransp" Then chkTransp.Value = False
    mBusy = False
    AtualizarEstado
End Sub
Private Sub chkMono_Click(): ExclVinil "chkMono": End Sub
Private Sub chkPoli_Click(): ExclVinil "chkPoli": End Sub
Private Sub chkCast_Click(): ExclVinil "chkCast": End Sub
Private Sub chkFosco_Click(): ExclVinil "chkFosco": End Sub
Private Sub chkTransp_Click(): ExclVinil "chkTransp": End Sub

Private Sub chkBrilho_Click()
    If mBusy Then Exit Sub
    mBusy = True
    If chkBrilho.Value Then chkMate.Value = False
    mBusy = False
    MontarResumo
End Sub
Private Sub chkMate_Click()
    If mBusy Then Exit Sub
    mBusy = True
    If chkMate.Value Then chkBrilho.Value = False
    mBusy = False
    MontarResumo
End Sub

' Lonas, Tecido e Roll-ups: só um de cada vez (clicar outra vez tira-o)
Private Sub ExclLonas(ByVal quem As String)
    If mBusy Then Exit Sub
    mBusy = True
    If quem <> "chkLonas" Then chkLonas.Value = False
    If quem <> "chkTecido" Then chkTecido.Value = False
    If quem <> "chkRollup" Then chkRollup.Value = False
    mBusy = False
    AtualizarEstado
End Sub
Private Sub chkLonas_Click(): ExclLonas "chkLonas": End Sub
' o responsavel tambem fica em maiusculas
Private Sub txtResp_Change()
    Dim p As Long
    If mBusy Then Exit Sub
    If txtResp.Text = UCase$(txtResp.Text) Then Exit Sub
    mBusy = True
    p = txtResp.SelStart
    txtResp.Text = UCase$(txtResp.Text)
    txtResp.SelStart = p
    mBusy = False
End Sub
' o nome do cliente fica sempre em maiusculas (ja ao escrever)
Private Sub txtCliente_Change()
    Dim p As Long
    If mBusy Then Exit Sub
    If txtCliente.Text = UCase$(txtCliente.Text) Then Exit Sub
    mBusy = True
    p = txtCliente.SelStart
    txtCliente.Text = UCase$(txtCliente.Text)
    txtCliente.SelStart = p
    mBusy = False
End Sub
Private Sub chkTecido_Click(): ExclLonas "chkTecido": End Sub
Private Sub chkRollup_Click(): ExclLonas "chkRollup": End Sub
' lonas: Vulcanizada e/ou Com ilhos; sem nenhuma = lona simples
' Recolhe o que esta escrito sem validar (Anterior: nao perde nada)
Public Sub Recolher()
    Dim s As String
    On Error Resume Next
    If chkMono.Value Then
        s = s & "Vinil monomérico" & vbLf
    ElseIf chkPoli.Value Then
        s = s & "Vinil polimérico" & vbLf
    ElseIf chkCast.Value Then
        s = s & "Vinil cast" & vbLf
    ElseIf chkFosco.Value Then
        s = s & "Vinil fosco" & vbLf
    ElseIf chkTransp.Value Then
        s = s & "Vinil transparente" & IIf(chkEsp.Value, " (espelhado)", "") & vbLf
    End If
    If chkLonas.Value Then
        s = s & "Lonas" & vbLf
        If chkVulc.Value Then s = s & "Lonas vulcanizada" & vbLf
        If chkIlhos.Value Then s = s & "Lonas com ilhós" & vbLf
    End If
    If chkTecido.Value Then s = s & "Tecido" & vbLf
    If chkRollup.Value Then s = s & "Roll-ups" & vbLf
    If chkBrilho.Value Then
        s = s & "Laminação brilho" & vbLf
    ElseIf chkMate.Value Then
        s = s & "Laminação mate" & vbLf
    End If
    If Len(s) > 0 Then Materiais = Left$(s, Len(s) - 1) Else Materiais = ""
    DataEntrega = Trim(txtEntrega.Text)
    If Len(DataEntrega) > 0 And Len(Trim(txtHora.Text)) > 0 Then DataEntrega = DataEntrega & " " & Trim(txtHora.Text)
    Cliente = UCase$(Trim(txtCliente.Text))
    DescTrabalho = Trim(txtDescTrab.Text)
    Responsavel = UCase$(Trim(txtResp.Text))
    obs = Trim(txtObs.Text)
End Sub

' Repoe o que o utilizador tinha escrito (ao voltar do passo anterior)
Public Sub Restaurar(ByVal mat As String, ByVal cli As String, ByVal desc As String, ByVal ent As String, ByVal resp As String, ByVal ob As String)
    On Error Resume Next
    If InStr(mat, "Vinil monomérico") > 0 Then chkMono.Value = True
    If InStr(mat, "Vinil polimérico") > 0 Then chkPoli.Value = True
    If InStr(mat, "Vinil cast") > 0 Then chkCast.Value = True
    If InStr(mat, "Vinil fosco") > 0 Then chkFosco.Value = True
    If InStr(mat, "Vinil transparente") > 0 Then chkTransp.Value = True
    If InStr(mat, "(espelhado)") > 0 Then chkEsp.Value = True
    If InStr(mat, "Lonas") > 0 Then chkLonas.Value = True
    If InStr(mat, "Lonas vulcanizada") > 0 Then chkVulc.Value = True
    If InStr(mat, "ilhós") > 0 Then chkIlhos.Value = True
    If InStr(mat, "Tecido") > 0 Then chkTecido.Value = True
    If InStr(mat, "Roll-ups") > 0 Then chkRollup.Value = True
    If InStr(mat, "brilho") > 0 Then chkBrilho.Value = True
    If InStr(mat, "mate") > 0 Then chkMate.Value = True
    txtCliente.Text = cli
    txtDescTrab.Text = desc
    If InStr(ent, " ") > 0 Then                ' "dd/mm/aaaa hh:mm": a hora vai para a caixa Hora
        txtEntrega.Text = Left$(ent, InStr(ent, " ") - 1): txtHora.Text = Trim$(Mid$(ent, InStr(ent, " ") + 1))
    Else
        txtEntrega.Text = ent
    End If
    txtResp.Text = resp
    txtObs.Text = ob
End Sub

Private Sub btnVoltarM_Click()
    If ZoomAberto() Then FecharZoom: Exit Sub
    Recolher
    Voltar = True
    Cancelado = True
    Me.Hide
End Sub

Private Sub btnSaltar_Click()
    If ZoomAberto() Then FecharZoom: Exit Sub   ' Esc na vista grande so a fecha
    Cancelado = True
    Me.Hide
End Sub

Private Sub btnPrint_Click()
    If ZoomAberto() Then FecharZoom: Exit Sub
    Cancelado = True
    Imprimir = False
    btnOk_Click                       ' mesmas verificacoes do Finalizar
    If Not Cancelado Then Imprimir = True
End Sub

Private Sub btnOk_Click()
    Dim s As String
    If ZoomAberto() Then FecharZoom: Exit Sub   ' Enter na vista grande so a fecha
    If chkMono.Value Then
        s = s & "Vinil monomérico" & vbLf
    ElseIf chkPoli.Value Then
        s = s & "Vinil polimérico" & vbLf
    ElseIf chkCast.Value Then
        s = s & "Vinil cast" & vbLf
    ElseIf chkFosco.Value Then
        s = s & "Vinil fosco" & vbLf
    ElseIf chkTransp.Value Then
        s = s & "Vinil transparente" & IIf(chkEsp.Value, " (espelhado)", "") & vbLf
    End If
    If chkLonas.Value Then
        s = s & "Lonas" & vbLf
        If chkVulc.Value Then s = s & "Lonas vulcanizada" & vbLf
        If chkIlhos.Value Then s = s & "Lonas com ilhós" & vbLf
    End If
    If chkTecido.Value Then s = s & "Tecido" & vbLf
    If chkRollup.Value Then s = s & "Roll-ups" & vbLf
    If chkBrilho.Value Then
        s = s & "Laminação brilho" & vbLf
    ElseIf chkMate.Value Then
        s = s & "Laminação mate" & vbLf
    End If
    If Len(s) = 0 And Len(ImpObjetos) = 0 Then
        EditorLayout.EasyMsg "Escolha o material de cada objeto na janela do bleed (carregue em ""Anterior"").", vbExclamation, "CONCLUS" & ChrW(195) & "O"
        Exit Sub
    End If
    DataEntrega = Trim(txtEntrega.Text)
    If Len(DataEntrega) > 0 Then
        Dim dg As String, dd As Date, okD As Boolean
        dg = Replace(DataEntrega, "/", "")
        If Len(dg) = 8 And IsNumeric(dg) Then
            On Error Resume Next
            dd = DateSerial(CInt(Mid$(dg, 5, 4)), CInt(Mid$(dg, 3, 2)), CInt(Left$(dg, 2)))
            okD = (Day(dd) = CInt(Left$(dg, 2)) And Month(dd) = CInt(Mid$(dg, 3, 2)) And Err.Number = 0)
            On Error GoTo 0
        End If
        If Not okD Then
            EditorLayout.EasyMsg "Escreva a data de entrega s" & ChrW(243) & " com n" & ChrW(250) & "meros, por exemplo 20112026 (ou deixe vazio).", vbExclamation, "CONCLUS" & ChrW(195) & "O"
            txtEntrega.SetFocus
            Exit Sub
        End If
        If dd < Date Then
            EditorLayout.EasyMsg "A data de entrega n" & ChrW(227) & "o pode ser anterior a hoje (" & Format(Date, "dd/mm/yyyy") & ").", vbExclamation, "CONCLUS" & ChrW(195) & "O"
            txtEntrega.SetFocus
            Exit Sub
        End If
        DataEntrega = Format(dd, "dd/mm/yyyy")
    End If
    ' hora de entrega (opcional): hh:mm
    Dim hr As String, hh As Long, mi As Long
    hr = Replace(Trim(txtHora.Text), ":", "")
    If Len(hr) > 0 Then
        If Len(DataEntrega) = 0 Then
            EditorLayout.EasyMsg "Escreva primeiro a data de entrega (a hora fica nesse dia).", vbExclamation, "CONCLUS" & ChrW(195) & "O"
            txtEntrega.SetFocus
            Exit Sub
        End If
        If Len(hr) = 3 Then hr = "0" & hr
        If Len(hr) = 1 Or Len(hr) = 2 Then hr = Right$("0" & hr, 2) & "00"
        If Len(hr) <> 4 Or Not IsNumeric(hr) Then hh = 99 Else hh = CLng(Left$(hr, 2)): mi = CLng(Right$(hr, 2))
        If hh > 23 Or mi > 59 Then
            EditorLayout.EasyMsg "Escreva a hora de entrega s" & ChrW(243) & " com n" & ChrW(250) & "meros, por exemplo 1500 (15:00), ou deixe vazio.", vbExclamation, "CONCLUS" & ChrW(195) & "O"
            txtHora.SetFocus
            Exit Sub
        End If
        DataEntrega = DataEntrega & " " & Format(hh, "00") & ":" & Format(mi, "00")
    End If
    Cliente = UCase$(Trim(txtCliente.Text))
    DescTrabalho = Trim(txtDescTrab.Text)
    If Len(Cliente) = 0 Or Len(DescTrabalho) = 0 Then
        EditorLayout.EasyMsg "Preencha o Cliente e a Descrição do trabalho antes de carregar Seguinte.", vbExclamation, "CONCLUS" & ChrW(195) & "O"
        If Len(Cliente) = 0 Then txtCliente.SetFocus Else txtDescTrab.SetFocus
        Exit Sub
    End If
    Responsavel = UCase$(Trim(txtResp.Text))
    If Len(Responsavel) = 0 Then
        EditorLayout.EasyMsg "Preencha o Responsável (quem faz a ficha) antes de carregar Seguinte.", vbExclamation, "CONCLUS" & ChrW(195) & "O"
        txtResp.SetFocus
        Exit Sub
    End If
    DataFicha = Now
    GuardarHistorico "clientes", Cliente
    GuardarHistorico "descricoes", DescTrabalho
    GuardarHistorico "responsaveis", Responsavel
    If Len(s) > 0 Then Materiais = Left$(s, Len(s) - 1) Else Materiais = ""   ' sem material escolhido: Left$(s,-1) dava erro 5
    obs = Trim(txtObs.Text)
    Cancelado = False
    Me.Hide
End Sub

' ---------------------------------------------------------------------------
' Resumo de impressao (parte de baixo): cartoes com um desenho para cada valor,
' e por baixo do logotipo os m2 de cada material (vinil, lona, cast, placas...).
' 4 desenhos; o clique em "Estilo n/4" muda e fica guardado neste PC.
' ---------------------------------------------------------------------------

Public Sub DefinirResumo(ByVal rolo As Double, ByVal lg As Double, ByVal vinil As Double, ByVal lamin As Double, _
                         ByVal areaP As Double, ByVal apr As Double, ByVal esc As Long)
    Dim m2 As String
    m2 = " m" & ChrW(178)
    mRsCap(1) = "ROLO": mRsVal(1) = Format(rolo, "0.00") & " m"
    mRsCap(2) = "COMPRIMENTO": mRsVal(2) = Format(lg, "0.00") & " m"
    mRsCap(3) = ChrW(193) & "REA DAS PE" & ChrW(199) & "AS": mRsVal(3) = M2Txt(areaP) & m2
    mRsCap(4) = "APROVEITAMENTO": mRsVal(4) = Format(apr, "0") & " %"
    mRsLamV = lamin
    mRsApr = apr
    mRsTot = vinil
    mRsEsc = ""
    If esc > 1 Then mRsEsc = "PDF " & ChrW(224) & " escala 1:" & esc & "  (no RIP imprimir a " & (esc * 100) & " %)"
    mRsPlanos = "PLANOS A IMPRIMIR: " & SangriaMiras.PlanosAImprimir()
    mTemRes = True
End Sub

' placas: "PVC 3 mm|0.05;DBOND|0.12" (nome|m2)
Public Sub DefinirPlacasM2(ByVal lista As String)
    Dim p() As String, q() As String, i As Long
    On Error Resume Next
    mNPl = 0
    If Len(lista) = 0 Then Exit Sub
    p = Split(lista, ";")
    For i = 0 To UBound(p)
        q = Split(p(i), "|")
        If UBound(q) >= 1 And mNPl < 8 Then
            mNPl = mNPl + 1
            mPlN(mNPl) = q(0)
            mPlV(mNPl) = Val(q(1))
        End If
    Next i
End Sub

Private Function RsAcc(ByVal i As Long) As Long
    RsAcc = Choose(i, &HB16300, &HAA9600, &H45DE8, &H43A02E, &HA03F7B, &H3C3CD6)
End Function

Private Function RsLbl(ByVal nome As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single, _
                       ByVal txt As String, ByVal tam As Single, ByVal neg As Boolean, ByVal cor As Long, ByVal alin As Long) As MSForms.Label
    Dim lb As MSForms.Label
    On Error Resume Next
    Set lb = Me.Controls.Add("Forms.Label.1", nome, True)
    lb.Left = L: lb.Top = T + mRsDesl: lb.Width = w: lb.Height = h
    lb.Caption = txt: lb.BackStyle = 0: lb.BorderStyle = 0: lb.SpecialEffect = 0
    lb.Font.Name = "Segoe UI": lb.Font.Size = tam: lb.Font.Bold = neg
    lb.ForeColor = cor: lb.TextAlign = alin: lb.WordWrap = False
    Set RsLbl = lb
End Function

' fundo arredondado com sombra (como os botoes do menu)
Private Sub RsCard(ByVal nome As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single, ByVal r As Single, ByVal cor As Long)
    Dim f As String, im As MSForms.Image, lb As MSForms.Label
    On Error Resume Next
    f = ImagemRedonda(w + 5, h + 5, 0, 0, 5, 5, r, Me.BackColor, cor, cor)
    If Len(f) > 0 Then Set im = NovaImagem(nome, L, T + mRsDesl, w + 5, h + 5, f)
    If im Is Nothing Then
        Set lb = RsLbl(nome, L, T, w, h, "", 8, False, cor, 1)
        lb.BackStyle = 1: lb.BackColor = cor
    End If
End Sub

Private Sub RsLimpar(ByVal pref As String)
    Dim i As Long
    On Error Resume Next
    For i = Me.Controls.Count - 1 To 0 Step -1
        If Left$(Me.Controls(i).Name, Len(pref)) = pref Then Me.Controls.Remove Me.Controls(i).Name
    Next
End Sub

Private Function RsY0() As Single
    Dim tb As Single
    On Error Resume Next
    tb = btnOk.Top - mRsDesl
    If tb < 100 Then tb = 744
    RsY0 = tb - RS_H - 26       ' a linha de cartoes acaba um pouco acima dos botoes
End Function

' m2 com 2 casas; abaixo de 0,01 mostra 3 (senao pecas pequenas apareciam como 0,00)
Private Function M2Txt(ByVal v As Double) As String
    If v > 0 And v < 0.01 Then M2Txt = Format(v, "0.000") Else M2Txt = Format(v, "0.00")
End Function

' Cartoes do resumo: TODOS do mesmo tamanho e na mesma linha (7 posicoes: 3 para o material, 4 para rolo/comprimento/area/aproveitamento).
' Cada cartao: nome pequeno em cima e o valor ao centro (horizontal e vertical).

Private Sub RsCartao(ByVal id As String, ByVal x As Single, ByVal y As Single, ByVal cap As String, ByVal valor As String, ByVal cor As Long)
    Dim tc As Single, n As Long
    On Error Resume Next
    n = Len(cap)
    If n <= 12 Then
        tc = 7.5
    ElseIf n <= 14 Then
        tc = 7
    ElseIf n <= 16 Then
        tc = 6.5
    Else
        tc = 6
    End If
    RsCard "rs_f" & id, x, y, RS_W, RS_H, 10, &HFFFFFF
    RsLbl "rs_c" & id, x, y + 7, RS_W, 12, cap, tc, True, &H606060, 2
    RsLbl "rs_v" & id, x, y + 22, RS_W, 22, valor, 14, True, cor, 2
End Sub

' m2 de cada material (vinil, cast, lona, tecido...), laminacao e placas + os 4 valores do rolo, todos na mesma linha e do mesmo tamanho.
' A linha fica logo acima dos botoes Anterior / OK / Cancelar.
Private Sub MontarMat()
    Dim n As Long, nm(1 To 8) As String, vl(1 To 8) As Double, i As Long, x As Single, y0 As Single, y As Single, m2 As String, nl As Long, ng As Long
    On Error Resume Next
    If Not mTemRes Then Exit Sub
    m2 = " m" & ChrW(178)
    mRsNMat = 0
    ' 1.o o material (vinil/lona/tecido/roll-up), 2.o a laminacao, depois as placas
    ' os materiais vem dos objetos (escolhidos na janela do bleed): um cartao com os m2 de cada um
    ng = 0
    ng = SangriaMiras.NMateriais()
    If ng > 0 Then
        For i = 1 To ng
            If n < 6 Then n = n + 1: nm(n) = SangriaMiras.MatNomeI(i): vl(n) = SangriaMiras.MatM2I(i)
        Next i
    Else
        If chkMono.Value Then n = n + 1: nm(n) = "VINIL MONOM" & ChrW(201) & "RICO": vl(n) = mRsTot
        If chkPoli.Value Then n = n + 1: nm(n) = "VINIL POLIM" & ChrW(201) & "RICO": vl(n) = mRsTot
        If chkCast.Value Then n = n + 1: nm(n) = "VINIL CAST": vl(n) = mRsTot
        If chkFosco.Value Then n = n + 1: nm(n) = "VINIL FOSCO": vl(n) = mRsTot
        If chkTransp.Value Then n = n + 1: nm(n) = "VINIL TRANSPARENTE": vl(n) = mRsTot
        If chkLonas.Value Then n = n + 1: nm(n) = "LONA": vl(n) = mRsTot
        If chkTecido.Value Then n = n + 1: nm(n) = "TECIDO": vl(n) = mRsTot
        If chkRollup.Value Then n = n + 1: nm(n) = "ROLL-UP": vl(n) = mRsTot
        If chkBrilho.Value Then n = n + 1: nm(n) = "LAMINA" & ChrW(199) & ChrW(195) & "O BRILHO": vl(n) = mRsLamV
            If chkMate.Value Then n = n + 1: nm(n) = "LAMINA" & ChrW(199) & ChrW(195) & "O MATE": vl(n) = mRsLamV
    End If
    For i = 1 To mNPl
        If n < 8 Then n = n + 1: nm(n) = UCase$(mPlN(i)): vl(n) = mPlV(i)
    Next i
    If n > 6 Then n = 6
    mRsNMat = n
    nl = (n - 1) \ 3 + 1
    If nl < 1 Then nl = 1
    y0 = RsY0() - (nl - 1) * (RS_H + RS_G + 4)
    ' os 4 valores do rolo: sempre nas 4 posicoes da direita da 1.a linha
    For i = 1 To 4
        x = RS_X0 + (2 + i) * (RS_W + RS_G)
        RsCartao "s" & i, x, y0, mRsCap(i), mRsVal(i), RsAcc(i)
    Next i
    If n = 0 Then
        RsLbl "rs_m0", RS_X0, y0 + 14, 3 * RS_W + 2 * RS_G, 30, "Escolha o material de cada objeto na janela do bleed", 10, False, &H808080, 2
    End If
    For i = 1 To n
        x = RS_X0 + ((i - 1) Mod 3) * (RS_W + RS_G): y = y0 + ((i - 1) \ 3) * (RS_H + RS_G + 4)
        RsCartao "m" & i, x, y, nm(i), M2Txt(vl(i)) & m2, &H3C3CD6   ' valor a vermelho
    Next i
    ' (o total de planos deixou de aparecer aqui: cada material tem os seus planos no seu bloco)
    If Len(mRsEsc) > 0 Then RsLbl "rs_e", RS_X0, y0 - 20, 3 * RS_W + 2 * RS_G, 16, mRsEsc, 8, False, &H606060, 1
End Sub

Private Sub MontarResumo()
    On Error Resume Next
    If Not mTemRes Then Exit Sub
    RsLimpar "rs_"
    MontarMat
End Sub

Private Sub mRsSel_Click()
    Dim est As Long
    est = Val(GetSetting("MUTOH", "Resumo", "Estilo", "1")) + 1
    If est > 4 Then est = 1
    SaveSetting "MUTOH", "Resumo", "Estilo", CStr(est)
    MontarResumo
End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    Dim extra As Single, c As Object
    If mTemRes Then extra = 150
    Tema
    Me.Zoom = ZOOM_FORM: Me.Width = 677: Me.Height = 634 + extra
    If Not mEscalada Then mEscalada = True: mK = FatorEcra(Me.Caption, 677)   ' monitores grandes: encolhe para o mesmo tamanho fisico
    If mK > 0 And mK < 0.97 Then Me.Zoom = CInt(ZOOM_FORM * mK): Me.Width = 677 * mK: Me.Height = (634 + extra) * mK
    Me.Caption = "CONCLUS" & ChrW(195) & "O"
    BarraAzul Me.Caption
    BarraCriar Me, "CONCLUS" & ChrW(195) & "O", True, ZOOM_FORM
    On Error Resume Next
    With Me.Controls("tit_barra"): .TextAlign = 1: .Left = 16: .Width = .Width - 16: End With   ' titulo encostado a esquerda
    On Error GoTo 0
    mRsDesl = BarraHF(Me)
    NumeroNaBarra
    Set mTitF = Me.Controls("tit_fundo"): Set mTit = Me.Controls("tit_barra"): Set mTitX = Me.Controls("tit_x")
    EditorLayout.Aplicar Me
    MontarResumo
    CentrarJanela Me.Caption
    BarraCortar Me
    CaixasGrandes
    CaixasAzuis
    BotoesAmarelos
    PorEasyCanto 0.093
    AlinharBotoes
    DimensaoPlano
    EsconderImpressao
    MontarMateriais      ' um bloco por material: preview, planos e dimensao
End Sub

' A Impressao (vinil, microperfurado, lonas, tecido, roll-ups) e a Laminacao passaram para a janela Objeto:
' aqui so se escondem (no fim da montagem da janela, sem mexer em mais nada)
Private Sub EsconderImpressao()
    Dim n As Variant, c As Object
    On Error Resume Next
    For Each n In Array("lblImp", "bx_lblImp", "lblVin", "bx_lblVin", "chkMono", "chkPoli", "chkCast", "chkFosco", "chkTransp", "chkEsp", _
                        "lblLam", "bx_lblLam", "chkBrilho", "chkMate", "chkLonas", "chkVulc", "chkIlhos", "chkTecido", "chkRollup")
        Set c = Nothing
        Set c = Me.Controls(CStr(n))
        If Not c Is Nothing Then c.Visible = False
    Next n
    AtualizarCaixas
End Sub

' ---------- Um bloco por material (preview, material, planos e dimensao) ----------
' O material escolhe-se na janela do bleed, objeto a objeto. Aqui mostra-se o que vai para cada material:
' o preview do plano, o nome do material, quantos planos e preciso imprimir e a largura x comprimento.
Private Sub MtLimpar()
    Dim i As Long
    On Error Resume Next
    Set mt1 = Nothing: Set mt2 = Nothing: Set mt3 = Nothing
    Set mt4 = Nothing: Set mt5 = Nothing: Set mt6 = Nothing
    For i = Me.Controls.Count - 1 To 0 Step -1
        If Left$(Me.Controls(i).Name, 3) = "mt_" Then Me.Controls.Remove Me.Controls(i).Name
    Next
End Sub

Private Sub MtEsconder(ByVal nome As String)
    Dim c As Object
    On Error Resume Next
    Set c = Nothing
    Set c = Me.Controls(nome)
    If Not c Is Nothing Then c.Visible = False
End Sub

Private Function MtLbl(ByVal nome As String, ByVal L As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single, _
                       ByVal txt As String, ByVal tam As Single, ByVal neg As Boolean, ByVal cor As Long) As MSForms.Label
    Dim lb As MSForms.Label
    On Error Resume Next
    Set lb = Me.Controls.Add("Forms.Label.1", nome, True)
    lb.Left = L: lb.Top = T: lb.Width = w: lb.Height = h
    lb.Caption = txt: lb.BackStyle = 0: lb.BorderStyle = 0: lb.SpecialEffect = 0
    lb.Font.Name = "Segoe UI": lb.Font.Size = tam: lb.Font.Bold = neg
    lb.ForeColor = cor: lb.TextAlign = 2: lb.WordWrap = False
    Set MtLbl = lb
End Function

Private Sub MtLigar(ByVal g As Long, ByVal im As MSForms.Image)
    Select Case g
        Case 1: Set mt1 = im
        Case 2: Set mt2 = im
        Case 3: Set mt3 = im
        Case 4: Set mt4 = im
        Case 5: Set mt5 = im
        Case 6: Set mt6 = im
    End Select
End Sub

' clicar num preview: esconde a janela para editar no Corel (igual ao preview antigo)
Private Sub MtClique()
    PedirVer = True
    Me.Hide
End Sub
Private Sub mt1_Click(): MtClique: End Sub
Private Sub mt2_Click(): MtClique: End Sub
Private Sub mt3_Click(): MtClique: End Sub
Private Sub mt4_Click(): MtClique: End Sub
Private Sub mt5_Click(): MtClique: End Sub
Private Sub mt6_Click(): MtClique: End Sub

Private Sub MontarMateriais()
    Dim ng As Long, g As Long, n As Long, pv As Object, pn As Object, cd As Object
    Dim x0 As Single, topo As Single, wTot As Single, baixo As Single, hB As Single
    Dim bw As Single, ih As Single, x As Single, gap As Single, np As Long
    Dim im As MSForms.Image, f As String, cap As String
    On Error Resume Next
    Set pv = Nothing
    Set pv = Me.Controls("imgPrev")
    If pv Is Nothing Then Exit Sub
    If MontarPlanos() Then Exit Sub         ' 06/12 (Pedro): um preview por plano
    MtLimpar
    ng = 0
    ng = SangriaMiras.NMateriais()
    If ng < 1 Then Exit Sub                  ' sem planificacao: fica o preview de sempre
    ' o preview unico, o logotipo e a dimensao dao lugar aos blocos de cada material
    pv.Visible = False
    MtEsconder "lblInfo": MtEsconder "imgLogo": MtEsconder "lblPlanoDim": MtEsconder "painelImp"
    x0 = pv.Left: topo = pv.Top
    wTot = 660 - x0
    Set pn = Nothing
    Set pn = Me.Controls("painelImp")
    If Not pn Is Nothing Then wTot = (pn.Left + pn.Width) - x0
    baixo = 0
    Set cd = Nothing
    Set cd = Me.Controls("rs_fs1")           ' primeiro cartao do resumo (ROLO)
    If Not cd Is Nothing Then baixo = cd.Top
    If baixo < topo + 200 Then baixo = topo + 300
    hB = baixo - 100 - topo
    If hB < 130 Then hB = 130
    n = ng: If n > 6 Then n = 6
    gap = 8
    bw = (wTot - (n - 1) * gap) / n
    If bw > 240 Then bw = 240
    ih = hB - 58
    If ih < 50 Then ih = 50
    For g = 1 To n
        x = x0 + (g - 1) * (bw + gap)
        f = ImagemRedonda(bw + 5, hB + 5, 0, 0, 5, 5, 10, Me.BackColor, &HFFFFFF, &HFFFFFF)
        If Len(f) > 0 Then NovaImagem "mt_f" & g, x, topo, bw + 5, hB + 5, f
        Set im = Nothing
        Set im = Me.Controls.Add("Forms.Image.1", "mt_i" & g, True)
        If Not im Is Nothing Then
            im.Left = x + 5: im.Top = topo + 5: im.Width = bw - 10: im.Height = ih
            im.BorderStyle = 1: im.BackColor = &HFFFFFF: im.PictureSizeMode = 3
            im.ControlTipText = "Clique para ver e editar o plano no Corel"
            f = SangriaMiras.MatPrevI(g)
            If Len(f) > 0 Then im.Picture = LoadPicture(f)
            MtLigar g, im
        End If
        MtLbl "mt_m" & g, x + 2, topo + ih + 9, bw, 15, SangriaMiras.MatNomeI(g), 8.5, True, &H1A1A1A
        np = SangriaMiras.MatPlanosI(g)
        cap = np & IIf(np = 1, " plano", " planos")
        MtLbl "mt_p" & g, x + 2, topo + ih + 24, bw, 21, cap, 14, True, &H3C3CD6
        cap = Format(SangriaMiras.MatLargI(g), "0.00") & " x " & Format(SangriaMiras.MatCompI(g), "0.00") & " m"
        MtLbl "mt_d" & g, x + 2, topo + ih + 44, bw, 15, cap, 9.5, False, &H404040
    Next g
    If ng > n Then MtLbl "mt_mais", x0, topo + hB + 8, wTot, 14, "(+" & (ng - n) & " material(is))", 8, False, &H808080
    MtObs x0, topo + hB + 12, wTot, baixo
End Sub

' ---------- 06/12/2026 (Pedro): janela CONCLUSAO ----------
' Sai a parte de cima (cliente, data da ficha, descricao, entrega, hora, responsavel: ja estao na 1.a folha) e, em vez de
' um preview com tudo, UM PREVIEW POR PLANO: os planos compridos (mais de 0,50 m) num preview largo cada um, os pequenos
' lado a lado (3 por linha). Por baixo de cada um: material, quantos planos, medida, metros lineares, area e placas.
' Ficam as observacoes, os quadrados do resumo e os botoes.

' Esconde a parte de cima (so se cliente, descricao e responsavel ja estiverem preenchidos). Devolve onde ela comecava.
Private Function TirarTopo() As Single
    Dim nm As Variant, pf As Variant, c As Object, t0 As Single, lim As Single
    On Error Resume Next
    If Len(Trim$(txtCliente.Text)) = 0 Or Len(Trim$(txtDescTrab.Text)) = 0 Or Len(Trim$(txtResp.Text)) = 0 Then Exit Function
    lim = imgPrev.Top - 2
    t0 = 99999
    For Each nm In Array("painelFT", "lblCli", "txtCliente", "lblDF", "lblDFv", "lblDT", "txtDescTrab", "lblDE", "txtEntrega", _
                         "lblHora", "txtHora", "lblResp", "txtResp", "linFT")
        For Each pf In Array("", "fx_", "bx_")
            Set c = Nothing
            Set c = Me.Controls(CStr(pf) & CStr(nm))
            If Not c Is Nothing Then
                If c.Top < t0 Then t0 = c.Top
                c.Visible = False
                c.TabStop = False
            End If
        Next pf
    Next nm
    If t0 > 99998 Then Exit Function
    ' o que sobrar nessa faixa (setas das caixas, etc.)
    For Each c In Me.Controls
        If c.Visible Then
            If c.Top >= t0 - 1 And c.Top + c.Height <= lim And Left$(c.Name, 4) <> "tit_" Then c.Visible = False
        End If
    Next c
    TirarTopo = t0
End Function

' um cartao de plano: preview em cima e os textos por baixo
Private Sub CartaoPlano(ByVal j As Long, ByVal g As Long, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, ByVal ih As Single)
    Dim f As String, im As MSForms.Image, rp As Long, lg As Double, cp As Double, t As String, yt As Single, pl As String
    On Error Resume Next
    f = ImagemRedonda(w + 5, h + 5, 0, 0, 5, 5, 10, Me.BackColor, &HFFFFFF, &HFFFFFF)
    If Len(f) > 0 Then NovaImagem "mt_f" & g, x, y, w + 5, h + 5, f
    Set im = Nothing
    Set im = Me.Controls.Add("Forms.Image.1", "mt_i" & g, True)
    If Not im Is Nothing Then
        im.Left = x + 6: im.Top = y + 6: im.Width = w - 12: im.Height = ih
        im.BorderStyle = 1: im.BorderColor = &HD2D2D2: im.BackColor = &HFFFFFF: im.PictureSizeMode = 3
        im.ControlTipText = "Clique para ver e editar o plano no Corel"
        f = SangriaMiras.PagPrevI(j)
        If Len(f) > 0 Then im.Picture = LoadPicture(f)
        MtLigar g, im
    End If
    rp = SangriaMiras.PagRepI(j): lg = SangriaMiras.PagLargI(j): cp = SangriaMiras.PagCompI(j)
    yt = y + 6 + ih + 6
    MtLbl "mt_m" & g, x, yt, w, 15, "PLANO " & j & " " & ChrW(183) & " " & SangriaMiras.PagNomeI(j), 8.5, True, &H1A1A1A
    MtLbl "mt_p" & g, x, yt + 15, w, 21, rp & IIf(rp = 1, " plano", " planos"), 14, True, &H3C3CD6
    t = Format(lg, "0.00") & " x " & Format(cp, "0.00") & " m  " & ChrW(183) & "  " & Format(cp * rp, "0.00") & " m lineares"
    MtLbl "mt_d" & g, x, yt + 36, w, 15, t, 9, False, &H404040
    t = ChrW(193) & "rea ocupada: " & Format(lg * cp * rp, "0.00") & " m" & ChrW(178)
    MtLbl "mt_a" & g, x, yt + 51, w, 15, t, 9, False, &H404040
    pl = SangriaMiras.PagPlacaI(j)
    If Len(pl) > 0 Then MtLbl "mt_l" & g, x, yt + 66, w, 15, "Placa " & pl, 9, True, &H404040
End Sub

Private Function MontarPlanos() As Boolean
    Dim np As Long, j As Long, pv As Object, pn As Object, cd As Object, t0 As Single
    Dim x0 As Single, topo As Single, wTot As Single, baixo As Single, zona As Single, gap As Single
    Dim vis As Long, nL As Long, nS As Long, nLin As Long, tb As Single, rh As Single, ih As Single
    Dim ws As Single, x As Single, y As Single, g As Long, k As Long, temPl As Boolean, yFim As Single
    Dim yObs As Single, nLinha As Long, iLinha As Long, porL As Long
    Dim porLL As Long, kL As Long, wl As Single
    On Error Resume Next
    np = 0
    np = SangriaMiras.NPlanosPag()
    If np < 1 Then Exit Function
    Set pv = Nothing
    Set pv = Me.Controls("imgPrev")
    If pv Is Nothing Then Exit Function
    mModoPlanos = True
    MontarPlanos = True
    SangriaMiras.LogJanela "conclusao: " & np & " planos"
    MtLimpar
    Me.Controls.Remove "mt_mais"
    pv.Visible = False
    MtEsconder "lblInfo": MtEsconder "imgLogo": MtEsconder "lblPlanoDim": MtEsconder "painelImp"
    x0 = pv.Left: topo = pv.Top
    wTot = 660 - x0
    Set pn = Nothing
    Set pn = Me.Controls("painelImp")
    If Not pn Is Nothing Then wTot = (pn.Left + pn.Width) - x0
    t0 = TirarTopo()
    SangriaMiras.LogJanela "conclusao: topo escondido (" & t0 & ")"
    If t0 > 0 And t0 < topo Then topo = t0
    MtEsconder "fx_painelImp"
    ' 06/12 01:20 (Pedro): os quadrados do resumo descem para junto dos botoes; observacoes mais baixas; o resto e preview
    baixo = DescerResumo()
    If baixo < topo + 200 Then baixo = topo + 300
    yObs = baixo - 8 - 34 - 20                 ' etiqueta "Observacoes" + caixa de 34
    zona = yObs - 8 - topo
    If zona < 150 Then zona = 150
    vis = np: If vis > 12 Then vis = 12        ' 08/12 (Pedro): os ultimos planos (ex. as ovais) tem de aparecer - antes so 6
    For j = 1 To vis
        If PlanoLargo(j) Then nL = nL + 1 Else nS = nS + 1
        If Len(SangriaMiras.PagPlacaI(j)) > 0 Then temPl = True
    Next j
    porL = 4                                   ' pequenos: ate 4 por linha, e a linha divide-se pelos que tem
    porLL = 1: If nL > 3 Then porLL = 2         ' 08/12: muitos planos compridos -> 2 por linha
    nLin = (nL + porLL - 1) \ porLL + (nS + porL - 1) \ porL
    If nLin < 1 Then nLin = 1
    gap = 8
    tb = 6 + 6 + 66 + IIf(temPl, 15, 0) + 6
    rh = (zona - (nLin - 1) * gap) / nLin
    ih = rh - tb
    If ih < 36 Then ih = 36: rh = ih + tb
    ws = (wTot - 2 * gap) / 3
    y = topo: g = 0
    ' 1.o os compridos (cada um na sua linha, preview largo; mais de 3 -> 2 por linha)
    kL = 0
    wl = (wTot - (porLL - 1) * gap) / porLL
    For j = 1 To vis
        If PlanoLargo(j) Then
            g = g + 1
            SangriaMiras.LogJanela "conclusao: plano " & j & " (largo) " & SangriaMiras.PagPrevI(j)
            CartaoPlano j, g, x0 + (kL Mod porLL) * (wl + gap), y, wl, rh, ih
            kL = kL + 1
            If kL Mod porLL = 0 Then y = y + rh + gap
        End If
    Next j
    If kL Mod porLL <> 0 Then y = y + rh + gap
    ' depois os pequenos: cada linha ocupa a largura toda, dividida pelos planos dessa linha (2 -> metade cada, 4 -> um quarto)
    k = 0
    For j = 1 To vis
        If Not PlanoLargo(j) Then
            g = g + 1
            iLinha = k \ porL
            nLinha = nS - iLinha * porL: If nLinha > porL Then nLinha = porL
            ws = (wTot - (nLinha - 1) * gap) / nLinha
            x = x0 + (k Mod porL) * (ws + gap)
            SangriaMiras.LogJanela "conclusao: plano " & j & " " & SangriaMiras.PagPrevI(j)
            CartaoPlano j, g, x, y + iLinha * (rh + gap), ws, rh, ih
            k = k + 1
        End If
    Next j
    If np > vis Then MtLbl "mt_mais", x0, yObs - 14, wTot, 14, "(+" & (np - vis) & " planos)", 8, False, &H808080
    ObsEmBaixo x0, yObs, wTot, 34
    SangriaMiras.LogJanela "conclusao: janela montada"
End Function

' plano com preview largo (linha so dele): compridos (> 0,50 m) que nao sejam rotulos; os rotulos ficam sempre lado a lado
Private Function PlanoLargo(ByVal j As Long) As Boolean
    On Error Resume Next
    PlanoLargo = (SangriaMiras.PagCompI(j) > 0.5 And Not SangriaMiras.PagRotI(j))
End Function

' Desce os quadrados do resumo (rs_...) para logo acima dos botoes. Devolve o topo deles (onde acaba a zona de cima).
Private Function DescerResumo() As Single
    Dim c As Object, tMin As Single, bMax As Single, lim As Single, d As Single, b As Object
    On Error Resume Next
    tMin = 99999: bMax = 0
    For Each c In Me.Controls
        If Left$(c.Name, 3) = "rs_" And c.Visible Then
            If c.Top < tMin Then tMin = c.Top
            If c.Top + c.Height > bMax Then bMax = c.Top + c.Height
        End If
    Next c
    If tMin > 99998 Then DescerResumo = 0: Exit Function
    Set b = Nothing
    Set b = Me.Controls("pil_btnOk")
    If b Is Nothing Then Set b = Me.Controls("btnOk")
    If Not b Is Nothing Then lim = b.Top - 6 Else lim = bMax
    d = lim - bMax
    If d > 1 Then
        For Each c In Me.Controls
            If Left$(c.Name, 3) = "rs_" Then c.Top = c.Top + d
        Next c
        tMin = tMin + d
    End If
    DescerResumo = tMin
End Function

' Observacoes por baixo dos previews: etiqueta em T e caixa (com o fundo redondo) de altura h
Private Sub ObsEmBaixo(ByVal x0 As Single, ByVal T As Single, ByVal w As Single, ByVal h As Single)
    Dim lb As Object, bx As Object, tb As Object, fx As Object, dx As Single, dy2 As Single
    On Error Resume Next
    Set tb = Nothing
    Set tb = Me.Controls("txtObs")
    If tb Is Nothing Then Exit Sub
    Set lb = Nothing
    Set lb = Me.Controls("lblObs")
    If Not lb Is Nothing Then
        dx = (x0 + 2) - lb.Left: dy2 = T - lb.Top
        lb.Left = lb.Left + dx: lb.Top = lb.Top + dy2
        Set bx = Nothing
        Set bx = Me.Controls("bx_lblObs")
        If Not bx Is Nothing Then bx.Left = bx.Left + dx: bx.Top = bx.Top + dy2
    End If
    tb.Left = x0: tb.Top = T + 20: tb.Width = w: tb.Height = h
    Set fx = Nothing
    Set fx = Me.Controls("fx_txtObs")      ' fundo redondo da caixa: anda com ela (antes ficava no sitio antigo)
    If Not fx Is Nothing Then fx.Left = tb.Left - 4: fx.Top = tb.Top - 3: fx.Width = tb.Width + 9: fx.Height = tb.Height + 8: fx.ZOrder 1
End Sub
' Observacoes: logo acima dos cartoes do resumo (antes ficavam por cima deles)
Private Sub MtObs(ByVal x0 As Single, ByVal T As Single, ByVal w As Single, ByVal baixo As Single)
    Dim lb As Object, bx As Object, tb As Object, h As Single, dx As Single, dy2 As Single
    On Error Resume Next
    Set tb = Nothing
    Set tb = Me.Controls("txtObs")
    If tb Is Nothing Then Exit Sub
    Set lb = Nothing
    Set lb = Me.Controls("lblObs")
    If Not lb Is Nothing Then
        dx = (x0 + 2) - lb.Left: dy2 = T - lb.Top
        lb.Left = lb.Left + dx: lb.Top = lb.Top + dy2
        Set bx = Nothing
        Set bx = Me.Controls("bx_lblObs")
        If Not bx Is Nothing Then bx.Left = bx.Left + dx: bx.Top = bx.Top + dy2
    End If
    h = baixo - 10 - (T + 20)
    If h > 70 Then h = 70
    If h < 32 Then h = 32
    tb.Left = x0: tb.Top = T + 20: tb.Width = w: tb.Height = h
End Sub

' por baixo do preview e por cima do logotipo Point Pear: a dimensao do plano (largura do rolo x comprimento)
Private Sub DimensaoPlano()
    Dim lb As Object, il As Object, t As String
    On Error Resume Next
    If Not mTemRes Then Exit Sub
    Set il = Me.Controls("imgLogo")
    If il Is Nothing Then Exit Sub
    Set lb = Me.Controls("lblPlanoDim")
    If lb Is Nothing Then Set lb = Me.Controls.Add("Forms.Label.1", "lblPlanoDim", True)
    t = "Plano: " & Replace(mRsVal(1), " m", "") & " x " & Replace(mRsVal(2), " m", "") & " m"
    lb.Caption = t
    lb.Font.Name = "Segoe UI": lb.Font.Size = 12: lb.Font.Bold = True
    lb.BackStyle = 0: lb.ForeColor = &H0&: lb.TextAlign = 2: lb.WordWrap = False
    lb.Width = 210: lb.Height = 22
    lb.Left = il.Left + il.Width / 2 - lb.Width / 2
    Dim pv As Object, pb As Single
    Set pv = Me.Controls("imgPrev")
    If pv Is Nothing Then lb.Top = il.Top - lb.Height - 6 Else pb = pv.Top + pv.Height: lb.Top = (pb + il.Top) / 2 - lb.Height / 2      ' a meio entre o preview e o logotipo
    lb.ZOrder 0
End Sub

' Botoes Print, Anterior, Finalizar e Cancelar: amarelos com letras pretas
Private Sub pbPrint_Click(): btnPrint_Click: End Sub
Private Sub pbVoltarM_Click(): btnVoltarM_Click: End Sub
Private Sub pbOk_Click(): btnOk_Click: End Sub
Private Sub pbSaltar_Click(): btnSaltar_Click: End Sub

Private Sub BotoesAmarelos()
    On Error Resume Next
    Set pbPrint = Pilula("btnPrint")
    Set pbVoltarM = Pilula("btnVoltarM")
    Set pbOk = Pilula("btnOk")
    Set pbSaltar = Pilula("btnSaltar")
End Sub
' Botao grande, completamente redondo, amarelo com sombra e letras pretas.
' O botao verdadeiro fica por baixo (Enter/Esc continuam a funcionar); a imagem e a etiqueta por cima recebem o clique.
Private Function Pilula(ByVal nome As String) As MSForms.Label ' (botoes da folha de servicos: 16 para a esquerda, longe da margem)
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
    b.Left = b.Left - 26
    w = b.Width: h = 38
    L0 = b.Left + b.Width / 2 - w / 2
    T0 = b.Top + b.Height / 2 - h / 2 - 2
    f = ImagemRedonda(w + 4, h + 5, 0, 0, 4, 5, h / 2, Me.BackColor, &HC7FF&, &HC7FF&)
    If Len(f) = 0 Then Exit Function
    Set im = NovaImagem("pil_" & nome, L0, T0, w + 4, h + 5, f)
    If im Is Nothing Then Exit Function
    Set l = Me.Controls.Add("Forms.Label.1", "pit_" & nome, True)
    l.Left = L0: l.Width = w: l.Height = 19: l.Top = T0 + (h - 19) / 2
    l.Caption = b.Caption: l.TextAlign = 2: l.BackStyle = 0
    l.ForeColor = &H0&: l.Font.Name = "Segoe UI": l.Font.Size = 14: l.Font.Bold = True
    l.MousePointer = 0
    Set Pilula = l
End Function

' Textos a azul passam a caixa preta com cantos redondos e letras amarelas (feito no fim, com tudo ja no sitio)
Private Sub CaixasAzuis()
    Dim c As Object, p As Object, im As MSForms.Image, f As String, w As Single, h As Single, cx As Single, ta As Long, bg As Long
    Dim lista As New Collection, k As Variant, ox As Single, orr As Single, cb As Long, ct As Long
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
            ta = c.TextAlign: cx = c.Left + c.Width / 2: ox = c.Left: orr = c.Left + c.Width
            If c.Name = "lblDFv" Then cb = &HC7FF&: ct = &H0& Else cb = &H0&: ct = &HC7FF&
            c.Font.Bold = False
            c.WordWrap = False: c.AutoSize = True
            w = c.Width + 26: h = c.Height + 4
            c.AutoSize = False
            c.Width = w: c.Height = h - 4
            If ta = 2 Then
                c.Left = cx - w / 2
            ElseIf ta = 3 Then
                c.Left = orr - w
            ElseIf ox <= 15 Then
                c.Left = ox + 3          ' Cliente / Descricao / Data de entrega: caixa mais para dentro
            Else
                c.Left = ox - 13
            End If
            If c.Name = "lblVin" Or c.Name = "lblLam" Then c.Left = Me.Controls("chkMono").Left   ' Vinil / Laminacao: extremidade alinhada com os quadrados
            c.Top = c.Top
            c.TextAlign = 2: c.ForeColor = ct: c.BackStyle = 0
            bg = Me.BackColor
            For Each p In Me.Controls
                If Left$(p.Name, 6) = "painel" Then
                    If c.Left + w / 2 >= p.Left And c.Left + w / 2 <= p.Left + p.Width And c.Top + h / 2 >= p.Top And c.Top + h / 2 <= p.Top + p.Height Then bg = p.BackColor
                End If
            Next
            f = ImagemRedonda(w, h, 0, 0, 0, 0, 8, bg, cb, cb)
            Set im = Nothing
            If Len(f) > 0 Then Set im = NovaImagem("bx_" & c.Name, c.Left, c.Top - 1, w, h, f)
            If Not im Is Nothing Then c.ZOrder 0
        End If
    Next
End Sub

' Logotipo Easy Print no canto de baixo, a esquerda (alinhado com os botoes), com fade e movimento
' A base dos botoes redondos fica ao nivel da frase do copyright
Private Sub AlinharBotoes()
    Dim n As Variant, p As Object, lb As Object, dy As Single
    On Error Resume Next
    Set lb = Me.Controls("lblCreditoh")
    Set p = Me.Controls("pil_btnOk")
    If lb Is Nothing Or p Is Nothing Then Exit Sub
    dy = (lb.Top + lb.Height) - (p.Top + 38)
    For Each n In Array("btnPrint", "btnVoltarM", "btnOk", "btnSaltar")
        Me.Controls("pil_" & n).Top = Me.Controls("pil_" & n).Top + dy
        Me.Controls("pit_" & n).Top = Me.Controls("pit_" & n).Top + dy
        Me.Controls(CStr(n)).Top = Me.Controls(CStr(n)).Top + dy
    Next
End Sub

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
    ' duas linhas: "(c) Copyright" maior em cima, e por baixo "Graphic Producer, & Point Pear"
    Dim l1 As Object
    lb.Caption = "Graphic Producer, & Point Pear"
    lb.Font.Name = "Segoe UI": lb.Font.Size = 9: lb.Font.Bold = False
    lb.BackStyle = 0: lb.ForeColor = &H606060: lb.TextAlign = 1: lb.WordWrap = False
    lb.Width = 270: lb.Height = 15
    lb.Left = im.Left + 0.95 * w + 3
    lb.Top = im.Top + 0.9 * h - lb.Height
    Set l1 = Nothing
    Set l1 = Me.Controls("lblCreditoh1")
    If l1 Is Nothing Then Set l1 = Me.Controls.Add("Forms.Label.1", "lblCreditoh1", True)
    l1.Caption = ChrW(169) & " Copyright"
    l1.Font.Name = "Segoe UI": l1.Font.Size = 14: l1.Font.Bold = True
    l1.BackStyle = 0: l1.ForeColor = &H404040: l1.TextAlign = 1: l1.WordWrap = False
    l1.Width = 270: l1.Height = 22
    l1.Left = lb.Left: l1.Top = lb.Top - l1.Height + 2
    l1.ZOrder 0
    lb.ZOrder 0
End Sub

Private Sub NumeroNaBarra()
    On Error Resume Next
    BarraNumero Me, "N" & ChrW(186) & " " & SangriaMiras.NumeroServico()
    lblInfo.Visible = False          ' o numero passou para a barra amarela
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

' A hora forma-se sozinha: 1500 -> 15:00
Private Sub txtHora_Change()
    Dim t As String, d As String, i As Long, ch As String, r As String
    If mFmtHora Then Exit Sub
    t = txtHora.Text
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch Like "[0-9]" Then d = d & ch
    Next i
    If Len(d) > 4 Then d = Left$(d, 4)
    r = d
    If Len(d) > 2 Then r = Left$(d, 2) & ":" & Mid$(d, 3)
    If r <> t Then
        mFmtHora = True
        txtHora.Text = r
        txtHora.SelStart = Len(r)
        mFmtHora = False
    End If
End Sub

' 04/12 (Pedro): ficha ja criada (EDITAR): cliente, descricao e responsavel ficam bloqueados; so a data/hora de entrega muda
Public Sub BloquearFichaCriada()
    Dim c As Variant
    On Error Resume Next
    For Each c In Array("txtCliente", "txtDescTrab", "txtResp")
        With Me.Controls(CStr(c))
            .Locked = True: .TabStop = False
            .BackColor = &HE1E1E1: .ForeColor = &H787878
            .ControlTipText = "Ficha j" & ChrW(225) & " criada: n" & ChrW(227) & "o se muda. S" & ChrW(243) & " a data e a hora de entrega podem ser alteradas."
        End With
    Next c
    txtEntrega.SetFocus
End Sub

' A data forma-se sozinha: so se escrevem os numeros (20112026) e as barras entram automaticamente
Private Sub txtEntrega_Change()
    Dim t As String, d As String, i As Long, ch As String, r As String
    If mFmtData Then Exit Sub
    t = txtEntrega.Text
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch Like "[0-9]" Then d = d & ch
    Next i
    If Len(d) > 8 Then d = Left$(d, 8)
    r = d
    If Len(d) > 4 Then
        r = Left$(d, 2) & "/" & Mid$(d, 3, 2) & "/" & Mid$(d, 5)
    ElseIf Len(d) > 2 Then
        r = Left$(d, 2) & "/" & Mid$(d, 3)
    End If
    If r <> t Then
        mFmtData = True
        txtEntrega.Text = r
        txtEntrega.SelStart = Len(r)
        mFmtData = False
    End If
End Sub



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
