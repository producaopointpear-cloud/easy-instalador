Attribute VB_Name = "InstaladorMUTOH"
' Instalador do plugin MUTOH para CorelDRAW.
' Uso: importar este ficheiro no Editor de scripts (GlobalMacros) e correr "Instalar" (F5).
' Procura sozinho a pasta "Instalador Servicos", "SERVICO" ou "Instalador MUTOH" (OneDrive, Ambiente de trabalho, Transferencias, C:\MUTOH) e apaga as versoes antigas.
' Para tirar o plugin: correr "Desinstalar".
Option Explicit
Private mAvisoBV As String    ' texto do aviso de arranque (so quando houve atualizacao ou falhou)
Private mEstadoAtu As String   ' estado da ultima verificacao de atualizacao (para a janela de arranque)
Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
Private Declare PtrSafe Function FindWindowJ Lib "user32" Alias "FindWindowA" (ByVal c As String, ByVal t As String) As LongPtr
Private Declare PtrSafe Function RedrawWindowJ Lib "user32" Alias "RedrawWindow" (ByVal hwnd As LongPtr, ByVal lpRect As LongPtr, ByVal hrgn As LongPtr, ByVal flags As Long) As Long
Private mTmr As LongPtr
Private mBV As Object, mTmrBV As LongPtr, mTentBV As Long
Private Declare PtrSafe Function IsWindowVisibleBV Lib "user32" Alias "IsWindowVisible" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsIconicBV Lib "user32" Alias "IsIconic" (ByVal hwnd As LongPtr) As Long
Private mTmrN As Long

Private Const CAT_MACROS As String = "2cc24a3e-fe24-4708-9a74-9c75406eebcd"
' A janelinha verde do "Atualizado" era aberta a partir de um temporizador do Windows (SetTimer + UserForms.Add).
' Com o Corel ocupado a arrancar ou a abrir um ficheiro grande isso prendia o Corel (25/11/2026).
' A atualizacao continua a ficar registada em verificacao.log. Por em True so quando houver maneira segura de a mostrar.
Private Const AVISO_ATUALIZADO As Boolean = False

Public Sub Instalar()
    Dim r As String, orig As String, fn As Variant
    ' procura a pasta com os ficheiros mais recentes (C:\MUTOH, OneDrive, Ambiente de trabalho, Transferencias...)
    orig = ProcurarOrigem()
    If orig = "" Then
        orig = InputBox("Nao encontrei os ficheiros do EASY PRINT. Escreva o caminho da pasta que tem o SangriaMiras.bas:", TitInst(), PB() & "\")
        If orig = "" Then Exit Sub
        If Right(orig, 1) <> "\" Then orig = orig & "\"
        If Dir(orig & "SangriaMiras.bas") = "" Then MsgBox "Nao encontrei SangriaMiras.bas em " & orig, vbExclamation, TitInst(): Exit Sub
    End If
    On Error Resume Next
    MkDir PASTA_PADRAO
    If StrComp(orig, PASTA_PADRAO, vbTextCompare) <> 0 Then
        For Each fn In Array("SangriaMiras.bas", "frmSangria.frm", "frmMateriais.frm", "frmObra.frm", "frmBoasVindas.frm", "MirasRoland.bas", "InstaladorMUTOH.bas", "EditorLayout.bas", "CEdit.cls", "Lancador.bas", "TraceContorno.bas", "frmTrace.frm", "frmAviso.frm", "CutContourHelper.ps1", "CutContour.xml", "easy_print_icone.png", "easy_icone_v6.png", "logo_easy_menu.bmp", "logo_easy_canto.jpg", "logo_easy_canto_f15.jpg", "AvisoAtualizado.ps1", "aviso_easy_print.png", "easy_print_icone2.png")
            FileCopy orig & fn, PASTA_PADRAO & fn
        Next
    End If
    On Error GoTo 0
    r = InstalarDe(PASTA_PADRAO)
    MsgBox "Ficheiros usados de: " & orig & vbCrLf & vbCrLf & r, vbInformation, TitInst()
End Sub

' Titulo das janelas do instalador
Private Function TitInst() As String
    TitInst = "INSTALADOR EASY PRINT"
End Function

' Devolve a pasta (com "\" no fim) onde o SangriaMiras.bas e mais recente
Private Function ProcurarOrigem() As String
    Dim cand As New Collection, c As Variant, u As String, d As String, melhor As Date, t As Date
    u = Environ("USERPROFILE")
    cand.Add PASTA_PADRAO
    For Each c In Array("\Desktop\", "\Ambiente de trabalho\", "\Downloads\", "\Transferencias\", "\Documents\", "\Documentos\")
        cand.Add u & c & "SERVI" & ChrW(199) & "O" & "\"
        cand.Add u & c & "Instalador Servi" & ChrW(231) & "os\"
        cand.Add u & c & "Instalador MUTOH\"
        cand.Add u & c & "MUTOH\"
    Next
    On Error Resume Next
    d = Dir(u & "\OneDrive*", vbDirectory)
    Do While d <> ""
        For Each c In Array("\Claude Point Pear\", "\Claude\", "\Desktop\", "\Ambiente de trabalho\", "\")
            cand.Add u & "\" & d & c & "SERVI" & ChrW(199) & "O" & "\"
            cand.Add u & "\" & d & c & "Instalador Servi" & ChrW(231) & "os\"
            cand.Add u & "\" & d & c & "Instalador MUTOH\"
        Next
        d = Dir()
    Loop
    For Each c In cand
        t = 0
        If Dir(c & "SangriaMiras.bas") <> "" Then
            If Dir(c & "frmSangria.frm") <> "" And Dir(c & "frmMateriais.frm") <> "" Then
                t = FileDateTime(c & "SangriaMiras.bas")
                If FileDateTime(c & "frmSangria.frm") > t Then t = FileDateTime(c & "frmSangria.frm")
                If FileDateTime(c & "frmMateriais.frm") > t Then t = FileDateTime(c & "frmMateriais.frm")
                If Dir(c & "frmObra.frm") <> "" Then If FileDateTime(c & "frmObra.frm") > t Then t = FileDateTime(c & "frmObra.frm")
                If t >= melhor Then melhor = t: ProcurarOrigem = CStr(c)   ' em empate fica a pasta de fora (nao C:\MUTOH)
            End If
        End If
    Next
End Function

' Nomes de modulos de versoes antigas do MUTOH (o instalador e os modulos atuais nao entram)
Private Function EhObsoleto(ByVal nome As String) As Boolean
    Dim n As String: n = LCase$(nome)
    If n = "instaladormutoh" Or n = "sangriamiras" Or n = "frmsangria" Or n = "frmmateriais" Then Exit Function
    If Left$(n, 10) = "instalador" Or Left$(n, 5) = "mutoh" Or Left$(n, 6) = "sangri" Or Left$(n, 8) = "planific" Then EhObsoleto = True
End Function

' Apaga tudo o que e de versoes antigas (modulos que nao se deixam remover ficam vazios)
Private Function LimparAntigos(ByVal proj As Object) As String
    Dim i As Long, comp As Object, nm As String
    For i = proj.VBComponents.Count To 1 Step -1
        Set comp = proj.VBComponents(i)
        nm = comp.Name
        If EhObsoleto(nm) Then
            On Error Resume Next
            Err.Clear
            proj.VBComponents.Remove comp
            If Err.Number <> 0 Then
                Err.Clear
                If comp.CodeModule.CountOfLines > 0 Then comp.CodeModule.DeleteLines 1, comp.CodeModule.CountOfLines
                LimparAntigos = LimparAntigos & "Esvaziado: " & nm & vbCrLf
            Else
                LimparAntigos = LimparAntigos & "Apagado: " & nm & vbCrLf
            End If
            On Error GoTo 0
        End If
    Next
End Function

' Tira o MUTOH do Corel (faz copia antes). Depois feche e reabra o Corel.
Public Sub Desinstalar()
    Dim proj As Object, comp As Object, bk As String, cb As CommandBar, nmv As Variant, c2 As Object
    If MsgBox("Apagar o EASY PRINT do CorelDRAW?", vbYesNo + vbQuestion, TitInst()) <> vbYes Then Exit Sub
    Set proj = ProjetoGlobal()
    On Error Resume Next
    MkDir PASTA_PADRAO
    bk = PASTA_PADRAO & "backup_" & Format(Now, "yyyymmdd_hhnnss") & "\"
    MkDir bk
    For Each comp In proj.VBComponents
        comp.Export bk & comp.Name & Extensao(comp.Type)
    Next
    Set cb = Application.CommandBars("MUTOH")
    If Not cb Is Nothing Then cb.Delete
    Set cb = Nothing
    For Each nmv In Array("SangriaMiras", "frmSangria", "frmMateriais", "frmObra", "EditorLayout", "CEdit", "Lancador", "TraceContorno", "frmTrace")
        Set c2 = Componente(proj, CStr(nmv))
        If Not c2 Is Nothing Then
            Err.Clear
            proj.VBComponents.Remove c2
            If Err.Number <> 0 Then Err.Clear: c2.CodeModule.DeleteLines 1, c2.CodeModule.CountOfLines
        End If
    Next
    LimparAntigos proj
    On Error GoTo 0
    gravar
    MsgBox "EASY apagado. Copia em " & bk & vbCrLf & "Feche e abra o CorelDRAW.", vbInformation, TitInst()
End Sub

' Pode ser chamada de fora (GMSManager.RunMacro) para atualizar sem abrir o editor.
Public Function InstalarDe(ByVal pasta As String) As String
    Dim proj As Object, comp As Object, nome As Variant, bk As String, passo As String, avisos As String
    On Error GoTo Erro
    RegistarPasso "inicio InstalarDe " & pasta
    ' 05/12 20:40 (Pedro: o Corel prendia ao atualizar): parar os temporizadores do Windows ANTES de mexer nos modulos.
    ' Trocar modulos com um temporizador ligado deixava-o a chamar codigo que ja nao existia (Corel preso / VBE7.DLL).
    PararTemporizadores
    If Right(pasta, 1) <> "\" Then pasta = pasta & "\"
    If Dir(pasta & "SangriaMiras.bas") = "" Then
        InstalarDe = "Nao encontrei " & pasta & "SangriaMiras.bas. Copie os ficheiros para C:\MUTOH ou corra Instalar."
        Exit Function
    End If
    passo = "abrir o projeto GlobalMacros": RegistarPasso passo
    Set proj = ProjetoGlobal()

    RegistarPasso "migrar dados"
    MigrarDados
    ' 1) copia de seguranca (se um modulo nao exportar, segue em frente)
    RegistarPasso "copia de seguranca"
    bk = pasta & "backup_" & Format(Now, "yyyymmdd_hhnnss") & "\"
    MkDir bk
    For Each comp In proj.VBComponents
        On Error Resume Next
        comp.Export bk & comp.Name & Extensao(comp.Type)
        If Err.Number <> 0 Then avisos = avisos & "Sem copia: " & comp.Name & vbCrLf
        Err.Clear
        On Error GoTo Erro
    Next

    ' 1b) apaga as versoes antigas do MUTOH (comeca do zero)
    passo = "limpar versoes antigas": RegistarPasso passo
    avisos = avisos & LimparAntigos(proj)

    ' 2) substitui o codigo dos modulos no proprio sitio (Remove da erro "Path/File access error" nos forms)
    passo = "atualizar editor": RegistarPasso passo
    CriarForm proj, pasta & "EditorLayout.bas", "EditorLayout", 1
    CriarForm proj, pasta & "CEdit.cls", "CEdit", 2
    If Componente(proj, "Lancador") Is Nothing Then CriarForm proj, pasta & "Lancador.bas", "Lancador", 1   ' nao se substitui: e o que esta a correr
    passo = "atualizar frmObra": RegistarPasso passo
    CriarForm proj, pasta & "frmObra.frm", "frmObra", 3
    If Dir(pasta & "frmBoasVindas.frm") <> "" Then
        passo = "atualizar frmBoasVindas": RegistarPasso passo
        CriarForm proj, pasta & "frmBoasVindas.frm", "frmBoasVindas", 3
    End If
    If Dir(pasta & "TraceContorno.bas") <> "" And Dir(pasta & "frmTrace.frm") <> "" Then
        passo = "atualizar Trace": RegistarPasso passo
        CriarForm proj, pasta & "TraceContorno.bas", "TraceContorno", 1
        CriarForm proj, pasta & "frmTrace.frm", "frmTrace", 3
    End If
    passo = "atualizar SangriaMiras": RegistarPasso passo
    CriarForm proj, pasta & "SangriaMiras.bas", "SangriaMiras", 1
    passo = "atualizar frmSangria": RegistarPasso passo
    CriarForm proj, pasta & "frmSangria.frm", "frmSangria", 3
    passo = "atualizar frmMateriais": RegistarPasso passo
    CriarForm proj, pasta & "frmMateriais.frm", "frmMateriais", 3
    If Dir(pasta & "MirasRoland.bas") <> "" Then
        passo = "atualizar MirasRoland": RegistarPasso passo
        CriarForm proj, pasta & "MirasRoland.bas", "MirasRoland", 1
    End If
    ' areas do menu (ficheiros Bot*, Uv*, Dtf*, Cnc*, Las*, Cut*, Xrx*, Edt*): cada uma no seu modulo, entram sozinhas
    Dim ar As Variant, qa() As String
    For Each ar In FicheirosAreas(pasta)
        qa = Split(CStr(ar), "|")
        passo = "atualizar area " & qa(1): RegistarPasso passo
        CriarForm proj, pasta & qa(0), qa(1), CLng(qa(2))
    Next
    ' janela de aviso do EASY (modulo 02): substitui as janelas do Windows (EditorLayout.Aviso / EasyMsg)
    If Dir(pasta & "frmAviso.frm") <> "" Then
        passo = "atualizar frmAviso": RegistarPasso passo
        CriarForm proj, pasta & "frmAviso.frm", "frmAviso", 3
    End If

    ' 4) botao MUTOH a cada arranque (ThisMacroStorage)
    passo = "preparar ThisMacroStorage": RegistarPasso passo
    PrepararArranque proj

    ' 5) cria ja o botao e grava
    passo = "criar o botao MUTOH": RegistarPasso passo
    On Error Resume Next
    CriarBarra False, True      ' sem temporizador (05/12): o codigo acabou de ser trocado
    If Err.Number <> 0 Then avisos = avisos & "Botao: " & Err.Description & " (o botao e criado ao abrir o Corel)" & vbCrLf
    Err.Clear
    On Error GoTo Erro
    ' 6) confere que o codigo ficou mesmo no Corel (se um modulo nao ficou, NAO se da como instalado: tenta outra vez no proximo arranque)
    passo = "conferir o codigo instalado": RegistarPasso passo
    Dim dif As String
    dif = CodigoDiferente(pasta)
    If Len(dif) > 0 Then
        RegistarPasso "NAO FICOU: " & dif
        InstalarDe = "Erro ao conferir: " & dif & " nao ficou atualizado no Corel" & vbCrLf & avisos
        Exit Function
    End If
    passo = "gravar": RegistarPasso passo
    On Error Resume Next
    SaveSetting "MUTOH", "Atualizar", "Versao", VersaoDe(pasta)
    SaveSetting "MUTOH", "Atualizar", "Quando", Format(Now, "dd/mm/yyyy HH:nn")   ' data a vista na janela do menu
    On Error GoTo Erro
    gravar
    If Not GravouAgora(proj) Then
        RegistarPasso "AVISO: o GlobalMacros nao gravou; tento outra vez"
        gravar
        If Not GravouAgora(proj) Then RegistarPasso "AVISO: o GlobalMacros continua sem gravar (o arranque seguinte confere e instala outra vez)"
    End If
    RegistarPasso "fim (instalado)"
    InstalarDe = "EASY instalado." & vbCrLf & avisos & "Copia das macros antigas em: " & bk & vbCrLf & _
                 "Feche o CorelDRAW uma vez para o botao ficar gravado."
    Exit Function
Erro:
    InstalarDe = "Erro ao " & passo & ": " & Err.Description & vbCrLf & avisos
End Function

' ---------- conferir o codigo que esta no Corel ----------
' Assinatura de um modulo: numero de linhas com texto + nomes dos procedimentos (sem maiusculas: o editor do VBA acerta-as
' sozinho; sem linhas "Attribute" e "Option Explicit"). Igual no ficheiro e no Corel = o modulo esta instalado.
Private Function AssinaturaTexto(ByVal txt As String) As String
    Dim ls() As String, i As Long, t As String, n As Long, procs As String, p As Long, w() As String, k As Long
    txt = Replace(Replace(txt, vbCrLf, vbLf), vbCr, vbLf)
    ls = Split(txt, vbLf)
    For i = 0 To UBound(ls)
        t = LCase$(Trim$(ls(i)))
        If Len(t) > 0 And Left$(t, 10) <> "attribute " And t <> "option explicit" Then
            n = n + 1
            w = Split(t, " ")
            k = 0
            If UBound(w) >= 1 Then
                If w(0) = "public" Or w(0) = "private" Or w(0) = "friend" Then k = 1
            End If
            If UBound(w) >= k + 1 Then
                If w(k) = "static" Then k = k + 1
            End If
            If UBound(w) >= k + 1 Then
                If w(k) = "sub" Or w(k) = "function" Then
                    p = InStr(w(k + 1), "("): If p > 0 Then w(k + 1) = Left$(w(k + 1), p - 1)
                    procs = procs & "," & w(k + 1)
                End If
            End If
        End If
    Next i
    AssinaturaTexto = n & ":" & procs
End Function

' o texto do ficheiro tal como o CriarForm o cola no Corel (sem o cabecalho dos .frm)
Private Function TextoDoFicheiro(ByVal ficheiro As String, ByVal tipo As Long) As String
    Dim f As Integer, b() As Byte, s As String, p As Long, n As Long
    On Error GoTo Fim
    n = FileLen(ficheiro)
    If n = 0 Then Exit Function
    ReDim b(0 To n - 1)
    f = FreeFile
    Open ficheiro For Binary Access Read As #f
    Get #f, , b
    Close #f
    s = StrConv(b, vbUnicode)
    If tipo = 3 Then
        p = InStr(1, s, "Attribute VB_Exposed", vbTextCompare)
        If p > 0 Then s = Mid$(s, p)
    End If
    TextoDoFicheiro = s
Fim:
End Function

' Devolve o nome do primeiro modulo cujo codigo no Corel nao e o dos ficheiros da pasta (vazio = esta tudo instalado)
Private Function CodigoDiferente(ByVal pasta As String) As String
    Dim proj As Object, comp As Object, it As Variant, q() As String, cod As String
    On Error GoTo Fim
    If Right$(pasta, 1) <> "\" Then pasta = pasta & "\"
    Set proj = ProjetoGlobal()
    If proj Is Nothing Then Exit Function
    For Each it In Array("EditorLayout.bas|EditorLayout|1", "CEdit.cls|CEdit|2", "frmObra.frm|frmObra|3", "frmBoasVindas.frm|frmBoasVindas|3", _
                         "TraceContorno.bas|TraceContorno|1", "frmTrace.frm|frmTrace|3", "SangriaMiras.bas|SangriaMiras|1", _
                         "frmSangria.frm|frmSangria|3", "frmMateriais.frm|frmMateriais|3", "MirasRoland.bas|MirasRoland|1", _
                         "frmAviso.frm|frmAviso|3")
        q = Split(CStr(it), "|")
        If Len(Dir(pasta & q(0))) > 0 Then
            Set comp = Componente(proj, q(1))
            If comp Is Nothing Then CodigoDiferente = q(1) & " (falta)": Exit Function
            cod = ""
            If comp.CodeModule.CountOfLines > 0 Then cod = comp.CodeModule.Lines(1, comp.CodeModule.CountOfLines)
            If AssinaturaTexto(cod) <> AssinaturaTexto(TextoDoFicheiro(pasta & q(0), CLng(q(2)))) Then CodigoDiferente = q(1): Exit Function
        End If
    Next
    For Each it In FicheirosAreas(pasta)            ' areas do menu
        q = Split(CStr(it), "|")
        Set comp = Componente(proj, q(1))
        If comp Is Nothing Then CodigoDiferente = q(1) & " (falta)": Exit Function
        cod = ""
        If comp.CodeModule.CountOfLines > 0 Then cod = comp.CodeModule.Lines(1, comp.CodeModule.CountOfLines)
        If AssinaturaTexto(cod) <> AssinaturaTexto(TextoDoFicheiro(pasta & q(0), CLng(q(2)))) Then CodigoDiferente = q(1): Exit Function
    Next
    Exit Function
Fim:
    CodigoDiferente = ""        ' se nao conseguir conferir, nao forca nada
End Function

' no maximo 3 reinstalacoes por "codigo diferente" com a mesma versao (para nao instalar a cada arranque se algo nao bater)
Private Function PodeReparar(ByVal v As String) As Boolean
    Dim r As String, n As Long, p As Long
    r = GetSetting("MUTOH", "Atualizar", "Reparo", "")
    p = InStrRev(r, "#")
    If p > 0 Then
        If Left$(r, p - 1) = v Then n = Val(Mid$(r, p + 1))
    End If
    If n >= 3 Then Exit Function
    SaveSetting "MUTOH", "Atualizar", "Reparo", v & "#" & (n + 1)
    PodeReparar = True
End Function

' o ficheiro do GlobalMacros foi gravado agora mesmo?
Private Function GravouAgora(ByVal proj As Object) As Boolean
    Dim fic As String
    On Error GoTo Fim
    fic = proj.FileName
    If Len(fic) = 0 Then GravouAgora = True: Exit Function      ' nao se sabe onde esta: nao se insiste
    GravouAgora = (DateDiff("s", FileDateTime(fic), Now) < 60)
    Exit Function
Fim:
    GravouAgora = True
End Function

' Reaproveita (ou cria) o modulo/form, apaga o codigo antigo e cola o codigo do ficheiro.
Private Sub CriarForm(ByVal proj As Object, ByVal ficheiro As String, ByVal nome As String, ByVal tipo As Long)
    Dim comp As Object, f As Integer, ln As String, txt As String, dentro As Boolean
    f = FreeFile
    Open ficheiro For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        If tipo = 3 Then
            If dentro Then
                If Left(ln, 10) <> "Attribute " Then txt = txt & ln & vbCrLf
            ElseIf Left(ln, 20) = "Attribute VB_Exposed" Then
                dentro = True
            End If
        Else
            If Left(ln, 10) <> "Attribute " Then txt = txt & ln & vbCrLf
        End If
    Loop
    Close #f
    Set comp = Componente(proj, nome)
    If comp Is Nothing Then
        Set comp = proj.VBComponents.Add(tipo)
        comp.Name = nome
    End If
    If comp.CodeModule.CountOfLines > 0 Then comp.CodeModule.DeleteLines 1, comp.CodeModule.CountOfLines
    comp.CodeModule.AddFromString txt
End Sub

' Codigo do CriarBarraMUTOH do ThisMacroStorage: so chama o CriarBarra deste modulo (que nunca apaga botoes)
Private Function CodigoCriarBarraMUTOH() As String
    CodigoCriarBarraMUTOH = "Public Sub CriarBarraMUTOH()" & vbCrLf & _
        "    On Error Resume Next" & vbCrLf & _
        "    InstaladorMUTOH.CriarBarra True" & vbCrLf & _
        "    Dim c As Object" & vbCrLf & _
        "    For Each c In Application.CommandBars(""MUTOH"").Controls" & vbCrLf & _
        "        If InStr(1, c.Caption, ""roland"", vbTextCompare) > 0 Then c.Caption = ""ROLAND"": c.ToolTipText = ""ROLAND""" & vbCrLf & _
        "    Next" & vbCrLf & _
        "End Sub"
End Function

Private Sub PrepararArranque(ByVal proj As Object)
    Dim comp As Object, cm As Object, txt As String, i As Long, j As Long, ok As Boolean
    Set comp = Componente(proj, "ThisMacroStorage")
    If comp Is Nothing Then Exit Sub
    Set cm = comp.CodeModule
    If cm.CountOfLines > 0 Then txt = cm.Lines(1, cm.CountOfLines)
    If InStr(1, txt, "Sub CriarBarraMUTOH", vbTextCompare) > 0 Then
        ' versoes antigas apagavam e recriavam os botoes da barra a cada arranque (o Corel podia crashar):
        ' troca o corpo antigo pelo novo, uma vez so
        If InStr(1, txt, "InstaladorMUTOH.CriarBarra", vbTextCompare) = 0 Then
            For i = 1 To cm.CountOfLines
                If InStr(1, cm.Lines(i, 1), "Sub CriarBarraMUTOH", vbTextCompare) > 0 Then
                    For j = i + 1 To cm.CountOfLines
                        If LCase$(Trim$(cm.Lines(j, 1))) = "end sub" Then Exit For
                    Next
                    If j <= cm.CountOfLines Then
                        cm.DeleteLines i, j - i + 1
                        cm.InsertLines i, CodigoCriarBarraMUTOH()
                    End If
                    Exit For
                End If
            Next
        End If
        GoTo Atualizador
    End If
    If InStr(1, txt, "GlobalMacroStorage_Start", vbTextCompare) > 0 Then
        For i = 1 To cm.CountOfLines
            If InStr(1, cm.Lines(i, 1), "Sub GlobalMacroStorage_Start", vbTextCompare) > 0 Then
                cm.InsertLines i + 1, "    On Error Resume Next" & vbCrLf & "    CriarBarraMUTOH" & vbCrLf & "    On Error GoTo 0"
                ok = True
                Exit For
            End If
        Next
    End If
    If Not ok Then
        cm.AddFromString "Private Sub GlobalMacroStorage_Start()" & vbCrLf & _
                         "    On Error Resume Next" & vbCrLf & _
                         "    CriarBarraMUTOH" & vbCrLf & _
                         "End Sub"
    End If
    cm.InsertLines cm.CountOfLines + 1, vbCrLf & CodigoCriarBarraMUTOH()
Atualizador:
    ' ao arrancar o Corel, ver se ha versao nova na pasta partilhada
    If cm.CountOfLines > 0 Then txt = cm.Lines(1, cm.CountOfLines)
    ' o botao e criado ANTES da atualizacao (que demora), para nao aparecer o nome antigo no arranque
    If InStr(1, txt, "CriarBarraMUTOH ' primeiro", vbTextCompare) = 0 And InStr(1, txt, "InstaladorMUTOH.VerificarAtualizacao", vbTextCompare) > 0 Then
        For i = 1 To cm.CountOfLines
            If InStr(1, cm.Lines(i, 1), "InstaladorMUTOH.VerificarAtualizacao", vbTextCompare) > 0 Then
                cm.InsertLines i, "    CriarBarraMUTOH ' primeiro: o botao aparece logo com o nome certo"
                Exit For
            End If
        Next
        txt = cm.Lines(1, cm.CountOfLines)
    End If
    If InStr(1, txt, "VerificarAtualizacao", vbTextCompare) > 0 Then Exit Sub
    For i = 1 To cm.CountOfLines
        If InStr(1, cm.Lines(i, 1), "Sub GlobalMacroStorage_Start", vbTextCompare) > 0 Then
            cm.InsertLines i + 1, "    On Error Resume Next" & vbCrLf & "    InstaladorMUTOH.VerificarAtualizacao"
            Exit For
        End If
    Next
End Sub

' Chamado a cada arranque do Corel: se a pasta de origem tiver uma versao diferente da instalada,
' copia para a pasta do plugin e instala sozinho. Nunca da erro (se a pasta nao estiver acessivel, nao faz nada).
' Pasta de origem: 1.a linha de C:\MUTOH\origem.txt (ex.: \\PC-HP\Instalador MUTOH ou uma pasta do OneDrive);
' sem esse ficheiro procura a pasta "Instalador MUTOH" como o Instalar.
' Chamada a cada arranque do Corel: verifica/instala a atualizacao e mostra a janela EASY Print durante uns segundos.
Public Sub VerificarAtualizacao()
    mEstadoAtu = ""
    VerificarAtualizacaoInterna
    ' 02/12 (Pedro: "cada vez que atualiza, o Corel para"): o botao SERVICO (Lancador.Abrir) chamava logo a seguir o
    ' SangriaMiras.MUTOH acabado de trocar, no mesmo clique, e o Corel encravava. Agora, se acabou de instalar, o clique
    ' termina aqui (End) e a janela "EASY PRINT atualizado" pede para carregar outra vez em SERVICO.
    If Left$(mEstadoAtu, 10) = "atualizado" Then End
    On Error Resume Next
    MostrarBoasVindas
End Sub

' Janela com o logotipo EASY Print e o estado da atualizacao. Late binding: se o form ainda nao estiver instalado, nao faz nada.
Private Sub MostrarBoasVindas()
    Dim f As Object, msg As String, sub1 As String
    On Error GoTo Fim
    If Left$(mEstadoAtu, 10) = "atualizado" Then
        msg = "EASY Print atualizado": sub1 = "O EASY est" & ChrW(225) & " atualizado."
    ElseIf Left$(mEstadoAtu, 6) = "FALHOU" Then
        msg = "EASY Print": sub1 = "N" & ChrW(227) & "o foi poss" & ChrW(237) & "vel atualizar. Pe" & ChrW(231) & "a ajuda."
    Else
        Exit Sub                ' nao houve atualizacao: nao mostra aviso nenhum
    End If
    mAvisoBV = sub1: mTentBV = 0
    AvisoExterno (Left$(mEstadoAtu, 6) = "FALHOU")
    If Not AVISO_ATUALIZADO Then Exit Sub      ' aviso desligado: nao abre janela nenhuma a partir do temporizador
    If mTmrBV = 0 Then mTmrBV = SetTimer(0, 0, 7000, AddressOf TimerMostrarBV)     ' espera que o Corel acabe de arrancar (senao a janela fica tapada/fecha sem se ver)
    Exit Sub
Fim:
    RegistarLocal "aviso: " & Err.Number & " " & Err.Description
    On Error Resume Next
    Unload mBV
    Set mBV = Nothing
End Sub

' Aviso "Atualizado" (logo EASY Print + Atualizado + data + hora, caixa branca com sombra, no meio do Corel).
' Corre num processo PowerShell a parte, sem esperar por ele: nao prende o Corel (a janela antiga, feita no VBA, prendia).
Private Sub AvisoExterno(ByVal falhou As Boolean)
    Dim ps As String, cmd As String, txt As String
    ' DESLIGADO: a caixa aparecia no meio do Corel e prendia-o. A data da ultima atualizacao
    ' fica a vista no menu do EASY, por baixo do logotipo, que e onde faz falta.
    Exit Sub
    On Error Resume Next
    ps = PASTA_PADRAO & "AvisoAtualizado.ps1"
    If Len(Dir(ps)) = 0 Then Exit Sub
    txt = "Atualizado": If falhou Then txt = "Falhou a atualiza" & ChrW(231) & ChrW(227) & "o"
    cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & ps & """" & _
          " -Texto """ & txt & """ -Data """ & Format(Now, "dd\/mm\/yyyy") & """ -Hora """ & Format(Now, "hh:nn") & """" & _
          " -Logo """ & PASTA_PADRAO & "aviso_easy_print.png"""
    CreateObject("WScript.Shell").Run cmd, 0, False
    If Err.Number <> 0 Then RegistarLocal "aviso externo: " & Err.Number & " " & Err.Description
End Sub

Public Sub TimerMostrarBV(ByVal hwnd As LongPtr, ByVal msg As Long, ByVal id As LongPtr, ByVal t As Long)
    On Error GoTo Fim
    KillTimer 0, mTmrBV
    mTmrBV = 0
    ' com o "Delay Load VBA" desligado as macros arrancam antes de a janela do Corel aparecer: o aviso abria por tras
    ' e fechava sem se ver. Espera (de 2 em 2 s, ate ~1 min) que a janela do Corel esteja visivel.
    Dim hc As LongPtr
    hc = 0: hc = Application.AppWindow.Handle
    If hc = 0 Or IsWindowVisibleBV(hc) = 0 Or IsIconicBV(hc) <> 0 Then
        mTentBV = mTentBV + 1
        If mTentBV < 30 Then mTmrBV = SetTimer(0, 0, 2000, AddressOf TimerMostrarBV)
        Exit Sub
    End If
    ' ja ha uma janela EASY aberta (ex.: o menu): nao mostra o aviso (dava o erro 402 'Must close or hide topmost modal form')
    If FindWindowJ("ThunderDFrame", vbNullString) <> 0 Then Exit Sub
    ' so mostra o aviso se mesmo agora houve instalacao: sem isto aparecia "Atualizado" em arranques sem alteracoes
    If Left$(mEstadoAtu, 10) <> "atualizado" Then Exit Sub
    Set mBV = UserForms.Add("frmBoasVindas")
    mBV.Mostrar "EASY Print", mAvisoBV, PASTA_PADRAO & "logo_easy_aviso.jpg"   ' "Atualizado" ou "Falhou" (o form escolhe pelo texto)
    mTmrBV = SetTimer(0, 0, 3500, AddressOf TimerBV)     ' fecha sozinho ao fim de 3,5 s
    Exit Sub
Fim:
    RegistarLocal "aviso: " & Err.Number & " " & Err.Description
End Sub

Public Sub TimerBV(ByVal hwnd As LongPtr, ByVal msg As Long, ByVal id As LongPtr, ByVal t As Long)
    On Error Resume Next
    KillTimer 0, mTmrBV
    mTmrBV = 0
    mBV.Hide
    Unload mBV
    Set mBV = Nothing
End Sub

Private Sub VerificarAtualizacaoInterna()
    Dim orig As String, v As String, fn As Variant, r As String
    On Error GoTo Fim
    If InstaladorACorrer() Then RegistarLocal "instalador a correr: nao verifico agora": Exit Sub
    orig = OrigemAtualizacao()
    If Len(orig) = 0 Then RegistarLocal "origem nao encontrada (pasta Instalador Servicos nao existe neste PC / OneDrive por sincronizar)": Exit Sub
    SincronizarLayout orig
    v = VersaoDe(orig)
    If Len(v) = 0 Then RegistarLocal "nao consegui ler os ficheiros em " & orig & " (OneDrive ainda a descarregar?)": Exit Sub
    If v = GetSetting("MUTOH", "Atualizar", "Versao", "") Then
        ' a versao registada diz que esta instalado: confirma no proprio Corel (29/11: o registo dizia "instalado" mas o
        ' Corel tinha ficado com o modulo antigo -> erro de compilacao). Se o codigo no Corel nao for o dos ficheiros, reinstala.
        Dim dif As String
        dif = CodigoDiferente(PASTA_PADRAO)
        If Len(dif) = 0 Then RegistarLocal "sem alteracoes (" & orig & ")": Exit Sub
        If Not PodeReparar(v) Then RegistarLocal "codigo no Corel diferente dos ficheiros (" & dif & "), mas ja tentei 3 vezes com esta versao": Exit Sub
        RegistarLocal "codigo no Corel diferente dos ficheiros (" & dif & "): instalo outra vez"
    End If
    ' 02/12 (Pedro: "o Corel nao pode voltar a parar; e uma ma imagem ter de o fechar a mao"): o EASY NUNCA se instala
    ' dentro de um Corel aberto por uma pessoa. A versao nova fica a espera e e instalada pelo controlador (InstalarAuto.ps1)
    ' quando o Corel estiver fechado e ninguem mexer no PC ha 15 min. Nao se copia nada para a pasta de dados (assim o
    ' Controlador mostra o PC como "nao atualizado"). Para voltar ao modo antigo num PC: C:\EASY\Dados\instalar-com-corel-aberto.txt
    If Len(Dir(PB() & "\instalar-com-corel-aberto.txt")) = 0 Then
        RegistarLocal "versao nova pronta: instala-se sozinha com o Corel fechado (nao mexo no Corel aberto)"
        mEstadoAtu = ""
        Exit Sub
    End If
    On Error Resume Next
    MkDir Left$(PASTA_PADRAO, InStrRev(PASTA_PADRAO, "\", Len(PASTA_PADRAO) - 1) - 1)   ' PC sem OneDrive (so rede): cria tambem a pasta de cima
    Err.Clear
    MkDir PASTA_PADRAO
    On Error GoTo Fim
    If StrComp(orig, PASTA_PADRAO, vbTextCompare) <> 0 Then
        For Each fn In Array("SangriaMiras.bas", "frmSangria.frm", "frmMateriais.frm", "frmObra.frm", "frmBoasVindas.frm", "MirasRoland.bas", "InstaladorMUTOH.bas", "EditorLayout.bas", "CEdit.cls", "Lancador.bas", "TraceContorno.bas", "frmTrace.frm", "frmAviso.frm", "CutContourHelper.ps1", "CutContour.xml", "easy_print_icone.png", "easy_icone_v6.png", "logo_easy_menu.bmp", "logo_easy_canto.jpg", "logo_easy_aviso.jpg", "logo.png", "logo_janela.jpg", "mutoh_icone.png", "MutohPdfForm.ps1", "MUTOH_CutContour.xml", "AbrirEasyPrint.ps1", "AvisosEasyPrint.ps1", "AvisoAtualizado.ps1", "aviso_easy_print.png", "easy_print_icone2.png", "AtualizandoEasy.ps1", "AguardeEasy.ps1", "versao.txt")
            If Len(Dir(orig & fn)) > 0 Then
                On Error Resume Next      ' ficheiro em uso pelo Corel (ex.: CutContour.xml) nao pode travar a atualizacao do codigo
                FileCopy orig & fn, PASTA_PADRAO & fn
                If Err.Number <> 0 Then RegistarLocal "nao copiei " & fn & ": " & Err.Description: mEstadoAtu = ""
                Err.Clear
                On Error GoTo Fim
            End If
        Next
        Dim fa As String
        For Each fn In FicheirosAreas(orig)            ' areas do menu (Bot*, Uv*, ...)
            fa = Split(CStr(fn), "|")(0)
            On Error Resume Next
            FileCopy orig & fa, PASTA_PADRAO & fa
            If Err.Number <> 0 Then RegistarLocal "nao copiei " & fa & ": " & Err.Description: mEstadoAtu = ""
            Err.Clear
            On Error GoTo Fim
        Next
    End If
    JanelaAtualizar orig
    r = InstalarDe(PASTA_PADRAO)
    If Left$(r, 14) = "EASY instalado" Then
        SaveSetting "MUTOH", "Atualizar", "Versao", v
        RegistarAtualizacao orig, "atualizado"
        RegistarLocal "atualizado"
    Else
        RegistarAtualizacao orig, "FALHOU: " & Left$(Replace(r, vbCrLf, " "), 120)
        RegistarLocal "FALHOU: " & Left$(Replace(r, vbCrLf, " "), 120)
    End If
Fim:
End Sub

' Janela "EASY PRINT - a atualizar" (AtualizandoEasy.ps1): um programa a parte, que nao prende o Corel. Mostra uma barra
' que avanca com os passos do instalacao_passos.log e no fim "EASY PRINT atualizado - carregue outra vez em SERVICO".
Private Sub JanelaAtualizar(ByVal orig As String)
    Dim ps As String, ver As String, ff As Integer
    On Error Resume Next
    ps = PASTA_PADRAO & "AtualizandoEasy.ps1"
    If Len(Dir(ps)) = 0 Then ps = orig & "AtualizandoEasy.ps1"
    If Len(Dir(ps)) = 0 Then Exit Sub
    If Len(Dir(orig & "versao.txt")) > 0 Then ff = FreeFile: Open orig & "versao.txt" For Input As #ff: Line Input #ff, ver: Close #ff
    CreateObject("WScript.Shell").Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & ps & """ -Pasta """ & Left$(PASTA_PADRAO, Len(PASTA_PADRAO) - 1) & """ -Versao """ & Trim$(ver) & """", 0, False
    Err.Clear
End Sub

' O InstalarAuto.ps1 cria %TEMP%\easy_instalador.lock enquanto instala: a verificacao do arranque espera pela vez
' (editar o modulo InstaladorMUTOH ao mesmo tempo rebentava o Corel). Um lock com mais de 15 min e ignorado.
Private Function InstaladorACorrer() As Boolean
    Dim p As String
    On Error Resume Next
    p = Environ$("TEMP") & "\easy_instalador.lock"
    If Len(Dir(p)) > 0 Then InstaladorACorrer = (DateDiff("n", FileDateTime(p), Now) < 15)
End Function

' O layout.ini (feito no editor) partilha-se pela pasta de origem: se la estiver um mais recente que o local, copia-o para este PC
Private Sub SincronizarLayout(ByVal orig As String)
    On Error Resume Next
    If StrComp(orig, PASTA_PADRAO, vbTextCompare) = 0 Then Exit Sub
    If Len(Dir(orig & "layout.ini")) = 0 Then Exit Sub
    If Len(Dir(PASTA_PADRAO & "layout.ini")) > 0 Then
        If FileDateTime(orig & "layout.ini") <= FileDateTime(PASTA_PADRAO & "layout.ini") Then Exit Sub
    End If
    FileCopy orig & "layout.ini", PASTA_PADRAO & "layout.ini"
End Sub

' Registo local (C:\MUTOH\verificacao.log) de cada verificacao de atualizacao: serve para ver porque um PC nao atualiza
Private Sub RegistarLocal(ByVal estado As String)
    Dim f As Integer
    mEstadoAtu = estado
    On Error Resume Next
    MkDir PASTA_PADRAO
    f = FreeFile
    Open PASTA_PADRAO & "verificacao.log" For Append As #f
    Print #f, Format(Now, "yyyy-mm-dd hh:nn:ss") & " | " & estado & " | " & DescricaoCorel()
    Close #f
End Sub

' Versao do CorelDRAW onde o plugin esta a correr (ex.: "CorelDRAW 23.1.0.389 (64-bit)"): fica no verificacao.log
' para se ver logo em que versao algo falhou. Funciona em qualquer versao (X5 ... atual).
Public Function DescricaoCorel() As String
    Dim v As String, b As String
    On Error Resume Next
    v = Application.Version
    If Len(v) = 0 Then v = "?"
#If Win64 Then
    b = "64-bit"
#Else
    b = "32-bit"
#End If
    DescricaoCorel = "CorelDRAW " & v & " (" & b & ")"
End Function

' Regista (na pasta de origem, se der para escrever) quando um PC se atualizou: atualizacoes.log
Private Sub RegistarAtualizacao(ByVal orig As String, ByVal estado As String)
    Dim f As Integer
    On Error Resume Next
    f = FreeFile
    Open orig & "atualizacoes.log" For Append As #f
    Print #f, Format(Now, "yyyy-mm-dd hh:nn:ss") & " | " & Environ("COMPUTERNAME") & " | " & Environ("USERNAME") & " | " & estado
    Close #f
End Sub

Private Function OrigemAtualizacao() As String
    Dim f As Integer, ln As String
    On Error Resume Next
    ' origem.txt pode ter VARIAS pastas (uma por linha): usa a primeira que responder. Ex.: a pasta de rede de onde o
    ' instalador foi corrido (\\GRAPHICPRODUCER\...) e a do PRODUCAO - assim um PC fora do escritorio tambem atualiza.
    If Len(Dir(PASTA_PADRAO & "origem.txt")) > 0 Then
        f = FreeFile
        Open PASTA_PADRAO & "origem.txt" For Input As #f
        Do While Not EOF(f)
            Line Input #f, ln
            ln = Trim$(ln)
            If Len(ln) > 0 Then
                If Right$(ln, 1) <> "\" Then ln = ln & "\"
                Err.Clear
                If Len(Dir(ln & "SangriaMiras.bas")) > 0 And Err.Number = 0 Then OrigemAtualizacao = ln: Close #f: Exit Function
            End If
        Loop
        Close #f
    End If
    ' sem origem.txt que responda: a pasta do PRODUCAO pelo nome (escritorio) e pelo Tailscale (fora do escritorio)
    Dim alt As Variant
    For Each alt In Array("\\PRODUCAO\Instalador Servi" & ChrW(231) & "os\", "\\100.69.173.78\Instalador Servi" & ChrW(231) & "os\")
        Err.Clear
        If Len(Dir(CStr(alt) & "SangriaMiras.bas")) > 0 And Err.Number = 0 Then OrigemAtualizacao = CStr(alt): Exit Function
    Next
    OrigemAtualizacao = ProcurarOrigem()
End Function

' "Impressao digital" dos 3 ficheiros (tamanho + soma dos bytes): muda sempre que o codigo muda
Public Function VersaoDe(ByVal pasta As String) As String
    Dim fn As Variant, r As String
    On Error GoTo Erro
    If Right$(pasta, 1) <> "\" Then pasta = pasta & "\"
    For Each fn In Array("SangriaMiras.bas", "frmSangria.frm", "frmMateriais.frm", "frmObra.frm", "TraceContorno.bas", "frmTrace.frm", "InstaladorMUTOH.bas", "EditorLayout.bas", "CEdit.cls", "frmBoasVindas.frm", "CutContourHelper.ps1", "AvisoAtualizado.ps1")
        r = ResumoFicheiro(pasta & fn)
        If Len(r) = 0 Then VersaoDe = "": Exit Function
        VersaoDe = VersaoDe & r
    Next
    If Len(Dir(pasta & "frmAviso.frm")) > 0 Then VersaoDe = VersaoDe & ResumoFicheiro(pasta & "frmAviso.frm")   ' janela de aviso (so se existir)
    For Each fn In FicheirosAreas(pasta)            ' areas do menu: uma area nova ou alterada tambem conta como versao nova
        r = ResumoFicheiro(pasta & Split(CStr(fn), "|")(0))
        If Len(r) = 0 Then VersaoDe = "": Exit Function
        VersaoDe = VersaoDe & r
    Next
    Exit Function
Erro:
    VersaoDe = ""
End Function

' tamanho + soma dos bytes de um ficheiro ("" se estiver vazio). Um erro (ficheiro em falta) passa para quem chamou.
Private Function ResumoFicheiro(ByVal fic As String) As String
    Dim f As Integer, b() As Byte, i As Long, h As Double, n As Long
    n = FileLen(fic)
    If n = 0 Then Exit Function
    ReDim b(0 To n - 1)
    f = FreeFile
    Open fic For Binary Access Read As #f
    Get #f, , b
    Close #f
    h = 0
    For i = 0 To n - 1
        h = h + CDbl(b(i)) * ((i Mod 251) + 1)
    Next i
    ResumoFicheiro = n & "." & Format(h, "0") & ";"
End Function

' Botao MUTOH na barra "MUTOH". Nunca apaga a barra nem os outros botoes que o utilizador la pos
' (Miras Roland, CutContour...): so acrescenta o botao se faltar e lhe poe o nome "MUTOH".
' noArranque = True (chamado a cada arranque do Corel): so mexe no que estiver mal, nao cria botoes
' numa barra que ja existe e nao muda a barra de sitio (a nao ser que esteja a flutuar).
Private Sub RegistarBarra(ByVal t As String)
    On Error Resume Next
    Open PB() & "\barra_log.txt" For Append As #8: Print #8, Format(Now, "hh:nn:ss") & " " & t: Close #8
End Sub

' Quando o EASY foi instalado/atualizado neste PC. Fica a vista na janela do menu e no balao do botao,
' para se saber sempre se o PC tem a versao nova (a janela verde do arranque esta desligada: prendia o Corel).
Public Function AtualizadoEm() As String
    Dim q As String
    On Error Resume Next
    q = GetSetting("MUTOH", "Atualizar", "Quando", "")
    If Len(q) > 0 Then AtualizadoEm = "Atualizado " & q
End Function

Public Sub CriarBarra(Optional ByVal noArranque As Boolean = False, Optional ByVal semTimer As Boolean = False)
    Dim cb As CommandBar, ctl As Object, i As Long, k As Long, nova As Boolean
    On Error Resume Next
    Set cb = Application.CommandBars("MUTOH")
    Err.Clear
    If cb Is Nothing Then
        Set cb = Application.CommandBars.Add("MUTOH")
        nova = True
    End If
    If cb Is Nothing Then Exit Sub

    ' o botao do MUTOH que ja la estiver (o 1.o; repetidos saem, so na instalacao)
    For i = 1 To cb.Controls.Count
        If EhBotaoMUTOH(cb.Controls(i)) Then k = i: Exit For
    Next
    If k > 0 Then
        For i = cb.Controls.Count To k + 1 Step -1
            If EhBotaoMUTOH(cb.Controls(i)) Then cb.Controls.Remove i
        Next
    End If
    If k > 0 Then
        Set ctl = cb.Controls(k)
        On Error Resume Next
        ctl.OnAction = "GlobalMacros.Lancador.Abrir"   ' botao antigo passa a chamar o codigo novo
        On Error GoTo 0
    Else      ' falta o botao EASY (ex.: foi apagado da barra): volta a pô-lo, tambem no arranque
        Set ctl = cb.Controls.AddCustomButton(CAT_MACROS, "GlobalMacros.Lancador.Abrir")
        If ctl Is Nothing Then Set ctl = cb.Controls(cb.Controls.Count)
    End If

    If Not ctl Is Nothing Then
        On Error Resume Next
        If ctl.Caption <> "EASY" Then ctl.Caption = "EASY"
        ctl.ToolTipText = "EASY Print"     ' a data da atualizacao aparece no aviso e no menu das areas
        ctl.DescriptionText = "EASY"
        ctl.Tag = "EASY"
        ' Logo EASY Print. (Botao vazio ate passar o rato = o Corel so carrega as macros quando se mexe nele:
        '  opcao Ferramentas > Opcoes > CorelDRAW > VBA > "Delay Load VBA" tem de estar desligada.)
        Dim ic As String, verIc As String
        ' easy_print_icone2.png: nome novo (o Corel prende o easy_print_icone.png e a atualizacao nao o conseguia trocar)
        ic = PB() & "\easy_print_icone2.png"
        If Len(Dir(ic)) = 0 Then ic = PB() & "\easy_print_icone.png"
        If Len(Dir(ic)) = 0 Then ic = PB() & "\easy_icone_v6.png"
        If Len(Dir(ic)) > 0 Then
            verIc = Dir(ic) & "|" & FileLen(ic) & "|" & Format(FileDateTime(ic), "yyyymmddhhnnss")
            ' o icone tem de ser posto em TODOS os arranques: o Corel nao o guarda entre sessoes (fica o icone vazio)
            ctl.SetIcon2 ic             ' o Corel inverte claro/escuro: o ficheiro e amarelo escuro com letras brancas, aparece amarelo com letras pretas
            SaveSetting "MUTOH", "Barra", "Icone", verIc
            If ctl.Style <> 1 Then ctl.Style = 1
        Else
            ctl.Style = 2
        End If
    End If
    ' botao Roland (miras opticas): so se ainda nao existir na barra
    If Not noArranque Then
        Dim temR As Boolean, ctlR As Object
        For i = 1 To cb.Controls.Count
            If InStr(1, cb.Controls(i).Caption, "roland", vbTextCompare) > 0 Then temR = True: Exit For
        Next
        If Not temR Then
            Set ctlR = cb.Controls.AddCustomButton(CAT_MACROS, "GlobalMacros.MirasRoland.ROLAND")
            If ctlR Is Nothing Then Set ctlR = cb.Controls(cb.Controls.Count)
            ctlR.Caption = "ROLAND": ctlR.ToolTipText = "ROLAND"
            On Error Resume Next
            ctlR.Style = 2
            On Error GoTo 0
        End If
    End If
    ' botao CutContour (Trace de imagens): so acrescenta se faltar; nunca apaga botoes
    Dim ct As Object, jaTem As Boolean, sc As String, sa As String
    For i = 1 To cb.Controls.Count
        sc = "": sc = cb.Controls(i).Caption
        sa = "": sa = cb.Controls(i).OnAction
        If InStr(1, sc & "|" & sa, "TraceContorno", vbTextCompare) > 0 Or LCase$(sc) = "cutcontour" Then jaTem = True: Exit For
    Next
    If Not jaTem And Not noArranque Then
        Set ct = Nothing
        Set ct = cb.Controls.AddCustomButton(CAT_MACROS, "GlobalMacros.TraceContorno.CutContourBotao")
        If ct Is Nothing Then Set ct = cb.Controls(cb.Controls.Count)
        ct.Caption = "CutContour"
        ct.ToolTipText = "CutContour: contorno de corte da imagem selecionada, com preview de n" & ChrW(243) & "s"
    End If
    If Not cb.Visible Then cb.Visible = True
    If noArranque Then
        If cb.Position = cuiBarFloating Then cb.Position = cuiBarTop
    ElseIf cb.Position <> cuiBarTop Then
        cb.Position = cuiBarTop   ' na barra de cima, junto aos outros atalhos
    End If
    ArrumarRolandEPaletas
    RepintarBarra cb
    If Not semTimer Then IniciarRepintar
End Sub

' O Corel so pintava o icone do botao EASY quando o rato passava por cima: esconde e mostra cada botao
' e manda o Windows repintar a janela do Corel e todas as barras (so esconder/mostrar nao chegava)
Private Sub RepintarBarra(ByVal cb As Object)
    Dim c As Object
    On Error Resume Next
    For Each c In cb.Controls
        c.Visible = False
        c.Visible = True
    Next c
    DoEvents
    Application.Refresh
    PintarCorel
End Sub

' Pede ao Windows para apagar e redesenhar a janela do Corel e tudo o que esta dentro dela (as barras de botoes incluidas)
Private Sub PintarCorel()
    Dim h As LongPtr
    On Error Resume Next
    h = Application.AppWindow.Handle
    If h = 0 Then h = FindWindowJ(vbNullString, Application.AppWindow.Caption)
    If h = 0 Then Exit Sub
    RedrawWindowJ h, 0, 0, &H1 Or &H4 Or &H80 Or &H100 Or &H400   ' invalida + apaga + filhos + ja + moldura
    DoEvents
End Sub

' O Corel carrega a barra depois das macros arrancarem (PCs mais lentos): repete o redesenho de 3 em 3 segundos durante uns 18 s
' 05/12 20:40: desliga os temporizadores deste modulo (chamado no inicio do InstalarDe, antes de trocar codigo)
Public Sub PararTemporizadores()
    On Error Resume Next
    If mTmr <> 0 Then KillTimer 0, mTmr
    mTmr = 0: mTmrN = 0
    If mTmrBV <> 0 Then KillTimer 0, mTmrBV
    mTmrBV = 0
End Sub

Public Sub IniciarRepintar()
    On Error Resume Next
    mTmrN = 0
    If mTmr = 0 Then mTmr = SetTimer(0, 0, 3000, AddressOf TimerRepintar)
End Sub

Public Sub TimerRepintar(ByVal hwnd As LongPtr, ByVal msg As Long, ByVal id As LongPtr, ByVal t As Long)
    Dim cb As Object, c As Object
    On Error Resume Next
    mTmrN = mTmrN + 1
    Set cb = Application.CommandBars("MUTOH")
    If Not cb Is Nothing Then
        For Each c In cb.Controls
            c.Visible = False
            c.Visible = True
        Next c
        PintarCorel
    End If
    If mTmrN = 2 Or mTmrN = 5 Or mTmrN = 8 Or mTmrN = 11 Then CriarBarra True, True      ' o Corel carrega a barra guardada tarde: confirma que o EASY la esta (uma so vez)
    If mTmrN >= 12 Then KillTimer 0, mTmr: mTmr = 0
End Sub

' Botao das miras Roland passa a dizer so "Roland"; fecha a paleta CutContour que tenha ficado aberta
Private Sub ArrumarRolandEPaletas()
    Dim b As Object, c As Object, i As Long, cap As String
    On Error Resume Next
    For Each b In Application.CommandBars
        For Each c In b.Controls
            cap = ""
            cap = c.Caption
            If InStr(1, cap, "MirasRoland", vbTextCompare) > 0 Or StrComp(cap, "Miras Roland", vbTextCompare) = 0 Then
                c.Caption = "ROLAND"
                c.ToolTipText = "ROLAND"
            End If
            Err.Clear
        Next
    Next
    For i = Palettes.Count To 1 Step -1
        If InStr(1, Palettes(i).Name, "CutContour", vbTextCompare) > 0 Then Palettes(i).Close
        Err.Clear
    Next
End Sub

' E o botao do plugin MUTOH? (pelo nome; o botao sem nome mostra o nome da macro, ex. "SangriaMiras.MUTOH")
Private Function EhBotaoMUTOH(ByVal ctl As Object) As Boolean
    Dim c As String
    On Error Resume Next
    c = LCase$(ctl.Caption)
    If Len(c) = 0 Then Exit Function
    If InStr(c, "roland") > 0 Or InStr(c, "cutcontour") > 0 Or InStr(c, "contour") > 0 Then Exit Function
    EhBotaoMUTOH = (c = "obra" Or c = "servi" & ChrW(231) & "o" Or c = "easy" Or c = "easy print" Or c = "mutoh" Or InStr(c, "sangriamiras") > 0 Or InStr(c, "mutoh") > 0)
End Function

' Grava o GlobalMacros (equivalente a Ctrl+S no editor)
Public Sub gravar()
    Dim vis As Boolean
    On Error Resume Next
    Set Application.VBE.ActiveVBProject = ProjetoGlobal()
    Application.VBE.CommandBars.FindControl(ID:=3).Execute
    ' 02/12: em todas as instalacoes ficava "o GlobalMacros nao gravou" (o Gravar do editor do VBA nao faz nada enquanto
    ' o editor nunca foi aberto) e o arranque seguinte voltava a instalar. Se nao gravou, abre o editor um instante,
    ' grava e volta a esconde-lo.
    If Not GravouAgora(ProjetoGlobal()) Then
        vis = Application.VBE.MainWindow.Visible
        Application.VBE.MainWindow.Visible = True
        DoEvents
        Set Application.VBE.ActiveVBProject = ProjetoGlobal()
        Application.VBE.CommandBars.FindControl(ID:=3).Execute
        DoEvents
        If Not vis Then Application.VBE.MainWindow.Visible = False
    End If
End Sub

' Diagnostico: devolve o codigo dos modulos que nao sao do plugin
Public Function Diagnostico() As String
    Dim proj As Object, comp As Object, s As String
    Set proj = ProjetoGlobal()
    For Each comp In proj.VBComponents
        s = s & "=== " & comp.Name & " (tipo " & comp.Type & ", " & comp.CodeModule.CountOfLines & " linhas)" & vbCrLf
        Select Case comp.Name
            Case "SangriaMiras", "frmSangria", "frmMateriais", "InstaladorMUTOH"
            Case Else
                If comp.CodeModule.CountOfLines > 0 Then s = s & comp.CodeModule.Lines(1, comp.CodeModule.CountOfLines) & vbCrLf
        End Select
    Next
    Diagnostico = s
End Function

' Retira um modulo pelo nome (faz copia antes) e grava
Public Function RemoverModulo(ByVal nome As String) As String
    Dim proj As Object, comp As Object
    Set proj = ProjetoGlobal()
    Set comp = Componente(proj, nome)
    If comp Is Nothing Then RemoverModulo = "Nao existe: " & nome: Exit Function
    comp.Export PASTA_PADRAO & "removido_" & nome & Extensao(comp.Type)
    proj.VBComponents.Remove comp
    gravar
    RemoverModulo = "Removido: " & nome
End Function

Private Function ProjetoGlobal() As Object
    Dim p As Object
    For Each p In Application.VBE.VBProjects
        If StrComp(p.Name, "GlobalMacros", vbTextCompare) = 0 Then Set ProjetoGlobal = p: Exit Function
    Next
    Err.Raise vbObjectError + 1, , "Projeto GlobalMacros nao encontrado"
End Function

Private Function Componente(ByVal proj As Object, ByVal nome As String) As Object
    Dim c As Object
    For Each c In proj.VBComponents
        If StrComp(c.Name, nome, vbTextCompare) = 0 Then Set Componente = c: Exit Function
    Next
End Function

Private Function Extensao(ByVal t As Long) As String
    Select Case t
        Case 1: Extensao = ".bas"
        Case 3: Extensao = ".frm"
        Case Else: Extensao = ".cls"
    End Select
End Function

' ---------- AREAS DO MENU ----------
' Cada area tem o seu ficheiro com prefixo (Bot* Botao, Uv* UV, Dtf* DTF, Cnc* CNC, Las* Laser, Cut* Cut, Xrx* Xerox,
' Edt* Editar). Os ficheiros com estes prefixos entram SOZINHOS na copia, na instalacao, na versao e na conferencia:
' para uma area nova basta por o ficheiro na pasta do instalador (nao e preciso mexer nas listas).
' "ficheiro|modulo|tipo" de cada ficheiro de codigo das areas que esta na pasta (tipo 1 = .bas, 2 = .cls, 3 = .frm)
Private Function FicheirosAreas(ByVal pasta As String) As Collection
    Dim c As Collection, pr As Variant, ex As Variant, fn As String, tipo As Long, p As Long
    Const PREF_AREAS As String = "Bot|Uv|Dtf|Cnc|Las|Cut|Xrx|Edt"
    Set c = New Collection
    Set FicheirosAreas = c
    On Error Resume Next
    If Right$(pasta, 1) <> "\" Then pasta = pasta & "\"
    For Each pr In Split(PREF_AREAS, "|")
        For Each ex In Array("bas", "cls", "frm")
            Select Case CStr(ex)
                Case "bas": tipo = 1
                Case "cls": tipo = 2
                Case Else: tipo = 3
            End Select
            fn = ""
            fn = Dir(pasta & pr & "*." & ex)
            Do While Len(fn) > 0
                p = InStrRev(fn, ".")
                If p > 1 Then
                    If StrComp(Mid$(fn, p + 1), CStr(ex), vbTextCompare) = 0 Then c.Add fn & "|" & Left$(fn, p - 1) & "|" & tipo
                End If
                fn = ""
                fn = Dir
            Loop
        Next
    Next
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

Private Function PASTA_PADRAO() As String
    PASTA_PADRAO = PB() & "\"
End Function

' Traz da antiga pasta C:\MUTOH as definicoes e o historico (so o que ainda nao existir na pasta nova)
Private Sub MigrarDados()
    Dim fn As Variant, a As String, b As String, r As String, pb_ As String
    On Error Resume Next
    ' PB() usa Dir(): chamado dentro do ciclo Dir() de baixo estragava a procura e o ciclo nunca acabava (Corel preso)
    pb_ = PB()
    If StrComp(pb_, "C:\MUTOH", vbTextCompare) = 0 Then Exit Sub
    If Len(Dir("C:\MUTOH", vbDirectory)) = 0 Then Exit Sub
    For Each fn In Array("pasta_cloud.txt", "historico_pasta.txt", "origem.txt", "escala_janelas.txt")
        If Len(Dir("C:\MUTOH\" & fn)) > 0 And Len(Dir(pb_ & "\" & fn)) = 0 Then FileCopy "C:\MUTOH\" & fn, pb_ & "\" & fn
    Next
    If Len(Dir("C:\MUTOH\historico", vbDirectory)) > 0 Then
        MkDir pb_ & "\historico"
        Err.Clear
        r = Dir("C:\MUTOH\historico\*.txt")
        Do While Len(r) > 0
            If Not Existe(pb_ & "\historico\" & r) Then FileCopy "C:\MUTOH\historico\" & r, pb_ & "\historico\" & r
            r = Dir
            If Err.Number <> 0 Then Err.Clear: Exit Do
        Loop
    End If
End Sub

' regista cada passo da instalacao (para saber onde para, se o Corel ficar preso)
Private Sub RegistarPasso(ByVal t As String)
    Dim f As Integer
    On Error Resume Next
    f = FreeFile
    Open "C:\EASY\Dados\instalacao_passos.log" For Append As #f
    Print #f, Format(Now, "yyyy-mm-dd hh:nn:ss") & " | " & t
    Close #f
End Sub

Private Function Existe(ByVal p As String) As Boolean
    Dim a As Long
    On Error Resume Next
    a = GetAttr(p)
    Existe = (Err.Number = 0)
End Function
