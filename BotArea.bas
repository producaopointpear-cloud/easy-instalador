Attribute VB_Name = "BotArea"
' AREA MUTOH do EASY PRINT (modulo 10). O menu do SERVICO chama BotArea.Abrir quando se escolhe MUTOH.
' Por agora so abre o MUTOH de sempre (SangriaMiras.SangriaMirasEPlanificar). Aos poucos, o codigo
' do MUTOH passa de SangriaMiras.bas para ficheiros Bot*. Um erro aqui fecha so esta area.
' (03/12/2026: linha para experimentar a janela "Ha uma atualizacao" no HP e no PRINT, envio das 00:55)
Option Explicit

Public Sub Abrir()
    On Error GoTo Erro
    SangriaMiras.SangriaMirasEPlanificar
    Exit Sub
Erro:
    EditorLayout.EasyMsg "A area MUTOH deu um erro e foi fechada." & vbCrLf & vbCrLf & _
           "Erro " & Err.Number & ": " & Err.Description, vbExclamation, "EASY PRINT - MUTOH"
End Sub
