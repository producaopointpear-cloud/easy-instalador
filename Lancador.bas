Attribute VB_Name = "Lancador"
Option Explicit
' Ponto de entrada do botao SERVICO. Este modulo nunca e substituido pelas atualizacoes:
' primeiro ve se ha versao nova (e instala-a), depois abre o menu.
Public Sub Abrir()
    On Error Resume Next
    InstaladorMUTOH.VerificarAtualizacao
    Err.Clear
    On Error GoTo 0
    SangriaMiras.MUTOH
End Sub
