Attribute VB_Name = "mod01_Principal"
Option Explicit

Public Sub Macro1()

    Dim wb As Workbook
    Dim telaAnterior As Boolean
    Dim alertasAnteriores As Boolean
    Dim numeroErro As Long
    Dim descricaoErro As String

    Set wb = ThisWorkbook

    If UCase$(wb.name) = "PERSONAL.XLSB" Then
        MsgBox "Importe estes módulos no arquivo do projeto e execute a Macro1 desse arquivo.", vbExclamation
        Exit Sub
    End If

    telaAnterior = Application.ScreenUpdating
    alertasAnteriores = Application.DisplayAlerts

    On Error GoTo TratarErro

    wb.Activate
    Randomize

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    VerificarOuCriarDadosCentrais
    CriarTabelaDados
    CriarPlanilhaMacro1
    CriarPlanilhaMacro2

Finalizar:

    Application.CutCopyMode = False
    Application.ScreenUpdating = telaAnterior
    Application.DisplayAlerts = alertasAnteriores

    If numeroErro <> 0 Then
        MsgBox "Erro na execução da Macro1" & vbCrLf & _
            "Código: " & numeroErro & vbCrLf & _
            "Descrição: " & descricaoErro, vbCritical
    End If

    Exit Sub

TratarErro:

    numeroErro = Err.Number
    descricaoErro = Err.Description
    Resume Finalizar

End Sub
