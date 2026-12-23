Attribute VB_Name = "ModImportacao"
Option Explicit

Public Sub ImportarBase()

    
    Dim nomeAbaImportada As String
    Dim listaAbas As String
    Dim escolhaAba As Variant
    Dim indiceAba As Long
    Dim iAba As Long

    Dim seletor As FileDialog
    Dim caminho As String

    Dim wbOrigem As Workbook
    Dim arquivoAberto As Workbook
    Dim wsOrigem As Worksheet
    Dim wsDestino As Worksheet
    Dim aba As Worksheet
    Dim dados As Range

    Dim abriuArquivo As Boolean
    Dim eventosAnteriores As Boolean
    Dim segurancaAnterior As Long
    Dim coluna As Long
    Dim quantidade As Long
    Dim numeroErro As Long
    Dim descricaoErro As String

    eventosAnteriores = Application.EnableEvents
    segurancaAnterior = Application.AutomationSecurity

    On Error GoTo TratarErro

    ' Seleciona o arquivo.
    Set seletor = Application.FileDialog(msoFileDialogFilePicker)

    With seletor
        .title = "Selecione a base de dados"
        .AllowMultiSelect = False

        .filters.Clear
        .filters.Add "Arquivos Excel", "*.xlsx;*.xlsm;*.xlsb;*.xls"

        If .Show <> -1 Then Exit Sub

        caminho = .SelectedItems(1)
    End With

    If StrComp(caminho, ThisWorkbook.FullName, vbTextCompare) = 0 Then
        MsgBox "Selecione o arquivo que contém a base de dados.", _
               vbExclamation
        Exit Sub
    End If

    Application.EnableEvents = False

    ' Reutiliza o arquivo caso ele já esteja aberto.
    For Each arquivoAberto In Application.Workbooks
        If StrComp(arquivoAberto.FullName, caminho, _
                   vbTextCompare) = 0 Then
            Set wbOrigem = arquivoAberto
            Exit For
        End If
    Next arquivoAberto

    ' Abre sem executar macros nem atualizar vínculos.
    If wbOrigem Is Nothing Then

        Application.AutomationSecurity = _
            msoAutomationSecurityForceDisable

        Set wbOrigem = Application.Workbooks.Open( _
            Filename:=caminho, _
            UpdateLinks:=0, _
            ReadOnly:=True)

        abriuArquivo = True

    End If

    Application.AutomationSecurity = segurancaAnterior

    If wbOrigem.Worksheets.count = 0 Then
        Err.Raise vbObjectError + 1000, , _
                  "O arquivo não possui planilhas de dados."
    End If

        ' Se houver apenas uma aba, utiliza essa aba.
    If wbOrigem.Worksheets.count = 1 Then

        Set wsOrigem = wbOrigem.Worksheets(1)

    Else

        ' Mostra os números e nomes das abas.
        listaAbas = ""

        For iAba = 1 To wbOrigem.Worksheets.count

            listaAbas = listaAbas & iAba & " - " & _
                        wbOrigem.Worksheets(iAba).name & vbCrLf

        Next iAba
        
        MsgBox "Abas disponíveis:" & vbCrLf & listaAbas, vbInformation

        Do

            escolhaAba = Application.InputBox( _
                Prompt:="Digite o número da aba que deseja importar.", _
                title:="Escolher aba", _
                Default:=1, _
                Type:=1)

            ' Cancelar retorna um valor Boolean.
            If VarType(escolhaAba) = vbBoolean Then

                If abriuArquivo Then
                    wbOrigem.Close SaveChanges:=False
                End If

                Application.EnableEvents = eventosAnteriores
                Application.AutomationSecurity = segurancaAnterior

                Exit Sub

            End If

            If escolhaAba >= 1 And _
               escolhaAba <= wbOrigem.Worksheets.count Then

                If escolhaAba = Fix(escolhaAba) Then
                    indiceAba = CLng(escolhaAba)
                    Exit Do
                End If

            End If

            MsgBox "Digite um número inteiro entre 1 e " & _
                   wbOrigem.Worksheets.count & ".", vbExclamation

        Loop

        Set wsOrigem = wbOrigem.Worksheets(indiceAba)

    End If

    ' Nesta etapa, a tabela deve começar em A1,
    ' com cabeçalhos e sem linhas ou colunas vazias no meio.
    nomeAbaImportada = wsOrigem.name
    Set dados = wsOrigem.Range("A1").CurrentRegion

    If dados.rows.count < 2 Then
        Err.Raise vbObjectError + 1001, , _
                  "Não foram encontrados cabeçalhos e registros a partir de A1."
    End If

    ' Localiza a aba de importação no próprio projeto.
    For Each aba In ThisWorkbook.Worksheets
        If StrComp(aba.name, "Base_Importada", _
                   vbTextCompare) = 0 Then
            Set wsDestino = aba
            Exit For
        End If
    Next aba

    If wsDestino Is Nothing Then

        Set wsDestino = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets( _
                ThisWorkbook.Worksheets.count))

        wsDestino.name = "Base_Importada"

    End If

    wsDestino.Cells.Clear

    ' Copia somente os valores.
    wsDestino.Range("A1").Resize( _
        dados.rows.count, dados.Columns.count).Value2 = dados.Value2

    ' Mantém os formatos de data e números de cada coluna,
    ' usando o primeiro registro como referência.
    For coluna = 1 To dados.Columns.count

        wsDestino.Range( _
            wsDestino.Cells(2, coluna), _
            wsDestino.Cells(dados.rows.count, coluna) _
        ).NumberFormat = dados.Cells(2, coluna).NumberFormat

    Next coluna

    With wsDestino.Range("A1").Resize(1, dados.Columns.count)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
    End With

    wsDestino.UsedRange.Columns.AutoFit

    quantidade = dados.rows.count - 1

    ' Fecha somente se esta rotina abriu o arquivo.
    If abriuArquivo Then
        wbOrigem.Close SaveChanges:=False
    End If

    Application.EnableEvents = eventosAnteriores

    ThisWorkbook.Activate
    wsDestino.Activate

        MsgBox "Arquivo de origem: " & caminho & vbCrLf & _
           "Aba escolhida: " & nomeAbaImportada & vbCrLf & _
           "Projeto de destino: " & ThisWorkbook.name & vbCrLf & _
           "Aba de destino: Base_Importada" & vbCrLf & _
           "Registros importados: " & quantidade, _
           vbInformation
    Exit Sub

TratarErro:

    numeroErro = Err.Number
    descricaoErro = Err.Description

    On Error Resume Next

    If abriuArquivo Then
        wbOrigem.Close SaveChanges:=False
    End If

    Application.EnableEvents = eventosAnteriores
    Application.AutomationSecurity = segurancaAnterior

    On Error GoTo 0

    MsgBox "Não foi possível concluir a importação." & vbCrLf & _
           "Código: " & numeroErro & vbCrLf & _
           "Descrição: " & descricaoErro, vbCritical

End Sub

Public Sub PrepararMapeamento()

    Dim wb As Workbook
    Dim wsBase As Worksheet
    Dim wsMapa As Worksheet
    Dim aba As Worksheet

    Dim campos As Variant
    Dim ultimaColuna As Long
    Dim coluna As Long
    Dim i As Long
    Dim cabecalho As String
    Dim lista As String

    On Error GoTo TratarErro

    Set wb = ThisWorkbook
    Set wsBase = wb.Worksheets("Base_Importada")

    campos = Array( _
        "Nome_Cliente", _
        "Cidade", _
        "TIPO CLIENTE", _
        "Data Venda", _
        "Nome Produto", _
        "Tipo Transacao", _
        "Vendedor", _
        "Quantidade Vendida", _
        "Valor Unitário", _
        "Total Vendas")

    ultimaColuna = wsBase.Cells( _
        1, wsBase.Columns.count).End(xlToLeft).Column

    ' Confere os cabeçalhos antes de preparar o mapeamento.
    For coluna = 1 To ultimaColuna

        If IsError(wsBase.Cells(1, coluna).value) Then
            MsgBox "Existe um erro em um dos cabeçalhos da base.", _
                   vbExclamation
            Exit Sub
        End If

        If Len(Trim$(CStr(wsBase.Cells(1, coluna).value))) = 0 Then
            MsgBox "Existe uma coluna sem cabeçalho na base.", _
                   vbExclamation
            Exit Sub
        End If

    Next coluna

    For Each aba In wb.Worksheets
        If StrComp(aba.name, "Mapeamento", vbTextCompare) = 0 Then
            Set wsMapa = aba
            Exit For
        End If
    Next aba

    If wsMapa Is Nothing Then

        Set wsMapa = wb.Worksheets.Add( _
            After:=wb.Worksheets(wb.Worksheets.count))

        wsMapa.name = "Mapeamento"

    End If

    ' Executar novamente esta rotina refaz o mapeamento.
    wsMapa.Cells.Clear

    wsMapa.Range("A1").value = "Colunas disponíveis"
    wsMapa.Range("D1").value = "Campo do projeto"
    wsMapa.Range("E1").value = "Coluna da base"

    For coluna = 1 To ultimaColuna
        wsMapa.Cells(coluna + 1, 1).value = _
            wsBase.Cells(1, coluna).value
    Next coluna

    ' Lista dos cabeçalhos disponíveis na própria aba.
    lista = "=$A$2:$A$" & (ultimaColuna + 1)

    For i = LBound(campos) To UBound(campos)

        wsMapa.Cells(i + 2, 4).value = campos(i)

        With wsMapa.Cells(i + 2, 5).Validation

            .Delete

            .Add Type:=xlValidateList, _
                 AlertStyle:=xlValidAlertStop, _
                 Formula1:=lista

            .InCellDropdown = True
            .ShowError = True
            .ErrorTitle = "Coluna inválida"
            .ErrorMessage = "Escolha uma coluna da lista."

        End With

        ' Sugere a correspondência quando os nomes são iguais.
        For coluna = 1 To ultimaColuna

            cabecalho = CStr(wsBase.Cells(1, coluna).value)

            If StrComp(Trim$(cabecalho), CStr(campos(i)), _
                       vbTextCompare) = 0 Then

                wsMapa.Cells(i + 2, 5).value = cabecalho
                Exit For

            End If

        Next coluna

    Next i

    With wsMapa.Range("A1")
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = RGB(31, 78, 121)
    End With

    With wsMapa.Range("D1:E1")
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = RGB(31, 78, 121)
    End With

    wsMapa.Range("E2:E11").Interior.Color = RGB(255, 242, 204)

    wsMapa.Columns("A").ColumnWidth = 26
    wsMapa.Columns("D:E").ColumnWidth = 26

    wb.Activate
    wsMapa.Activate

    MsgBox "Confira as correspondências nas células amarelas.", _
           vbInformation

    Exit Sub

TratarErro:

    MsgBox "Erro ao preparar o mapeamento:" & vbCrLf & _
           Err.Description, vbCritical

End Sub
Public Sub AplicarMapeamento()

    Dim wb As Workbook
    Dim wsBase As Worksheet
    Dim wsMapa As Worksheet
    Dim wsDestino As Worksheet
    Dim wsBackup As Worksheet
    Dim tabela As ListObject
    Dim origem As Range

    Dim campos As Variant
    Dim dados As Variant
    Dim resultado() As Variant
    Dim colunas(0 To 9) As Long

    Dim i As Long
    Dim j As Long
    Dim linha As Long
    Dim encontrados As Long
    Dim ultimaLinhaAnterior As Long
    Dim colunaEscolhida As String
    Dim valor As Variant
    Dim nomeBackup As String
    Dim contexto As String

    Dim eventosAnteriores As Boolean
    Dim telaAnterior As Boolean

    eventosAnteriores = Application.EnableEvents
    telaAnterior = Application.ScreenUpdating

    On Error GoTo TratarErro

    Set wb = ThisWorkbook
    Set wsBase = wb.Worksheets("Base_Importada")
    Set wsMapa = wb.Worksheets("Mapeamento")
    Set wsDestino = wb.Worksheets("Dados_centrais")

    campos = Array( _
        "Nome_Cliente", _
        "Cidade", _
        "TIPO CLIENTE", _
        "Data Venda", _
        "Nome Produto", _
        "Tipo Transacao", _
        "Vendedor", _
        "Quantidade Vendida", _
        "Valor Unitário", _
        "Total Vendas")

    Set origem = wsBase.Range("A1").CurrentRegion

    If origem.rows.count < 2 Then
        Err.Raise vbObjectError + 1100, , _
                  "A base importada não contém registros."
    End If

    dados = origem.Value2

    ' Valida as dez escolhas do mapeamento.
    For i = 0 To 9

        contexto = "Mapeamento do campo: " & campos(i)

        If IsError(wsMapa.Cells(i + 2, 4).value) Then
            Err.Raise vbObjectError + 1101, , _
                      "Existe um erro na coluna D do mapeamento."
        End If

        If CStr(wsMapa.Cells(i + 2, 4).value) <> campos(i) Then
            Err.Raise vbObjectError + 1102, , _
                      "A ordem dos campos da coluna D foi alterada." & _
                      vbCrLf & "Execute PrepararMapeamento novamente."
        End If

        If IsError(wsMapa.Cells(i + 2, 5).value) Then
            Err.Raise vbObjectError + 1103, , _
                      "Existe um erro na coluna E do mapeamento."
        End If

        colunaEscolhida = Trim$( _
            CStr(wsMapa.Cells(i + 2, 5).value))

        If colunaEscolhida = "" Then
            Err.Raise vbObjectError + 1104, , _
                      "Escolha uma coluna para esse campo."
        End If

        encontrados = 0

        For j = 1 To origem.Columns.count

            If IsError(dados(1, j)) Then
                Err.Raise vbObjectError + 1105, , _
                          "Existe um erro nos cabeçalhos da base."
            End If

            If StrComp(Trim$(CStr(dados(1, j))), _
                       colunaEscolhida, vbTextCompare) = 0 Then

                colunas(i) = j
                encontrados = encontrados + 1

            End If

        Next j

        If encontrados <> 1 Then
            Err.Raise vbObjectError + 1106, , _
                      "O cabeçalho escolhido deve existir uma única " & _
                      "vez na base: " & colunaEscolhida
        End If

        For j = 0 To i - 1
            If colunas(j) = colunas(i) Then
                Err.Raise vbObjectError + 1107, , _
                          "Uma mesma coluna foi escolhida para dois campos."
            End If
        Next j

    Next i

    ' Monta e valida os dados antes de alterar Dados_centrais.
    ReDim resultado(1 To origem.rows.count, 1 To 10)

    For i = 0 To 9

        resultado(1, i + 1) = campos(i)

        For linha = 2 To origem.rows.count

            contexto = "Linha " & linha & _
                       " de Base_Importada; campo: " & campos(i)

            valor = dados(linha, colunas(i))

            If IsError(valor) Then
                Err.Raise vbObjectError + 1108, , _
                          "O registro contém um erro do Excel."
            End If

            If Len(Trim$(CStr(valor))) = 0 Then
                Err.Raise vbObjectError + 1109, , _
                          "Este campo está vazio."
            End If

            Select Case i

                            Case 3

                    If IsNumeric(valor) Then

                        ' Data armazenada como número pelo Excel.
                        If CDbl(valor) < 1 Or _
                           CDbl(valor) >= 2958466 Then

                            Err.Raise vbObjectError + 1110, , _
                                      "A data da venda está fora do intervalo válido."

                        End If

                        resultado(linha, i + 1) = CDbl(valor)

                    ElseIf IsDate(valor) Then

                        ' Data armazenada como texto reconhecível.
                        resultado(linha, i + 1) = CDbl(CDate(valor))

                    Else

                        Err.Raise vbObjectError + 1110, , _
                                  "A data da venda é inválida."

                    End If

                    resultado(linha, i + 1) = CDbl(CDate(valor))

                Case 7, 8, 9
                    If Not IsNumeric(valor) Then
                        Err.Raise vbObjectError + 1111, , _
                                  "Este campo precisa conter um número."
                    End If

                    resultado(linha, i + 1) = CDbl(valor)

                Case Else
                    resultado(linha, i + 1) = Trim$(CStr(valor))

            End Select

        Next linha

    Next i

    contexto = "Preparação de Dados_centrais"

    If wsDestino.ProtectContents Then
        Err.Raise vbObjectError + 1112, , _
                  "A aba Dados_centrais está protegida."
    End If

    If wsDestino.ListObjects.count > 1 Then
        Err.Raise vbObjectError + 1113, , _
                  "Dados_centrais contém mais de uma tabela."
    End If

    If wsDestino.ListObjects.count = 1 Then

        Set tabela = wsDestino.ListObjects(1)

        If tabela.Range.row <> 1 Or _
           tabela.Range.Column <> 1 Or _
           tabela.ListColumns.count <> 10 Then

            Err.Raise vbObjectError + 1114, , _
                      "A tabela de Dados_centrais deve começar em A1 " & _
                      "e possuir dez colunas."

        End If

    End If

    Application.EnableEvents = False
    Application.ScreenUpdating = False

    ' Copia a aba atual antes de substituir os dados.
    nomeBackup = AtualizarBackupDadosCentrais(wsDestino)

    contexto = "Transferência para Dados_centrais"

    ultimaLinhaAnterior = wsDestino.UsedRange.row + _
                          wsDestino.UsedRange.rows.count - 1

    If Not tabela Is Nothing Then

        tabela.ShowTotals = False

        tabela.Resize wsDestino.Range("A1").Resize( _
            origem.rows.count, 10)

    End If

    ' Remove registros antigos que excedam o tamanho da nova base.
    If ultimaLinhaAnterior > origem.rows.count Then

        wsDestino.Range( _
            wsDestino.Cells(origem.rows.count + 1, 1), _
            wsDestino.Cells(ultimaLinhaAnterior, 10) _
        ).ClearContents

    End If

    wsDestino.Range("A1").Resize( _
        origem.rows.count, 10).Value2 = resultado

    wsDestino.Range("D2:D" & origem.rows.count).NumberFormat = _
        "dd/mm/yyyy"

    wsDestino.Range("H2:H" & origem.rows.count).NumberFormat = "0"

    wsDestino.Range("I2:J" & origem.rows.count).NumberFormat = _
        """R$"" #,##0.00"

    wsDestino.Columns("A:J").AutoFit

    Application.EnableEvents = eventosAnteriores
    Application.ScreenUpdating = telaAnterior

    wb.Activate
    wsDestino.Activate

    MsgBox (origem.rows.count - 1) & _
           " registros transferidos para Dados_centrais." & vbCrLf & _
           "Backup da base anterior: " & nomeBackup & vbCrLf & vbCrLf & _
           "Agora execute a Macro1 para atualizar o dashboard.", _
           vbInformation

    Exit Sub

TratarErro:

    Application.EnableEvents = eventosAnteriores
    Application.ScreenUpdating = telaAnterior

    MsgBox "Não foi possível concluir a transferência." & vbCrLf & _
           contexto & vbCrLf & _
           Err.Description & vbCrLf & _
           IIf(nomeBackup <> "", _
               "Backup disponível: " & nomeBackup, _
               "Dados_centrais ainda não foi alterada."), _
           vbCritical

End Sub

Private Function AtualizarBackupDadosCentrais( _
    ByVal wsOrigem As Worksheet) As String

    Dim wb As Workbook
    Dim wsBackup As Worksheet
    Dim aba As Worksheet
    Dim origem As Range

    Set wb = wsOrigem.Parent

    For Each aba In wb.Worksheets
        If aba.name = "Backup_Dados_centrais" Then
            Set wsBackup = aba
            Exit For
        End If
    Next aba

    If wsBackup Is Nothing Then

        Set wsBackup = wb.Worksheets.Add( _
            After:=wb.Worksheets(wb.Worksheets.count))

        wsBackup.name = "Backup_Dados_centrais"

    End If

    Set origem = wsOrigem.UsedRange

    wsBackup.Cells.Clear

    ' Guarda os valores e os formatos numéricos da base anterior.
    origem.Copy

    wsBackup.Range(origem.Address).PasteSpecial _
        Paste:=xlPasteValuesAndNumberFormats

    Application.CutCopyMode = False

    wsBackup.UsedRange.Columns.AutoFit

    AtualizarBackupDadosCentrais = wsBackup.name

End Function

