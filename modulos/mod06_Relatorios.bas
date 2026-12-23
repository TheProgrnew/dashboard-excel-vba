Attribute VB_Name = "mod06_Relatorios"
Option Explicit
Public pc As PivotCache
Public Sub CriarTabelaDados()


  Dim ws As Worksheet
    Dim ultimaLinha As Long

    Set ws = ThisWorkbook.Worksheets("Dados_centrais")

    If ws.ListObjects.count > 0 Then Exit Sub

    ultimaLinha = ws.Cells(ws.rows.count, 1).End(xlUp).row

    ws.ListObjects.Add( _
        xlSrcRange, _
        ws.Range("A1:J" & ultimaLinha), _
        , xlYes).name = "Tabela1"

End Sub
Public Sub CriarPlanilhaMacro1()

    Dim wsOrigem As Worksheet
    Dim wsDestino As Worksheet
    Dim wb As Workbook
    Dim ultimaLinha As Long
    Dim i As Long

    Set wb = ThisWorkbook
    Set wsOrigem = wb.Worksheets("Dados_centrais")
    
    ' Procura a aba Macro1 no mesmo arquivo.
    Set wsDestino = Nothing
    
    On Error Resume Next
    Set wsDestino = wb.Worksheets("Macro1")
    On Error GoTo 0
    
    If wsDestino Is Nothing Then
    
        ' Cria somente se ainda não existir.
        Set wsDestino = wb.Worksheets.Add(After:=wsOrigem)
        wsDestino.name = "Macro1"
    
    Else
    
        ' Limpa os dados anteriores da aba de destino.
        ultimaLinha = wsDestino.Cells( _
            wsDestino.rows.count, "A").End(xlUp).row
    
        If ultimaLinha >= 2 Then
            wsDestino.Range("A2:J" & ultimaLinha).ClearContents
        End If
    
    End If

    ultimaLinha = wsOrigem.Cells(wsOrigem.rows.count, 1).End(xlUp).row

    '=========================
    ' CABEÇALHOS
    '=========================

    wsDestino.Range("A1").value = "Vendedor"
    wsDestino.Range("B1").value = "Quantidade Vendida"
    wsDestino.Range("C1").value = "Valor Unitário"
    wsDestino.Range("D1").value = "Total Vendas"
    wsDestino.Range("E1").value = "Nome_Cliente"
    wsDestino.Range("F1").value = "Cidade"
    wsDestino.Range("G1").value = "TIPO CLIENTE"
    wsDestino.Range("H1").value = "Data Venda"
    wsDestino.Range("I1").value = "Nome Produto"
    wsDestino.Range("J1").value = "Tipo Transacao"

    '=========================
    ' COPIAR DADOS
    '=========================

    For i = 2 To ultimaLinha

        wsDestino.Cells(i, 1).value = wsOrigem.Cells(i, 7).value   'Vendedor
        wsDestino.Cells(i, 2).value = wsOrigem.Cells(i, 8).value   'Quantidade
        wsDestino.Cells(i, 3).value = wsOrigem.Cells(i, 9).value   'Valor Unitário
        wsDestino.Cells(i, 4).value = wsOrigem.Cells(i, 10).value  'Total Vendas

        wsDestino.Cells(i, 5).value = wsOrigem.Cells(i, 1).value   'Cliente
        wsDestino.Cells(i, 6).value = wsOrigem.Cells(i, 2).value   'Cidade
        wsDestino.Cells(i, 7).value = wsOrigem.Cells(i, 3).value   'Tipo Cliente
        wsDestino.Cells(i, 8).value = wsOrigem.Cells(i, 4).value   'Data Venda
        wsDestino.Cells(i, 9).value = wsOrigem.Cells(i, 5).value   'Produto
        wsDestino.Cells(i, 10).value = wsOrigem.Cells(i, 6).value  'Transação

    Next i

    '=========================
    ' AJUSTAR LARGURA
    '=========================

    wsDestino.Columns.AutoFit

    wsDestino.Columns("C:C").ColumnWidth = 15.86
    wsDestino.Columns("D:D").ColumnWidth = 13.71
    wsDestino.Columns("H:H").ColumnWidth = 12.14

End Sub
Public Sub CriarPlanilhaMacro2()

    '=========================
    ' PLANILHA MACRO 2
    '=========================

    On Error Resume Next
    ThisWorkbook.Worksheets("Macro2").Delete
    On Error GoTo 0

    ThisWorkbook.Worksheets.Add After:=ThisWorkbook.Worksheets("Macro1")
    ActiveSheet.name = "Macro2"

    CopiarDadosMacro1

    CriarTabelaMacro2

    AplicarFormatacaoMacro2

    AplicarFormatoMoeda

    AplicarFormatacaoCondicional

    CriarResumoVendedores

    CriarTabelaResumo

    FormatarTabelaResumo

    CriarObservacoes

    FormatarObservacoes

    FormatarTitulos

    FormatarAlinhamentos

    FinalizarRelatorio

    ' Atualiza o dashboard salvo sem recriar seu visual.
    If DV_AtualizarVisualSalvo() Then Exit Sub

    CriarPlanilhaDashboardDados

    CriarCacheTabelaDinamica

    CriarTabelaDinamicaVendedores

    CriarTabelaDinamicaCidades

    CriarTabelaDinamicaProdutos

    FormatarTabelaDinamica

    '=========================
    ' CARTÕES, LAYOUT E GRÁFICOS
    '=========================

    CriarCardsDashboard

    FormatarDashboard

    FormatarLayoutDashboard

    CriarGraficosDashboard

    CriarSegmentacoes
    
    OrganizarDashboardVendas
    
    DV_AplicarTemaEscuro

End Sub

Public Sub CopiarDadosMacro1()


    '=========================
    ' COPIA DADOS DA MACRO1
    '=========================
    
        ThisWorkbook.Worksheets("Macro1").Range("A1").CurrentRegion.Copy _
        Destination:=ThisWorkbook.Worksheets("Macro2").Range("A1")

End Sub
Public Sub CriarTabelaMacro2()
    
  
    '=========================
    ' TABELA MACRO2
    '=========================
    
    Dim ws As Worksheet
    Dim ultimaLinha As Long

    Set ws = ThisWorkbook.Worksheets("Macro2")

    ultimaLinha = ws.Cells(ws.rows.count, 1).End(xlUp).row

    If ws.ListObjects.count > 0 Then Exit Sub

    ws.ListObjects.Add( _
        xlSrcRange, _
        ws.Range("A1:J" & ultimaLinha), _
        , xlYes).name = "Tabela_Macro2"



End Sub
Public Sub AplicarFormatacaoMacro2()
    
    
    '=========================
    ' FORMATACAO DA MACRO2
    '=========================
    
    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets("Macro2")

    ws.Cells.EntireColumn.AutoFit

    ws.Columns("C:C").ColumnWidth = 15.86
    ws.Columns("D:D").ColumnWidth = 13.71
    ws.Columns("H:H").ColumnWidth = 12.14

End Sub
Public Sub AplicarFormatoMoeda()
    
    
    '=========================
    ' APLICA FORMATO MOEDA
    '=========================
    
    
     Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets("Macro2")
    
    ws.Columns("C:D").NumberFormat = _
    "_-[$R$-pt-BR] * #,##0.00_-"
  

End Sub
Public Sub AplicarFormatacaoCondicional()
    
    
    '==============================
    ' APLICA FORMATACAO CONDICIONAL
    '==============================
    
    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets("Macro2")

    ws.Columns("D:D").FormatConditions.Delete

    With ws.Columns("D:D").FormatConditions.Add( _
        Type:=xlExpression, _
        Formula1:="=$D2<1000")

        .Interior.Color = 65535

    End With

    With ws.Columns("D:D").FormatConditions.Add( _
        Type:=xlExpression, _
        Formula1:="=$D2>=5000")

        .Interior.Color = 5296274

    End With


    
     
End Sub
Public Sub CriarResumoVendedores()
    
    
    '===================================
    ' CRIA MINI TABELA RESUMO VENDEDORES
    '===================================

    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets("Macro2")
    
    
    
    CriarCabecalhoResumo
    PreencherVendedores
    CalcularResumoVendedores
    FormatarResumoVendedores
    CriarObservacoes
    FormatarObservacoes
    CriarMelhorVendedor
    CriarMaiorVenda
    CriarMenorVenda
    CriarMediaVendas
    CriarTotalRegistros
    CriarIndicadoresGerais
    CriarResumoCidades
    CriarCidadeDestaque
    CriarProdutosDestaque
    FormatarIndicadores
    FormatarCidadeDestaque
    
    
    
    

End Sub
Public Sub CriarCabecalhoResumo()
    
    '=========================
    ' CABEÇALHOS
    '=========================
    
    Dim ws As Worksheet
    
    Set ws = ThisWorkbook.Worksheets("Macro2")
    
    ws.Range("L1").value = "Vendedor"
    ws.Range("M1").value = "Total Soma"

End Sub
Public Sub PreencherVendedores()

    '=========================
    ' VENDEDORES
    '=========================

    Dim ws As Worksheet
    
    Set ws = ThisWorkbook.Worksheets("Macro2")

    
    ws.Range("L2").value = "Ana"
    ws.Range("L3").value = "Benedito"
    ws.Range("L4").value = "Marcelo"
    ws.Range("L5").value = "Thiago"

End Sub
Public Sub CalcularResumoVendedores()

    '=========================
    ' FÓRMULA
    '=========================

    Dim ws As Worksheet
    
    Set ws = ThisWorkbook.Worksheets("Macro2")
    
    ws.Range("M2").Formula = _
        "=SUMIF(A:A,L2,D:D)"

    ws.Range("M2").AutoFill _
        Destination:=ws.Range("M2:M5")

End Sub
Public Sub FormatarResumoVendedores()

    '=========================
    ' RESUMO VENDEDORES
    '=========================
    
    Dim ws As Worksheet
    
    Set ws = ThisWorkbook.Worksheets("Macro2")


    ws.Range("M2:M5").NumberFormat = _
        "$ #,##0.00"

    ws.Range("L1:M1").HorizontalAlignment = _
        xlCenter

    ws.Columns("L:L").ColumnWidth = 10

    ws.Columns("M:M").ColumnWidth = 16.29

End Sub

Public Sub CriarTabelaResumo()

    '=========================
    ' TABELA RESUMO
    '=========================

     Dim ws As Worksheet
    Dim tbl As ListObject

    Set ws = ThisWorkbook.Worksheets("Macro2")

    On Error Resume Next
    Set tbl = ws.ListObjects("Tabela_Resumo")
    On Error GoTo 0

    If tbl Is Nothing Then

        Set tbl = ws.ListObjects.Add( _
            xlSrcRange, _
            ws.Range("L1:M5"), _
            , xlYes)

        tbl.name = "Tabela_Resumo"

    End If

End Sub

Public Sub FormatarTabelaResumo()
    
    '=========================
    ' FORMATAR TABELA RESUMO
    '=========================
    
    Dim ws As Worksheet
    
    Set ws = ThisWorkbook.Worksheets("Macro2")
    
    ws.ListObjects("Tabela_Resumo").TableStyle = _
    "TableStyleMedium2"


End Sub

Public Sub CriarObservacoes()

    '=========================
    ' CRIAR OBSERVACOES
    '=========================
    
    Dim ws As Worksheet
    
    Set ws = ThisWorkbook.Worksheets("Macro2")
    
    ws.Range("L9").value = "OBSERVAÇÕES"
    
    ws.Range("L10").value = _
    "Relatório gerado automaticamente."
    
    ws.Range("L11").value = _
    "Valores calculados com base na coluna Total Vendas."

End Sub

Public Sub FormatarObservacoes()

    '=========================
    ' FORMATAR OBSERVACOES
    '=========================

    Dim ws As Worksheet
    
    Set ws = ThisWorkbook.Worksheets("Macro2")

    ws.Range("L8").Font.Bold = True
    ws.Range("L8:L10").WrapText = True
    ws.Range("L8").Font.Bold = True
    
    ws.Range("L8").Font.Size = 12

    ws.Columns("L:L").ColumnWidth = 40
    
    
End Sub

Public Sub CriarMelhorVendedor()

    '=========================
    ' MELHOR VENDEDOR
    '=========================
    
    Dim ws As Worksheet
    
    Dim maiorValor As Double
    
    Dim linhaMaior As Long
    
    
    Set ws = ThisWorkbook.Worksheets("Macro2")
    
    
    ws.Range("L14").value = "MELHOR VENDEDOR:"
    ws.Range("L15").value = "Total vendido:"
    
    maiorValor = Application.WorksheetFunction.Max( _
    ws.Range("M2:M5"))
    
    ws.Range("M15").value = maiorValor
    
    ws.Range("M15").NumberFormat = "$ #,##0.00"
    
    linhaMaior = Application.WorksheetFunction.Match( _
    maiorValor, _
    ws.Range("M2:M5"), _
    0)
    
    ws.Range("M14").value = _
    ws.Range("L" & linhaMaior + 1).value
    
    ws.Range("L13:M15").Font.Bold = True
    
    
    
    
    
End Sub

Public Sub CriarMaiorVenda()

    '=========================
    'MAIOR VENDA
    '=========================

    Dim ws As Worksheet
    Dim maiorVenda As Double
    
    Set ws = ThisWorkbook.Worksheets("Macro2")
    
    maiorVenda = Application.WorksheetFunction.Max( _
    ws.Range("D:D"))
    
    ws.Range("L16").value = "INDICADORES GERAIS"
    
    ws.Range("L17").value = "Maior venda:"
    ws.Range("M17").value = maiorVenda
    
    ws.Range("M17").NumberFormat = _
    "$ #,##0.00"
    
    
End Sub

Public Sub CriarMenorVenda()

    Dim ws As Worksheet
    Dim ultimaLinha As Long
    Dim menorVenda As Double

    Set ws = ThisWorkbook.Worksheets("Macro2")

    ultimaLinha = ws.Cells(ws.rows.count, "A").End(xlUp).row

    If ultimaLinha < 2 Then Exit Sub

    menorVenda = Application.WorksheetFunction.Min( _
        ws.Range("D2:D" & ultimaLinha))

    ws.Range("L21").value = "Menor venda:"
    ws.Range("M21").value = menorVenda
    ws.Range("M21").NumberFormat = """R$"" #,##0.00"

End Sub

Public Sub CriarMediaVendas()

    '=========================
    ' MÉDIA VENDA
    '=========================
    
    
    Dim ws As Worksheet
    Dim mediaVenda As Double
    
    Set ws = ThisWorkbook.Worksheets("Macro2")
    
    mediaVenda = Application.WorksheetFunction.Average( _
    ws.Range("D:D"))
    
    ws.Range("L18").value = "Média vendas:"
    ws.Range("M18").value = mediaVenda
    
    ws.Range("M18").NumberFormat = _
    "$ #,##0.00"
    


End Sub

Public Sub CriarTotalRegistros()

    '=========================
    ' TOTAL REGISTRO
    '=========================


    Dim ws As Worksheet
    Dim totalLinhas As Long
    
    Set ws = ThisWorkbook.Worksheets("Macro2")
    
    totalLinhas = ws.Cells(ws.rows.count, "A").End(xlUp).row - 1
    
    ws.Range("L19").value = "Total registros:"
    ws.Range("M19").value = totalLinhas
    
End Sub

Public Sub CriarIndicadoresGerais()

    '=========================
    ' INDICADORES GERAIS
    '=========================

    Dim ws As Worksheet
    Dim totalGeral As Double
    
    Set ws = ThisWorkbook.Worksheets("Macro2")
    
    totalGeral = Application.WorksheetFunction.Sum( _
    ws.ListObjects("Tabela_Macro2").ListColumns("Total Vendas").DataBodyRange)
    
    ws.Range("L20").value = "Total Geral:"
    ws.Range("M20").value = totalGeral
    
    ws.Range("M20").NumberFormat = _
    "$ #,##0.00"
    
End Sub

Public Sub CriarResumoCidades()
    
    '=========================
    ' DECLARAR AS VARIÁVEIS
    '=========================
    
    Dim ws As Worksheet
    
    

    Dim totalSP As Double
    Dim totalRJ As Double
    Dim totalCuritiba As Double
    Dim totalRecife As Double
    Dim totalBH As Double
    
    Set ws = ThisWorkbook.Worksheets("Macro2")

    '====================================
    ' CALCULAR O TOTAL VENDIDO POR CIDADE
    '====================================


    totalSP = Application.WorksheetFunction.SumIf( _
    ws.Range("F:F"), "São Paulo", ws.Range("D:D"))
    
    totalRJ = Application.WorksheetFunction.SumIf( _
    ws.Range("F:F"), "Rio de Janeiro", ws.Range("D:D"))
    
    totalCuritiba = Application.WorksheetFunction.SumIf( _
    ws.Range("F:F"), "Curitiba", ws.Range("D:D"))
    
    totalRecife = Application.WorksheetFunction.SumIf( _
    ws.Range("F:F"), "Recife", ws.Range("D:D"))
    
    '=========================
    ' EXIBIR RESULTADOS
    '=========================
    
    totalBH = Application.WorksheetFunction.SumIf( _
    ws.Range("F:F"), "Belo Horizonte", ws.Range("D:D"))
    
    ws.Range("L22").value = "São Paulo"
    ws.Range("M22").value = totalSP
    
    ws.Range("L23").value = "Rio de Janeiro"
    ws.Range("M23").value = totalRJ
    
    ws.Range("L24").value = "Curitiba"
    ws.Range("M24").value = totalCuritiba
    
    ws.Range("L25").value = "Recife"
    ws.Range("M25").value = totalRecife
    
    ws.Range("L26").value = "Belo Horizonte"
    ws.Range("M26").value = totalBH
    
    '=========================
    ' FORMATAR COMO MOEDA
    '=========================
    
    ws.Range("M22:M26").NumberFormat = _
    "$ #,##0.00"

    
End Sub
Sub CriarCidadeDestaque()

  

    '=============================
    ' CIDADE DESTAQUE
    '=============================

    Dim ws As Worksheet

    Dim maiorValor As Double
    Dim cidadeDestaque As String

    Set ws = ThisWorkbook.Worksheets("Macro2")

    maiorValor = Application.WorksheetFunction.Max( _
                    ws.Range("M22:M26"))

    If ws.Range("M22").value = maiorValor Then
        cidadeDestaque = ws.Range("L22").value

    ElseIf ws.Range("M23").value = maiorValor Then
        cidadeDestaque = ws.Range("L23").value

    ElseIf ws.Range("M24").value = maiorValor Then
        cidadeDestaque = ws.Range("L24").value

    ElseIf ws.Range("M25").value = maiorValor Then
        cidadeDestaque = ws.Range("L25").value

    ElseIf ws.Range("M26").value = maiorValor Then
        cidadeDestaque = ws.Range("L26").value

    End If

    ws.Range("L32").value = "Cidade Destaque:"
    ws.Range("M32").value = cidadeDestaque

    ws.Range("L33").value = "Total Vendido:"
    ws.Range("M33").value = maiorValor

    ws.Range("M33").NumberFormat = "$ #,##0.00"

End Sub

Public Sub CriarProdutosDestaque()

    '=============================
    ' PRODUTO DESTAQUE
    '=============================

    Dim ws As Worksheet
    Dim ultimaLinha As Long

    Dim dict As Object

    Dim produto As String
    Dim valorVenda As Double

    Dim produtoDestaque As String
    Dim maiorValor As Double

    Dim i As Long
    Dim chave As Variant

    Set ws = ThisWorkbook.Worksheets("Macro2")

    ultimaLinha = ws.Cells(ws.rows.count, "A").End(xlUp).row

    Set dict = CreateObject("Scripting.Dictionary")

    produtoDestaque = ""
    maiorValor = 0

    For i = 2 To ultimaLinha

        produto = ws.Cells(i, 9).value      'Coluna I
        valorVenda = ws.Cells(i, 4).value   'Coluna D

        If dict.Exists(produto) Then

            dict(produto) = dict(produto) + valorVenda

        Else

            dict.Add produto, valorVenda

        End If

    Next i

    For Each chave In dict.keys

        If dict(chave) > maiorValor Then

            maiorValor = dict(chave)
            produtoDestaque = chave

        End If

    Next chave

    ws.Range("L35").value = "Produto Destaque:"
    ws.Range("M35").value = produtoDestaque

    ws.Range("L36").value = "Valor Vendido:"
    ws.Range("M36").value = maiorValor

    ws.Range("M36").NumberFormat = "$ #,##0.00"

End Sub
Public Sub FormatarCidadeDestaque()

    '=============================
    ' FORMATAR CIDADE DESTAQUE
    '=============================

    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets("Macro2")

    With ws.Range("L22:M26")

        ' Bordas internas
        .Borders.LineStyle = xlContinuous

        ' Borda externa
        .BorderAround _
            LineStyle:=xlContinuous, _
            Weight:=xlMedium

        ' Fonte
        .Font.Bold = True

        ' Alinhamento
        .VerticalAlignment = xlCenter
        .HorizontalAlignment = xlCenter

    End With

End Sub

Public Sub FormatarIndicadores()

    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets("Macro2")

    'Melhor vendedor
    ws.Range("L13:M14").Borders.LineStyle = xlContinuous
    ws.Range("L13:M14").Font.Bold = True
    
    ws.Range("L13:M14").BorderAround _
    LineStyle:=xlContinuous, _
    Weight:=xlMedium
    

    'Indicadores gerais
    ws.Range("L16:M20").Borders.LineStyle = xlContinuous
    
    ws.Range("L16:M20").BorderAround _
    LineStyle:=xlContinuous, _
    Weight:=xlMedium

    'Cidade destaque
    ws.Range("L32:M33").Borders.LineStyle = xlContinuous
    ws.Range("L32:M33").Font.Bold = True

    ws.Range("L32:M33").BorderAround _
    LineStyle:=xlContinuous, _
    Weight:=xlMedium
    
    'Produto destaque
    ws.Range("L35:M36").Borders.LineStyle = xlContinuous
    ws.Range("L35:M36").Font.Bold = True
    
    ws.Range("L35:M36").BorderAround _
    LineStyle:=xlContinuous, _
    Weight:=xlMedium

End Sub
Public Sub FormatarTitulos()

    Dim ws As Worksheet
    
    Set ws = ThisWorkbook.Worksheets("Macro2")


    '=============================
    ' CABEÇALHO PRINCIPAL DA TABELA
    '=============================

    With ws.Range("A1:J1")
    
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        
    End With


    '=============================
    ' CABEÇALHO RESUMO VENDEDORES
    '=============================

    With ws.Range("L1:M1")
    
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        
    End With
    
    With ws.Range("L9")

    .Interior.Color = RGB(31, 78, 121)
    .Font.Color = RGB(255, 255, 255)

    End With
    
    '=============================
    ' MELHOR VENDEDOR
    '=============================
    
    With ws.Range("L13")
    
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
    
    End With
    
    
    '=============================
    ' INDICADORES GERAIS
    '=============================
    
    With ws.Range("L16:L20")
    
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
    
    End With
    
    
    '=============================
    ' CIDADE DESTAQUE
    '=============================
    
    With ws.Range("L32")
    
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
    
    End With
    
    
    '=============================
    ' PRODUTO DESTAQUE
    '=============================
    
    With ws.Range("L35")
    
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
    
    End With

    

End Sub
Public Sub FormatarAlinhamentos()

    Dim ws As Worksheet
    
    Set ws = ThisWorkbook.Worksheets("Macro2")


    '=============================
    ' ALINHAR TABELA PRINCIPAL
    '=============================

    With ws.Range("A1:J1000")
    
        .VerticalAlignment = xlCenter
        
    End With


    'Texto à esquerda

    ws.Columns("A:B").HorizontalAlignment = xlLeft
    ws.Columns("E:G").HorizontalAlignment = xlLeft
    ws.Columns("I:J").HorizontalAlignment = xlLeft


    'Números centralizados

    ws.Columns("B:D").HorizontalAlignment = xlCenter
    ws.Columns("H:H").HorizontalAlignment = xlCenter


    '=============================
    ' RESUMOS
    '=============================

    ws.Range("L1:M36").VerticalAlignment = xlCenter

    ws.Columns("L:M").HorizontalAlignment = xlCenter


End Sub
Public Sub FinalizarRelatorio()

    Dim ws As Worksheet

    Set ws = ThisWorkbook.Worksheets("Macro2")

    ws.Activate

    'Congelar primeira linha
    ActiveWindow.SplitRow = 1
    ActiveWindow.FreezePanes = True

    'Ocultar linhas de grade
    ActiveWindow.DisplayGridlines = False

    'Zoom
    ActiveWindow.Zoom = 100

    'Selecionar primeira célula
    ws.Range("A1").Select

End Sub
Public Sub CriarPlanilhaDashboardDados()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim aba As Worksheet
    Dim alertasAnteriores As Boolean
    Dim numeroErro As Long
    Dim descricaoErro As String

    Set wb = ThisWorkbook

    If wb Is Nothing Then Exit Sub

    If UCase$(wb.name) = "PERSONAL.XLSB" Then
        MsgBox "Ative o arquivo Projeto VBA.xlsm."
        Exit Sub
    End If

    alertasAnteriores = Application.DisplayAlerts

    On Error GoTo TratarErro

    ' Procura a aba sem provocar erro quando ela não existe.
    For Each aba In wb.Worksheets

        If StrComp(aba.name, "Dashboard_Dados", _
                   vbTextCompare) = 0 Then

            Set ws = aba
            Exit For

        End If

    Next aba

    ' Recria somente a aba gerada pela automação.
    If Not ws Is Nothing Then
        Application.DisplayAlerts = False
        ws.Delete
    End If

    Application.DisplayAlerts = alertasAnteriores

    Set ws = wb.Worksheets.Add( _
        After:=wb.Worksheets(wb.Worksheets.count))

    ws.name = "Dashboard_Dados"

    Exit Sub

TratarErro:

    numeroErro = Err.Number
    descricaoErro = Err.Description

    Application.DisplayAlerts = alertasAnteriores

    Err.Raise numeroErro, _
        "CriarPlanilhaDashboardDados", descricaoErro

End Sub


Public Sub CriarCacheTabelaDinamica()

    '=========================
    ' CRIAR PIVOT CACHE
    '=========================

    Dim wb As Workbook
    Dim ws As Worksheet

    Set wb = ThisWorkbook
    Set ws = wb.Worksheets("Macro2")


    Set pc = wb.PivotCaches.Create( _
        SourceType:=xlDatabase, _
        SourceData:=ws.ListObjects("Tabela_Macro2").Range)


End Sub
Public Sub CriarTabelaDinamicaVendedores()

    '=========================
    ' CRIAR PIVOT VENDEDORES
    '=========================

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim pt As PivotTable
    
    Set wb = ThisWorkbook
    Set ws = wb.Worksheets("Dashboard_Dados")
    
    Set pt = ws.PivotTables.Add( _
        PivotCache:=pc, _
        TableDestination:=ws.Range("AA8"), _
        TableName:="Pivot_Vendedores")

    With pt

        .PivotFields("Vendedor").Orientation = xlRowField
        .PivotFields("Vendedor").Position = 1


        .AddDataField .PivotFields("Total Vendas"), _
    "Total Vendido", xlSum


    End With
    


End Sub
    
Public Sub CriarTabelaDinamicaCidades()

    '=========================
    ' PIVOT POR CIDADE
    '=========================

    Dim ws As Worksheet
    Dim pt As PivotTable


    Set ws = ThisWorkbook.Worksheets("Dashboard_Dados")


    Set pt = ws.PivotTables.Add( _
        PivotCache:=pc, _
        TableDestination:=ws.Range("AD8"), _
        TableName:="Pivot_Cidades")


    With pt

        .PivotFields("Cidade").Orientation = xlRowField
        .PivotFields("Cidade").Position = 1


         .AddDataField .PivotFields("Total Vendas"), "Total Vendido", xlSum


    End With


End Sub
Public Sub CriarTabelaDinamicaProdutos()

    '=========================
    ' PIVOT POR PRODUTO
    '=========================

    Dim ws As Worksheet
    Dim pt As PivotTable


    Set ws = ThisWorkbook.Worksheets("Dashboard_Dados")


    Set pt = ws.PivotTables.Add( _
        PivotCache:=pc, _
        TableDestination:=ws.Range("AG8"), _
        TableName:="Pivot_Produtos")


    With pt

        .PivotFields("Nome Produto").Orientation = xlRowField
        .PivotFields("Nome Produto").Position = 1


        .AddDataField .PivotFields("Total Vendas"), "Total Vendido", xlSum


    End With


End Sub
Public Sub FormatarTabelaDinamica()

    Dim ws As Worksheet
    Dim pt As PivotTable

    Set ws = ThisWorkbook.Worksheets("Dashboard_Dados")


    '=========================
    ' FORMATAR PIVOT VENDEDORES
    '=========================

    On Error Resume Next
    Set pt = ws.PivotTables("Pivot_Vendedores")
    On Error GoTo 0

    If Not pt Is Nothing Then

        With pt

            .TableStyle2 = "PivotStyleMedium9"
            .ShowTableStyleRowStripes = True

        End With

    End If


    Set pt = Nothing


    '=========================
    ' FORMATAR PIVOT CIDADES
    '=========================

    On Error Resume Next
    Set pt = ws.PivotTables("Pivot_Cidades")
    On Error GoTo 0


    If Not pt Is Nothing Then

        With pt

            .TableStyle2 = "PivotStyleMedium9"
            .ShowTableStyleRowStripes = True

        End With

    End If


    Set pt = Nothing


    '=========================
    ' FORMATAR PIVOT PRODUTOS
    '=========================

    On Error Resume Next
    Set pt = ws.PivotTables("Pivot_Produtos")
    On Error GoTo 0


    If Not pt Is Nothing Then

        With pt

            .TableStyle2 = "PivotStyleMedium9"
            .ShowTableStyleRowStripes = True

        End With

    End If


    ws.Columns.AutoFit


End Sub

Public Sub CriarGraficosDashboard()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim grafico As ChartObject
    Dim esquerda As Double
    Dim topo As Double
    Dim i As Long

    Set wb = ThisWorkbook
    Set ws = wb.Worksheets("Dashboard_Dados")

    esquerda = ws.Range("D6").Left
    topo = ws.Range("D9").Top

    '=========================
    ' LIMPAR GRÁFICOS ANTIGOS
    '=========================

    For i = ws.ChartObjects.count To 1 Step -1
        ws.ChartObjects(i).Delete
    Next i

    '=========================
    ' GRÁFICO VENDEDORES
    '=========================

    Set grafico = ws.ChartObjects.Add( _
        Left:=esquerda, _
        Top:=topo, _
        width:=400, _
        Height:=200)

    grafico.name = "GraficoVendedores"

    With grafico.Chart

        .SetSourceData _
            source:=ws.PivotTables("Pivot_Vendedores").TableRange1

        .chartType = xlBarClustered
        .HasTitle = True
        .ChartTitle.Text = "Vendas por Vendedor"
        .HasLegend = False
        .ShowAllFieldButtons = False

        With .Axes(xlValue)
            .TickLabels.NumberFormat = """R$"" #,##0"
            .TickLabels.Font.Size = 9
            .TickLabels.Orientation = 0
            .MinimumScaleIsAuto = True
            .MaximumScaleIsAuto = True
            .MajorUnitIsAuto = True
        End With

    End With

    '=========================
    ' GRÁFICO CIDADES
    '=========================

    Set grafico = ws.ChartObjects.Add( _
        Left:=esquerda + 420, _
        Top:=topo, _
        width:=400, _
        Height:=200)

    grafico.name = "GraficoCidades"

    With grafico.Chart

        .SetSourceData _
            source:=ws.PivotTables("Pivot_Cidades").TableRange1

        .chartType = xlPie
        .HasTitle = True
        .ChartTitle.Text = "Vendas por Cidade"
        .HasLegend = True
        .Legend.Position = xlLegendPositionRight
        .ShowAllFieldButtons = False

    End With

    '=========================
    ' GRÁFICO PRODUTOS
    '=========================

    Set grafico = ws.ChartObjects.Add( _
        Left:=esquerda, _
        Top:=topo + 220, _
        width:=820, _
        Height:=280)

    grafico.name = "GraficoProdutos"

    With grafico.Chart

        .SetSourceData _
            source:=ws.PivotTables("Pivot_Produtos").TableRange1

        .chartType = xlColumnClustered
        .HasTitle = True
        .ChartTitle.Text = "Vendas por Produto"
        .HasLegend = False
        .ShowAllFieldButtons = False

        .Axes(xlValue).TickLabels.NumberFormat = """R$"" #,##0"
        .Axes(xlCategory).TickLabels.Font.Size = 9

    End With

End Sub
Public Sub FormatarDashboard()

Dim ws As Worksheet

Set ws = ThisWorkbook.Worksheets("Dashboard_Dados")


With ws

    'tirar linhas de grade
    ActiveWindow.DisplayGridlines = False


    'CARD TOTAL VENDAS

    .Range("B1:C1").Merge
    .Range("B2:C3").Merge

    .Range("B1:C1").Font.Bold = True
    .Range("B1:C1").HorizontalAlignment = xlCenter

    .Range("B2:C3").Font.Size = 16
    .Range("B2:C3").Font.Bold = True
    .Range("B2:C3").HorizontalAlignment = xlCenter


    'CARD VENDEDOR

    .Range("E1:F1").Merge
    .Range("E2:F3").Merge

    .Range("E1:F1").Font.Bold = True
    .Range("E1:F1").HorizontalAlignment = xlCenter

    .Range("E2:F3").Font.Size = 16
    .Range("E2:F3").Font.Bold = True
    .Range("E2:F3").HorizontalAlignment = xlCenter


    'CARD CIDADE

    .Range("H1:I1").Merge
    .Range("H2:I3").Merge

    .Range("H1:I1").Font.Bold = True
    .Range("H1:I1").HorizontalAlignment = xlCenter

    .Range("H2:I3").Font.Size = 16
    .Range("H2:I3").Font.Bold = True
    .Range("H2:I3").HorizontalAlignment = xlCenter


End With


End Sub

Public Sub FormatarLayoutDashboard()

    Dim wb As Workbook
    Dim ws As Worksheet

    Set wb = ThisWorkbook
    Set ws = wb.Worksheets("Dashboard_Dados")

    ws.Activate

    ActiveWindow.DisplayGridlines = False
    ActiveWindow.Zoom = 85

    With ws

        .Range("B1:C3").Interior.Color = RGB(31, 78, 121)
        .Range("E1:F3").Interior.Color = RGB(31, 78, 121)
        .Range("H1:I3").Interior.Color = RGB(31, 78, 121)

        .Range("B1:I3").Font.Color = RGB(255, 255, 255)
        .Range("B1:I3").Font.Bold = True

        .Range("B1:I3").HorizontalAlignment = xlCenter
        .Range("B1:I3").VerticalAlignment = xlCenter

        .Range("B1:C3").Borders.LineStyle = xlContinuous
        .Range("E1:F3").Borders.LineStyle = xlContinuous
        .Range("H1:I3").Borders.LineStyle = xlContinuous

        ' Ajusta somente as colunas das tabelas.
        .Columns("A:B").AutoFit

    End With

End Sub
Public Sub CriarSegmentacoes()

    Dim wb As Workbook
    Dim ws As Worksheet
    Dim pt As PivotTable
    Dim sc As SlicerCache
    Dim cacheExistente As SlicerCache
    Dim tabelaLigada As PivotTable
    Dim alvo As PivotTable
    Dim filtroVisual As Slicer
    Dim ligada As Boolean
    Dim i As Long

    Set wb = ThisWorkbook

    If wb Is Nothing Then
        MsgBox "Abra e ative o arquivo do dashboard."
        Exit Sub
    End If

    If UCase$(wb.name) = "PERSONAL.XLSB" Then
        MsgBox "Ative o arquivo do dashboard antes de executar."
        Exit Sub
    End If

    Set ws = wb.Worksheets("Dashboard_Dados")
    Set pt = ws.PivotTables("Pivot_Vendedores")

    '=================================
    ' LOCALIZAR UM CACHE COMPATÍVEL
    '=================================

    Set sc = Nothing

    For Each cacheExistente In wb.SlicerCaches

        If cacheExistente.SourceName = "Vendedor" Then

            For Each tabelaLigada In cacheExistente.PivotTables

                If tabelaLigada.CacheIndex = pt.CacheIndex Then
                    Set sc = cacheExistente
                    Exit For
                End If

            Next tabelaLigada

        End If

        If Not sc Is Nothing Then Exit For

    Next cacheExistente

    '=================================
    ' CRIAR CACHE, SE NECESSÁRIO
    '=================================

    If sc Is Nothing Then
        Set sc = wb.SlicerCaches.Add2(pt, "Vendedor")
    End If

    '=================================
    ' CONECTAR AS TRÊS TABELAS
    '=================================

    For Each alvo In ws.PivotTables

        Select Case alvo.name

            Case "Pivot_Vendedores", "Pivot_Cidades", "Pivot_Produtos"

                ligada = False

                For Each tabelaLigada In sc.PivotTables

                    If tabelaLigada.name = alvo.name And _
                       tabelaLigada.Parent.name = ws.name Then

                        ligada = True
                        Exit For

                    End If

                Next tabelaLigada

                If Not ligada Then
                    sc.PivotTables.AddPivotTable alvo
                End If

        End Select

    Next alvo

    '=================================
    ' REMOVER SOMENTE O FILTRO VISUAL
    ' CRIADO POR ESTA ROTINA
    '=================================

    For i = sc.Slicers.count To 1 Step -1

        Set filtroVisual = sc.Slicers(i)

        If filtroVisual.name = "FiltroVisualVendedor" Then
            filtroVisual.Delete
        End If

    Next i

    '=================================
    ' CRIAR O FILTRO VISÍVEL
    '=================================

    ' Procura um filtro deste cache na aba do dashboard.
    Set filtroVisual = Nothing
    
    For i = 1 To sc.Slicers.count
    
        If sc.Slicers(i).Shape.Parent Is ws Then
            Set filtroVisual = sc.Slicers(i)
            Exit For
        End If
    
    Next i
    
    ' Cria somente se ainda não houver um nessa aba.
    If filtroVisual Is Nothing Then
        Set filtroVisual = sc.Slicers.Add(ws)
    End If
    
    ' Ajusta a aparência do filtro.
    With filtroVisual
        .caption = "Vendedor"
        .NumberOfColumns = 4
        .width = 440
        .Height = 90
        .Top = ws.Range("K1").Top
        .Left = ws.Range("K1").Left
    End With

End Sub

Public Sub CriarCardsDashboard()

    Dim wb As Workbook
    Dim ws As Worksheet

    Dim nomesVendedores As String
    Dim valoresVendedores As String
    Dim nomesCidades As String
    Dim valoresCidades As String

    Set wb = ThisWorkbook
    Set ws = wb.Worksheets("Dashboard_Dados")

    ' Cada coluna contém cabeçalho, categorias e Total Geral.
    ' Subtraímos 2 para considerar somente as categorias.

    nomesVendedores = _
        "OFFSET($AA$9,0,0,COUNTA($AA:$AA)-2,1)"

    valoresVendedores = _
        "OFFSET($AB$9,0,0,COUNTA($AA:$AA)-2,1)"

    nomesCidades = _
        "OFFSET($AD$9,0,0,COUNTA($AD:$AD)-2,1)"

    valoresCidades = _
        "OFFSET($AE$9,0,0,COUNTA($AD:$AD)-2,1)"

    '=========================
    ' TOTAL DE VENDAS
    '=========================

    ws.Range("B1").value = "TOTAL VENDAS"

    ws.Range("B2").Formula = _
        "=GETPIVOTDATA(""Total Vendido"",$AA$8)"

    ws.Range("B2").NumberFormat = """R$"" #,##0.00"

    '=========================
    ' MELHOR VENDEDOR
    '=========================

    ws.Range("E1").value = "MELHOR VENDEDOR"

    ws.Range("E2").Formula = _
        "=IFERROR(INDEX(" & nomesVendedores & _
        ",MATCH(MAX(" & valoresVendedores & ")," & _
        valoresVendedores & ",0)),""Sem dados"")"

    '=========================
    ' CIDADE DESTAQUE
    '=========================

    ws.Range("H1").value = "CIDADE DESTAQUE"

    ws.Range("H2").Formula = _
        "=IFERROR(INDEX(" & nomesCidades & _
        ",MATCH(MAX(" & valoresCidades & ")," & _
        valoresCidades & ",0)),""Sem dados"")"

    ws.Calculate

End Sub

Public Sub OrganizarDashboardVendas()

    Dim ws As Worksheet
    Dim cache As SlicerCache
    Dim filtro As Slicer
    Dim grafico As ChartObject

    Dim esquerda As Double
    Dim topoGraficos As Double
    Dim largura As Double
    Dim espaco As Double
    Dim quantidade As Long
    Dim linhasFiltro As Long

    On Error GoTo TratarErro

    Set ws = ThisWorkbook.Worksheets("Dashboard_Dados")

    esquerda = ws.Range("A1").Left + 2
    largura = 804
    espaco = 4

    topoGraficos = ws.Range("A8").Top

    ' Alinha os valores e títulos dos cartões.
    With ws.Range("B1:I3")
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ' Coloca o filtro abaixo dos cartões.
    For Each cache In ThisWorkbook.SlicerCaches

        For Each filtro In cache.Slicers

            If filtro.Shape.Parent Is ws Then

                If filtro.caption = "Vendedor" Then

                    quantidade = cache.SlicerItems.count

                    If quantidade < 1 Then quantidade = 1

                    linhasFiltro = (quantidade + 5) \ 6

                    With filtro
                        .NumberOfColumns = 6
                        .Left = esquerda
                        .Top = ws.Range("A4").Top + 2
                        .width = largura
                        .RowHeight = 18
                        .Height = 26 + linhasFiltro * 18
                    End With

                    If filtro.Top + filtro.Height + 6 > topoGraficos Then
                        topoGraficos = filtro.Top + filtro.Height + 6
                    End If

                End If

            End If

        Next filtro

    Next cache

    ' Gráfico de vendedores à esquerda.
    Set grafico = ws.ChartObjects("GraficoVendedores")

    With grafico
        .Left = esquerda
        .Top = topoGraficos
        .width = (largura - espaco) / 2
        .Height = 200
    End With

    ' Gráfico de cidades à direita.
    Set grafico = ws.ChartObjects("GraficoCidades")

    With grafico
        .Left = esquerda + (largura + espaco) / 2
        .Top = topoGraficos
        .width = (largura - espaco) / 2
        .Height = 200
    End With

    ' Gráfico de produtos abaixo dos dois.
    Set grafico = ws.ChartObjects("GraficoProdutos")

    With grafico
        .Left = esquerda
        .Top = topoGraficos + 200 + espaco
        .width = largura
        .Height = 200
    End With

    ThisWorkbook.Activate
    ws.Activate

    ActiveWindow.DisplayGridlines = False

    Exit Sub

TratarErro:

    MsgBox "Não foi possível organizar o dashboard." & _
           vbCrLf & Err.Description, vbCritical

End Sub


' Reutiliza o dashboard desenhado pelo usuario.
' A criacao original acima e usada somente quando a aba ainda nao existe.
Private Function DV_AtualizarVisualSalvo() As Boolean
    Dim ws As Worksheet, aba As Worksheet
    Dim nomes As Variant, nome As Variant
    Dim pt As PivotTable, candidato As PivotTable
    Dim origem As ListObject, dados As Range
    Dim caches As Object, cacheAtual As PivotCache
    Dim chave As Variant, sc As SlicerCache, sl As Slicer
    Dim figura As Shape
    Dim posicoes As Object, medidas As Variant
    Dim larguras(1 To 52) As Double
    Dim alturas(1 To 80) As Double
    Dim indice As Long
    Dim numeroErro As Long, descricaoErro As String

    On Error GoTo TratarErro
    For Each aba In ThisWorkbook.Worksheets
        If StrComp(aba.name, "Dashboard_Dados", vbTextCompare) = 0 Then
            Set ws = aba
            Exit For
        End If
    Next aba
    If ws Is Nothing Then Exit Function

    nomes = Array("Pivot_Vendedores", "Pivot_Cidades", "Pivot_Produtos")
    Set caches = CreateObject("Scripting.Dictionary")
    Set posicoes = CreateObject("Scripting.Dictionary")

    ' Valida o modelo antes de alterar os dados das tabelas dinamicas.
    For Each nome In nomes
        Set pt = Nothing
        For Each candidato In ws.PivotTables
            If candidato.name = CStr(nome) Then
                Set pt = candidato
                Exit For
            End If
        Next candidato
        If pt Is Nothing Then
            Err.Raise vbObjectError + 706, "DV_AtualizarVisualSalvo", _
                "A tabela " & CStr(nome) & " nao existe no dashboard salvo."
        End If
        If Not caches.Exists(CStr(pt.CacheIndex)) Then
            caches.Add CStr(pt.CacheIndex), pt.CacheIndex
        End If
    Next nome

    Set origem = ThisWorkbook.Worksheets("Macro2").ListObjects("Tabela_Macro2")
    If origem.DataBodyRange Is Nothing Then
        Err.Raise vbObjectError + 707, "DV_AtualizarVisualSalvo", _
            "A base nao possui registros para atualizar o dashboard."
    End If
    Set dados = origem.HeaderRowRange.Resize( _
        origem.DataBodyRange.rows.count + 1, origem.ListColumns.count)

    ' Guarda as dimensoes do visual existente.
    For indice = 1 To 52
        larguras(indice) = ws.Columns(indice).ColumnWidth
    Next indice
    For indice = 1 To 80
        alturas(indice) = ws.rows(indice).RowHeight
    Next indice
    For Each figura In ws.Shapes
        posicoes.Add figura.name, Array(figura.Left, figura.Top, _
            figura.width, figura.Height)
    Next figura

    For Each nome In nomes
        Set pt = ws.PivotTables(CStr(nome))
        pt.PreserveFormatting = True
        pt.HasAutoFormat = False
    Next nome

    ' Limpa as selecoes anteriores para mostrar toda a nova importacao.
    For Each sc In ThisWorkbook.SlicerCaches
        For Each sl In sc.Slicers
            If sl.Shape.Parent Is ws Then
                sc.ClearManualFilter
                Exit For
            End If
        Next sl
    Next sc

    ' Reutiliza cada cache para conservar os vinculos com os filtros.
    For Each chave In caches.keys
        Set cacheAtual = ThisWorkbook.PivotCaches(caches(chave))
        cacheAtual.SourceData = dados.Address( _
            RowAbsolute:=True, ColumnAbsolute:=True, _
            ReferenceStyle:=xlR1C1, External:=True)
        cacheAtual.MissingItemsLimit = xlMissingItemsNone
        cacheAtual.Refresh
    Next chave
    For Each nome In nomes
        Set pt = ws.PivotTables(CStr(nome))
        If Not pt.RefreshTable Then
            Err.Raise vbObjectError + 708, "DV_AtualizarVisualSalvo", _
                "Nao foi possivel atualizar " & CStr(nome) & "."
        End If
    Next nome

    DV_RestaurarDimensoes ws, posicoes, larguras, alturas
    ws.Calculate
    ThisWorkbook.Activate
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    DV_AtualizarVisualSalvo = True
    Exit Function

TratarErro:
    numeroErro = Err.Number
    descricaoErro = Err.Description
    ' Restaura as medidas mesmo se a atualizacao dos dados falhar.
    On Error Resume Next
    If Not posicoes Is Nothing Then
        If posicoes.count > 0 Then
            DV_RestaurarDimensoes ws, posicoes, larguras, alturas
        End If
    End If
    On Error GoTo 0
    Err.Raise numeroErro, "DV_AtualizarVisualSalvo", _
        "Falha ao atualizar o dashboard salvo: " & descricaoErro
End Function

Private Sub DV_RestaurarDimensoes(ByVal ws As Worksheet, _
        ByVal posicoes As Object, ByRef larguras() As Double, _
        ByRef alturas() As Double)
    Dim indice As Long, figura As Shape, medidas As Variant
    For indice = LBound(larguras) To UBound(larguras)
        ws.Columns(indice).ColumnWidth = larguras(indice)
    Next indice
    For indice = LBound(alturas) To UBound(alturas)
        ws.rows(indice).RowHeight = alturas(indice)
    Next indice
    For Each figura In ws.Shapes
        If posicoes.Exists(figura.name) Then
            medidas = posicoes(figura.name)
            With figura
                .Left = medidas(0)
                .Top = medidas(1)
                .width = medidas(2)
                .Height = medidas(3)
            End With
        End If
    Next figura
End Sub
