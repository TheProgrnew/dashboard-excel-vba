Attribute VB_Name = "mod02_Dados"
Option Explicit

'=================================
' VERIFICAÇÕES
'=================================

Public Sub VerificarOuCriarDadosCentrais()

    Dim wb As Workbook
    Dim ws As Worksheet

    Set wb = ThisWorkbook

    If wb Is Nothing Then Exit Sub

    If UCase$(wb.name) = "PERSONAL.XLSB" Then
        MsgBox "Ative o arquivo do projeto no Excel."
        Exit Sub
    End If

    For Each ws In wb.Worksheets
        If StrComp(ws.name, "Dados_centrais", vbTextCompare) = 0 Then
            Exit Sub
        End If
    Next ws

    CriarBaseExemplo

End Sub

Public Function PlanilhaExiste(nomePlanilha As String) As Boolean

    Dim ws As Worksheet

    For Each ws In ThisWorkbook.Worksheets

        If ws.name = nomePlanilha Then

            PlanilhaExiste = True
            Exit Function

        End If

    Next ws

End Function


'=================================
' CRIAÇÃO DA BASE DE DADOS
'=================================

Public Sub CriarBaseExemplo()

    Dim ws As Worksheet
    Dim i As Long

    Set ws = ThisWorkbook.Worksheets.Add

    ws.name = "Dados_centrais"

    ' Cabeçalhos
    ws.Range("A1").value = "Nome_Cliente"
    ws.Range("B1").value = "Cidade"
    ws.Range("C1").value = "TIPO CLIENTE"
    ws.Range("D1").value = "Data Venda"
    ws.Range("E1").value = "Nome Produto"
    ws.Range("F1").value = "Tipo Transacao"
    ws.Range("G1").value = "Vendedor"
    ws.Range("H1").value = "Quantidade Vendida"
    ws.Range("I1").value = "Valor Unitário"
    ws.Range("J1").value = "Total Vendas"

    For i = 2 To 101

        ws.Cells(i, 1).value = EscolherCliente()
        ws.Cells(i, 2).value = EscolherCidade()
        ws.Cells(i, 3).value = EscolherTipoCliente()
        ws.Cells(i, 4).value = EscolherDataVenda()
        ws.Cells(i, 5).value = EscolherProduto()
        ws.Cells(i, 6).value = EscolherTransacao()
        ws.Cells(i, 7).value = EscolherVendedor()

        ws.Cells(i, 8).value = Int(Rnd() * 10) + 1

        ws.Cells(i, 9).value = EscolherValorUnitario()

        ws.Cells(i, 10).FormulaR1C1 = "=RC[-2]*RC[-1]"

    Next i

    ws.Columns.AutoFit

End Sub


'=================================
' CLIENTES
'=================================

Public Function EscolherCliente() As String

    Dim clientes

    clientes = Array( _
        "João Silva", _
        "Maria Oliveira", _
        "Pedro Costa", _
        "Ana Souza", _
        "João Costa", _
        "Maria Silva", _
        "Pedro Silva", _
        "Ana Silva", _
        "João Oliveira", _
        "Maria das Almas", _
        "Pedro Oliveira", _
        "Ana Santos", _
        "Maria Constantina", _
        "Ana Lima", _
        "Marcelo Dias", _
        "Bruno Costa", _
        "Carla Oliveira", _
        "Daniel Santos", _
        "Elisa Mendes", _
        "Fernando Lima", _
        "Gabriela Pinto")

    EscolherCliente = _
        clientes(Int(Rnd() * (UBound(clientes) + 1)))

End Function


'=================================
' CIDADES
'=================================

Public Function EscolherCidade() As String

    Dim cidades

    cidades = Array( _
        "São Paulo", _
        "Rio de Janeiro", _
        "Belo Horizonte", _
        "Curitiba", _
        "Recife")

    EscolherCidade = cidades(Int(Rnd() * 5))

End Function


'=================================
' PRODUTOS
'=================================

Public Function EscolherProduto() As String

    Dim produtos

    produtos = Array( _
        "Notebook", _
        "Monitor", _
        "Teclado", _
        "Mouse", _
        "Impressora")

    EscolherProduto = produtos(Int(Rnd() * 5))

End Function


'=================================
' VENDEDORES
'=================================

Public Function EscolherVendedor() As String

    Dim vendedores

    vendedores = Array( _
        "Ana", _
        "Benedito", _
        "Marcelo", _
        "Thiago")

    EscolherVendedor = vendedores(Int(Rnd() * 4))

End Function


'=================================
' TRANSAÇÕES
'=================================

Public Function EscolherTransacao() As String

    Dim transacoes

    transacoes = Array( _
        "PIX", _
        "Cartão", _
        "Boleto")

    EscolherTransacao = transacoes(Int(Rnd() * 3))

End Function


'=================================
' TIPOS DE CLIENTE
'=================================

Public Function EscolherTipoCliente() As String

    Dim tipos

    tipos = Array( _
        "Premium", _
        "Padrão", _
        "VIP")

    EscolherTipoCliente = tipos(Int(Rnd() * 3))

End Function


'=================================
' VALORES
'=================================

Public Function EscolherValorUnitario() As Double

    Dim valores

    valores = Array( _
        40, _
        70, _
        150, _
        250, _
        330, _
        480, _
        570, _
        800, _
        3500)

    EscolherValorUnitario = _
        valores(Int(Rnd() * (UBound(valores) + 1)))

End Function


'=================================
' DATAS
'=================================

Public Function EscolherDataVenda() As Date

    EscolherDataVenda = _
        DateSerial(2024, 1, 1) + Int(Rnd() * 365)

End Function

