Attribute VB_Name = "modTemaDashboard"
Option Explicit

Public Sub DV_AplicarTemaEscuro()
    Dim ws As Worksheet, g As ChartObject, serie As Series
    Dim cache As SlicerCache, filtro As Slicer
    Dim forma As Shape, fundo As Shape
    Dim esquerda As Double, topo As Double, direita As Double, rodape As Double
    Dim cor As Long, i As Long, telaAnterior As Boolean

    telaAnterior = Application.ScreenUpdating
    On Error GoTo TratarErro
    Set ws = ThisWorkbook.Worksheets("Dashboard_Dados")
    If ws.ChartObjects.count = 0 Then
        MsgBox "Gere o dashboard de vendas antes de aplicar o tema.", vbInformation
        Exit Sub
    End If
    Application.ScreenUpdating = False
    DV_AjustarFiltroEPosicao ws
    esquerda = ws.Range("A4").Left
    topo = ws.Range("A4").Top
    direita = esquerda + 804
    rodape = topo + 200

    For Each g In ws.ChartObjects
        If g.Left + g.width > direita Then direita = g.Left + g.width
        If g.Top + g.Height > rodape Then rodape = g.Top + g.Height
    Next g

    For Each cache In ThisWorkbook.SlicerCaches
        For Each filtro In cache.Slicers
            If filtro.Shape.Parent Is ws Then
                If filtro.Left + filtro.width > direita Then direita = filtro.Left + filtro.width
                If filtro.Top + filtro.Height > rodape Then rodape = filtro.Top + filtro.Height
                filtro.Style = "DV_FiltroPreto"
                
            End If
        Next filtro
    Next cache

    For Each forma In ws.Shapes
        If forma.name = "DV_FundoEscuro" Then Set fundo = forma: Exit For
    Next forma
    If fundo Is Nothing Then
        Set fundo = ws.Shapes.AddShape(msoShapeRectangle, esquerda, topo, direita - esquerda + 2, rodape - topo + 2)
        fundo.name = "DV_FundoEscuro"
    End If
    With fundo
        .Left = esquerda: .Top = topo
        .width = direita - esquerda + 2
        .Height = rodape - topo + 2
        .Fill.Solid
        .Fill.ForeColor.RGB = RGB(0, 0, 0)
        .Line.Visible = msoFalse
        .Placement = xlFreeFloating
        .ZOrder msoSendToBack
    End With

    For Each g In ws.ChartObjects
        With g.Chart
            .ChartArea.Format.Fill.Solid
            .ChartArea.Format.Fill.ForeColor.RGB = RGB(0, 0, 0)
            .ChartArea.Format.Line.Visible = msoTrue
            .ChartArea.Format.Line.ForeColor.RGB = RGB(120, 120, 120)
            .PlotArea.Format.Fill.Solid
            .PlotArea.Format.Fill.ForeColor.RGB = RGB(0, 0, 0)
            .PlotArea.Format.Line.Visible = msoFalse
            .HasLegend = False
            .HasTitle = True
            .ChartTitle.Font.Size = 12

            If g.name = "GraficoCidades" Then
                .ChartTitle.Text = "CIDADES:"
                .ChartTitle.Font.Color = RGB(255, 255, 255)
                For Each serie In .SeriesCollection
                    For i = 1 To serie.Points.count
                        With serie.Points(i).Format
                            .Fill.Solid
                            .Fill.ForeColor.RGB = RGB(255, 255, 0)
                            .Line.Visible = msoTrue
                            .Line.ForeColor.RGB = RGB(0, 0, 0)
                            .Line.Weight = 1
                        End With
                    Next i
                    serie.ApplyDataLabels
                    With serie.DataLabels
                        .ShowCategoryName = True
                        .ShowPercentage = True
                        .ShowValue = False
                        .ShowSeriesName = False
                        .Separator = vbLf
                        .Position = xlLabelPositionBestFit
                        .NumberFormat = "0%"
                        .Font.Color = RGB(0, 0, 0)
                        .Font.Size = 9
                    End With
                Next serie
            Else
                If g.name = "GraficoVendedores" Then
                    .ChartTitle.Text = "Vendedor"
                    .ChartTitle.Font.Color = RGB(160, 185, 225)
                    cor = RGB(255, 255, 0)
                Else
                    .ChartTitle.Text = "Produto"
                    .ChartTitle.Font.Color = RGB(145, 230, 145)
                    cor = RGB(0, 210, 0)
                End If
                With .Axes(xlValue)
                    .TickLabels.Font.Color = RGB(220, 220, 220)
                    .TickLabels.Font.Size = 8
                    .TickLabels.NumberFormatLinked = False
                    .TickLabels.NumberFormatLinked = False
                    .TickLabels.NumberFormat = """R$"" #.##0"
                    .Format.Line.ForeColor.RGB = RGB(120, 120, 120)
                    .HasMajorGridlines = True
                    .MajorGridlines.Format.Line.ForeColor.RGB = RGB(45, 45, 45)
                    .MajorGridlines.Format.Line.Weight = 0.5
                    .MaximumScaleIsAuto = True
                End With
                With .Axes(xlCategory)
                    .TickLabels.Font.Color = RGB(210, 220, 235)
                    If g.name = "GraficoProdutos" Then
                        .TickLabels.Font.Size = 10
                    Else
                        .TickLabels.Font.Size = 8
                    End If
                    .Format.Line.ForeColor.RGB = RGB(120, 120, 120)
                    .HasMajorGridlines = False
                End With
                For Each serie In .SeriesCollection
                    serie.Format.Fill.Solid
                    serie.Format.Fill.ForeColor.RGB = cor
                    serie.Format.Line.Visible = msoFalse
                    serie.HasDataLabels = True
                    With serie.DataLabels
                    
                    If g.name = "GraficoProdutos" Then
                        .Font.Size = 10
                    Else
                        .Font.Size = 8
                    End If
                    
                        .ShowValue = True
                        .ShowCategoryName = False
                        .ShowSeriesName = False
                        .Position = xlLabelPositionOutsideEnd
                        .NumberFormatLinked = False
                        .NumberFormatLinked = False
                        .NumberFormat = """R$"" #.##0"
                        .Font.Color = RGB(220, 230, 245)
                        .Font.Size = 8
                        .Format.Fill.Solid
                        .Format.Fill.ForeColor.RGB = RGB(0, 0, 0)
                        .Format.Line.Visible = msoTrue
                        .Format.Line.ForeColor.RGB = RGB(160, 160, 160)
                    End With
                Next serie
            End If
        End With
    Next g

    ThisWorkbook.Activate
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    Application.ScreenUpdating = telaAnterior
    Exit Sub
    
TratarErro:

    Application.ScreenUpdating = telaAnterior

    MsgBox "Não foi possível concluir o tema escuro: " & _
           Err.Description, vbCritical

End Sub


' Ajusta o filtro antes de medir o fundo e pintar os graficos.
' Usa o estilo nativo da segmentacao, sem alterar Shape.Fill.
Private Sub DV_AjustarFiltroEPosicao(ByVal ws As Worksheet)
    Dim estilo As TableStyle, modelo As TableStyle
    Dim cache As SlicerCache, filtro As Slicer
    Dim linhas As Long, quantidade As Long
    Dim topoGraficos As Double, esquerda As Double
    Dim achouFiltro As Boolean

    On Error Resume Next
    Set estilo = ThisWorkbook.TableStyles("DV_FiltroPreto")
    Err.Clear
    On Error GoTo 0

    If estilo Is Nothing Then
        Set modelo = ThisWorkbook.TableStyles("SlicerStyleDark1")
        Set estilo = modelo.Duplicate("DV_FiltroPreto")
    End If

    estilo.ShowAsAvailableSlicerStyle = True
    With estilo.TableStyleElements(xlWholeTable)
        .Interior.Color = RGB(0, 0, 0)
        .Font.Color = RGB(255, 255, 255)
    End With
    With estilo.TableStyleElements(xlHeaderRow)
        .Interior.Color = RGB(0, 0, 0)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With

    esquerda = ws.Range("A1").Left + 2
    topoGraficos = ws.Range("A8").Top

    For Each cache In ThisWorkbook.SlicerCaches
        For Each filtro In cache.Slicers
            If filtro.Shape.Parent Is ws Then
                If filtro.caption = "Vendedor" Then
                    quantidade = cache.SlicerItems.count
                    If quantidade < 1 Then quantidade = 1
                    linhas = (quantidade + 5) \ 6
                    With filtro
                        .NumberOfColumns = 6
                        .Left = esquerda
                        .Top = ws.Range("A4").Top + 2
                        .width = 804
                        .DisplayHeader = True
                        .RowHeight = 22
                        .Height = 38 + linhas * 22
                        .Style = estilo.name
                    End With
                    achouFiltro = True
                    If filtro.Top + filtro.Height + 6 > topoGraficos Then
                        topoGraficos = filtro.Top + filtro.Height + 6
                    End If
                End If
            End If
        Next filtro
    Next cache

    If Not achouFiltro Then Exit Sub

    With ws.ChartObjects("GraficoVendedores")
        .Left = esquerda
        .Top = topoGraficos
        .width = 400
        .Height = 200
    End With
    With ws.ChartObjects("GraficoCidades")
        .Left = esquerda + 404
        .Top = topoGraficos
        .width = 400
        .Height = 200
    End With
    With ws.ChartObjects("GraficoProdutos")
        .Left = esquerda
        .Top = topoGraficos + 204
        .width = 804
        .Height = 200
    End With
End Sub
