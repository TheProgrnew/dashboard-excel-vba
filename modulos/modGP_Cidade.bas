Attribute VB_Name = "modGP_Cidade"
Option Explicit

Private Const C_CACHE As String = "GP_SC_Cidade"
Private Const C_PIVOT As String = "GP_PivotCidade"
Private Const C_SL As String = "GP_SegmentacaoCidade"
Private Const C_APOIO As String = "GP_ApoioCidade"
Private mFiltrando As Boolean

' Medidas do filtro que aparece na imagem enviada.
Private Const C_VISUAL As String = "DV_FiltroPreto"
Private Const C_RECUO As Double = 156
Private Const C_LARGURA As Double = 136
Private Const C_MARGEM As Double = 8
Private Const C_ALTURA_LINHA As Double = 24
Private Const C_ALTURA_MAXIMA As Double = 300

Public Sub GP_InstalarSegmentacaoCidade()
    On Error GoTo Falha
    GP_CidadeSincronizar True
    GP_GerarDashboard
    MsgBox "Segmentacao Cidade criada. Selecione uma cidade e confira o painel.", vbInformation
    Exit Sub
Falha:
    MsgBox "Nao foi possivel instalar a segmentacao: " & Err.Description, vbExclamation
End Sub

Private Function CidadeCache() As SlicerCache
    Dim sc As SlicerCache
    For Each sc In ThisWorkbook.SlicerCaches
        If sc.name = C_CACHE Then
            Set CidadeCache = sc
            Exit Function
        End If
    Next sc
End Function

Private Function CidadeSheet(ByVal nome As String) As Worksheet
    Dim s As Worksheet
    For Each s In ThisWorkbook.Worksheets
        If s.name = nome Then
            Set CidadeSheet = s
            Exit Function
        End If
    Next s
End Function

Private Function CidadeSlicer(ByVal p As Worksheet) As Slicer
    Dim sc As SlicerCache, sl As Slicer
    Set sc = CidadeCache()
    If sc Is Nothing Then Exit Function
    For Each sl In sc.Slicers
        If sl.name = C_SL Then
            If sl.Shape.Parent Is p Then
                Set CidadeSlicer = sl
                Exit Function
            End If
        End If
    Next sl
End Function

Public Function GP_CidadeColuna(ByVal s As Worksheet) As Long
    Dim i As Long, nome As String
    For i = 1 To s.Cells(1, s.Columns.count).End(xlToLeft).Column
        nome = LCase$(Trim$(CStr(s.Cells(1, i).value)))
        If nome = "cidade" Or nome = "municipio" Or nome = "município" Then
            GP_CidadeColuna = i
            Exit Function
        End If
    Next i
End Function

Public Function GP_CidadeChave(ByVal valor As Variant) As String
    If IsEmpty(valor) Or IsNull(valor) Then Exit Function
    If IsError(valor) Then Exit Function
    GP_CidadeChave = CStr(valor)
End Function

Public Sub GP_CidadeSincronizar(Optional ByVal criar As Boolean = False)
    Dim sc As SlicerCache, sl As Slicer
    Dim base As Worksheet, apoio As Worksheet, painel As Worksheet
    Dim pt As PivotTable, item As PivotTable, pc As PivotCache
    Dim fonte As Range, campo As String, col As Long
    Dim eventos As Boolean, tela As Boolean, numero As Long, mensagem As String

    If mFiltrando Then Exit Sub
    Set sc = CidadeCache()
    If sc Is Nothing And Not criar Then Exit Sub
    eventos = Application.EnableEvents
    tela = Application.ScreenUpdating
    On Error GoTo Falha
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Set base = CidadeSheet("Gerador_Base")
    Set painel = CidadeSheet("Gerador_Painel")
    If base Is Nothing Then Err.Raise vbObjectError + 2240, , "Prepare o gerador e importe uma base primeiro."
    If painel Is Nothing Then Err.Raise vbObjectError + 2241, , "A aba Gerador_Painel nao existe."
    col = GP_CidadeColuna(base)
    If col = 0 Then
        If criar Then Err.Raise vbObjectError + 2242, , "A base precisa de uma coluna Cidade ou Municipio."
        Set sl = CidadeSlicer(painel)
        If Not sl Is Nothing Then sl.Shape.Visible = msoFalse
        GoTo Sair
    End If
    Set fonte = base.Range("A1").CurrentRegion
    If fonte.rows.count < 2 Then Err.Raise vbObjectError + 2243, , "Importe uma base com registros."
    campo = CStr(base.Cells(1, col).value)
    Set apoio = CidadeSheet(C_APOIO)
    If apoio Is Nothing Then
        If Not criar Then Err.Raise vbObjectError + 2244, , "Instale novamente a segmentacao Cidade."
        Set apoio = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
        apoio.name = C_APOIO
    End If
    For Each item In apoio.PivotTables
        If item.name = C_PIVOT Then Set pt = item: Exit For
    Next item
    ' Recria somente o apoio quando a coluna muda de nome entre importacoes.
    If Not pt Is Nothing Then
        If CStr(apoio.Range("E1").value) <> campo Then
            If Not sc Is Nothing Then sc.Delete
            Set sc = Nothing
            pt.TableRange2.Clear
            Set pt = Nothing
        End If
    End If
    If pt Is Nothing Then
        Set pc = ThisWorkbook.PivotCaches.Create(xlDatabase, _
            fonte.Address(True, True, xlR1C1, True))
        Set pt = pc.CreatePivotTable(apoio.Range("A3"), C_PIVOT)
        With pt.PivotFields(campo)
            .Orientation = xlRowField
            .Position = 1
        End With
        pt.AddDataField pt.PivotFields(campo), "Registros por cidade", xlCount
        apoio.Range("E1").value = campo
    Else
        Set pc = pt.PivotCache
        pc.SourceData = fonte.Address(True, True, xlR1C1, True)
    End If
    pc.MissingItemsLimit = xlMissingItemsNone
    pc.Refresh
    pt.RefreshTable
    If sc Is Nothing Then Set sc = ThisWorkbook.SlicerCaches.Add(pt, campo, C_CACHE)
    Set sl = CidadeSlicer(painel)
    
    If sl Is Nothing Then

    ThisWorkbook.Activate
    painel.Activate

    Set sl = sc.Slicers.Add( _
        SlicerDestination:=painel.name, _
        name:=C_SL, _
        caption:="Cidade", _
        Top:=160, _
        Left:=8, _
        width:=136, _
        Height:=260)

    End If
    
    With sl
        .caption = "Cidade"
        .NumberOfColumns = 1
        .RowHeight = C_ALTURA_LINHA
        .DisplayHeader = True
        .Shape.Visible = msoTrue
    End With
    ThisWorkbook.Activate
    painel.Activate
    apoio.Visible = xlSheetVeryHidden
Sair:
    Application.EnableEvents = eventos
    Application.ScreenUpdating = tela
    Exit Sub
Falha:
    numero = Err.Number: mensagem = Err.Description
    Application.EnableEvents = eventos
    Application.ScreenUpdating = tela
    Err.Raise numero, "GP_CidadeSincronizar", mensagem
End Sub

Public Function GP_CidadesSelecionadas() As Object
    Dim sc As SlicerCache, si As SlicerItem, cidades As Object, chave As String
    Set sc = CidadeCache()
    If sc Is Nothing Then Exit Function
    If sc.FilterCleared Then Exit Function
    Set cidades = CreateObject("Scripting.Dictionary")
    cidades.CompareMode = vbTextCompare
    For Each si In sc.SlicerItems
        If si.selected Then
            chave = si.name
            If chave = "(blank)" Or chave = "(em branco)" Then chave = ""
            cidades(chave) = True
        End If
    Next si
    Set GP_CidadesSelecionadas = cidades
End Function

Public Function GP_CidadeDescricao() As String
    Dim cidades As Object, nomes As Variant
    Dim sc As SlicerCache, base As Worksheet
    Set sc = CidadeCache()
    If sc Is Nothing Then Exit Function
    Set base = CidadeSheet("Gerador_Base")
    If base Is Nothing Then Exit Function
    If GP_CidadeColuna(base) = 0 Then Exit Function
    Set cidades = GP_CidadesSelecionadas()
    If cidades Is Nothing Then
        GP_CidadeDescricao = " / Cidade = (Todos)"
    ElseIf cidades.count = 0 Then
        GP_CidadeDescricao = " / Cidade = (Nenhuma)"
    Else
        nomes = cidades.keys
        GP_CidadeDescricao = " / Cidade = " & Join(nomes, ", ")
    End If
End Function

Public Function GP_CidadeRecuo(ByVal p As Worksheet) As Double
    Dim sl As Slicer, s As Worksheet
    Set s = CidadeSheet("Gerador_Base")
    If s Is Nothing Then Exit Function
    If GP_CidadeColuna(s) = 0 Then Exit Function
    Set sl = CidadeSlicer(p)
    If Not sl Is Nothing Then GP_CidadeRecuo = C_RECUO
End Function

Public Sub GP_CidadePosicionar(ByVal p As Worksheet)
    Dim sl As Slicer, figura As Shape, fundo As Shape, sc As SlicerCache
    Dim eventos As Boolean, numero As Long, mensagem As String
    Dim altura As Double

    Set sl = CidadeSlicer(p)
    If sl Is Nothing Then Exit Sub
    If GP_CidadeRecuo(p) = 0 Then Exit Sub
    For Each figura In p.Shapes
        If figura.name = "GP_FundoPainel" Then Set fundo = figura: Exit For
    Next figura
    If fundo Is Nothing Then Exit Sub
    Set sc = CidadeCache()
    eventos = Application.EnableEvents
    On Error GoTo Falha
    Application.EnableEvents = False

    CidadeAplicarAparencia sl, sc
    altura = 50 + sc.SlicerItems.count * C_ALTURA_LINHA
    altura = Application.Min(fundo.Height - 2 * C_MARGEM, altura, C_ALTURA_MAXIMA)
    If altura < 60 Then altura = 60
    With sl
        .Left = fundo.Left + C_MARGEM
        .Top = fundo.Top + C_MARGEM
        .width = C_LARGURA
        .Height = altura
        .Shape.Placement = xlFreeFloating
        .Shape.ZOrder msoBringToFront
    End With
    Application.EnableEvents = eventos
    Exit Sub
Falha:
    numero = Err.Number: mensagem = Err.Description
    Application.EnableEvents = eventos
    Err.Raise numero, "GP_CidadePosicionar", mensagem
End Sub

Public Sub GP_CidadeLimpar()
    Dim sc As SlicerCache, eventos As Boolean
    Dim numero As Long, mensagem As String
    Set sc = CidadeCache()
    If sc Is Nothing Then Exit Sub
    eventos = Application.EnableEvents
    On Error GoTo Falha
    Application.EnableEvents = False
    sc.ClearManualFilter
    Application.EnableEvents = eventos
    Exit Sub
Falha:
    numero = Err.Number: mensagem = Err.Description
    Application.EnableEvents = eventos
    Err.Raise numero, "GP_CidadeLimpar", mensagem
End Sub

Public Sub GP_AoFiltrarCidade(ByVal tabela As PivotTable)
    Dim eventos As Boolean, mensagem As String
    If tabela.name <> C_PIVOT Then Exit Sub
    If mFiltrando Then Exit Sub
    eventos = Application.EnableEvents
    On Error GoTo Falha
    mFiltrando = True
    Application.EnableEvents = False
    GP_GerarDashboard
Finalizar:
    mFiltrando = False
    Application.EnableEvents = eventos
    If Len(mensagem) > 0 Then MsgBox mensagem, vbExclamation
    Exit Sub
Falha:
    mensagem = "Nao foi possivel atualizar o filtro Cidade: " & Err.Description
    Resume Finalizar
End Sub

' Aplica o estilo do arquivo sem modificar quais cidades estao selecionadas.
Private Sub CidadeAplicarAparencia(ByVal sl As Slicer, ByVal sc As SlicerCache)
    Dim estilo As TableStyle
    With sl
        .caption = "Cidade"
        .DisplayHeader = True
        .NumberOfColumns = 1
        .RowHeight = C_ALTURA_LINHA
        .Shape.Visible = msoTrue
    End With
    For Each estilo In ThisWorkbook.TableStyles
        If estilo.name = C_VISUAL Then
            sl.Style = estilo.name
            Exit For
        End If
    Next estilo
    If Not sc.OLAP Then
        sc.SortUsingCustomLists = False
        sc.SortItems = xlSlicerSortAscending
    End If
End Sub

' Atalho para aplicar o visual sem refazer os calculos do painel.
Public Sub GP_FormatarSegmentacaoCidade()
    Dim painel As Worksheet, sl As Slicer
    Dim tela As Boolean
    tela = Application.ScreenUpdating
    On Error GoTo Falha
    Set painel = CidadeSheet("Gerador_Painel")
    If painel Is Nothing Then
        MsgBox "Gere o painel primeiro.", vbInformation
        Exit Sub
    End If
    Set sl = CidadeSlicer(painel)
    If sl Is Nothing Then
        MsgBox "Clique em Atualizar painel para criar a segmentacao Cidade.", vbInformation
        Exit Sub
    End If
    Application.ScreenUpdating = False
    GP_CidadePosicionar painel
    ThisWorkbook.Activate
    painel.Activate
    ActiveWindow.DisplayGridlines = False
    Application.ScreenUpdating = tela
    Exit Sub
Falha:
    Application.ScreenUpdating = tela
    MsgBox "Nao foi possivel formatar a segmentacao Cidade: " & Err.Description, vbExclamation
End Sub
