Attribute VB_Name = "modGP_Vendedor"
Option Explicit

Private Const C_CACHE As String = "GP_SC_Vendedor"
Private Const C_PIVOT As String = "GP_PivotVendedor"
Private Const C_SL As String = "GP_SegmentacaoVendedor"
Private Const C_APOIO As String = "GP_ApoioVendedor"
Private mFiltrando As Boolean
Private mFiltroVisual As Boolean

' Medidas do filtro que aparece na imagem enviada.
Private Const C_VISUAL As String = "DV_FiltroPreto"
Private Const C_RECUO As Double = 156
Private Const C_LARGURA As Double = 136
Private Const C_MARGEM As Double = 8
Private Const C_ALTURA_LINHA As Double = 24
Private Const C_ALTURA_MAXIMA As Double = 300

Public Sub GP_InstalarSegmentacaoVendedor()
    On Error GoTo Falha
    GP_VendedorSincronizar True
    GP_GerarDashboard
    MsgBox "Segmentacao Vendedor criada. Selecione um vendedor e confira o painel.", vbInformation
    Exit Sub
Falha:
    MsgBox "Nao foi possivel instalar a segmentacao: " & Err.Description, vbExclamation
End Sub

Private Function VendedorCache() As SlicerCache
    Dim sc As SlicerCache
    For Each sc In ThisWorkbook.SlicerCaches
        If sc.name = C_CACHE Then
            Set VendedorCache = sc
            Exit Function
        End If
    Next sc
End Function

Private Function VendedorSheet(ByVal nome As String) As Worksheet
    Dim s As Worksheet
    For Each s In ThisWorkbook.Worksheets
        If s.name = nome Then
            Set VendedorSheet = s
            Exit Function
        End If
    Next s
End Function

Private Function VendedorSlicer(ByVal p As Worksheet) As Slicer
    Dim sc As SlicerCache, sl As Slicer
    Set sc = VendedorCache()
    If sc Is Nothing Then Exit Function
    For Each sl In sc.Slicers
        If sl.name = C_SL Then
            If sl.Shape.Parent Is p Then
                Set VendedorSlicer = sl
                Exit Function
            End If
        End If
    Next sl
End Function

Public Function GP_VendedorColuna(ByVal s As Worksheet) As Long
    Dim i As Long, nome As String
    For i = 1 To s.Cells(1, s.Columns.count).End(xlToLeft).Column
        nome = LCase$(Trim$(CStr(s.Cells(1, i).value)))
        If nome = "vendedor" Or nome = "representante" Or nome = "responsavel" Or nome = "responsável" Then
            GP_VendedorColuna = i
            Exit Function
        End If
    Next i
End Function

Public Function GP_VendedorChave(ByVal valor As Variant) As String
    If IsEmpty(valor) Or IsNull(valor) Then Exit Function
    If IsError(valor) Then Exit Function
    GP_VendedorChave = CStr(valor)
End Function

Public Sub GP_VendedorSincronizar(Optional ByVal criar As Boolean = False)
    Dim sc As SlicerCache, sl As Slicer
    Dim base As Worksheet, apoio As Worksheet, painel As Worksheet
    Dim pt As PivotTable, item As PivotTable, pc As PivotCache
    Dim fonte As Range, campo As String, col As Long
    Dim eventos As Boolean, tela As Boolean, numero As Long, mensagem As String

    If mFiltrando Then Exit Sub
    Set sc = VendedorCache()
    If sc Is Nothing And Not criar Then Exit Sub
    eventos = Application.EnableEvents
    tela = Application.ScreenUpdating
    On Error GoTo Falha
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Set base = VendedorSheet("Gerador_Base")
    Set painel = VendedorSheet("Gerador_Painel")
    If base Is Nothing Then Err.Raise vbObjectError + 2240, , "Prepare o gerador e importe uma base primeiro."
    If painel Is Nothing Then Err.Raise vbObjectError + 2241, , "A aba Gerador_Painel nao existe."
    col = GP_VendedorColuna(base)
    If col = 0 Then
        If criar Then Err.Raise vbObjectError + 2242, , "A base precisa de uma coluna Vendedor ou Representante."
        Set sl = VendedorSlicer(painel)
        If Not sl Is Nothing Then sl.Shape.Visible = msoFalse
        GoTo Sair
    End If
    Set fonte = base.Range("A1").CurrentRegion
    If fonte.rows.count < 2 Then Err.Raise vbObjectError + 2243, , "Importe uma base com registros."
    campo = CStr(base.Cells(1, col).value)
    Set apoio = VendedorSheet(C_APOIO)
    If apoio Is Nothing Then
        If Not criar Then Err.Raise vbObjectError + 2244, , "Instale novamente a segmentacao Vendedor."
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
        pt.AddDataField pt.PivotFields(campo), "Registros por vendedor", xlCount
        apoio.Range("E1").value = campo
    Else
        Set pc = pt.PivotCache
        pc.SourceData = fonte.Address(True, True, xlR1C1, True)
    End If
    pc.MissingItemsLimit = xlMissingItemsNone
    pc.Refresh
    pt.RefreshTable
    If sc Is Nothing Then Set sc = ThisWorkbook.SlicerCaches.Add(pt, campo, C_CACHE)
    Set sl = VendedorSlicer(painel)
    
    If sl Is Nothing Then

    ThisWorkbook.Activate
    painel.Activate

    Set sl = sc.Slicers.Add( _
        SlicerDestination:=painel.name, _
        name:=C_SL, _
        caption:="Vendedor", _
        Top:=160, _
        Left:=8, _
        width:=136, _
        Height:=260)

    End If
    
    With sl
        .caption = "Vendedor"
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
    Err.Raise numero, "GP_VendedorSincronizar", mensagem
End Sub

Public Function GP_VendedoresSelecionados() As Object
    Dim sc As SlicerCache, si As SlicerItem, vendedores As Object, chave As String
    Set sc = VendedorCache()
    If sc Is Nothing Then Exit Function
    If sc.FilterCleared Then Exit Function
    Set vendedores = CreateObject("Scripting.Dictionary")
    vendedores.CompareMode = vbTextCompare
    For Each si In sc.SlicerItems
        If si.selected Then
            chave = si.name
            If chave = "(blank)" Or chave = "(em branco)" Then chave = ""
            vendedores(chave) = True
        End If
    Next si
    Set GP_VendedoresSelecionados = vendedores
End Function

Public Function GP_VendedorDescricao() As String
    Dim vendedores As Object, nomes As Variant
    Dim sc As SlicerCache, base As Worksheet
    Set sc = VendedorCache()
    If sc Is Nothing Then Exit Function
    Set base = VendedorSheet("Gerador_Base")
    If base Is Nothing Then Exit Function
    If GP_VendedorColuna(base) = 0 Then Exit Function
    Set vendedores = GP_VendedoresSelecionados()
    If vendedores Is Nothing Then
        GP_VendedorDescricao = " / Vendedor = (Todos)"
    ElseIf vendedores.count = 0 Then
        GP_VendedorDescricao = " / Vendedor = (Nenhuma)"
    Else
        nomes = vendedores.keys
        GP_VendedorDescricao = " / Vendedor = " & Join(nomes, ", ")
    End If
End Function

Public Function GP_VendedorRecuo(ByVal p As Worksheet) As Double
    Dim sl As Slicer, s As Worksheet
    Set s = VendedorSheet("Gerador_Base")
    If s Is Nothing Then Exit Function
    If GP_VendedorColuna(s) = 0 Then Exit Function
    Set sl = VendedorSlicer(p)
    If Not sl Is Nothing Then GP_VendedorRecuo = C_RECUO
End Function

Public Sub GP_VendedorPosicionar(ByVal p As Worksheet)
    Dim sl As Slicer, slCidade As Slicer, figura As Shape, fundo As Shape
    Dim sc As SlicerCache, candidato As SlicerCache, item As Slicer
    Dim eventos As Boolean, numero As Long, mensagem As String
    Dim altura As Double, disponivel As Double, topo As Double

    Set sl = VendedorSlicer(p)
    If sl Is Nothing Then Exit Sub
    If GP_VendedorRecuo(p) = 0 Then Exit Sub
    For Each figura In p.Shapes
        If figura.name = "GP_FundoPainel" Then Set fundo = figura: Exit For
    Next figura
    If fundo Is Nothing Then Exit Sub
    Set sc = VendedorCache()
    For Each candidato In ThisWorkbook.SlicerCaches
        If candidato.name = "GP_SC_Cidade" Then
            For Each item In candidato.Slicers
                If item.name = "GP_SegmentacaoCidade" Then
                    If item.Shape.Parent Is p Then
                        If item.Shape.Visible <> msoFalse Then Set slCidade = item
                    End If
                End If
            Next item
        End If
    Next candidato

    eventos = Application.EnableEvents
    On Error GoTo Falha
    Application.EnableEvents = False
    VendedorAplicarAparencia sl, sc
    altura = Application.Min(50 + sc.SlicerItems.count * C_ALTURA_LINHA, C_ALTURA_MAXIMA)
    topo = fundo.Top + C_MARGEM
    disponivel = fundo.Height - 2 * C_MARGEM
    If Not slCidade Is Nothing Then
        ' Encurta os cartoes somente se nao couberem na moldura.
        If disponivel < 128 Then
            Err.Raise vbObjectError + 2250, , "Aumente a altura da moldura para acomodar Cidade e Vendedor."
        End If
        If slCidade.Height + C_MARGEM + altura > disponivel Then
            slCidade.Height = Application.Min(slCidade.Height, (disponivel - C_MARGEM) / 2)
        End If
        slCidade.Left = fundo.Left + C_MARGEM
        slCidade.Top = fundo.Top + C_MARGEM
        slCidade.width = C_LARGURA
        topo = slCidade.Top + slCidade.Height + C_MARGEM
        disponivel = fundo.Top + fundo.Height - C_MARGEM - topo
    End If
    altura = Application.Min(altura, disponivel)
    If altura < 60 Then Err.Raise vbObjectError + 2251, , "Aumente a altura da moldura para exibir Vendedor."
    With sl
        .Left = fundo.Left + C_MARGEM
        .Top = topo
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
    Err.Raise numero, "GP_VendedorPosicionar", mensagem
End Sub

Public Sub GP_VendedorLimpar()
    Dim sc As SlicerCache, eventos As Boolean
    Dim numero As Long, mensagem As String
    Set sc = VendedorCache()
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
    Err.Raise numero, "GP_VendedorLimpar", mensagem
End Sub

Public Sub GP_AoFiltrarVendedor(ByVal tabela As PivotTable)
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
    mensagem = "Nao foi possivel atualizar o filtro Vendedor: " & Err.Description
    Resume Finalizar
End Sub

' Aplica o estilo do arquivo sem modificar quais vendedores estao selecionadas.
Private Sub VendedorAplicarAparencia(ByVal sl As Slicer, ByVal sc As SlicerCache)
    Dim estilo As TableStyle
    With sl
        .caption = "Vendedor"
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
Public Sub GP_FormatarSegmentacaoVendedor()
    Dim painel As Worksheet, sl As Slicer
    Dim tela As Boolean
    tela = Application.ScreenUpdating
    On Error GoTo Falha
    Set painel = VendedorSheet("Gerador_Painel")
    If painel Is Nothing Then
        MsgBox "Gere o painel primeiro.", vbInformation
        Exit Sub
    End If
    Set sl = VendedorSlicer(painel)
    If sl Is Nothing Then
        MsgBox "Clique em Atualizar painel para criar a segmentacao Vendedor.", vbInformation
        Exit Sub
    End If
    Application.ScreenUpdating = False
    GP_VendedorPosicionar painel
    ThisWorkbook.Activate
    painel.Activate
    ActiveWindow.DisplayGridlines = False
    Application.ScreenUpdating = tela
    Exit Sub
Falha:
    Application.ScreenUpdating = tela
    MsgBox "Nao foi possivel formatar a segmentacao Vendedor: " & Err.Description, vbExclamation
End Sub

' Impede que a selecao de um filtro atualize o cache do outro filtro.
Public Function GP_FiltroVisualEmAtualizacao() As Boolean
    GP_FiltroVisualEmAtualizacao = mFiltroVisual
End Function

Public Sub GP_AoFiltrarPainel(ByVal tabela As PivotTable)
    Dim mensagem As String
    If tabela.name <> "GP_PivotCidade" And tabela.name <> "GP_PivotVendedor" Then Exit Sub
    If mFiltroVisual Then Exit Sub
    On Error GoTo Falha
    mFiltroVisual = True
    GP_AoFiltrarCidade tabela
    GP_AoFiltrarVendedor tabela
Finalizar:
    mFiltroVisual = False
    If Len(mensagem) > 0 Then MsgBox mensagem, vbExclamation
    Exit Sub
Falha:
    mensagem = "Nao foi possivel combinar Cidade e Vendedor: " & Err.Description
    Resume Finalizar
End Sub

' Reaplica a selecao se uma atualizacao de dados tiver alterado o cache.
Public Sub GP_RestaurarSelecaoVisual(ByVal nomeCache As String, ByVal selecao As Object)
    Dim sc As SlicerCache, candidato As SlicerCache, item As SlicerItem
    Dim chave As String, quantidade As Long
    Dim eventos As Boolean, numero As Long, mensagem As String
    If selecao Is Nothing Then Exit Sub
    For Each candidato In ThisWorkbook.SlicerCaches
        If candidato.name = nomeCache Then Set sc = candidato: Exit For
    Next candidato
    If sc Is Nothing Then Exit Sub
    For Each item In sc.SlicerItems
        chave = item.name
        If chave = "(blank)" Or chave = "(em branco)" Then chave = ""
        If selecao.Exists(chave) Then quantidade = quantidade + 1
    Next item
    If quantidade = 0 Then Exit Sub
    eventos = Application.EnableEvents
    On Error GoTo Falha
    Application.EnableEvents = False
    sc.ClearManualFilter
    For Each item In sc.SlicerItems
        chave = item.name
        If chave = "(blank)" Or chave = "(em branco)" Then chave = ""
        If Not selecao.Exists(chave) Then item.selected = False
    Next item
    Application.EnableEvents = eventos
    Exit Sub
Falha:
    numero = Err.Number: mensagem = Err.Description
    Application.EnableEvents = eventos
    Err.Raise numero, "GP_RestaurarSelecaoVisual", mensagem
End Sub
