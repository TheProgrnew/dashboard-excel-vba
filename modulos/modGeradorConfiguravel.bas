Attribute VB_Name = "modGeradorConfiguravel"
Option Explicit

' Gerador independente do modelo de vendas. Requer Excel desktop para Windows.
Private Const GP_HOME As String = "Gerador_Inicio"
Private Const GP_BASE As String = "Gerador_Base"
Private Const GP_CFG As String = "Gerador_Config"
Private Const GP_PANEL As String = "Gerador_Painel"
Private Const GP_LIST As String = "Gerador_Listas"
Private Const GP_BACK As String = "Gerador_Backup"
Private Const GP_ALL As String = "(Todos)"
Private Const GP_NONE As String = "(Nenhum)"
Private Const GP_LIMIT As Long = 100000

Public Sub GP_Instalar()
    Dim s As Worksheet, b As Worksheet, c As Worksheet, l As Worksheet
    Dim p As Worksheet, bak As Worksheet
    On Error GoTo Falha
    Set s = GP_Sheet(GP_HOME)
    Set b = GP_Sheet(GP_BASE)
    Set c = GP_Sheet(GP_CFG)
    Set l = GP_Sheet(GP_LIST)
    Set p = GP_Sheet(GP_PANEL)
    Set bak = GP_Sheet(GP_BACK)
    GP_Title s, "Gerador de dashboards", "Importe uma tabela, escolha a analise e gere o painel."
    s.Range("B5").value = "1. Importe Excel ou CSV, ou use Dados_centrais do projeto."
    s.Range("B6").value = "2. Escolha a medida, as categorias, os graficos e os filtros."
    s.Range("B7").value = "3. Atualize as opcoes dos filtros depois de escolher seus campos."
    s.Range("B8").value = "4. Clique em Gerar dashboard. Repita ao mudar as escolhas."
    s.Range("B10").value = "Dados_centrais e o dashboard de vendas continuam independentes."
    s.Range("B11").value = "Ao importar outra base, confira novamente todos os campos da analise."
    s.Columns("B").ColumnWidth = 92
    GP_Button s, "Importar Excel ou CSV", "GP_Importar", 25, 255, 210
    GP_Button s, "Usar Dados_centrais", "GP_UsarBaseAtual", 250, 255, 210
    GP_Button s, "Configurar analise", "GP_Configurar", 25, 300, 210
    GP_Button s, "Gerar dashboard", "GP_GerarDashboard", 250, 300, 210
    GP_Button s, "Restaurar ultima base", "GP_RestaurarBase", 25, 345, 210
    GP_Title c, "Configurar analise", "Os campos amarelos sao editaveis. Gere o painel depois de mudar as escolhas."
    c.Range("A5").value = "Escolha": c.Range("B5").value = "Valor"
    c.Range("A6:A17").value = Application.Transpose(Array( _
        "Operacao", "Coluna numerica", "Categoria do grafico 1", _
        "Tipo do grafico 1", "Categoria do grafico 2", "Tipo do grafico 2", _
        "Categoria do grafico 3", "Tipo do grafico 3", "Campo do filtro 1", _
        "Valor do filtro 1", "Campo do filtro 2", "Valor do filtro 2"))
    c.Range("A18").value = "Formato da medida"
    c.Range("A20").value = "Operacoes"
    c.Range("B20").value = "Soma e Media exigem numeros em todas as linhas filtradas. Contagem conta registros."
    c.Range("A21").value = "Categorias"
    c.Range("B21").value = "Escolha uma categoria principal. Os graficos 2 e 3 sao opcionais."
    c.Range("A22").value = "Graficos"
    c.Range("B22").value = "Cada grafico mostra ate 10 categorias com os maiores resultados."
    c.Range("A23").value = "Filtros"
    c.Range("B23").value = "Depois de mudar o campo, clique em Atualizar opcoes dos filtros."
    c.Range("A24").value = "Atualizacao"
    c.Range("B24").value = "As escolhas sao aplicadas ao clicar em Gerar dashboard."
    c.Columns("A").ColumnWidth = 30
    c.Columns("B").ColumnWidth = 75
    c.Range("A5:B24").WrapText = True
    c.Range("A6:B18").RowHeight = 25
    c.Range("A20:B24").RowHeight = 32
    c.Range("B6:B18").Interior.Color = RGB(255, 242, 204)
    If Len(CStr(c.Range("B6").value)) = 0 Then
        c.Range("B6").value = "Soma"
        c.Range("B9").value = "Barras"
        c.Range("B11").value = "Colunas"
        c.Range("B13").value = "Barras"
        c.Range("B15").value = GP_ALL
        c.Range("B17").value = GP_ALL
        c.Range("B18").value = "Numero"
    End If
    l.Range("F1:F3").value = Application.Transpose(Array("Soma", "Media", "Contagem"))
    l.Range("G1:G3").value = Application.Transpose(Array("Barras", "Colunas", "Pizza"))
    l.Range("H1:H2").value = Application.Transpose(Array("Numero", "Moeda (R$)"))
    GP_Validation c.Range("B6"), l.Range("F1:F3"), "GP_Operacoes"
    GP_Validation c.Range("B9"), l.Range("G1:G3"), "GP_Tipos"
    GP_Validation c.Range("B11"), l.Range("G1:G3"), "GP_Tipos"
    GP_Validation c.Range("B13"), l.Range("G1:G3"), "GP_Tipos"
    GP_Validation c.Range("B18"), l.Range("H1:H2"), "GP_Formatos"
    GP_Button c, "Atualizar opcoes dos filtros", "GP_AtualizarFiltros", 25, 660, 220
    GP_Button c, "Gerar dashboard", "GP_GerarDashboard", 260, 660, 200
    GP_Button c, "Inicio", "GP_Inicio", 475, 660, 110
    If Application.CountA(p.UsedRange) = 0 Then GP_Title p, "Dashboard configuravel", "Importe uma base e configure sua analise."
    If Application.CountA(b.UsedRange) > 0 Then GP_HeaderLists
    s.Activate
    MsgBox "Gerador instalado. Use Importar Excel ou CSV ou Usar Dados_centrais.", vbInformation
    Exit Sub
Falha:
    MsgBox "Nao foi possivel instalar o gerador: " & Err.Description, vbCritical
End Sub

Public Sub GP_Inicio()
    GP_Sheet(GP_HOME).Activate
End Sub

Public Sub GP_Configurar()
    GP_Sheet(GP_CFG).Activate
End Sub

Public Sub GP_Importar()
    Dim f As Variant, ext As String, a As Variant, fmts() As String
    Dim label As String, ok As Boolean
    On Error GoTo Falha
    If Not GP_Ready Then Exit Sub
    f = Application.GetOpenFilename("Excel e CSV (*.xlsx;*.xlsm;*.xlsb;*.xls;*.csv),*.xlsx;*.xlsm;*.xlsb;*.xls;*.csv", , "Escolha uma tabela")
    If VarType(f) = vbBoolean Then Exit Sub
    ext = LCase$(Mid$(CStr(f), InStrRev(CStr(f), ".") + 1))
    If ext = "csv" Then
        ok = GP_ReadCSV(CStr(f), a, fmts)
        label = CStr(f)
    Else
        If StrComp(CStr(f), ThisWorkbook.FullName, vbTextCompare) = 0 Then
            MsgBox "Para a base deste projeto, use Usar Dados_centrais.", vbExclamation
            Exit Sub
        End If
        ok = GP_ReadExcel(CStr(f), a, fmts, label)
    End If
    If Not ok Then Exit Sub
    GP_Validate a
    GP_Commit a, fmts, label
    MsgBox UBound(a, 1) - 1 & " registros importados. Confira os campos na configuracao.", vbInformation
    GP_Configurar
    Exit Sub
Falha:
    MsgBox "Importacao interrompida: " & Err.Description, vbCritical
End Sub

Public Sub GP_UsarBaseAtual()
    Dim s As Worksheet, a As Variant, fmt() As String
    On Error GoTo Falha
    If Not GP_Ready Then Exit Sub
    Set s = ThisWorkbook.Worksheets("Dados_centrais")
    GP_ReadSheet s, 1, a, fmt, 10
    GP_Validate a
    GP_Commit a, fmt, ThisWorkbook.name & " / Dados_centrais"
    With GP_Sheet(GP_CFG)
        .Range("B6").value = "Soma"
        .Range("B7").value = "Total Vendas"
        .Range("B8").value = "Vendedor"
        .Range("B10").value = "Cidade"
        .Range("B12").value = "Nome Produto"
        .Range("B18").value = "Moeda (R$)"
    End With
    GP_Configurar
    MsgBox "Base atual carregada no gerador. Confira a configuracao.", vbInformation
    Exit Sub
Falha:
    MsgBox "Nao foi possivel usar Dados_centrais: " & Err.Description, vbCritical
End Sub

Public Sub GP_RestaurarBase()
    Dim s As Worksheet, a As Variant, fmt() As String
    On Error GoTo Falha
    If Not GP_Ready Then Exit Sub
    Set s = GP_Sheet(GP_BACK)
    If Application.CountA(s.UsedRange) = 0 Then
        MsgBox "Ainda nao existe uma base anterior no backup do gerador.", vbInformation
        Exit Sub
    End If
    GP_ReadSheet s, 1, a, fmt
    GP_Validate a
    GP_Commit a, fmt, "Base restaurada do backup"
    GP_Configurar
    MsgBox "Base restaurada. Confira a configuracao e gere o painel.", vbInformation
    Exit Sub
Falha:
    MsgBox "Nao foi possivel restaurar: " & Err.Description, vbCritical
End Sub

Private Function GP_ReadExcel(ByVal path As String, ByRef a As Variant, ByRef fmt() As String, ByRef label As String) As Boolean
    Dim w As Workbook, other As Workbook, s As Worksheet
    Dim opened As Boolean, oldEvents As Boolean, oldSecurity As Long
    Dim chosen As Variant, header As Variant, names As String, k As Long
    Dim eno As Long, edesc As String
    oldEvents = Application.EnableEvents
    oldSecurity = Application.AutomationSecurity
    On Error GoTo Falha
    Application.EnableEvents = False
    For Each other In Application.Workbooks
        If StrComp(other.FullName, path, vbTextCompare) = 0 Then Set w = other: Exit For
    Next other
    If w Is Nothing Then
        Application.AutomationSecurity = msoAutomationSecurityForceDisable
        Set w = Application.Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
        opened = True
    End If
    Application.AutomationSecurity = oldSecurity
    If w.Worksheets.count = 0 Then Err.Raise vbObjectError + 2100, , "O arquivo nao possui planilhas."
    Set s = w.Worksheets(1)
    If w.Worksheets.count > 1 Then
        For k = 1 To w.Worksheets.count
            names = names & k & " - " & w.Worksheets(k).name & vbCrLf
            If Len(names) > 900 Then names = names & "... consulte as demais abas no arquivo.": Exit For
        Next k
        MsgBox "Abas do arquivo:" & vbCrLf & names, vbInformation
        Do
            chosen = Application.InputBox("Numero da aba (1 a " & w.Worksheets.count & "):", "Escolher aba", 1, Type:=1)
            If VarType(chosen) = vbBoolean Then GoTo Sair
            If chosen >= 1 And chosen <= w.Worksheets.count Then
                If chosen = Fix(chosen) Then Set s = w.Worksheets(CLng(chosen)): Exit Do
            End If
            MsgBox "Escolha um numero inteiro valido.", vbExclamation
        Loop
    End If
    header = Application.InputBox("Linha dos cabecalhos (a tabela deve comecar na coluna A):", "Cabecalhos", 1, Type:=1)
    If VarType(header) = vbBoolean Then GoTo Sair
    If header <> Fix(header) Or header < 1 Or header >= s.rows.count Then Err.Raise vbObjectError + 2101, , "Linha de cabecalho invalida."
    GP_ReadSheet s, CLng(header), a, fmt
    label = path & " / " & s.name & " / cabecalhos na linha " & header
    GP_ReadExcel = True
Sair:
    If opened Then w.Close SaveChanges:=False
    Application.EnableEvents = oldEvents
    Application.AutomationSecurity = oldSecurity
    Exit Function
Falha:
    eno = Err.Number: edesc = Err.Description
    On Error Resume Next
    If opened Then w.Close SaveChanges:=False
    Application.EnableEvents = oldEvents
    Application.AutomationSecurity = oldSecurity
    On Error GoTo 0
    Err.Raise eno, "GP_ReadExcel", edesc
End Function

Private Sub GP_ReadSheet(ByVal s As Worksheet, ByVal hr As Long, ByRef a As Variant, ByRef fmt() As String, Optional ByVal fixedCols As Long = 0)
    Dim lastCol As Long, lastRow As Long, hit As Range, area As Range
    Dim r As Long, c As Long, v As Variant
    lastCol = fixedCols
    If lastCol = 0 Then lastCol = s.Cells(hr, s.Columns.count).End(xlToLeft).Column
    If lastCol > 200 Then Err.Raise vbObjectError + 2102, , "Limite desta versao: 200 colunas."
    Set area = s.Range(s.Cells(hr, 1), s.Cells(s.rows.count, lastCol))
    Set hit = area.Find(What:="*", After:=area.Cells(1, 1), LookIn:=xlValues, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False, SearchFormat:=False)
    If hit Is Nothing Then Err.Raise vbObjectError + 2103, , "A tabela esta vazia."
    lastRow = hit.row
    If lastRow <= hr Then Err.Raise vbObjectError + 2104, , "A tabela precisa de cabecalhos e ao menos um registro."
    If lastRow - hr > GP_LIMIT Then Err.Raise vbObjectError + 2105, , "Limite desta versao: 100.000 registros."
    a = s.Range(s.Cells(hr, 1), s.Cells(lastRow, lastCol)).Value2
    ReDim fmt(1 To lastCol)
    For c = 1 To lastCol
        fmt(c) = s.Cells(hr + 1, c).NumberFormat
        ' Normaliza datas do Excel, inclusive arquivos no sistema de 1904.
        If GP_IsDateFormat(fmt(c)) Then
            For r = 2 To UBound(a, 1)
                v = s.Cells(hr + r - 1, c).value
                If VarType(v) = vbDate Then a(r, c) = CDbl(CDate(v))
            Next r
            fmt(c) = "dd/mm/yyyy"
        End If
    Next c
End Sub

Private Function GP_ReadCSV(ByVal path As String, ByRef a As Variant, ByRef fmt() As String) As Boolean
    Dim encoding As Variant, delimChoice As Variant, decimalChoice As Variant
    Dim stream As Object, txt As String, sep As String, decSep As String
    Dim records As Collection, row As Collection, fields As Variant
    Dim r As Long, c As Long, width As Long
    encoding = Application.InputBox("Codificacao: 1 = UTF-8 (padrao); 2 = Windows-1252.", "CSV", 1, Type:=1)
    If VarType(encoding) = vbBoolean Then Exit Function
    If encoding <> 1 And encoding <> 2 Then Err.Raise vbObjectError + 2110, , "Codificacao invalida."
    If FileLen(path) > 52428800 Then Err.Raise vbObjectError + 2116, , "Limite desta versao: CSV de 50 MB."
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    If encoding = 1 Then stream.Charset = "utf-8" Else stream.Charset = "windows-1252"
    stream.Open
    stream.LoadFromFile path
    txt = stream.ReadText
    stream.Close
    If encoding = 1 Then
        If InStr(txt, ChrW(&HFFFD)) > 0 Then Err.Raise vbObjectError + 2117, , "O arquivo nao parece UTF-8. Tente novamente escolhendo Windows-1252."
    End If
    If Len(txt) > 0 Then
        If AscW(Left$(txt, 1)) = -257 Then txt = Mid$(txt, 2)
    End If
    delimChoice = Application.InputBox("Separador: 1 = detectar; 2 = ponto e virgula; 3 = virgula; 4 = tabulacao.", "CSV", 1, Type:=1)
    If VarType(delimChoice) = vbBoolean Then Exit Function
    Select Case delimChoice
        Case 1: sep = GP_Delimiter(txt)
        Case 2: sep = ";"
        Case 3: sep = ","
        Case 4: sep = vbTab
        Case Else: Err.Raise vbObjectError + 2111, , "Separador invalido."
    End Select
    decimalChoice = Application.InputBox("Casas decimais dos numeros: 1 = virgula (1.234,56); 2 = ponto (1,234.56).", "CSV", 1, Type:=1)
    If VarType(decimalChoice) = vbBoolean Then Exit Function
    Select Case decimalChoice
        Case 1: decSep = ","
        Case 2: decSep = "."
        Case Else: Err.Raise vbObjectError + 2112, , "Formato decimal invalido."
    End Select
    Set records = GP_ParseCSV(txt, sep)
    If records.count < 2 Then Err.Raise vbObjectError + 2113, , "CSV sem cabecalhos e registros."
    width = records(1).count
    If width > 200 Or records.count - 1 > GP_LIMIT Then Err.Raise vbObjectError + 2114, , "Limite: 200 colunas e 100.000 registros."
    ReDim a(1 To records.count, 1 To width)
    ReDim fmt(1 To width)
    For c = 1 To width: fmt(c) = "General": Next c
    For r = 1 To records.count
        Set row = records(r)
        If row.count <> width Then Err.Raise vbObjectError + 2115, , "Registro " & r & " do CSV possui " & row.count & " campos; esperado: " & width & ". Confira o separador."
        For c = 1 To width
            If r = 1 Then a(r, c) = Trim$(row(c)) Else a(r, c) = GP_CSVValue(CStr(row(c)), decSep, fmt(c))
        Next c
    Next r
    GP_ReadCSV = True
End Function

Private Function GP_Delimiter(ByVal txt As String) As String
    Dim i As Long, ch As String, quoted As Boolean, counts(0 To 2) As Long
    For i = 1 To Len(txt)
        ch = Mid$(txt, i, 1)
        If ch = """" Then quoted = Not quoted
        If Not quoted Then
            If ch = vbCr Or ch = vbLf Then Exit For
            If ch = ";" Then counts(0) = counts(0) + 1
            If ch = "," Then counts(1) = counts(1) + 1
            If ch = vbTab Then counts(2) = counts(2) + 1
        End If
    Next i
    GP_Delimiter = ";"
    If counts(1) > counts(0) Then GP_Delimiter = ","
    If counts(2) > counts(0) And counts(2) > counts(1) Then GP_Delimiter = vbTab
End Function

Private Function GP_ParseCSV(ByVal txt As String, ByVal sep As String) As Collection
    Dim records As New Collection, row As New Collection
    Dim field As String, ch As String, i As Long, quoted As Boolean, closed As Boolean
    i = 1
    Do While i <= Len(txt)
        ch = Mid$(txt, i, 1)
        If quoted Then
            If ch = """" Then
                If Mid$(txt, i + 1, 1) = """" Then
                    field = field & """": i = i + 1
                Else
                    quoted = False: closed = True
                End If
            Else
                field = field & ch
            End If
        ElseIf ch = sep Then
            row.Add field: field = "": closed = False
        ElseIf ch = vbCr Or ch = vbLf Then
            row.Add field
            GP_AddRecord records, row
            Set row = New Collection: field = "": closed = False
            If ch = vbCr And Mid$(txt, i + 1, 1) = vbLf Then i = i + 1
        ElseIf ch = """" Then
            If Len(field) <> 0 Or closed Then Err.Raise vbObjectError + 2120, , "Aspas fora do inicio de um campo CSV."
            quoted = True
        Else
            If closed Then Err.Raise vbObjectError + 2121, , "Conteudo inesperado depois das aspas no CSV."
            field = field & ch
        End If
        i = i + 1
    Loop
    If quoted Then Err.Raise vbObjectError + 2122, , "O CSV possui um campo com aspas nao fechadas."
    If Len(field) > 0 Or row.count > 0 Or closed Then row.Add field: GP_AddRecord records, row
    Set GP_ParseCSV = records
End Function

Private Sub GP_AddRecord(ByVal records As Collection, ByVal row As Collection)
    Dim v As Variant, nonempty As Boolean
    For Each v In row
        If Len(CStr(v)) > 0 Then nonempty = True: Exit For
    Next v
    If nonempty Then records.Add row
    If records.count > GP_LIMIT + 1 Then Err.Raise vbObjectError + 2123, , "O CSV ultrapassa 100.000 registros."
End Sub

Private Function GP_CSVValue(ByVal original As String, ByVal decSep As String, ByRef fmt As String) As Variant
    Dim t As String, re As Object, normalized As String, d As Date
    Dim parts As Variant, yy As Long, mm As Long, dd As Long, dayFirst As Boolean
    t = Trim$(Replace(original, ChrW(160), " "))
    If Len(t) = 0 Then GP_CSVValue = "": Exit Function
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^(\d{4}-\d{2}-\d{2}|\d{2}/\d{2}/\d{4})$"
    If re.Test(t) Then
        dayFirst = InStr(t, "/") > 0
        If dayFirst Then parts = Split(t, "/") Else parts = Split(t, "-")
        If dayFirst Then
            dd = CLng(parts(0)): mm = CLng(parts(1)): yy = CLng(parts(2))
        Else
            yy = CLng(parts(0)): mm = CLng(parts(1)): dd = CLng(parts(2))
        End If
        If yy < 1900 Or yy > 9999 Or mm < 1 Or mm > 12 Or dd < 1 Or dd > 31 Then Err.Raise vbObjectError + 2130, , "Data invalida no CSV: " & t
        d = DateSerial(yy, mm, dd)
        If Day(d) <> dd Or Month(d) <> mm Then Err.Raise vbObjectError + 2131, , "Data invalida no CSV: " & t
        fmt = "dd/mm/yyyy": GP_CSVValue = CDbl(d): Exit Function
    End If
    ' Preserva codigos com zeros iniciais ou mais de 15 digitos.
    re.Pattern = "^\d+$"
    If re.Test(t) Then
        If (Len(t) > 1 And Left$(t, 1) = "0") Or Len(t) > 15 Then GP_CSVValue = original: Exit Function
    End If
    If Left$(t, 2) = "R$" Then t = Trim$(Mid$(t, 3))
    If decSep = "," Then
        re.Pattern = "^[+-]?(\d{1,3}(\.\d{3})+|\d+)(,\d+)?$"
        normalized = Replace(Replace(t, ".", ""), ",", ".")
    Else
        re.Pattern = "^[+-]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$"
        normalized = Replace(t, ",", "")
    End If
    If re.Test(t) And Len(Replace(Replace(normalized, ".", ""), "-", "")) <= 15 Then
        GP_CSVValue = Val(normalized)
    Else
        GP_CSVValue = original
    End If
End Function

Private Sub GP_Validate(ByRef a As Variant)
    Dim dict As Object, r As Long, c As Long, h As String, hasValue As Boolean
    Set dict = CreateObject("Scripting.Dictionary"): dict.CompareMode = vbTextCompare
    For c = 1 To UBound(a, 2)
        If IsError(a(1, c)) Then Err.Raise vbObjectError + 2140, , "Erro no cabecalho " & c & "."
        h = Trim$(CStr(a(1, c)))
        If Len(h) = 0 Then Err.Raise vbObjectError + 2141, , "Coluna " & c & " sem cabecalho."
        If h = GP_NONE Or h = GP_ALL Then Err.Raise vbObjectError + 2142, , "Cabecalho reservado: " & h
        If dict.Exists(h) Then Err.Raise vbObjectError + 2143, , "Cabecalho repetido: " & h
        dict.Add h, True: a(1, c) = h
    Next c
    For r = 2 To UBound(a, 1)
        hasValue = False
        For c = 1 To UBound(a, 2)
            If IsError(a(r, c)) Then Err.Raise vbObjectError + 2144, , "Erro do Excel na linha " & r & ", coluna " & c & "."
            If Len(CStr(a(r, c))) > 32767 Then Err.Raise vbObjectError + 2146, , "Celula com mais de 32.767 caracteres na linha " & r & "."
            If Len(CStr(a(r, c))) > 0 Then hasValue = True
        Next c
        If Not hasValue Then Err.Raise vbObjectError + 2145, , "Linha " & r & " inteiramente vazia. Remova as linhas vazias da tabela."
    Next r
End Sub

Private Sub GP_Commit(ByRef a As Variant, ByRef fmt() As String, ByVal source As String)
    Dim s As Worksheet, bak As Worksheet, c As Worksheet
    Dim events As Boolean, screen As Boolean, col As Long, r As Long, eno As Long, edesc As String
    Dim safe As Variant
    Set s = GP_Sheet(GP_BASE): Set bak = GP_Sheet(GP_BACK): Set c = GP_Sheet(GP_CFG)
    events = Application.EnableEvents: screen = Application.ScreenUpdating
    On Error GoTo Falha
    Application.EnableEvents = False: Application.ScreenUpdating = False
    If Application.CountA(s.UsedRange) > 0 Then
        bak.Cells.Clear
        s.UsedRange.Copy
        bak.Range(s.UsedRange.Address).PasteSpecial xlPasteValuesAndNumberFormats
        Application.CutCopyMode = False
    End If
    ' Impede que textos iniciados por =, +, - ou @ sejam executados como formulas.
    safe = a
    For r = 1 To UBound(safe, 1)
        For col = 1 To UBound(safe, 2)
            If VarType(safe(r, col)) = vbString Then
                If Len(safe(r, col)) > 0 Then
                    If InStr(1, "=+-@", Left$(safe(r, col), 1), vbBinaryCompare) > 0 Or Left$(safe(r, col), 1) = "'" Then safe(r, col) = "'" & safe(r, col)
                End If
            End If
        Next col
    Next r
    s.Cells.Clear
    s.Range("A1").Resize(UBound(a, 1), UBound(a, 2)).Value2 = safe
    For col = 1 To UBound(a, 2)
        s.Range(s.Cells(2, col), s.Cells(UBound(a, 1), col)).NumberFormat = fmt(col)
    Next col
    GP_Header s.Range("A1").Resize(1, UBound(a, 2))
    s.UsedRange.Columns.AutoFit
    For col = 1 To UBound(a, 2)
        If s.Columns(col).ColumnWidth > 36 Then s.Columns(col).ColumnWidth = 36
    Next col
    GP_Sheet(GP_HOME).Range("B13").value = "Origem: " & source
    GP_Sheet(GP_HOME).Range("B14").value = "Registros: " & UBound(a, 1) - 1 & " | Importado em: " & Format(Now, "dd/mm/yyyy hh:nn")
    GP_HeaderLists
    c.Range("B15").value = GP_ALL: c.Range("B17").value = GP_ALL
    GP_CidadeLimpar
    GP_VendedorLimpar
    GP_AtualizarFiltrosInterno False
    GP_Sheet(GP_PANEL).Range("A3").value = "Base alterada. Confira a configuracao e clique em Gerar dashboard."
    GP_Sheet(GP_PANEL).Range("A3").Interior.Color = RGB(255, 242, 204)
Sair:
    Application.EnableEvents = events: Application.ScreenUpdating = screen
    Exit Sub
Falha:
    eno = Err.Number: edesc = Err.Description
    Application.CutCopyMode = False
    Application.EnableEvents = events: Application.ScreenUpdating = screen
    Err.Raise eno, "GP_Commit", edesc
End Sub

Private Sub GP_HeaderLists()
    Dim s As Worksheet, l As Worksheet, c As Worksheet, n As Long, j As Long, rr As Variant, v As String
    Set s = GP_Sheet(GP_BASE): Set l = GP_Sheet(GP_LIST): Set c = GP_Sheet(GP_CFG)
    n = s.Cells(1, s.Columns.count).End(xlToLeft).Column
    l.Range("A:A").ClearContents
    l.Range("A1").value = GP_NONE
    For j = 1 To n: l.Cells(j + 1, 1).Value2 = "'" & CStr(s.Cells(1, j).value): Next j
    For Each rr In Array(7, 8, 10, 12, 14, 16)
        GP_Validation c.Cells(rr, 2), l.Range("A1:A" & n + 1), "GP_Campos"
        v = CStr(c.Cells(rr, 2).value)
        If Not GP_HasField(s, v) Then c.Cells(rr, 2).value = GP_NONE
    Next rr
    If CStr(c.Range("B8").value) = GP_NONE Then c.Range("B8").Value2 = "'" & CStr(s.Cells(1, 1).value)
End Sub

Public Sub GP_AtualizarFiltros()
    GP_AtualizarFiltrosInterno True
End Sub

Private Sub GP_AtualizarFiltrosInterno(ByVal mostrarMensagem As Boolean)
    Dim s As Worksheet, l As Worksheet, c As Worksheet, d As Object
    Dim data As Variant, r As Long, k As Long, col As Long, baseRow As Long, listCol As Long
    Dim valRow As Long, key As String, keys As Variant, i As Long
    On Error GoTo Falha
    If Not GP_Ready Then Exit Sub
    Set s = GP_Sheet(GP_BASE): Set l = GP_Sheet(GP_LIST): Set c = GP_Sheet(GP_CFG)
    If Application.CountA(s.UsedRange) = 0 Then Exit Sub
    data = s.Range("A1").CurrentRegion.Value2
    For k = 1 To 2
        If k = 1 Then baseRow = 14: listCol = 2 Else baseRow = 16: listCol = 3
        valRow = baseRow + 1
        l.Columns(listCol).ClearContents
        l.Cells(1, listCol).value = GP_ALL
        Set d = CreateObject("Scripting.Dictionary"): d.CompareMode = vbTextCompare
        col = GP_Field(s, CStr(c.Cells(baseRow, 2).value), False)
        If col > 0 Then
            For r = 2 To UBound(data, 1)
                key = GP_Text(data(r, col), s.Cells(2, col).NumberFormat)
                If key = GP_ALL Then Err.Raise vbObjectError + 2150, , "O campo do filtro contem o valor reservado (Todos). Escolha outro campo ou renomeie esse valor na base."
                If Len(key) = 0 Then key = "(Vazio)"
                If Not d.Exists(key) Then d.Add key, True
            Next r
        End If
        If d.count > 32759 Then Err.Raise vbObjectError + 2151, , "O filtro tem mais de 32.759 valores distintos. Escolha um campo com menos valores."
        If d.count > 0 Then
            keys = d.keys
            For i = 0 To d.count - 1: l.Cells(i + 2, listCol).Value2 = "'" & CStr(keys(i)): Next i
        End If
        GP_Validation c.Cells(valRow, 2), l.Range(l.Cells(1, listCol), l.Cells(d.count + 1, listCol)), "GP_Filtro" & k
        key = CStr(c.Cells(valRow, 2).value)
        If key <> GP_ALL Then
            If Not d.Exists(key) Then c.Cells(valRow, 2).value = GP_ALL
        End If
    Next k
    If mostrarMensagem Then MsgBox "Opcoes dos filtros atualizadas. Escolha os valores e gere o dashboard.", vbInformation
    Exit Sub
Falha:
    If mostrarMensagem Then
        MsgBox "Nao foi possivel atualizar os filtros: " & Err.Description, vbCritical
    Else
        Err.Raise Err.Number, "GP_AtualizarFiltros", Err.Description
    End If
End Sub

Public Sub GP_GerarDashboard()
    Dim s As Worksheet, c As Worksheet, p As Worksheet, l As Worksheet, a As Variant
    Dim metric As String, formatCode As String, measure As Long, cats(1 To 3) As Long
    Dim filters(1 To 2) As Long, selected(1 To 2) As String, fmt(1 To 2) As String
    Dim groups(1 To 3) As Object, sums(1 To 3) As Object, counts(1 To 3) As Object
    Dim r As Long, k As Long, pass As Boolean, key As String, amount As Double
    Dim total As Double, n As Long, types(1 To 3) As String, catNames(1 To 3) As String
    Dim oldScreen As Boolean, matched As Long
    Dim layoutSalvo As Object
    Dim erroGeracao As String
    Dim cidadesSelecionadas As Object
    Dim colunaCidade As Long
    Dim colunaVendedor As Long, vendedoresSelecionados As Object
    oldScreen = Application.ScreenUpdating
    On Error GoTo Falha
    If Not GP_Ready Then Exit Sub
    Set s = GP_Sheet(GP_BASE): Set c = GP_Sheet(GP_CFG)
    Set p = GP_Sheet(GP_PANEL): Set l = GP_Sheet(GP_LIST)
    If Application.CountA(s.UsedRange) = 0 Then Err.Raise vbObjectError + 2160, , "Importe uma base primeiro."
    a = s.Range("A1").CurrentRegion.Value2
    If Not IsArray(a) Then Err.Raise vbObjectError + 2161, , "Base sem registros."
    If UBound(a, 1) < 2 Then Err.Raise vbObjectError + 2162, , "Base sem registros."
    metric = CStr(c.Range("B6").value)
    If metric <> "Soma" And metric <> "Media" And metric <> "Contagem" Then Err.Raise vbObjectError + 2163, , "Escolha Soma, Media ou Contagem."
    If metric <> "Contagem" Then measure = GP_Field(s, CStr(c.Range("B7").value), True)
    For k = 1 To 3
        catNames(k) = CStr(c.Cells(6 + k * 2, 2).value)
        cats(k) = GP_Field(s, catNames(k), k = 1)
        types(k) = CStr(c.Cells(7 + k * 2, 2).value)
        If types(k) <> "Barras" And types(k) <> "Colunas" And types(k) <> "Pizza" Then Err.Raise vbObjectError + 2164, , "Tipo de grafico invalido."
        Set sums(k) = CreateObject("Scripting.Dictionary"): sums(k).CompareMode = vbTextCompare
        Set counts(k) = CreateObject("Scripting.Dictionary"): counts(k).CompareMode = vbTextCompare
    Next k
    filters(1) = GP_Field(s, CStr(c.Range("B14").value), False)
    filters(2) = GP_Field(s, CStr(c.Range("B16").value), False)
    selected(1) = CStr(c.Range("B15").value): selected(2) = CStr(c.Range("B17").value)
    For k = 1 To 2
        If filters(k) > 0 Then fmt(k) = s.Cells(2, filters(k)).NumberFormat
    Next k
    colunaCidade = GP_CidadeColuna(s)
    colunaVendedor = GP_VendedorColuna(s)
    Set cidadesSelecionadas = GP_CidadesSelecionadas()
    Set vendedoresSelecionados = GP_VendedoresSelecionados()

    If Not GP_FiltroVisualEmAtualizacao() Then
        If colunaCidade > 0 Then
            GP_CidadeSincronizar True
        Else
            GP_CidadeSincronizar
        End If
        If colunaVendedor > 0 Then
            GP_VendedorSincronizar True
        Else
            GP_VendedorSincronizar
        End If
        GP_RestaurarSelecaoVisual "GP_SC_Cidade", cidadesSelecionadas
        GP_RestaurarSelecaoVisual "GP_SC_Vendedor", vendedoresSelecionados
    End If

    Set cidadesSelecionadas = GP_CidadesSelecionadas()
    Set vendedoresSelecionados = GP_VendedoresSelecionados()
    For r = 2 To UBound(a, 1)
        pass = True
        If colunaCidade > 0 Then
            If Not cidadesSelecionadas Is Nothing Then
                If Not cidadesSelecionadas.Exists(GP_CidadeChave(a(r, colunaCidade))) Then pass = False
            End If
        End If
        If colunaVendedor > 0 Then
            If Not vendedoresSelecionados Is Nothing Then
                If Not vendedoresSelecionados.Exists(GP_VendedorChave(a(r, colunaVendedor))) Then pass = False
            End If
        End If
        For k = 1 To 2
            If filters(k) > 0 And selected(k) <> GP_ALL Then
                key = GP_Text(a(r, filters(k)), fmt(k))
                If Len(key) = 0 Then key = "(Vazio)"
                If StrComp(key, selected(k), vbTextCompare) <> 0 Then pass = False
            End If
        Next k
        If pass Then
            amount = 1
            If metric <> "Contagem" Then
                If IsError(a(r, measure)) Or IsEmpty(a(r, measure)) Then Err.Raise vbObjectError + 2165, , "Medida vazia ou com erro na linha " & r & "."
                If VarType(a(r, measure)) = vbString Or VarType(a(r, measure)) = vbBoolean Then Err.Raise vbObjectError + 2166, , "A medida da linha " & r & " esta como texto. Corrija o numero na origem e reimporte."
                If Not IsNumeric(a(r, measure)) Then Err.Raise vbObjectError + 2167, , "Medida nao numerica na linha " & r & "."
                amount = CDbl(a(r, measure))
            End If
            n = n + 1: total = total + amount
            For k = 1 To 3
                If cats(k) > 0 Then
                    key = GP_Text(a(r, cats(k)), s.Cells(2, cats(k)).NumberFormat)
                    If Not sums(k).Exists(key) Then sums(k).Add key, 0#: counts(k).Add key, 0&
                    sums(k)(key) = CDbl(sums(k)(key)) + amount
                    counts(k)(key) = CLng(counts(k)(key)) + 1
                End If
            Next k
        End If
    Next r
    formatCode = "#,##0"
    If CStr(c.Range("B18").value) = "Moeda (R$)" Then formatCode = """R$"" #,##0"
    If metric = "Contagem" Then formatCode = "#,##0"
    Set layoutSalvo = GP_CapturarMedidasPainel(p)
    Application.ScreenUpdating = False
    For k = p.ChartObjects.count To 1 Step -1: p.ChartObjects(k).Delete: Next k
    p.UsedRange.UnMerge
    p.Cells.Clear
    GP_Title p, "Dashboard configuravel", "Atualizado em " & Format(Now, "dd/mm/yyyy hh:nn:ss")
    p.Columns("A:T").ColumnWidth = 10
    p.Range("A5:D5").Merge: p.Range("F5:J5").Merge: p.Range("K5:O5").Merge
    p.Range("A6:D7").Merge: p.Range("F6:J7").Merge: p.Range("K6:O7").Merge
    p.Range("A8:S8").Merge: p.Range("A9:S9").Merge
    p.Range("A5:O7").VerticalAlignment = xlCenter
    p.Range("A5:O5").WrapText = True
    p.rows(5).RowHeight = 32
    p.Range("A8:S9").WrapText = True
    p.rows("8:9").RowHeight = 22
    p.Range("A5").value = "Registros filtrados": p.Range("A6").value = n
    Select Case metric

        Case "Contagem"
            p.Range("F5").value = "TOTAL DE REGISTROS"

        Case "Media"
            If CStr(c.Range("B7").value) = "Total Vendas" Then
                p.Range("F5").value = "MÉDIA DAS VENDAS"
            Else
                p.Range("F5").value = _
                    "MÉDIA DE " & UCase$(CStr(c.Range("B7").value))
            End If

        Case Else
            If CStr(c.Range("B7").value) = "Total Vendas" Then
                p.Range("F5").value = "TOTAL DE VENDAS"
            Else
                p.Range("F5").value = _
                    "TOTAL DE " & UCase$(CStr(c.Range("B7").value))
            End If

    End Select
    If n = 0 Then
        p.Range("F6").value = "Sem dados"
    ElseIf metric = "Media" Then
        p.Range("F6").value = total / n
    Else
        p.Range("F6").value = total
    End If
    p.Range("F6").NumberFormat = formatCode
    p.Range("A6").NumberFormat = "#,##0"
    Select Case LCase$(catNames(1))

        Case "vendedor", "representante"
            p.Range("K5").value = "VENDEDORES DISTINTOS"

        Case "cidade", "municipio", "município"
            p.Range("K5").value = "CIDADES DISTINTAS"

        Case "nome produto", "produto"
            p.Range("K5").value = "PRODUTOS DISTINTOS"

        Case "item"
            p.Range("K5").value = "ITENS DISTINTOS"

        Case Else
            p.Range("K5").value = _
                "VALORES DISTINTOS: " & UCase$(catNames(1))

    End Select
    
    
    p.Range("K6").value = sums(1).count
    GP_Header p.Range("A5:D5")
    GP_Header p.Range("F5:J5")
    GP_Header p.Range("K5:O5")
    p.Range("A6:O6").Font.Size = 16
    p.Range("A6:O6").Font.Bold = True
    p.Range("A8").value = "Filtros: " & CStr(c.Range("B14").value) & " = " & selected(1) & " / " & CStr(c.Range("B16").value) & " = " & selected(2)
    p.Range("A9").value = "Graficos: ate 10 maiores categorias. O indicador considera todos os registros filtrados."
    
    p.Range("A8").value = p.Range("A8").value & GP_CidadeDescricao() & GP_VendedorDescricao()
    GP_OrganizarCartoes p
    
    GP_Button p, "Configurar analise", "GP_Configurar", _
        p.Range("M1").Left, p.Range("A1").Top + 4, _
        p.Range("M1:P1").width - 6

    GP_Button p, "Atualizar painel", "GP_GerarDashboard", _
        p.Range("Q1").Left, p.Range("A1").Top + 4, _
        p.Range("Q1:T1").width - 2
    
    
    If n = 0 Then
        p.Range("A12").value = "Nenhum registro corresponde aos filtros escolhidos."
    Else
        For k = 1 To 3
            If cats(k) > 0 Then GP_Chart p, l, k, sums(k), counts(k), metric, catNames(k), types(k), formatCode
        Next k
    End If
    If Not layoutSalvo Is Nothing Then GP_ReaplicarMedidasPainel p, layoutSalvo
    If n > 0 Then
        GP_AjustarTemplatePainel p
        GP_AlinharConjunto p
    End If
    GP_CidadePosicionar p
    GP_VendedorPosicionar p
    p.Activate
    Application.ScreenUpdating = oldScreen
    Exit Sub
Falha:
    erroGeracao = Err.Description
    On Error Resume Next
    If Not p Is Nothing Then
        If Not layoutSalvo Is Nothing Then GP_ReaplicarMedidasPainel p, layoutSalvo
    End If
    On Error GoTo 0
    Application.ScreenUpdating = oldScreen
    If Not p Is Nothing Then p.Range("A3").value = "Atualizacao nao concluida. O painel anterior pode estar desatualizado."
    MsgBox "Nao foi possivel gerar o dashboard: " & erroGeracao, vbCritical
End Sub

Private Sub GP_Chart(ByVal p As Worksheet, ByVal l As Worksheet, ByVal idx As Long, ByVal sums As Object, ByVal counts As Object, ByVal metric As String, ByVal category As String, ByVal chartType As String, ByVal fmt As String)
    Dim keys As Variant, key As Variant, names(1 To 10) As String, vals(1 To 10) As Double
    Dim value As Double, count As Long, i As Long, j As Long, col As Long, pos As Long
    Dim g As ChartObject, x As Double, y As Double, width As Double, negative As Boolean
    keys = sums.keys
    For Each key In keys
        value = CDbl(sums(key))
        If metric = "Media" Then value = value / CLng(counts(key))
        If value < 0 Then negative = True
        pos = 0
        For i = 1 To count
            If value > vals(i) Then pos = i: Exit For
        Next i
        If pos = 0 And count < 10 Then pos = count + 1
        If pos > 0 Then
            If count < 10 Then count = count + 1
            For j = count To pos + 1 Step -1: names(j) = names(j - 1): vals(j) = vals(j - 1): Next j
            names(pos) = CStr(key)
            If Len(names(pos)) = 0 Then names(pos) = "(Vazio)"
            vals(pos) = value
        End If
    Next key
    col = 10 + (idx - 1) * 4
    l.Range(l.Cells(1, col), l.Cells(12, col + 1)).Clear
    l.Cells(1, col).Value2 = "'" & category: l.Cells(1, col + 1).value = metric
    For i = 1 To count
        l.Cells(i + 1, col).NumberFormat = "@"
        l.Cells(i + 1, col).Value2 = "'" & names(i)
        l.Cells(i + 1, col + 1).value = vals(i)
    Next i
    l.Range(l.Cells(2, col + 1), l.Cells(count + 1, col + 1)).NumberFormat = fmt
    ' Usa a mesma largura total dos cartoes, com intervalo de 12 pontos.
    x = p.Range("A1").Left + 2
    y = p.Range("A11").Top
    width = (p.Range("A1:T1").width - 4 - 12) / 2
    If idx = 2 Then x = x + width + 12
    If idx = 3 Then
        y = y + 240 + 12
        width = p.Range("A1:T1").width - 4
    End If
    Set g = p.ChartObjects.Add(x, y, width, 240)
    g.name = "GP_Grafico" & idx
    With g.Chart
        .SetSourceData l.Range(l.Cells(1, col), l.Cells(count + 1, col + 1))
        Select Case chartType
            Case "Colunas": .chartType = xlColumnClustered
            Case "Pizza"
                If negative Or metric = "Media" Or GP_ZeroValues(vals, count) Then .chartType = xlBarClustered Else .chartType = xlPie
            Case Else: .chartType = xlBarClustered
        End Select
        .HasTitle = True
        .ChartTitle.Text = metric & " por " & category & " (ate 10 maiores)"
        If chartType = "Pizza" And .chartType <> xlPie Then .ChartTitle.Text = .ChartTitle.Text & " - barras: media, zero ou negativos"
        .HasLegend = (.chartType = xlPie)
        If .HasLegend Then .Legend.Position = xlLegendPositionRight
        If .chartType <> xlPie Then
            .Axes(xlValue).TickLabels.NumberFormat = fmt
            .Axes(xlValue).TickLabels.Font.Size = 9
            .Axes(xlCategory).TickLabels.Font.Size = 9
        End If
    End With
    GP_EstiloCinza g, idx, category, fmt
End Sub

Private Function GP_ZeroValues(ByRef a() As Double, ByVal n As Long) As Boolean
    Dim i As Long, total As Double
    For i = 1 To n: total = total + Abs(a(i)): Next i
    GP_ZeroValues = (total = 0)
End Function

Private Function GP_HasField(ByVal s As Worksheet, ByVal field As String) As Boolean
    Dim col As Long
    For col = 1 To s.Cells(1, s.Columns.count).End(xlToLeft).Column
        If StrComp(CStr(s.Cells(1, col).value), field, vbTextCompare) = 0 Then GP_HasField = True: Exit Function
    Next col
End Function

Private Function GP_Field(ByVal s As Worksheet, ByVal field As String, ByVal required As Boolean) As Long
    Dim c As Long
    If field <> GP_NONE And Len(field) > 0 Then
        For c = 1 To s.Cells(1, s.Columns.count).End(xlToLeft).Column
            If StrComp(CStr(s.Cells(1, c).value), field, vbTextCompare) = 0 Then GP_Field = c: Exit Function
        Next c
        Err.Raise vbObjectError + 2170, , "Campo nao encontrado na base: " & field & ". Confira a configuracao."
    End If
    If required Then Err.Raise vbObjectError + 2171, , "Escolha a coluna numerica e a categoria principal conforme a operacao."
End Function

Private Function GP_Text(ByVal v As Variant, ByVal fmt As String) As String
    If IsError(v) Then Err.Raise vbObjectError + 2172, , "A base contem um erro de celula. Corrija a origem."
    If IsEmpty(v) Then Exit Function
    If GP_IsDateFormat(fmt) And IsNumeric(v) And Len(CStr(v)) > 0 Then
        GP_Text = Format(CDate(v), "dd/mm/yyyy")
    Else
        GP_Text = Trim$(CStr(v))
    End If
End Function

Private Function GP_IsDateFormat(ByVal fmt As String) As Boolean
    fmt = LCase$(fmt)
    GP_IsDateFormat = InStr(fmt, "yy") > 0 Or InStr(fmt, "dd") > 0
End Function

Private Function GP_Sheet(ByVal name As String) As Worksheet
    Dim s As Worksheet
    For Each s In ThisWorkbook.Worksheets
        If StrComp(s.name, name, vbTextCompare) = 0 Then Set GP_Sheet = s: Exit Function
    Next s
    Set s = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.count))
    s.name = name
    s.Cells.Font.name = "Calibri": s.Cells.Font.Size = 11
    Set GP_Sheet = s
End Function

Private Function GP_Ready() As Boolean
    Dim s As Worksheet, found As Boolean
    For Each s In ThisWorkbook.Worksheets
        If s.name = GP_CFG Then found = True: Exit For
    Next s
    If Not found Then MsgBox "Execute GP_Instalar uma vez para preparar o gerador.", vbInformation: Exit Function
    GP_Ready = True
End Function

Private Sub GP_Validation(ByVal target As Range, ByVal source As Range, ByVal name As String)
    Dim nm As name
    For Each nm In ThisWorkbook.names
        If StrComp(nm.name, name, vbTextCompare) = 0 Then nm.Delete: Exit For
    Next nm
    ThisWorkbook.names.Add name:=name, RefersTo:="='" & source.Worksheet.name & "'!" & source.Address
    With target.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=" & name
        .InCellDropdown = True: .ShowError = True
        .ErrorMessage = "Escolha uma opcao da lista."
    End With
End Sub

Private Sub GP_Title(ByVal s As Worksheet, ByVal title As String, ByVal subtitle As String)
    s.Range("A1").value = title
    s.Range("A1").Font.Bold = True: s.Range("A1").Font.Size = 18
    s.Range("A3").value = subtitle
End Sub

Private Sub GP_Header(ByVal r As Range)
    r.Interior.Color = RGB(31, 78, 121)
    r.Font.Bold = True: r.Font.Color = vbWhite
End Sub

Private Sub GP_Button(ByVal s As Worksheet, ByVal caption As String, ByVal macro As String, ByVal x As Double, ByVal y As Double, ByVal width As Double)
    Dim b As Button
    For Each b In s.Buttons
        If b.name = "btn_" & macro Then b.Delete: Exit For
    Next b
    Set b = s.Buttons.Add(x, y, width, 32)
    b.name = "btn_" & macro
    b.caption = caption
    b.OnAction = "'" & Replace(ThisWorkbook.name, "'", "''") & "'!" & macro
End Sub

Public Sub GP_TestarCSV()
    Dim rows As Collection, a As Variant, fmt As String, quote As String
    Dim n As Long, expectedError As Long
    On Error GoTo Falha
    quote = Chr$(34)
    Set rows = GP_ParseCSV("Produto;Valor" & vbCrLf & quote & "Cabo; especial" & quote & ";1.234,56" & vbCrLf, ";")
    GP_Assert rows.count = 2, "CSV com CRLF", n
    GP_Assert rows(2)(1) = "Cabo; especial", "Separador dentro de aspas", n
    Set rows = GP_ParseCSV("Nome,Obs" & vbLf & "Ana," & quote & "Linha 1" & vbLf & "Linha 2 " & quote & quote & "ok" & quote & quote & quote, ",")
    GP_Assert rows.count = 2, "Quebra de linha dentro de aspas", n
    GP_Assert rows(2)(2) = "Linha 1" & vbLf & "Linha 2 " & quote & "ok" & quote, "Aspas escapadas", n
    GP_Assert GP_Delimiter("A;B;C" & vbCrLf & "1;2;3") = ";", "Deteccao de separador", n
    fmt = "General": a = GP_CSVValue("1.234,56", ",", fmt)
    GP_Assert Abs(CDbl(a) - 1234.56) < 0.0000001, "Decimal brasileiro", n
    a = GP_CSVValue("1,234.56", ".", fmt)
    GP_Assert Abs(CDbl(a) - 1234.56) < 0.0000001, "Decimal com ponto", n
    a = GP_CSVValue("-75,25", ",", fmt)
    GP_Assert Abs(CDbl(a) + 75.25) < 0.0000001, "Numero negativo", n
    a = GP_CSVValue("00123", ",", fmt)
    GP_Assert VarType(a) = vbString And CStr(a) = "00123", "Codigo com zero inicial", n
    a = GP_CSVValue("1234567890123456", ",", fmt)
    GP_Assert VarType(a) = vbString, "Codigo com mais de 15 digitos", n
    a = GP_CSVValue("2026-12-15", ",", fmt)
    GP_Assert CDbl(a) = CDbl(DateSerial(2026, 12, 15)), "Data ISO", n
    a = GP_CSVValue("15/12/2026", ",", fmt)
    GP_Assert CDbl(a) = CDbl(DateSerial(2026, 12, 15)), "Data brasileira", n
    a = GP_CSVValue("=1+1", ",", fmt)
    GP_Assert VarType(a) = vbString, "Formula tratada como texto na leitura", n
    On Error Resume Next
    a = GP_CSVValue("31/02/2026", ",", fmt)
    expectedError = Err.Number: Err.Clear
    On Error GoTo Falha
    GP_Assert expectedError <> 0, "Rejeicao de data inexistente", n
    On Error Resume Next
    Set rows = GP_ParseCSV("A;B" & vbLf & quote & "incompleto;2", ";")
    expectedError = Err.Number: Err.Clear
    On Error GoTo Falha
    GP_Assert expectedError <> 0, "Rejeicao de aspas nao fechadas", n
    MsgBox n & " verificacoes do leitor CSV passaram neste Excel.", vbInformation
    Exit Sub
Falha:
    MsgBox "Autoteste interrompido: " & Err.Description, vbCritical
End Sub

Private Sub GP_Assert(ByVal condition As Boolean, ByVal label As String, ByRef count As Long)
    If Not condition Then Err.Raise vbObjectError + 2190, , "Falhou: " & label
    count = count + 1
End Sub
Public Sub GP_LimparFiltrosEVoltar()

    Dim wsConfig As Worksheet
    Dim wsInicio As Worksheet

    On Error GoTo TratarErro

    Set wsConfig = ThisWorkbook.Worksheets("Gerador_Config")
    Set wsInicio = ThisWorkbook.Worksheets("Botão_Macro")

    ' Mostra todos os valores nos dois filtros.
    wsConfig.Range("B15").value = "(Todos)"
    wsConfig.Range("B17").value = "(Todos)"

    ' Atualiza os cartões e os gráficos.
    GP_CidadeLimpar
    GP_VendedorLimpar
    GP_GerarDashboard

    ThisWorkbook.Activate
    wsInicio.Activate

    Exit Sub

TratarErro:

    MsgBox "Não foi possível limpar os filtros e voltar." & _
           vbCrLf & Err.Description, vbCritical

End Sub

Public Sub GP_CriarBotaoLimpar()

    Dim ws As Worksheet
    Dim botao As Button
    Dim existente As Button
    Dim figura As Shape
    Dim topo As Double

    On Error GoTo TratarErro

    Set ws = ThisWorkbook.Worksheets("Botão_Macro")

    ' Procura o botão para não duplicá-lo.
    For Each existente In ws.Buttons

        If existente.name = "GP_btnLimparVoltar" Then
            Set botao = existente
            Exit For
        End If

    Next existente

    If botao Is Nothing Then

        topo = ws.Range("B12").Top

        For Each figura In ws.Shapes

            If figura.Top + figura.Height + 12 > topo Then
                topo = figura.Top + figura.Height + 12
            End If

        Next figura

        Set botao = ws.Buttons.Add( _
            Left:=ws.Range("B2").Left, _
            Top:=topo, _
            width:=220, _
            Height:=32)

        botao.name = "GP_btnLimparVoltar"

    End If

    botao.caption = "Limpar filtros e voltar"

    botao.OnAction = "'" & _
        Replace(ThisWorkbook.name, "'", "''") & _
        "'!GP_LimparFiltrosEVoltar"

    ThisWorkbook.Activate
    ws.Activate

    MsgBox "Botão criado na aba Botão_Macro.", vbInformation

    Exit Sub

TratarErro:

    MsgBox "Não foi possível criar o botão." & _
           vbCrLf & Err.Description, vbCritical

End Sub

Private Sub GP_OrganizarCartoes(ByVal p As Worksheet)

    Dim titulos As Variant
    Dim valores As Variant
    Dim cabecalhos As Variant
    Dim resultados As Variant
    Dim formatoMedida As String
    Dim i As Long

    ' Guarda os títulos e os resultados já calculados.
    titulos = Array( _
        p.Range("A5").value, _
        p.Range("F5").value, _
        p.Range("K5").value)

    valores = Array( _
        p.Range("A6").Value2, _
        p.Range("F6").Value2, _
        p.Range("K6").Value2)

    formatoMedida = p.Range("F6").NumberFormat

    p.Range("A5:T7").UnMerge
    p.Range("A5:T7").Clear

    ' Tres cartoes com seis colunas e uma coluna de intervalo.
    p.Columns("A:T").ColumnWidth = 10
    p.rows(5).RowHeight = 28
    p.rows("6:7").RowHeight = 18

    cabecalhos = Array("A5:F5", "H5:M5", "O5:T5")
    resultados = Array("A6:F7", "H6:M7", "O6:T7")

    For i = 0 To 2

        With p.Range(cabecalhos(i))
            .Merge
            .Cells(1, 1).value = titulos(i)
            .HorizontalAlignment = xlLeft
            .VerticalAlignment = xlCenter
        End With

        GP_Header p.Range(cabecalhos(i))

        With p.Range(resultados(i))
            .Merge
            .Cells(1, 1).Value2 = valores(i)
            .Font.Bold = True
            .Font.Size = 16
            .HorizontalAlignment = xlRight
            .VerticalAlignment = xlCenter
        End With

    Next i

    p.Range("A6").NumberFormat = "#,##0"
    p.Range("H6").NumberFormat = formatoMedida
    p.Range("O6").NumberFormat = "#,##0"

End Sub


' Guarda somente dimensoes e posicoes; nao altera os calculos ou as cores.
Private Function GP_CapturarMedidasPainel(ByVal p As Worksheet) As Object
    Dim dados As Object, formas As Object
    Dim figura As Shape
    Dim colunas(1 To 52) As Double, linhas(1 To 100) As Double
    Dim i As Long

    ' Na primeira geracao ainda nao existe um layout de graficos para guardar.
    If p.ChartObjects.count = 0 Then Exit Function
    Set dados = CreateObject("Scripting.Dictionary")
    Set formas = CreateObject("Scripting.Dictionary")
    For i = 1 To 52
        colunas(i) = p.Columns(i).ColumnWidth
    Next i
    For i = 1 To 100
        linhas(i) = p.rows(i).RowHeight
    Next i
    For Each figura In p.Shapes
        formas.Add figura.name, Array(figura.Left, figura.Top, _
            figura.width, figura.Height)
    Next figura
    dados.Add "Colunas", colunas
    dados.Add "Linhas", linhas
    dados.Add "Formas", formas
    Set GP_CapturarMedidasPainel = dados
End Function

Private Sub GP_ReaplicarMedidasPainel(ByVal p As Worksheet, ByVal dados As Object)
    Dim formas As Object, figura As Shape
    Dim colunas As Variant, linhas As Variant, medida As Variant
    Dim i As Long

    colunas = dados("Colunas")
    linhas = dados("Linhas")
    Set formas = dados("Formas")
    ' Restaura as celulas primeiro, pois as formas podem acompanhar as celulas.
    For i = LBound(colunas) To UBound(colunas)
        p.Columns(i).ColumnWidth = colunas(i)
    Next i
    For i = LBound(linhas) To UBound(linhas)
        p.rows(i).RowHeight = linhas(i)
    Next i
    For Each figura In p.Shapes
        If formas.Exists(figura.name) Then
            medida = formas(figura.name)
            With figura
                .Left = medida(0)
                .Top = medida(1)
                .width = medida(2)
                .Height = medida(3)
            End With
        End If
    Next figura
End Sub

' Aplica a aparencia do painel de referencia, conservando a analise escolhida.
Private Sub GP_EstiloCinza(ByVal g As ChartObject, ByVal indice As Long, _
        ByVal categoria As String, ByVal formato As String)
    Dim serie As Series
    Dim corBarra As Long, corLinha As Long
    Dim maior As Double, menor As Double
    Dim valor As Variant
    Dim valores As Variant, i As Long
    Dim titulo As String

    titulo = categoria
    If indice = 3 Then
        If LCase$(categoria) = "nome produto" Then titulo = "Produto"
    End If
    Select Case indice
        Case 1
            corBarra = RGB(0, 0, 0)
            corLinha = RGB(0, 128, 0)
        Case 2
            corBarra = RGB(255, 153, 153)
            corLinha = RGB(0, 0, 0)
        Case Else
            corBarra = RGB(255, 153, 204)
            corLinha = RGB(0, 0, 0)
    End Select

    ThisWorkbook.Activate
    g.Parent.Activate
    g.Activate
    With g.Chart
        .ChartArea.Format.Fill.Solid
        .ChartArea.Format.Fill.ForeColor.RGB = RGB(166, 166, 166)
        .ChartArea.Format.Line.Visible = msoTrue
        .ChartArea.Format.Line.ForeColor.RGB = RGB(128, 128, 128)
        .PlotArea.Format.Fill.Solid
        .PlotArea.Format.Fill.ForeColor.RGB = RGB(166, 166, 166)
        .PlotArea.Format.Line.Visible = msoFalse
        .HasTitle = True
        With .ChartTitle
            .Text = titulo
            .Font.name = "Calibri"
            .Font.Size = 12
            .Font.Bold = True
            .Font.Color = RGB(0, 0, 0)
            .Left = 12
            .Top = 8
        End With

        For Each serie In .SeriesCollection
            serie.Format.Fill.Solid
            serie.Format.Fill.ForeColor.RGB = corBarra
            serie.Format.Line.Visible = msoTrue
            serie.Format.Line.ForeColor.RGB = corLinha
            serie.Format.Line.Weight = 1
            serie.HasDataLabels = True
            With serie.DataLabels
                .ShowValue = True
                .ShowCategoryName = False
                .ShowSeriesName = False
                .NumberFormatLinked = False
                .NumberFormatLocal = """R$"" #.##0"
                .Font.name = "Calibri"
                .Font.Size = 9
                If indice = 3 Then
                    .Font.Color = RGB(255, 190, 220)
                    .Format.Fill.Solid
                    .Format.Fill.ForeColor.RGB = RGB(0, 0, 0)
                Else
                    .Font.Color = RGB(0, 0, 0)
                    .Format.Fill.Visible = msoFalse
                End If
                .Format.Line.Visible = msoFalse
                If g.Chart.chartType <> xlPie Then
                    .Position = xlLabelPositionOutsideEnd
                End If
            End With
            valores = serie.Values
            If IsArray(valores) Then
                For i = LBound(valores) To UBound(valores)
                    valor = valores(i)
                    If IsNumeric(valor) Then
                        If CDbl(valor) > maior Then maior = CDbl(valor)
                        If CDbl(valor) < menor Then menor = CDbl(valor)
                    End If
                Next i
            End If
        Next serie

        If .chartType <> xlPie Then
            .HasLegend = False
            With .Axes(xlValue)
                .TickLabelPosition = xlTickLabelPositionNone
                .HasMajorGridlines = True
                .MajorGridlines.Format.Line.Visible = msoTrue
                .MajorGridlines.Format.Line.Weight = 0.5
                If indice = 2 Then
                    .MajorGridlines.Format.Line.ForeColor.RGB = RGB(140, 140, 140)
                Else
                    .MajorGridlines.Format.Line.ForeColor.RGB = RGB(0, 0, 0)
                End If
                .Format.Line.ForeColor.RGB = RGB(0, 0, 0)
                .MaximumScaleIsAuto = True
                .MinimumScaleIsAuto = True
                ' Reserva espaco visual para as caixas dos rotulos externos.
                If menor >= 0 And maior > 0 Then
                    .MinimumScale = 0
                    .MaximumScale = maior * 1.2
                End If
            End With
            With .Axes(xlCategory)
                .TickLabels.Font.name = "Calibri"
                .TickLabels.Font.Size = 9
                .TickLabels.Font.Color = RGB(0, 0, 0)
                .HasMajorGridlines = False
                .Format.Line.ForeColor.RGB = RGB(0, 0, 0)
            End With
        End If
    End With
End Sub

' Mantem o tamanho geral escolhido e uniformiza apenas o alinhamento.
Private Sub GP_AlinharConjunto(ByVal p As Worksheet)

    Dim fundo As Shape
    Dim g1 As ChartObject
    Dim g2 As ChartObject
    Dim g3 As ChartObject
    Dim largura As Double
    Dim altura As Double
    Dim recuo As Double

    Set fundo = p.Shapes("GP_FundoPainel")
    Set g1 = p.ChartObjects("GP_Grafico1")
    Set g2 = p.ChartObjects("GP_Grafico2")
    Set g3 = p.ChartObjects("GP_Grafico3")

    recuo = Application.Max(GP_CidadeRecuo(p), GP_VendedorRecuo(p))
    largura = (fundo.width - recuo) / 2
    altura = fundo.Height / 2

    With g1
        .Left = fundo.Left + recuo
        .Top = fundo.Top
        .width = largura
        .Height = altura
    End With

    With g2
        .Left = fundo.Left + recuo + largura
        .Top = fundo.Top
        .width = largura
        .Height = altura
    End With

    With g3
        .Left = fundo.Left + recuo
        .Top = fundo.Top + altura
        .width = fundo.width - recuo
        .Height = altura
    End With

    fundo.ZOrder msoSendToBack

End Sub

Private Sub GP_AjustarTemplatePainel(ByVal p As Worksheet)

    Dim fundo As Shape
    Dim figura As Shape
    Dim g As ChartObject
    Dim esquerda As Double, topo As Double
    Dim direita As Double, base As Double
    Dim encontrou As Boolean

    For Each figura In p.Shapes
        If figura.name = "GP_FundoPainel" Then
            Set fundo = figura
            Exit For
        End If
    Next figura

    If fundo Is Nothing Then

        For Each g In p.ChartObjects

            If Not encontrou Then
                esquerda = g.Left
                topo = g.Top
                direita = g.Left + g.width
                base = g.Top + g.Height
                encontrou = True
            Else
                If g.Left < esquerda Then esquerda = g.Left
                If g.Top < topo Then topo = g.Top
                If g.Left + g.width > direita Then direita = g.Left + g.width
                If g.Top + g.Height > base Then base = g.Top + g.Height
            End If

        Next g

        If Not encontrou Then Exit Sub

        Set fundo = p.Shapes.AddShape(msoShapeRectangle, _
            esquerda, topo, direita - esquerda, base - topo)

        fundo.name = "GP_FundoPainel"

    End If

    With fundo
        .AutoShapeType = msoShapeRectangle
        .Fill.Solid
        .Fill.ForeColor.RGB = RGB(166, 166, 166)
        .Line.Visible = msoFalse
        .ZOrder msoSendToBack
    End With

End Sub
