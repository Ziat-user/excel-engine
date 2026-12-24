Option Explicit
Option Compare Binary

' Address ("Sheet!A1") of the cell the last validation error refers to. ReportError selects it.
Public FailAddress As String
' The workbook the definition tables are read from while ImportProject checks it; Nothing
' for this workbook. Components!Schema is part of the engine and always comes from here.
Public SourceBook As Workbook

' Theme colors as BGR longs, matching scripts/build.ps1.
Public Const ColorChrome As Long = &HEFF2EE
Public Const ColorCard As Long = &HFFFFFF
Public Const ColorRaised As Long = &HE8EEE4
Public Const ColorEdge As Long = &HA6B09F
Public Const ColorInk As Long = &H1A2015
Public Const ColorMuted As Long = &H525A4C
Public Const ColorGo As Long = &H417C10
' A solid tile without a Sprite, so a wall is never invisible.
Public Const ColorTile As Long = &H564E4A

Public Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
End Function

Public Sub Require(ByVal ok As Boolean, ByVal message As String)
    If Not ok Then Err.Raise vbObjectError + 101, , message
End Sub

' Raise an error that names one cell of a definition row: row("@" & column) holds its address.
Public Sub RequireAt(ByVal ok As Boolean, ByVal row As Object, ByVal column As String, ByVal message As String)
    If ok Then Exit Sub
    FailAddress = row("@" & column)
    Err.Raise vbObjectError + 102, , FailAddress & " " & message
End Sub

' IDs, tags and names in commands: an ASCII letter, then letters, digits or underscores.
Public Function IsIdentifier(ByVal value As Variant) As Boolean
    Dim i As Long, ch As String
    If VarType(value) <> vbString Then Exit Function
    If Len(value) = 0 Or Len(value) > 64 Then Exit Function
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        If Not (ch Like "[A-Za-z]" Or (i > 1 And (ch Like "[0-9]" Or ch = "_"))) Then Exit Function
    Next
    IsIdentifier = True
End Function

' A file path written in a table: absolute if it starts with a drive or "\\", otherwise
' relative to the workbook's folder. "" stays "".
Public Function AssetPath(ByVal text As String) As String
    text = Replace(text, "/", "\")
    If Len(text) = 0 Then Exit Function
    If Mid$(text, 2, 1) = ":" Or Left$(text, 2) = "\\" Then AssetPath = text Else AssetPath = ThisWorkbook.Path & "\" & text
End Function

Public Function IsOneOf(ByVal value As Variant, ByVal options As String) As Boolean
    Dim item As Variant
    If VarType(value) <> vbString Then Exit Function
    For Each item In Split(options, "|")
        If item = value Then
            IsOneOf = True
            Exit Function
        End If
    Next
End Function

' Read a table whose header row must equal the space separated names. Blank rows are skipped.
' Each row is a Dictionary of column -> value, "@" & column -> cell address, "@" -> first cell.
Public Function RowsOf(ByVal sheetName As String, ByVal tableName As String, ByVal headers As String) As Collection
    Dim tbl As ListObject, names As Variant, data As Variant
    Dim body As Range, r As Long, c As Long, row As Object, blank As Boolean, mixed As Boolean, anyFormula As Variant
    Set RowsOf = New Collection
    Set tbl = TableOf(sheetName, tableName, headers)
    names = Split(headers)
    Set body = tbl.DataBodyRange
    If body Is Nothing Then Exit Function
    ' A single cell gives a scalar, not an array.
    If body.Cells.Count = 1 Then
        ReDim data(1 To 1, 1 To 1)
        data(1, 1) = body.Value2
    Else
        data = body.Value2
    End If
    ' HasFormula is True, False, or Null when only some cells hold formulas.
    anyFormula = body.HasFormula
    If IsNull(anyFormula) Then mixed = True Else mixed = anyFormula
    For r = 1 To UBound(data, 1)
        blank = True
        For c = 1 To UBound(data, 2)
            ' A zero-length string (from a pasted ="" or a lone apostrophe) counts as blank.
            If VarType(data(r, c)) = vbString Then
                If Len(data(r, c)) = 0 Then data(r, c) = Empty
            End If
            If Not IsEmpty(data(r, c)) Then blank = False
        Next
        If Not blank Then
            Set row = Dict()
            row.Add "@", sheetName & "!" & body.Cells(r, 1).Address(False, False)
            For c = 1 To UBound(data, 2)
                row.Add names(c - 1), data(r, c)
                row.Add "@" & names(c - 1), sheetName & "!" & body.Cells(r, c).Address(False, False)
                If mixed Then RequireAt Not body.Cells(r, c).HasFormula, row, names(c - 1), "数式は使えません。値を入力してください"
                RequireAt Not IsError(data(r, c)), row, names(c - 1), "エラー値は使えません"
            Next
            RowsOf.Add row
        End If
    Next
End Function

' The table, after checking that its header row equals the space separated names.
Public Function TableOf(ByVal sheetName As String, ByVal tableName As String, ByVal headers As String) As ListObject
    Dim sh As Worksheet, tbl As ListObject, names As Variant, c As Long
    On Error Resume Next
    Set sh = BookFor(sheetName, tableName).Worksheets(sheetName)
    If Not sh Is Nothing Then Set tbl = sh.ListObjects(tableName)
    On Error GoTo 0
    Require Not tbl Is Nothing, sheetName & " シートに " & tableName & " テーブルがありません"
    Require tbl.ShowHeaders, sheetName & " の " & tableName & " は見出し行を表示してください"
    names = Split(headers)
    If tbl.ListColumns.Count <> UBound(names) + 1 Then
        FailAddress = sheetName & "!" & tbl.HeaderRowRange.Cells(1, 1).Address(False, False)
        Require False, FailAddress & " " & tableName & " の列は " & Replace(headers, " ", ", ") & " です"
    End If
    For c = 1 To tbl.ListColumns.Count
        If tbl.ListColumns(c).Name <> names(c - 1) Then
            FailAddress = sheetName & "!" & tbl.HeaderRowRange.Cells(1, c).Address(False, False)
            Require False, FailAddress & " 列名を " & names(c - 1) & " に戻してください"
        End If
    Next
    Set TableOf = tbl
End Function

Public Function BookFor(ByVal sheetName As String, ByVal tableName As String) As Workbook
    If SourceBook Is Nothing Or (sheetName = "Components" And tableName = "Schema") Then
        Set BookFor = ThisWorkbook
    Else
        Set BookFor = SourceBook
    End If
End Function

' Write table text into a cell as text: in a General cell a value such as "=1+1" would
' become a formula, which the tables forbid.
Public Sub WriteText(ByVal target As Range, ByVal text As String)
    target.NumberFormat = "@"
    target.Value2 = text
End Sub

' WriteText, but a plain number goes in as a number, which Excel does not mark as a mistake.
' The mark itself cannot be switched off on a protected sheet.
Public Sub WriteShown(ByVal target As Range, ByVal text As String)
    If Len(text) <= 10 And CStr(Val(text)) = text Then
        target.NumberFormat = "General"
        target.Value2 = CDbl(text)
    Else
        WriteText target, text
    End If
End Sub

' Shape names and MCI aliases ignore case, so IDs used for them must differ in more than case.
Public Sub ClaimID(ByVal seen As Object, ByVal row As Object, ByVal column As String)
    RequireAt Not seen.Exists(LCase$(row(column))), row, column, column & " が重複しています（大文字・小文字だけの違いも不可）"
    seen.Add LCase$(row(column)), True
End Sub

Public Function IdField(ByVal row As Object, ByVal column As String, Optional ByVal required As Boolean = True) As String
    If IsEmpty(row(column)) And Not required Then Exit Function
    RequireAt IsIdentifier(row(column)), row, column, column & " は英字で始まる半角英数字と _ で指定してください"
    IdField = row(column)
End Function

' Text columns accept numbers too; the row keeps the value as text from then on.
Public Function TextField(ByVal row As Object, ByVal column As String, Optional ByVal required As Boolean = False) As String
    Dim v As Variant
    v = row(column)
    RequireAt VarType(v) <> vbBoolean, row, column, column & " は文字列で指定してください"
    If Not IsEmpty(v) Then
        TextField = CStr(v)
        row(column) = TextField
    End If
    RequireAt Not required Or Len(Trim$(TextField)) > 0, row, column, column & " を入力してください"
End Function

Public Function NumberField(ByVal row As Object, ByVal column As String, ByVal low As Double, ByVal high As Double, Optional ByVal whole As Boolean = False) As Double
    Dim v As Variant
    v = row(column)
    RequireAt VarType(v) = vbDouble, row, column, column & " は数値で指定してください"
    RequireAt v >= low And v <= high, row, column, column & " は " & low & "～" & high & " で指定してください"
    RequireAt Not whole Or v = Fix(v), row, column, column & " は整数で指定してください"
    NumberField = v
End Function

' A blank cell takes the fallback; anything else must be a number in range.
Public Function NumberOr(ByVal row As Object, ByVal column As String, ByVal fallback As Double, ByVal low As Double, ByVal high As Double, Optional ByVal whole As Boolean = False) As Double
    If IsEmpty(row(column)) Then
        NumberOr = fallback
    Else
        NumberOr = NumberField(row, column, low, high, whole)
    End If
End Function

Public Function BoolField(ByVal row As Object, ByVal column As String) As Boolean
    RequireAt VarType(row(column)) = vbBoolean, row, column, column & " は TRUE か FALSE で指定してください"
    BoolField = row(column)
End Function

Public Function ChoiceField(ByVal row As Object, ByVal column As String, ByVal options As String) As String
    RequireAt IsOneOf(row(column), options), row, column, column & " は " & Replace(options, "|", " / ") & " のいずれかです"
    ChoiceField = row(column)
End Function

Public Function RgbOf(ByVal row As Object, ByVal prefix As String) As Long
    RgbOf = RGB(NumberField(row, prefix & "Red", 0, 255, True), NumberField(row, prefix & "Green", 0, 255, True), NumberField(row, prefix & "Blue", 0, 255, True))
End Function

' A new table keeps one blank row; fill that before adding more.
Public Function AppendRow(ByVal tbl As ListObject) As Range
    If tbl.ListRows.Count = 1 Then
        If Application.WorksheetFunction.CountA(tbl.DataBodyRange) = 0 Then
            Set AppendRow = tbl.DataBodyRange
            Exit Function
        End If
    End If
    Set AppendRow = tbl.ListRows.Add.Range
End Function

' Dark or white text, whichever reads better on the color.
Public Function InkOn(ByVal color As Long) As Long
    If (color And 255) * 0.3 + (color \ 256 And 255) * 0.59 + (color \ 65536 And 255) * 0.11 < 128 Then InkOn = vbWhite Else InkOn = ColorInk
End Function

' ColorRaised is a plain button: white with an ink outline.
Public Function AddButton(ByVal sh As Worksheet, ByVal area As Range, ByVal caption As String, ByVal macro As String, ByVal fillColor As Long) As Shape
    Dim shp As Shape
    Set shp = sh.Shapes.AddShape(5, area.Left, area.Top, area.Width, area.Height)
    shp.Adjustments.Item(1) = 0
    shp.Fill.ForeColor.RGB = IIf(fillColor = ColorRaised, ColorCard, fillColor)
    If fillColor = ColorRaised Then
        shp.Line.ForeColor.RGB = ColorInk
        shp.Line.Weight = 0.75
    Else
        shp.Line.Visible = False
    End If
    ' TextFrame2 has no 255-character limit.
    shp.TextFrame2.TextRange.Text = caption
    With shp.TextFrame2.TextRange.Font
        .Bold = True
        .Size = 10
        .Name = "Segoe UI"
        .NameFarEast = "Yu Gothic UI"
        .Fill.ForeColor.RGB = IIf(fillColor = ColorRaised, ColorInk, vbWhite)
    End With
    shp.TextFrame.HorizontalAlignment = -4108
    shp.TextFrame.VerticalAlignment = -4108
    shp.OnAction = macro
    Set AddButton = shp
End Function

' A short fingerprint of a long text, to tell whether something changed.
Public Function Checksum(ByVal text As String) As String
    Dim i As Long, a As Double, b As Double, code As Long
    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1))
        If code < 0 Then code = code + 65536
        a = a * 31 + code
        a = a - Int(a / 2147483647#) * 2147483647#
        b = b * 131 + code
        b = b - Int(b / 1000000007#) * 1000000007#
    Next
    Checksum = Len(text) & "." & a & "." & b
End Function
