Option Explicit
Option Compare Binary

' Export and import of the definitions as a workbook without macros (docs/v2段階6計画.md
' sections 3 and 4). A table travels as an "image": Array(sheet, table, header address,
' header names, values), values being a 1-based 2D array or Empty for no rows.

' Every definition table, "Sheet Table". Export, import and CopilotGuide go by this list.
Public Const DefinitionTables As String = "Settings SceneSettings|Hierarchy GameObjects|Prefabs Types|Prefabs Defaults|Components Schema|Components Overrides|Assets Sprites|Assets Audio|Assets Tiles|Animation Clips|UI Labels|UI HUD|UI Dialogues|UI Choices|Scripts Rules|Scripts Conditions|Variables GameVariables|Input Bindings"
Private Const DefinitionSheets As String = "Settings|Hierarchy|Prefabs|Components|Assets|Animation|UI|Scripts|Variables|Input"

Private importFault As Long        ' tests: fail after writing this many tables, 0 = never

Public Sub ExportProject(ByVal path As String)
    On Error GoTo problem
    Require Not playing, "プレイ中は書き出せません。Stop してから書き出してください"
    WriteCopilotGuide
    SaveDefinitions path
    ShowStatus "書き出しました：" & path
    Exit Sub
problem:
    ReportError Err.Description
End Sub

Public Sub ImportTemplate(ByVal name As String)
    ImportProject ThisWorkbook.Path & "\templates\" & name & ".xlsx"
End Sub

' Check the whole source first; write only if it passes, after a backup. A failure while
' writing or validating puts every table and map back as it was.
Public Sub ImportProject(ByVal path As String)
    Dim book As Workbook, incoming As Collection, saved As Collection, backup As String
    Dim phase As Long, reason As String, events As Boolean, alerts As Boolean, updating As Boolean
    events = Application.EnableEvents
    alerts = Application.DisplayAlerts
    updating = Application.ScreenUpdating
    On Error GoTo problem
    Require Not playing, "プレイ中は読み込めません。Stop してから読み込んでください"
    Require Len(path) > 0, "読み込むファイルを選んでください"
    Require LCase$(Right$(path, 5)) = ".xlsx", "読み込めるのは .xlsx のファイルだけです：" & path
    Require Len(Dir$(path)) > 0, "ファイルがありません：" & path
    Application.EnableEvents = False
    Set book = OpenSource(path)
    phase = 1
    Require book.FileFormat = 51, "マクロなしの Excel ブック（.xlsx）ではありません"
    Set SourceBook = book
    LoadProject
    Set incoming = ReadImages(book, True)
    Set SourceBook = Nothing
    CloseSource book
    Set book = Nothing
    phase = 2
    CheckMapSheets incoming
    backup = BackupPath()
    SaveDefinitions backup
    Set saved = ReadImages(ThisWorkbook, False)
    phase = 3
    WriteImages incoming, True
    LoadProject
    Application.EnableEvents = events
    ' What the Inspector showed belongs to the old definitions.
    ClearInspectorView
    RefreshHome
    ShowStatus "検証 OK    /    読み込みました（バックアップ：" & backup & "）    /    " & ProjectSummary()
    Exit Sub
problem:
    reason = Err.Description
    ' Resume ends the error, so the cleanup's own errors are skipped instead of escaping.
    Resume recover
recover:
    On Error Resume Next
    Set SourceBook = Nothing
    If Not book Is Nothing Then CloseSource book
    If phase = 1 Then reason = "読み込むブックの " & reason
    If phase = 3 Then
        If RestoreImages(saved) Then
            reason = "読み込みに失敗したので元に戻しました：" & reason
        Else
            reason = "読み込みに失敗し、元にも戻せませんでした。バックアップ（" & backup & "）を読み込んでください：" & reason
        End If
    End If
    ' The dictionaries may hold the source's tables: load this workbook's again.
    LoadProject
    Application.EnableEvents = events
    Application.DisplayAlerts = alerts
    Application.ScreenUpdating = updating
    RefreshHome
    FailAddress = ""
    On Error GoTo 0
    ReportError reason
End Sub

' Writes the saved images back and checks them; False if either fails.
Private Function RestoreImages(ByVal saved As Collection) As Boolean
    On Error GoTo failed
    WriteImages saved, False
    LoadProject
    RestoreImages = True
    Exit Function
failed:
    RestoreImages = False
End Function

' A Map_ sheet without its own table is not the engine's, so it is neither saved nor
' replaced: an incoming map of the same name is refused before anything is written. So is
' one whose table name is taken elsewhere, as table names are unique in a workbook.
Private Sub CheckMapSheets(ByVal incoming As Collection)
    Dim image As Variant, sh As Worksheet, tbl As ListObject
    For Each image In incoming
        If IsMapSheet(image(0)) Then
            Set sh = Nothing
            On Error Resume Next
            Set sh = ThisWorkbook.Worksheets(image(0))
            On Error GoTo 0
            If Not sh Is Nothing Then Require HasOwnTable(sh), "このブックの " & sh.Name & " シートには同じ名前の表がないので、地図を置き換えられません。シートの名前を変えるか消してください"
            For Each sh In ThisWorkbook.Worksheets
                For Each tbl In sh.ListObjects
                    If StrComp(tbl.Name, image(1), vbTextCompare) = 0 And StrComp(tbl.Name, sh.Name, vbTextCompare) <> 0 Then
                        Require False, "このブックの " & sh.Name & " シートに " & tbl.Name & " という表があるので、地図を作れません。表の名前を変えてください"
                    End If
                Next
            Next
        End If
    Next
End Sub

' Map sheets are found as Excel finds sheets, without regard to case.
Private Function IsMapSheet(ByVal sheetName As String) As Boolean
    IsMapSheet = StrComp(Left$(sheetName, 4), "Map_", vbTextCompare) = 0
End Function

' For tests: make the next imports fail after writing n tables and maps (0 to stop). The
' maps are written last, after the old ones are deleted.
Public Sub SetImportFault(ByVal n As Long)
    importFault = n
End Sub

' For tests: every value of every definition table and map, with its type, as one string.
Public Function DefinitionHash() As String
    Dim image As Variant, r As Long, c As Long, text As String, v As Variant
    For Each image In ReadImages(ThisWorkbook, False)
        text = text & "#" & image(0) & "!" & image(1) & "@" & image(2) & ":" & Join(image(3), ",") & vbLf
        If Not IsEmpty(image(4)) Then
            For r = 1 To UBound(image(4), 1)
                For c = 1 To UBound(image(4), 2)
                    v = image(4)(r, c)
                    text = text & TypeName(v) & "=" & CStr(v) & vbTab
                Next
                text = text & vbLf
            Next
        End If
    Next
    DefinitionHash = text
End Function

' --- Writing a workbook --------------------------------------------------------------------

' The definition sheets, the maps and CopilotGuide, copied one by one (Excel cannot copy a
' group of sheets that holds tables), then stripped of shapes and formulas.
Private Sub SaveDefinitions(ByVal path As String)
    Dim book As Workbook, sh As Variant, i As Long, count As Long
    Dim alerts As Boolean, updating As Boolean, events As Boolean, number As Long, description As String
    Require LCase$(Right$(path, 5)) = ".xlsx", "書き出し先は .xlsx のファイルにしてください"
    alerts = Application.DisplayAlerts
    updating = Application.ScreenUpdating
    events = Application.EnableEvents
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo failed
    For Each sh In ExportedSheets()
        If book Is Nothing Then
            count = Workbooks.Count
            sh.Copy
            Require Workbooks.Count = count + 1, "書き出し用のブックを作れませんでした"
            Set book = Workbooks(Workbooks.Count)
        Else
            sh.Copy After:=book.Worksheets(book.Worksheets.Count)
        End If
    Next
    For Each sh In book.Worksheets
        ' A selected cell with a drop-down list carries a hidden "Drop Down" shape that
        ' Excel makes again on save; with A1 selected there is none.
        sh.Visible = -1
        sh.Activate
        sh.Range("A1").Select
        For i = sh.Shapes.Count To 1 Step -1
            sh.Shapes(i).Delete
        Next
        FreezeFormulas sh
    Next
    DropReferences book
    book.Worksheets(1).Activate
    ' No author or last editor: the file is meant to be passed on (and templates/ is shared).
    book.RemovePersonalInformation = True
    book.SaveAs path, 51
    GoTo cleanup
failed:
    number = Err.Number
    description = Err.Description
    Resume cleanup
cleanup:
    On Error Resume Next
    If Not book Is Nothing Then book.Close False
    ThisWorkbook.Activate
    Application.DisplayAlerts = alerts
    Application.ScreenUpdating = updating
    Application.EnableEvents = events
    On Error GoTo 0
    If number <> 0 Then Err.Raise number, , description
End Sub

Private Function ExportedSheets() As Collection
    Dim name As Variant, sh As Worksheet
    Set ExportedSheets = New Collection
    For Each name In Split(DefinitionSheets, "|")
        ExportedSheets.Add ThisWorkbook.Worksheets(CStr(name))
    Next
    For Each sh In ThisWorkbook.Worksheets
        If IsMapSheet(sh.Name) Then
            If HasOwnTable(sh) Then ExportedSheets.Add sh
        End If
    Next
    ExportedSheets.Add ThisWorkbook.Worksheets("CopilotGuide")
End Function

' Names and links copied with the sheets could point back at this workbook; the
' definitions need neither.
Private Sub DropReferences(ByVal book As Workbook)
    Dim i As Long, links As Variant, link As Variant
    On Error Resume Next
    For i = book.Names.Count To 1 Step -1
        book.Names(i).Delete
    Next
    links = book.LinkSources(1)
    If Not IsEmpty(links) Then
        For Each link In links
            book.BreakLink link, 1
        Next
    End If
    On Error GoTo 0
    Require IsEmpty(book.LinkSources(1)), "書き出すブックから、ほかのブックへのリンクを外せませんでした"
End Sub

Private Sub FreezeFormulas(ByVal sh As Worksheet)
    Dim cells As Range, cell As Range, v As Variant, whole As Range
    On Error Resume Next
    Set cells = sh.UsedRange.SpecialCells(-4123)
    On Error GoTo 0
    If cells Is Nothing Then Exit Sub
    For Each cell In cells
        ' An array formula, or one that spills, is replaced as a whole.
        Set whole = Nothing
        If cell.HasArray Then Set whole = cell.CurrentArray
        On Error Resume Next
        If whole Is Nothing Then If cell.HasSpill Then Set whole = cell.SpillingToRange
        On Error GoTo 0
        If whole Is Nothing Then
            v = cell.Value2
            If VarType(v) = vbString Then cell.NumberFormat = "@"
            cell.Value2 = v
        Else
            v = whole.Value2
            whole.Value2 = v
        End If
    Next
End Sub

Private Function BackupPath() As String
    Dim folder As String
    Dim stem As String, n As Long
    folder = Environ$("TEMP") & "\ExcelEngine"
    If Len(Dir$(folder, vbDirectory)) = 0 Then MkDir folder
    stem = folder & "\backup-" & Format$(Now, "yyyymmdd-hhnnss")
    BackupPath = stem & ".xlsx"
    ' Two imports within a second keep both backups.
    Do While Len(Dir$(BackupPath)) > 0
        n = n + 1
        BackupPath = stem & "-" & n & ".xlsx"
    Loop
End Function

' --- Reading a workbook ----------------------------------------------------------------

' Opened read-only, with macros off, so a workbook that carries code cannot run it.
Private Function OpenSource(ByVal path As String) As Workbook
    Dim security As Long, updating As Boolean, other As Workbook
    ' Excel cannot open two workbooks of one name, and closing it here would lose its edits.
    For Each other In Workbooks
        Require StrComp(other.Name, Dir$(path), vbTextCompare) <> 0, "同じ名前のブック（" & other.Name & "）が開いています。閉じてから読み込んでください"
    Next
    updating = Application.ScreenUpdating
    security = Application.AutomationSecurity
    Application.ScreenUpdating = False
    Application.AutomationSecurity = 3
    On Error GoTo failed
    Set OpenSource = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Application.AutomationSecurity = security
    Application.ScreenUpdating = updating
    ThisWorkbook.Activate
    Exit Function
failed:
    Application.AutomationSecurity = security
    Application.ScreenUpdating = updating
    Require False, "Excel のブックとして開けません：" & path
End Function

Private Sub CloseSource(ByVal book As Workbook)
    book.Close False
    ThisWorkbook.Activate
End Sub

' Every definition table but Schema, then the maps. From a source being imported, the map
' of each of its scenes, found as LoadMaps found it (Scenes holds them after LoadProject)
' and named Map_<SceneID>; from this workbook, each Map_ sheet with a table of its name.
Private Function ReadImages(ByVal book As Workbook, ByVal sceneMapsOnly As Boolean) As Collection
    Dim entry As Variant, parts As Variant, sh As Worksheet, key As Variant, image As Variant
    Set ReadImages = New Collection
    For Each entry In Split(DefinitionTables, "|")
        parts = Split(entry)
        If entry <> "Components Schema" Then ReadImages.Add ImageOf(book.Worksheets(parts(0)).ListObjects(parts(1)), False)
    Next
    If sceneMapsOnly Then
        For Each key In Scenes.Keys
            Set sh = Nothing
            On Error Resume Next
            Set sh = book.Worksheets("Map_" & key)
            On Error GoTo 0
            If Not sh Is Nothing Then
                image = ImageOf(sh.ListObjects("Map_" & key), True)
                image(0) = "Map_" & key
                image(1) = "Map_" & key
                ReadImages.Add image
            End If
        Next
    Else
        For Each sh In book.Worksheets
            If IsMapSheet(sh.Name) Then
                If HasOwnTable(sh) Then ReadImages.Add ImageOf(sh.ListObjects(sh.Name), True)
            End If
        Next
    End If
End Function

' Blank rows are left out of the tables, as the loaders skip them. A map keeps every row:
' an empty row is part of the map, which must have WorldH rows.
Private Function ImageOf(ByVal tbl As ListObject, ByVal keepBlankRows As Boolean) As Variant
    Dim names() As String, c As Long, r As Long, n As Long, data As Variant, kept As Variant
    ReDim names(0 To tbl.ListColumns.Count - 1)
    For c = 1 To tbl.ListColumns.Count
        names(c - 1) = tbl.ListColumns(c).Name
    Next
    If Not tbl.DataBodyRange Is Nothing Then
        If tbl.DataBodyRange.Cells.Count = 1 Then
            ReDim data(1 To 1, 1 To 1)
            data(1, 1) = tbl.DataBodyRange.Value2
        Else
            data = tbl.DataBodyRange.Value2
        End If
        If keepBlankRows Then
            kept = data
            n = 0
        Else
            For r = 1 To UBound(data, 1)
                If Not BlankRow(data, r) Then n = n + 1
            Next
        End If
        If n > 0 Then
            ReDim kept(1 To n, 1 To UBound(data, 2))
            n = 0
            For r = 1 To UBound(data, 1)
                If Not BlankRow(data, r) Then
                    n = n + 1
                    For c = 1 To UBound(data, 2)
                        kept(n, c) = data(r, c)
                    Next
                End If
            Next
        End If
    End If
    ImageOf = Array(tbl.Parent.Name, tbl.Name, tbl.HeaderRowRange.Cells(1, 1).Address(False, False), names, kept)
End Function

Private Function BlankRow(ByVal data As Variant, ByVal r As Long) As Boolean
    Dim c As Long
    For c = 1 To UBound(data, 2)
        If Not IsEmpty(data(r, c)) Then
            If VarType(data(r, c)) <> vbString Then Exit Function
            If Len(data(r, c)) > 0 Then Exit Function
        End If
    Next
    BlankRow = True
End Function

' --- Writing the tables -------------------------------------------------------------------

' Tables keep their place and are resized to the rows. The maps are replaced: every Map_
' sheet with its table goes, and each image makes a new sheet.
' The caller restores DisplayAlerts if a sheet cannot be deleted.
Private Sub WriteImages(ByVal images As Collection, ByVal faulty As Boolean)
    Dim image As Variant, written As Long, sh As Worksheet, i As Long, alerts As Boolean
    For Each image In images
        If Not IsMapSheet(image(0)) Then
            WriteTable ThisWorkbook.Worksheets(image(0)).ListObjects(image(1)), image(4)
            written = written + 1
            If faulty Then CheckFault written
        End If
    Next
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        Set sh = ThisWorkbook.Worksheets(i)
        If IsMapSheet(sh.Name) Then
            If HasOwnTable(sh) Then sh.Delete
        End If
    Next
    Application.DisplayAlerts = alerts
    For Each image In images
        If IsMapSheet(image(0)) Then
            AddMap image
            written = written + 1
            If faulty Then CheckFault written
        End If
    Next
End Sub

Private Sub CheckFault(ByVal written As Long)
    If importFault > 0 And written >= importFault Then Err.Raise vbObjectError + 120, , "テスト用の書き込みの失敗"
End Sub

Private Function HasOwnTable(ByVal sh As Worksheet) As Boolean
    Dim tbl As ListObject
    For Each tbl In sh.ListObjects
        If StrComp(tbl.Name, sh.Name, vbTextCompare) = 0 Then HasOwnTable = True
    Next
End Function

Private Sub WriteTable(ByVal tbl As ListObject, ByVal values As Variant)
    Dim rows As Long, body As Range, r As Long, c As Long
    ' A filter or a total row would keep the table from being resized.
    If Not tbl.AutoFilter Is Nothing Then
        If tbl.AutoFilter.FilterMode Then tbl.AutoFilter.ShowAllData
    End If
    If tbl.ShowTotals Then tbl.ShowTotals = False
    If Not tbl.DataBodyRange Is Nothing Then tbl.DataBodyRange.ClearContents
    If Not IsEmpty(values) Then rows = UBound(values, 1)
    ' A table with no rows keeps one blank row, as the build makes it.
    tbl.Resize tbl.HeaderRowRange.Resize(IIf(rows > 0, rows, 1) + 1)
    ' The cells under the header, not DataBodyRange: Excel may count the only row of an
    ' emptied table as its insert row and give no DataBodyRange.
    Set body = tbl.HeaderRowRange.Offset(1, 0).Resize(IIf(rows > 0, rows, 1))
    body.NumberFormat = "General"
    If rows = 0 Then Exit Sub
    ' Text stays text: in a General cell "001" would become 1 and "1/2" a date.
    For r = 1 To rows
        For c = 1 To UBound(values, 2)
            If VarType(values(r, c)) = vbString Then body.Cells(r, c).NumberFormat = "@"
        Next
    Next
    body.Value2 = values
End Sub

' A sheet made here is taken away again if the map cannot be finished, so a restore does
' not leave a Map_ sheet without its table.
Private Sub AddMap(ByVal image As Variant)
    Dim sh As Worksheet, top As Range, names As Variant, rows As Long, tbl As ListObject, c As Long
    Dim number As Long, description As String, alerts As Boolean
    Set sh = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    On Error GoTo failed
    sh.Name = image(0)
    names = image(3)
    Set top = sh.Range(image(2))
    For c = 0 To UBound(names)
        WriteText top.Offset(0, c), CStr(names(c))
    Next
    If Not IsEmpty(image(4)) Then rows = UBound(image(4), 1)
    Set tbl = sh.ListObjects.Add(1, top.Resize(IIf(rows > 0, rows, 1) + 1, UBound(names) + 1), , 1)
    tbl.Name = image(1)
    On Error Resume Next
    tbl.TableStyle = "EngineDark"
    On Error GoTo 0
    tbl.ShowAutoFilter = False
    WriteTable tbl, image(4)
    Exit Sub
failed:
    number = Err.Number
    description = Err.Description
    Resume remove
remove:
    On Error Resume Next
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    sh.Delete
    Application.DisplayAlerts = alerts
    On Error GoTo 0
    Err.Raise number, , description
End Sub
