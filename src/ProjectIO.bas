Option Explicit
Option Compare Binary

' Export and import of the definitions as a workbook without macros (docs/v2段階6計画.md
' sections 3 and 4). A table travels as an "image": Array(sheet, table, header address,
' header names, values), values being a 1-based 2D array or Empty for no rows.

' Every definition table, "Sheet Table". Export, import and CopilotGuide go by this list.
Public Const DefinitionTables As String = "Settings SceneSettings|Hierarchy GameObjects|Prefabs Types|Prefabs Defaults|Components Schema|Components Overrides|Assets Sprites|Assets Audio|Assets Tiles|Animation Clips|UI Labels|UI HUD|UI Dialogues|UI Choices|Scripts Rules|Scripts Conditions|Variables GameVariables|Input Bindings"
Private Const DefinitionSheets As String = "Settings|Hierarchy|Prefabs|Components|Assets|Animation|UI|Scripts|Variables|Input"

Private importFault As Long        ' tests: fail after writing this many tables, 0 = never
' While a part is imported: the maps ("map_<scene>") and "functions" that may be written.
' Nothing writes them all. The rest of the workbook is left as it is, even when restoring.
Private writeScope As Object
' Tables whose rows belong to a scene, by the column that says which.
Private Const SceneTables As String = "Settings SceneSettings|UI Labels|UI HUD|Input Bindings|Scripts Rules|Hierarchy GameObjects|Scripts Conditions|Components Overrides"
' The tables a table part is made of.
Private Const TableParts As String = "Prefabs=Prefabs Types,Prefabs Defaults|Sprites=Assets Sprites|Audio=Assets Audio|Tiles=Assets Tiles|Clips=Animation Clips|Dialogues=UI Dialogues,UI Choices|Variables=Variables GameVariables|Functions=Functions Functions"
' Home holds the list from K3 and, in a hidden column, the file and the stamps it was made with.
Private Const PartsTop As Long = 5
' Right of the last template on Home (scripts/home.ps1).
Private Const PartsColumn As Long = 75
Private Const PartsStore As Long = 90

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
    ImportWith path, ""
End Sub

' Only the scenes and tables named in units, "Scene:Cave|Table:Prefabs" (docs/段階11計画.md
' section 4). The rest of the definitions stays; the result is checked as a whole.
Public Sub ImportParts(ByVal path As String, ByVal units As String)
    If Len(units) = 0 Then
        ReportError "取り込むシーンか表を選んでください"
        Exit Sub
    End If
    ImportWith path, units
End Sub

' units "" imports everything.
Private Sub ImportWith(ByVal path As String, ByVal units As String)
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
    Set saved = ReadImages(ThisWorkbook, False)
    If Len(units) > 0 Then
        Set incoming = MergeImages(saved, incoming, units)
        Set writeScope = PartScope(units)
    End If
    CheckMapSheets incoming
    backup = BackupPath()
    SaveDefinitions backup
    phase = 3
    WriteImages incoming, True
    Set writeScope = Nothing
    LoadProject
    Application.EnableEvents = events
    ' What the Inspector showed belongs to the old definitions.
    ClearInspectorView
    ClearPartsList
    RefreshHome
    If Len(units) > 0 Then
        ShowStatus "検証 OK    /    一部を読み込みました（" & Replace(units, "|", "、") & "。バックアップ：" & backup & "）    /    " & ProjectSummary()
    Else
        ShowStatus "検証 OK    /    読み込みました（バックアップ：" & backup & "）    /    " & ProjectSummary()
    End If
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
        ' The restore writes back what the import wrote, under the same scope.
        If RestoreImages(saved) Then
            reason = "読み込みに失敗したので元に戻しました：" & reason
        Else
            reason = "読み込みに失敗し、元にも戻せませんでした。バックアップ（" & backup & "）を読み込んでください：" & reason
        End If
    End If
    Set writeScope = Nothing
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

' --- Parts: scenes and tables (docs/段階11計画.md section 4) -----------------------------------

Private Function FindImage(ByVal images As Collection, ByVal sheetName As String, ByVal tableName As String) As Variant
    Dim image As Variant
    For Each image In images
        If image(0) = sheetName And image(1) = tableName Then
            FindImage = image
            Exit Function
        End If
    Next
End Function

Private Function ColumnOf(ByVal image As Variant, ByVal name As String) As Long
    Dim c As Long
    For c = 0 To UBound(image(3))
        If image(3)(c) = name Then ColumnOf = c + 1
    Next
End Function

' The IDs (column idColumn) of the rows of an image whose SceneID is one of scenes, each
' with its scene.
Private Function IdsOfScenes(ByVal image As Variant, ByVal idColumn As String, ByVal scenes As Object) As Object
    Dim r As Long, sc As Long, ic As Long, ids As Object, scene As String
    ' A function's own name with arguments would call it again, so the set is built aside.
    Set ids = Dict()
    Set IdsOfScenes = ids
    If IsEmpty(image) Then Exit Function
    If IsEmpty(image(4)) Then Exit Function
    sc = ColumnOf(image, "SceneID")
    ic = ColumnOf(image, idColumn)
    For r = 1 To UBound(image(4), 1)
        scene = CStr(image(4)(r, sc))
        If scenes.Exists(scene) Then ids(CStr(image(4)(r, ic))) = scene
    Next
End Function

' Which rows of a table image belong to the scenes: Array(key column, key -> scene).
Private Function SceneKeys(ByVal images As Collection, ByVal entry As String, ByVal scenes As Object) As Variant
    Select Case entry
        Case "Scripts Conditions": SceneKeys = Array("RuleID", IdsOfScenes(FindImage(images, "Scripts", "Rules"), "RuleID", scenes))
        Case "Components Overrides": SceneKeys = Array("ObjectID", IdsOfScenes(FindImage(images, "Hierarchy", "GameObjects"), "ID", scenes))
        Case Else: SceneKeys = Array("SceneID", scenes)
    End Select
End Function

Private Function PartOfTable(ByVal entry As String) As String
    Dim part As Variant, pieces As Variant, t As Variant
    For Each part In Split(TableParts, "|")
        pieces = Split(part, "=")
        For Each t In Split(pieces(1), ",")
            If t = entry Then PartOfTable = pieces(0)
        Next
    Next
End Function

' The current images with the chosen parts taken from incoming. Each scene's rows go where
' that scene's first row was (a new scene's at the end); its map is replaced; a scene the
' source lacks loses its rows. A scene must be in one of the two books as written.
Private Function MergeImages(ByVal current As Collection, ByVal incoming As Collection, ByVal units As String) As Collection
    Dim scenes As Object, mapScenes As Object, tables As Object, unit As Variant, parts As Variant, image As Variant, entry As String
    Dim inNow As Object, inSource As Object, other As Variant, part As String
    Set scenes = Dict()
    Set mapScenes = Dict()
    Set tables = Dict()
    Set inNow = ScenesOf(current)
    Set inSource = ScenesOf(incoming)
    For Each unit In Split(units, "|")
        parts = Split(unit, ":")
        Require UBound(parts) = 1, "取り込む単位は Scene:<SceneID> か Table:<表> です：" & unit
        If parts(0) = "Scene" Then
            Require inNow.Exists(parts(1)) Or inSource.Exists(parts(1)), "シーン " & parts(1) & " は、このブックにも読み込むブックにもありません（大文字・小文字も同じに書いてください）"
            scenes(parts(1)) = parts(1)
            mapScenes(LCase$(parts(1))) = True
        Else
            Require parts(0) = "Table" And InStr("|" & TableParts, "|" & parts(1) & "=") > 0, "取り込む単位は Scene:<SceneID> か Table:<表> です：" & unit
            tables(parts(1)) = True
        End If
    Next
    Set MergeImages = New Collection
    For Each image In current
        entry = image(0) & " " & image(1)
        If image(0) = "Functions" Then
            ' Written only when chosen (see writeScope).
            other = Empty
            If tables.Exists("Functions") Then other = FindImage(incoming, "Functions", "Functions")
            If IsEmpty(other) Then MergeImages.Add image Else MergeImages.Add other
        ElseIf IsMapSheet(image(0)) Then
            If Not mapScenes.Exists(LCase$(Mid$(image(0), 5))) Then MergeImages.Add image
        Else
            part = PartOfTable(entry)
            If Len(part) > 0 And tables.Exists(part) Then
                MergeImages.Add FindImage(incoming, image(0), image(1))
            ElseIf InStr("|" & SceneTables & "|", "|" & entry & "|") > 0 And scenes.Count > 0 Then
                MergeImages.Add MergedRows(image, FindImage(incoming, image(0), image(1)), SceneKeys(current, entry, scenes), SceneKeys(incoming, entry, scenes))
            Else
                MergeImages.Add image
            End If
        End If
    Next
    For Each image In incoming
        If IsMapSheet(image(0)) Then
            If mapScenes.Exists(LCase$(Mid$(image(0), 5))) Then MergeImages.Add image
        End If
    Next
End Function

' The rows of now outside fromNow's keys; each scene's rows from source (inside fromSource's
' keys) go where that scene's first row in now was, and a scene now lacks goes at the end.
Private Function MergedRows(ByVal now As Variant, ByVal source As Variant, ByVal fromNow As Variant, ByVal fromSource As Variant) As Variant
    Dim rows As Collection, groups As Object, order As Collection, done As Object, r As Long, c As Long, kc As Long
    Dim values As Variant, item As Variant, n As Long, scene As String, key As String
    Set rows = New Collection
    Set groups = Dict()
    Set order = New Collection
    Set done = Dict()
    If Not IsEmpty(source(4)) Then
        kc = ColumnOf(source, fromSource(0))
        For r = 1 To UBound(source(4), 1)
            key = CStr(source(4)(r, kc))
            If fromSource(1).Exists(key) Then
                scene = fromSource(1)(key)
                If Not groups.Exists(scene) Then
                    groups.Add scene, New Collection
                    order.Add scene
                End If
                groups(scene).Add RowOf(source(4), r)
            End If
        Next
    End If
    If Not IsEmpty(now(4)) Then
        kc = ColumnOf(now, fromNow(0))
        For r = 1 To UBound(now(4), 1)
            key = CStr(now(4)(r, kc))
            If fromNow(1).Exists(key) Then
                scene = fromNow(1)(key)
                If Not done.Exists(scene) Then
                    done.Add scene, True
                    If groups.Exists(scene) Then
                        For Each item In groups(scene)
                            rows.Add item
                        Next
                    End If
                End If
            Else
                rows.Add RowOf(now(4), r)
            End If
        Next
    End If
    For Each item In order
        If Not done.Exists(item) Then
            For Each values In groups(item)
                rows.Add values
            Next
        End If
    Next
    values = Empty
    If rows.Count > 0 Then
        ReDim values(1 To rows.Count, 1 To UBound(now(3)) + 1)
        For n = 1 To rows.Count
            For c = 1 To UBound(values, 2)
                values(n, c) = rows(n)(c)
            Next
        Next
    End If
    MergedRows = Array(now(0), now(1), now(2), now(3), values)
End Function

Private Function RowOf(ByVal values As Variant, ByVal r As Long) As Variant
    Dim c As Long, row() As Variant
    ReDim row(1 To UBound(values, 2))
    For c = 1 To UBound(values, 2)
        row(c) = values(r, c)
    Next
    RowOf = row
End Function

' Every row of a part as text, for comparing the two books.
Private Function PartRows(ByVal images As Collection, ByVal unit As String) As Collection
    Dim parts As Variant, scenes As Object, image As Variant, entry As String, keys As Variant, kc As Long, r As Long, part As String
    Set PartRows = New Collection
    parts = Split(unit, ":")
    Set scenes = Dict()
    scenes(parts(1)) = True
    For Each image In images
        entry = image(0) & " " & image(1)
        If parts(0) = "Scene" Then
            If IsMapSheet(image(0)) Then
                If LCase$(Mid$(image(0), 5)) = LCase$(parts(1)) Then AddRowTexts PartRows, image, "", Nothing
            ElseIf InStr("|" & SceneTables & "|", "|" & entry & "|") > 0 Then
                keys = SceneKeys(images, entry, scenes)
                AddRowTexts PartRows, image, keys(0), keys(1)
            End If
        Else
            If image(0) = "Functions" Then part = "Functions" Else part = PartOfTable(entry)
            If part = parts(1) Then
                AddRowTexts PartRows, image, "", Nothing
                If image(0) = "Functions" Then PartRows.Add "tables:" & Join(image(3), "|")
            End If
        End If
    Next
End Function

Private Sub AddRowTexts(ByVal out As Collection, ByVal image As Variant, ByVal keyColumn As String, ByVal keys As Object)
    Dim r As Long, c As Long, kc As Long, text As String, take As Boolean
    If IsEmpty(image(4)) Then Exit Sub
    If Len(keyColumn) > 0 Then kc = ColumnOf(image, keyColumn)
    For r = 1 To UBound(image(4), 1)
        take = (kc = 0)
        If Not take Then take = keys.Exists(CStr(image(4)(r, kc)))
        If take Then
            text = image(1) & ":"
            For c = 1 To UBound(image(4), 2)
                text = text & TypeName(image(4)(r, c)) & "=" & CStr(image(4)(r, c)) & vbTab
            Next
            out.Add text
        End If
    Next
End Sub

Private Function JoinRows(ByVal rows As Collection) As String
    Dim item As Variant
    For Each item In rows
        JoinRows = JoinRows & item & vbLf
    Next
End Function

' Rows in one and not the other, counted both ways.
Private Function RowsDiffer(ByVal a As Collection, ByVal b As Collection) As Long
    Dim counts As Object, item As Variant
    Set counts = Dict()
    For Each item In a
        counts(item) = counts(item) + 1
    Next
    For Each item In b
        If counts.Exists(item) Then
            If counts(item) > 0 Then
                counts(item) = counts(item) - 1
            Else
                RowsDiffer = RowsDiffer + 1
            End If
        Else
            RowsDiffer = RowsDiffer + 1
        End If
    Next
    For Each item In counts.Items
        RowsDiffer = RowsDiffer + item
    Next
End Function

' Compares the source with this workbook and writes the list of parts on Home.
Public Sub ListParts(ByVal path As String)
    Dim book As Workbook, incoming As Collection, current As Collection, units As Collection, unit As Variant
    Dim inNow As Object, inSource As Object, image As Variant, r As Long, sc As Long, key As Variant, home As Worksheet
    Dim status As String, take As Boolean, diff As Long, lines As Collection, data() As Variant, i As Long, reason As String, events As Boolean, mine As Collection, theirs As Collection
    events = Application.EnableEvents
    On Error GoTo problem
    Require Not playing, "プレイ中は読み込めません。Stop してから読み込んでください"
    Require LCase$(Right$(path, 5)) = ".xlsx", "読み込めるのは .xlsx のファイルだけです：" & path
    Require Len(Dir$(path)) > 0, "ファイルがありません：" & path
    Application.EnableEvents = False
    Set book = OpenSource(path)
    Require book.FileFormat = 51, "マクロなしの Excel ブック（.xlsx）ではありません"
    Set SourceBook = book
    On Error GoTo sourceProblem
    LoadProject
    Set incoming = ReadImages(book, True)
    On Error GoTo problem
    Set SourceBook = Nothing
    CloseSource book
    Set book = Nothing
    Set current = ReadImages(ThisWorkbook, False)
    Set inNow = ScenesOf(current)
    Set inSource = ScenesOf(incoming)
    Set units = New Collection
    For Each key In inNow.Keys
        units.Add "Scene:" & key
    Next
    For Each key In inSource.Keys
        If Not inNow.Exists(key) Then units.Add "Scene:" & key
    Next
    For Each unit In Split(TableParts, "|")
        key = Split(unit, "=")(0)
        If key <> "Functions" Or Not IsEmpty(FindImage(incoming, "Functions", "Functions")) Then units.Add "Table:" & key
    Next
    Set lines = New Collection
    For Each unit In units
        key = Split(unit, ":")(1)
        Set mine = PartRows(current, CStr(unit))
        Set theirs = PartRows(incoming, CStr(unit))
        diff = RowsDiffer(mine, theirs)
        If Left$(unit, 6) = "Scene:" And Not inNow.Exists(key) Then
            status = "新規"
            take = True
        ElseIf Left$(unit, 6) = "Scene:" And Not inSource.Exists(key) Then
            status = "削除"
            take = False
        ElseIf diff = 0 And JoinRows(mine) = JoinRows(theirs) Then
            status = "同じ"
            take = False
        ElseIf diff = 0 Then
            ' Order matters: the first row of equal keys wins a lookup, and the first scene starts the game.
            status = "変更あり（並び順）"
            take = True
        Else
            status = "変更あり（" & diff & " 行）"
            take = True
        End If
        lines.Add Array(IIf(Left$(unit, 6) = "Scene:", "シーン", "表"), key, status, take)
    Next
    ' This workbook may be broken where the source is to mend it: the list is made anyway.
    On Error Resume Next
    LoadProject
    FailAddress = ""
    On Error GoTo problem
    WritePartsList path, lines
    Application.EnableEvents = events
    ShowStatus "一部を読み込む：取り込む行を TRUE にして「選んだ分を取り込む」を押してください（" & Dir$(path) & "）"
    Exit Sub
sourceProblem:
    reason = "読み込むブックの " & Err.Description
    Resume recover
problem:
    reason = Err.Description
    Resume recover
recover:
    On Error Resume Next
    Set SourceBook = Nothing
    If Not book Is Nothing Then CloseSource book
    LoadProject
    Application.EnableEvents = events
    FailAddress = ""
    On Error GoTo 0
    ReportError reason
End Sub

' SceneIDs of a SceneSettings image, in table order.
Private Function ScenesOf(ByVal images As Collection) As Object
    Dim image As Variant, r As Long, c As Long, found As Object
    Set found = Dict()
    Set ScenesOf = found
    image = FindImage(images, "Settings", "SceneSettings")
    If IsEmpty(image(4)) Then Exit Function
    c = ColumnOf(image, "SceneID")
    For r = 1 To UBound(image(4), 1)
        found(CStr(image(4)(r, c))) = True
    Next
End Function

Private Sub WritePartsList(ByVal path As String, ByVal lines As Collection)
    Dim home As Worksheet, i As Long, c As Long, area As Range
    ClearPartsList
    Set home = ThisWorkbook.Worksheets("Home")
    With home.Cells(PartsTop - 2, PartsColumn).Resize(1, 4)
        .Merge
        WriteText .Cells(1, 1), "一部を読み込む    /    " & Dir$(path)
        .Font.Bold = True
        .Font.Size = 8
        .Font.Color = ColorMuted
    End With
    Set area = home.Cells(PartsTop - 1, PartsColumn).Resize(lines.Count + 1, 4)
    area.NumberFormat = "@"
    area.Font.Size = 8
    area.Rows(1).Value2 = Array("種類", "名前", "状態", "取り込む")
    area.Rows(1).Font.Bold = True
    area.Rows(1).Interior.Color = ColorRaised
    For i = 1 To lines.Count
        For c = 0 To 2
            area.Cells(i + 1, c + 1).Value2 = lines(i)(c)
        Next
        area.Cells(i + 1, 4).NumberFormat = "General"
        area.Cells(i + 1, 4).Value2 = lines(i)(3)
    Next
    area.Offset(1).Resize(lines.Count).Interior.Color = ColorCard
    With area.Columns(4).Offset(1).Resize(lines.Count)
        .Interior.Color = ColorRaised
        .Validation.Add 3, 1, 1, "TRUE,FALSE"
    End With
    AddButton(home, home.Cells(PartsTop - 1, PartsColumn + 5).Resize(2, 2), "選んだ分を取り込む", "ImportPartsFromHome", ColorGo).Name = "PartsImport"
    WriteText home.Cells(1, PartsStore), path
    WriteText home.Cells(2, PartsStore), FileStamp(path)
    WriteText home.Cells(3, PartsStore), Checksum(DefinitionHash())
    home.Columns(PartsStore).Hidden = True
    CentreHome
End Sub

Private Function FileStamp(ByVal path As String) As String
    On Error Resume Next
    FileStamp = Format$(FileDateTime(path), "yyyymmddhhnnss") & "." & FileLen(path)
End Function

Public Sub ClearPartsList()
    Dim home As Worksheet
    On Error Resume Next
    Set home = ThisWorkbook.Worksheets("Home")
    home.Shapes("PartsImport").Delete
    With home.Cells(PartsTop - 2, PartsColumn).Resize(200, 4)
        .UnMerge
        .Clear
        .Interior.Color = ColorCard
    End With
    home.Range(home.Cells(1, PartsStore), home.Cells(3, PartsStore)).ClearContents
    CentreHome
End Sub

' The rows of the list marked TRUE, after checking that neither side changed since.
Public Sub ImportCheckedParts()
    Dim home As Worksheet, path As String, units As String, r As Long, kind As String
    On Error GoTo problem
    Set home = ThisWorkbook.Worksheets("Home")
    path = CStr(home.Cells(1, PartsStore).Value2)
    Require Len(path) > 0, "先に「一部を読み込む」で .xlsx を選んでください"
    Require Len(Dir$(path)) > 0, "ファイルがありません：" & path
    Require CStr(home.Cells(2, PartsStore).Value2) = FileStamp(path) And CStr(home.Cells(3, PartsStore).Value2) = Checksum(DefinitionHash()), "一覧を作った後に .xlsx か今の定義が変わりました。もう一度「一部を読み込む」で選んでください"
    r = PartsTop
    Do While Len(CStr(home.Cells(r, PartsColumn).Value2)) > 0
        If home.Cells(r, PartsColumn + 3).Value2 = True Then
            If home.Cells(r, PartsColumn).Value2 = "シーン" Then kind = "Scene" Else kind = "Table"
            units = units & IIf(Len(units) > 0, "|", "") & kind & ":" & CStr(home.Cells(r, PartsColumn + 1).Value2)
        End If
        r = r + 1
    Loop
    Require Len(units) > 0, "取り込む行を TRUE にしてください"
    ImportParts path, units
    Exit Sub
problem:
    ReportError Err.Description
End Sub

' For tests: the list as "種類,名前,状態,取り込む|...".
Public Function PartsListText() As String
    Dim home As Worksheet, r As Long, c As Long, line As String
    Set home = ThisWorkbook.Worksheets("Home")
    r = PartsTop
    Do While Len(CStr(home.Cells(r, PartsColumn).Value2)) > 0
        line = ""
        For c = 0 To 3
            line = line & IIf(c > 0, ",", "") & CStr(home.Cells(r, PartsColumn + c).Value2)
        Next
        PartsListText = PartsListText & IIf(Len(PartsListText) > 0, "|", "") & line
        r = r + 1
    Loop
End Function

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
        ' Functions keeps its formulas: they are the calculation the author can edit.
        If sh.Name <> "Functions" Then FreezeFormulas sh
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
    ExportedSheets.Add ThisWorkbook.Worksheets("Functions")
    ExportedSheets.Add ThisWorkbook.Worksheets("CopilotGuide")
End Function

' Names and links copied with the sheets could point back at this workbook; the
' definitions need neither.
Private Sub DropReferences(ByVal book As Workbook)
    Dim i As Long, links As Variant, link As Variant
    On Error Resume Next
    ' A name for cells of Functions stays: its formulas may use it.
    For i = book.Names.Count To 1 Step -1
        If Not FunctionsName(book.Names(i).RefersTo) Then book.Names(i).Delete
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

Private Function FunctionsName(ByVal refersTo As String) As Boolean
    If InStr(refersTo, "[") > 0 Or InStr(refersTo, "#REF") > 0 Then Exit Function
    FunctionsName = Left$(refersTo, 11) = "=Functions!" Or Left$(refersTo, 13) = "='Functions'!"
End Function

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
    ' A source without a Functions sheet (stage 10 and before) leaves this workbook's alone.
    image = FunctionsImage(book)
    If Not IsEmpty(image) Then ReadImages.Add image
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
        If image(0) = "Functions" Then
            If InScope("functions") Then
                WriteFunctions image
                written = written + 1
                If faulty Then CheckFault written
            End If
        ElseIf Not IsMapSheet(image(0)) Then
            WriteTable ThisWorkbook.Worksheets(image(0)).ListObjects(image(1)), image(4)
            written = written + 1
            If faulty Then CheckFault written
        End If
    Next
    alerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        Set sh = ThisWorkbook.Worksheets(i)
        If IsMapSheet(sh.Name) And InScope(LCase$(sh.Name)) Then
            If HasOwnTable(sh) Then sh.Delete
        End If
    Next
    Application.DisplayAlerts = alerts
    For Each image In images
        If IsMapSheet(image(0)) And InScope(LCase$(image(0))) Then
            AddMap image
            written = written + 1
            If faulty Then CheckFault written
        End If
    Next
End Sub

Private Function InScope(ByVal key As String) As Boolean
    If writeScope Is Nothing Then InScope = True Else InScope = writeScope.Exists(key)
End Function

Private Function PartScope(ByVal units As String) As Object
    Dim unit As Variant, parts As Variant, scope As Object
    Set scope = Dict()
    For Each unit In Split(units, "|")
        parts = Split(unit, ":")
        If parts(0) = "Scene" Then scope("map_" & LCase$(parts(1))) = True
        If unit = "Table:Functions" Then scope("functions") = True
    Next
    Set PartScope = scope
End Function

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

' The Functions sheet travels from row FunctionsTop down: every cell as its formula, the text
' cells marked "@", and each table as "Name@A6:D10" (docs/段階11計画.md section 6.3). Empty
' when the book has no Functions sheet.
Private Function FunctionsImage(ByVal book As Workbook) As Variant
    Dim sh As Worksheet, area As Range, formulas As Variant, formats As Variant, specs As String
    Dim tbl As ListObject, lastRow As Long, lastColumn As Long, r As Long, c As Long, values As Variant
    On Error Resume Next
    Set sh = book.Worksheets("Functions")
    On Error GoTo 0
    If sh Is Nothing Then Exit Function
    With sh.UsedRange
        lastRow = .Row + .Rows.Count - 1
        lastColumn = .Column + .Columns.Count - 1
    End With
    If lastRow >= FunctionsTop Then
        Set area = sh.Range(sh.Cells(FunctionsTop, 1), sh.Cells(lastRow, lastColumn))
        If area.Cells.Count = 1 Then
            ReDim formulas(1 To 1, 1 To 1)
            formulas(1, 1) = area.Formula
            ReDim values(1 To 1, 1 To 1)
            values(1, 1) = area.Value2
        Else
            formulas = area.Formula
            values = area.Value2
        End If
        ReDim formats(1 To UBound(formulas, 1), 1 To UBound(formulas, 2))
        For r = 1 To UBound(formulas, 1)
            For c = 1 To UBound(formulas, 2)
                If Len(formulas(r, c)) > 0 Then
                    ' Text that is not a formula stays text ("001", "TRUE"), whatever its format.
                    If Left$(formulas(r, c), 1) <> "=" And VarType(values(r, c)) = vbString Then
                        formats(r, c) = "@"
                    ElseIf VarType(values(r, c)) = vbString And Not area.Cells(r, c).HasFormula Then
                        ' Text that only looks like a formula ('=abc).
                        formats(r, c) = "@"
                    ElseIf area.Cells(r, c).NumberFormat = "@" Then
                        formats(r, c) = "@"
                    End If
                Else
                    formulas(r, c) = Empty
                End If
            Next
        Next
    End If
    For Each tbl In sh.ListObjects
        If tbl.Range.Row >= FunctionsTop Then specs = specs & IIf(Len(specs) > 0, "|", "") & tbl.Name & "@" & tbl.Range.Address(False, False)
    Next
    FunctionsImage = Array("Functions", "Functions", "A" & FunctionsTop, Split(specs, "|"), formulas, formats)
End Function

' Everything from row FunctionsTop down is replaced. The constants go first, then the tables,
' then the formulas, which may name the tables; Excel must not fill a formula down a column.
Private Sub WriteFunctions(ByVal image As Variant)
    Dim sh As Worksheet, i As Long, spec As Variant, parts As Variant, tbl As ListObject, area As Range
    Dim constants As Variant, r As Long, c As Long, fill As Boolean, formulas As Variant
    Set sh = ThisWorkbook.Worksheets("Functions")
    For i = sh.ListObjects.Count To 1 Step -1
        sh.ListObjects(i).Unlist
    Next
    sh.Range(sh.Rows(FunctionsTop), sh.Rows(sh.Rows.Count)).Clear
    formulas = image(4)
    If Not IsEmpty(formulas) Then
        Set area = sh.Range(image(2)).Resize(UBound(formulas, 1), UBound(formulas, 2))
        constants = formulas
        For r = 1 To UBound(formulas, 1)
            For c = 1 To UBound(formulas, 2)
                If image(5)(r, c) = "@" Then area.Cells(r, c).NumberFormat = "@"
                If Left$(CStr(formulas(r, c)), 1) = "=" And image(5)(r, c) <> "@" Then constants(r, c) = Empty
            Next
        Next
        area.Formula = constants
    End If
    For Each spec In image(3)
        parts = Split(spec, "@")
        Set tbl = sh.ListObjects.Add(1, sh.Range(parts(1)), , 1)
        tbl.Name = parts(0)
        On Error Resume Next
        tbl.TableStyle = "EngineTable"
        On Error GoTo 0
        tbl.ShowAutoFilter = False
    Next
    If IsEmpty(formulas) Then Exit Sub
    fill = Application.AutoCorrect.AutoFillFormulasInLists
    Application.AutoCorrect.AutoFillFormulasInLists = False
    On Error GoTo failed
    For r = 1 To UBound(formulas, 1)
        For c = 1 To UBound(formulas, 2)
            If Left$(CStr(formulas(r, c)), 1) = "=" And image(5)(r, c) <> "@" Then area.Cells(r, c).Formula = formulas(r, c)
        Next
    Next
    Application.AutoCorrect.AutoFillFormulasInLists = fill
    Exit Sub
failed:
    Application.AutoCorrect.AutoFillFormulasInLists = fill
    Err.Raise Err.Number, , "Functions の " & area.Cells(r, c).Address(False, False) & " の数式を書けません：" & Err.Description
End Sub

' The tiles of the Scene sheet (docs/段階11計画.md section 2.3): values (1 To WorldH, 1 To
' WorldW) into the scene's Map_ table. A scene without a map gets a sheet and a table; a table
' of another width (WorldW changed) is made again.
Public Sub WriteSceneMap(ByVal sceneID As String, ByVal values As Variant)
    Dim name As String, sh As Worksheet, names() As String, c As Long, top As String, alerts As Boolean, incoming As Collection
    name = "Map_" & sceneID
    ReDim names(0 To UBound(values, 2) - 1)
    For c = 1 To UBound(values, 2)
        names(c - 1) = "X" & Format$(c, "00")
    Next
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets(name)
    On Error GoTo 0
    top = "B2"
    If Not sh Is Nothing Then
        Require HasOwnTable(sh), "このブックの " & sh.Name & " シートには同じ名前の表がないので、地図を書けません。シートの名前を変えるか消してください"
        ' The sheet is never deleted here: what else is on it stays.
        Require sh.ListObjects(name).ListColumns.Count = UBound(values, 2), name & " の列の数が WorldW と違います。先に直してください"
        WriteTable sh.ListObjects(name), values
        Exit Sub
    End If
    Set incoming = New Collection
    incoming.Add Array(name, name, top, names, values)
    CheckMapSheets incoming
    AddMap incoming(1)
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
    tbl.TableStyle = "EngineTable"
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
