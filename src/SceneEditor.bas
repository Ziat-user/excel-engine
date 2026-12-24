Option Explicit
Option Compare Binary

' The Scene sheet (docs/段階11計画.md section 2): one scene's whole world, a square cell per
' unit, its tiles as TileCodes in the cells and its objects as shapes. Typing a TileCode or
' dragging a shape and pressing 配置を反映 writes Map_<SceneID> and Hierarchy back.
' The module cannot be called Scene: the sheet's code name is taken.

Private Const SceneCell As String = "F4"
Private Const PrefabCell As String = "F5"
Private Const NoteCell As String = "B6"
Private Const GridTop As Long = 8
Private Const GridLeft As Long = 2
Private Const UnitPoints As Double = 20
Public Const MaxEditorCells As Long = 200
' Hidden columns: the shown scene and its stamp, then the lists of the drop-downs.
Private Const StoreColumn As Long = 400
Private Const LastGridColumn As Long = StoreColumn - 2
Private Const ObjectPrefix As String = "Obj_"
Private Const HierarchyColumns As String = "ID SceneID Name ParentID PrefabID Active Tag X Y SortOrder"

Private Function EditorSheet() As Worksheet
    Set EditorSheet = ThisWorkbook.Worksheets("Scene")
End Function

' An error value reads as blank.
Private Function CellText(ByVal v As Variant) As String
    If Not IsError(v) Then CellText = Trim$(CStr(v))
End Function

' --- Layout, made once by the build ------------------------------------------------------------

Public Sub PrepareSceneSheet()
    Dim sh As Worksheet, label As Variant
    Set sh = EditorSheet()
    sh.Range("A1:BZ7").UnMerge
    sh.Range("B3:BZ7").Clear
    SetColumnPoints sh, GridLeft, LastGridColumn, UnitPoints
    sh.Range(sh.Columns(StoreColumn), sh.Columns(StoreColumn + 3)).Hidden = True
    With sh.Range("B2:AD2")
        .Merge
        .HorizontalAlignment = -4131
    End With
    For Each label In Array(Array("B4:E4", "SceneID"), Array("B5:E5", "PrefabID"))
        With sh.Range(label(0))
            .Merge
            .Value2 = label(1)
            .Font.Color = ColorMuted
            .Font.Bold = True
            .Font.Size = 9
        End With
    Next
    For Each label In Array(SceneCell, PrefabCell)
        With sh.Range(label).Resize(1, 6)
            .Merge
            .NumberFormat = "@"
            .Interior.Color = ColorRaised
        End With
    Next
    AddButton(sh, sh.Range("L4:O4"), "表示", "ShowSceneFromSheet", ColorGo).Name = "SceneShow"
    AddButton(sh, sh.Range("P4:U4"), "配置を反映", "ApplySceneEdits", ColorGo).Name = "SceneApply"
    AddButton(sh, sh.Range("L5:O5"), "ここに置く", "PlaceObjectHere", ColorRaised).Name = "ScenePlace"
    AddButton(sh, sh.Range("P5:S5"), "消す", "DeleteSelectedObject", ColorRaised).Name = "SceneDelete"
    AddButton(sh, sh.Range("T5:Z5"), "Inspector で開く", "OpenInspectorFromScene", ColorRaised).Name = "SceneInspect"
    ' The note takes two lines.
    sh.Rows(6).RowHeight = 30
    With sh.Range("B6:AD6")
        .Merge
        .WrapText = True
        .Font.Color = ColorMuted
        .Font.Size = 9
        .HorizontalAlignment = -4131
    End With
    WriteText sh.Range(NoteCell), "SceneID を選んで「表示」。セルの TileCode を書き換え、個体の図形をドラッグして「配置を反映」。ひな型を置くときは PrefabID を選び、マスのセルを選んで「ここに置く」"
    RefreshLists
End Sub

' The drop-downs of SceneID, PrefabID and the tile cells, from the tables as they are now.
' A broken table only leaves its list short.
Public Sub RefreshLists()
    Dim sh As Worksheet, events As Boolean
    events = Application.EnableEvents
    On Error Resume Next
    Application.EnableEvents = False
    Set sh = EditorSheet()
    WriteList sh, 1, "Settings", "SceneSettings", "SceneID Mode WorldW WorldH ViewW ViewH CameraMode CameraTarget Gravity StepMs MaxSteps Seed BGM AudioEnabled BGRed BGGreen BGBlue", "SceneID", sh.Range(SceneCell)
    WriteList sh, 2, "Prefabs", "Types", "PrefabID Tag SortOrder PoolSize", "PrefabID", sh.Range(PrefabCell)
    WriteList sh, 3, "Assets", "Tiles", "TileCode Name Solid SpriteID Tag", "TileCode", Nothing
    Application.EnableEvents = events
End Sub

' The column's values, or none when the table cannot be read (a broken table lists nothing;
' the check reports it).
Private Function ListValues(ByVal sheetName As String, ByVal tableName As String, ByVal headers As String, ByVal column As String) As Collection
    Dim row As Object, found As Collection
    Set found = New Collection
    Set ListValues = found
    On Error GoTo broken
    For Each row In RowsOf(sheetName, tableName, headers)
        If Not IsEmpty(row(column)) Then found.Add row(column)
    Next
    Exit Function
broken:
    FailAddress = ""
    Set ListValues = New Collection
End Function

Private Sub WriteList(ByVal sh As Worksheet, ByVal offset As Long, ByVal sheetName As String, ByVal tableName As String, ByVal headers As String, ByVal column As String, ByVal target As Range)
    Dim item As Variant, n As Long, col As Range
    Set col = sh.Columns(StoreColumn + offset)
    col.ClearContents
    For Each item In ListValues(sheetName, tableName, headers, column)
        n = n + 1
        WriteText col.Cells(n, 1), CStr(item)
    Next
    If target Is Nothing Then Exit Sub
    target.Validation.Delete
    If n > 0 Then target.Validation.Add 3, 1, 1, "=" & col.Cells(1, 1).Resize(n, 1).Address
End Sub

Private Function ListRange(ByVal offset As Long) As Range
    Dim sh As Worksheet, n As Long
    Set sh = EditorSheet()
    n = Application.WorksheetFunction.CountA(sh.Columns(StoreColumn + offset))
    If n > 0 Then Set ListRange = sh.Cells(1, StoreColumn + offset).Resize(n, 1)
End Function

' --- Showing a scene ------------------------------------------------------------------------------

Public Sub ShowSceneFromSheet()
    ShowScene CellText(EditorSheet().Range(SceneCell).Value2)
End Sub

Public Sub ShowScene(ByVal sceneID As String)
    Dim sh As Worksheet, s As Object, w As Long, h As Long, grid As Variant, r As Long, c As Long
    Dim area As Range, data() As Variant, key As Variant, events As Boolean, tiles As Range, updating As Boolean
    events = Application.EnableEvents
    updating = Application.ScreenUpdating
    On Error GoTo problem
    Require Not (playing Or awaiting), "プレイ中は Scene シートを使えません。Stop してから使ってください"
    Require Len(sceneID) > 0, "Scene の SceneID の欄（" & SceneCell & "）にシーンの SceneID を書いてください"
    LoadProject
    Require Scenes.Exists(sceneID), sceneID & " は Settings の SceneSettings にないシーンです"
    Set s = Scenes(sceneID)
    w = s("WorldW")
    h = s("WorldH")
    Require w <= MaxEditorCells And h <= MaxEditorCells, "世界（" & w & " × " & h & "）が大きすぎて Scene シートに描けません。" & MaxEditorCells & " × " & MaxEditorCells & " までです"
    Set sh = EditorSheet()
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    ClearEditor sh
    RefreshLists
    WriteText sh.Range(SceneCell), sceneID
    sh.Range(sh.Rows(GridTop), sh.Rows(GridTop + h - 1)).RowHeight = UnitPoints
    Set area = GridArea(w, h)
    ReDim data(1 To h, 1 To w)
    If SceneMaps.Exists(sceneID) Then
        grid = SceneMaps(sceneID)
        For r = 1 To h
            For c = 1 To w
                If Len(grid(r, c)) > 0 Then data(r, c) = grid(r, c)
            Next
        Next
    End If
    area.NumberFormat = "@"
    area.Value2 = data
    With area
        .Font.Size = 8
        .Font.Color = InkOn(RgbOf(s, "BG"))
        .HorizontalAlignment = -4108
        .VerticalAlignment = -4108
        .Interior.Color = RgbOf(s, "BG")
        .Borders.Color = ColorEdge
    End With
    For r = 1 To h
        For c = 1 To w
            If Not IsEmpty(data(r, c)) Then PaintTile area.Cells(r, c), CStr(data(r, c)), s
        Next
    Next
    Set tiles = ListRange(3)
    If Not tiles Is Nothing Then area.Validation.Add 3, 1, 1, "=" & tiles.Address
    For Each key In Objects.Keys
        If Objects(key)("SceneID") = sceneID Then DrawObject sh, CStr(key)
    Next
    WriteText sh.Cells(1, StoreColumn), sceneID
    WriteText sh.Cells(2, StoreColumn), SceneStamp(sceneID)
    WriteText sh.Range(NoteCell), "表示中：" & sceneID & "（" & w & " × " & h & "）    セルの TileCode を書き換え、個体の図形をドラッグして「配置を反映」。置くときは PrefabID を選び、マスのセルを選んで「ここに置く」"
    Application.ScreenUpdating = updating
    Application.EnableEvents = events
    sh.Activate
    ShowStatus "検証 OK    /    Scene：" & sceneID & "    /    " & ProjectSummary()
    Exit Sub
problem:
    Application.ScreenUpdating = updating
    Application.EnableEvents = events
    ReportError Err.Description
End Sub

Private Function GridArea(ByVal w As Long, ByVal h As Long) As Range
    Set GridArea = EditorSheet().Cells(GridTop, GridLeft).Resize(h, w)
End Function

Private Sub ClearEditor(ByVal sh As Worksheet)
    Dim i As Long
    For i = sh.Shapes.Count To 1 Step -1
        If Left$(sh.Shapes(i).Name, Len(ObjectPrefix)) = ObjectPrefix Then sh.Shapes(i).Delete
    Next
    sh.Range(sh.Cells(GridTop, 1), sh.Cells(GridTop + MaxEditorCells + 1, LastGridColumn)).Clear
    sh.Range(sh.Cells(1, StoreColumn), sh.Cells(2, StoreColumn)).ClearContents
End Sub

' A tile cell takes the color of its tile's Sprite. Without one a solid tile is gray and any
' other keeps the background, as in play.
Private Sub PaintTile(ByVal cell As Range, ByVal code As String, ByVal s As Object)
    Dim spriteID As String, color As Long
    color = RgbOf(s, "BG")
    If TileKinds.Exists(code) Then
        spriteID = CStr(TileKinds(code)("SpriteID"))
        If Len(spriteID) > 0 Then
            If Sprites.Exists(spriteID) Then color = RgbOf(Sprites(spriteID), "")
        ElseIf TileKinds(code)("Solid") Then
            color = ColorTile
        End If
    End If
    cell.Interior.Color = color
    cell.Font.Color = InkOn(color)
End Sub

' Typing into the grid paints the cells again (ThisWorkbook.Workbook_SheetChange).
Public Sub SceneCellsChanged(ByVal target As Range)
    Dim sceneID As String, inside As Range, cell As Range
    On Error GoTo done
    If Not ProjectReady Then Exit Sub
    sceneID = ShownScene()
    If Len(sceneID) = 0 Or Not Scenes.Exists(sceneID) Then Exit Sub
    Set inside = Application.Intersect(target, GridArea(Scenes(sceneID)("WorldW"), Scenes(sceneID)("WorldH")))
    If inside Is Nothing Then Exit Sub
    If inside.Cells.Count > 4096 Then Exit Sub
    For Each cell In inside.Cells
        PaintTile cell, CellText(cell.Value2), Scenes(sceneID)
    Next
done:
End Sub

' One object at its Hierarchy place, sized and turned like its Sprite. Title keeps where the
' shape was drawn and how far its center lies from the body's, so a move can be found.
Private Sub DrawObject(ByVal sh As Worksheet, ByVal id As String)
    Dim row As Object, prefab As String, sprite As Object, shp As Shape, path As String
    Dim sw As Double, shh As Double, offX As Double, offY As Double, flip As Boolean, unitX As Double, unitY As Double
    Dim cx As Double, cy As Double, l As Double, t As Double, glyph As String, hasSprite As Boolean
    Set row = Objects(id)
    prefab = CStr(row("PrefabID"))
    unitX = sh.Cells(GridTop, GridLeft).Width
    unitY = sh.Cells(GridTop, GridLeft).Height
    sw = 1
    shh = 1
    hasSprite = HasComponent(id, prefab, "Sprite")
    If hasSprite Then
        Set sprite = Sprites(ComponentValue(id, prefab, "Sprite.SpriteID"))
        sw = ComponentValue(id, prefab, "Sprite.W")
        shh = ComponentValue(id, prefab, "Sprite.H")
        flip = ComponentValue(id, prefab, "Sprite.FlipX")
        offX = ComponentValue(id, prefab, "Sprite.OffsetX") * unitX
        offY = ComponentValue(id, prefab, "Sprite.OffsetY") * unitY
        If flip Then offX = -offX
    End If
    cx = sh.Cells(GridTop, GridLeft).Left + (row("X") - 0.5) * unitX + offX
    cy = sh.Cells(GridTop, GridLeft).Top + (row("Y") - 0.5) * unitY + offY
    l = cx - sw * unitX / 2
    t = cy - shh * unitY / 2
    If hasSprite Then
        path = AssetPath(CStr(sprite("ImagePath")))
        If Len(path) > 0 Then
            If Len(Dir$(path)) > 0 Then
                On Error Resume Next
                Set shp = sh.Shapes.AddPicture(path, False, True, l, t, sw * unitX, shh * unitY)
                On Error GoTo 0
            End If
        End If
        If shp Is Nothing Then
            Set shp = sh.Shapes.AddShape(ShapeType(CStr(sprite("Shape"))), l, t, sw * unitX, shh * unitY)
            shp.Fill.ForeColor.RGB = RgbOf(sprite, "")
            shp.Line.Visible = False
            glyph = CStr(sprite("Glyph"))
            If Len(glyph) > 0 Then
                shp.TextFrame2.TextRange.Text = glyph
                shp.TextFrame2.TextRange.Font.Size = 9
                shp.TextFrame.HorizontalAlignment = -4108
                shp.TextFrame.VerticalAlignment = -4108
            End If
        End If
        If flip Then shp.Flip 0
        shp.Rotation = NormalAngle(ComponentValue(id, prefab, "Sprite.Angle"))
    Else
        ' Nothing to see in play: a dashed frame with the ID.
        Set shp = sh.Shapes.AddShape(1, l, t, unitX, unitY)
        shp.Fill.Visible = False
        shp.Line.ForeColor.RGB = InkOn(RgbOf(Scenes(row("SceneID")), "BG"))
        shp.Line.DashStyle = 4
        shp.TextFrame2.TextRange.Text = id
        shp.TextFrame2.TextRange.Font.Size = 6
        shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = InkOn(RgbOf(Scenes(row("SceneID")), "BG"))
        shp.TextFrame2.MarginLeft = 0
        shp.TextFrame2.MarginRight = 0
        shp.TextFrame2.WordWrap = False
        ' The frame keeps its size; a resize would read as a move.
        shp.TextFrame2.AutoSize = 0
    End If
    If Not row("Active") Then
        On Error Resume Next
        shp.Fill.Transparency = 0.6
        shp.Line.Visible = True
        shp.Line.DashStyle = 4
        shp.Line.ForeColor.RGB = InkOn(RgbOf(Scenes(row("SceneID")), "BG"))
        On Error GoTo 0
    End If
    shp.Placement = 3
    shp.Name = ObjectPrefix & id
    shp.AlternativeText = id
    shp.Title = Num(shp.Left) & "|" & Num(shp.Top) & "|" & Num(offX) & "|" & Num(offY)
End Sub

' The cell (from 1) whose centre is nearest to a point offset from the grid's corner.
Private Function SnapCell(ByVal offset As Double, ByVal unit As Double) As Long
    SnapCell = Int(offset / unit + 1)
End Function

' Points written and read without the locale's decimal separator.
Private Function Num(ByVal v As Double) As String
    Num = Trim$(Str$(v))
End Function

Private Function ShownScene() As String
    ShownScene = CellText(EditorSheet().Cells(1, StoreColumn).Value2)
End Function

' --- Writing back ----------------------------------------------------------------------------------

' The scene shown, refused when the tables it was drawn from changed since.
Private Function FreshScene() As String
    Dim sh As Worksheet
    Require Not (playing Or awaiting), "プレイ中は Scene シートを使えません。Stop してから使ってください"
    Set sh = EditorSheet()
    FreshScene = ShownScene()
    Require Len(FreshScene) > 0, "先に「表示」でシーンを開いてください"
    Require CellText(sh.Cells(2, StoreColumn).Value2) = SceneStamp(FreshScene), "表示した後に Hierarchy・SceneSettings・マップが変わりました。「表示」し直してください"
End Function

Public Sub ApplySceneEdits()
    Dim sh As Worksheet, sceneID As String, s As Object, w As Long, h As Long, shp As Shape, parts As Variant
    Dim tbl As ListObject, r As Long, c As Long, nx As Long, ny As Long, cx As Double, cy As Double, data As Variant
    Dim moved As Long, anyCode As Boolean, events As Boolean, unitX As Double, unitY As Double, v As Variant, cells As Range
    events = Application.EnableEvents
    On Error GoTo problem
    sceneID = FreshScene()
    LoadProject
    Require Scenes.Exists(sceneID), sceneID & " は Settings の SceneSettings にないシーンです"
    Set s = Scenes(sceneID)
    w = s("WorldW")
    h = s("WorldH")
    Set sh = EditorSheet()
    unitX = sh.Cells(GridTop, GridLeft).Width
    unitY = sh.Cells(GridTop, GridLeft).Height
    ' Every value is checked before anything is written.
    Set cells = GridArea(w, h)
    If cells.Cells.Count = 1 Then
        ReDim data(1 To 1, 1 To 1)
        data(1, 1) = cells.Value2
    Else
        data = cells.Value2
    End If
    For r = 1 To h
        For c = 1 To w
            v = data(r, c)
            If IsError(v) Then
                FailAddress = "Scene!" & cells.Cells(r, c).Address(False, False)
                Require False, FailAddress & " エラー値は使えません。TileCode を書いてください"
            End If
            If VarType(v) = vbString Then
                v = Trim$(v)
                If Len(v) = 0 Then v = Empty
            End If
            If Not IsEmpty(v) Then
                data(r, c) = CStr(v)
                anyCode = True
            Else
                data(r, c) = Empty
            End If
        Next
    Next
    Application.EnableEvents = False
    Set tbl = TableOf("Hierarchy", "GameObjects", HierarchyColumns)
    For Each shp In sh.Shapes
        If Left$(shp.Name, Len(ObjectPrefix)) = ObjectPrefix Then
            parts = Split(shp.Title, "|")
            If UBound(parts) = 3 Then
                ' Excel nudges shapes by a point or two on its own, so a shape counts as
                ' moved only when it lands on another cell than where it was drawn.
                nx = SnapCell(shp.Left + shp.Width / 2 - Val(parts(2)) - sh.Cells(GridTop, GridLeft).Left, unitX)
                ny = SnapCell(shp.Top + shp.Height / 2 - Val(parts(3)) - sh.Cells(GridTop, GridLeft).Top, unitY)
                If nx <> SnapCell(Val(parts(0)) + shp.Width / 2 - Val(parts(2)) - sh.Cells(GridTop, GridLeft).Left, unitX) _
                    Or ny <> SnapCell(Val(parts(1)) + shp.Height / 2 - Val(parts(3)) - sh.Cells(GridTop, GridLeft).Top, unitY) Then
                    If nx < 1 Then nx = 1
                    If nx > w Then nx = w
                    If ny < 1 Then ny = 1
                    If ny > h Then ny = h
                    r = HierarchyRow(tbl, shp.AlternativeText)
                    If r > 0 Then
                        With tbl.DataBodyRange
                            .Cells(r, 8).NumberFormat = "General"
                            .Cells(r, 8).Value2 = nx
                            .Cells(r, 9).NumberFormat = "General"
                            .Cells(r, 9).Value2 = ny
                        End With
                        moved = moved + 1
                    End If
                End If
            End If
        End If
    Next
    If anyCode Or MapExists(sceneID) Then WriteSceneMap sceneID, data
    Application.EnableEvents = events
    LoadProject
    ShowScene sceneID
    ShowStatus "検証 OK    /    " & sceneID & " の配置を反映しました（動かした個体 " & moved & "）    /    " & ProjectSummary()
    Exit Sub
problem:
    Application.EnableEvents = events
    ReportError Err.Description
End Sub

Private Function MapExists(ByVal sceneID As String) As Boolean
    Dim sh As Worksheet
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("Map_" & sceneID)
    MapExists = Not sh Is Nothing
End Function

Private Function HierarchyRow(ByVal tbl As ListObject, ByVal id As String) As Long
    Dim r As Long
    If tbl.DataBodyRange Is Nothing Then Exit Function
    For r = 1 To tbl.DataBodyRange.Rows.Count
        If CellText(tbl.DataBodyRange.Cells(r, 1).Value2) = id Then
            HierarchyRow = r
            Exit Function
        End If
    Next
End Function

' A new object of the PrefabID in F5 on the selected cell, written to Hierarchy at once.
Public Sub PlaceObjectHere()
    Dim sh As Worksheet, sceneID As String, prefab As String, cell As Range, c As Long, r As Long, id As String
    Dim reason As String, events As Boolean, written As Boolean
    events = Application.EnableEvents
    On Error GoTo problem
    sceneID = FreshScene()
    Set sh = EditorSheet()
    prefab = CellText(sh.Range(PrefabCell).Value2)
    Require Len(prefab) > 0, "Scene の PrefabID の欄（" & PrefabCell & "）に、置くひな型の PrefabID を書いてください"
    LoadProject
    Require PrefabTypes.Exists(prefab), prefab & " は Prefabs の Types にない PrefabID です"
    Require TypeName(Selection) = "Range", "置きたいマスのセルを選んでから押してください"
    Set cell = Selection.Cells(1, 1)
    Require cell.Worksheet Is sh, "置きたいマスのセルを選んでから押してください"
    c = cell.Column - GridLeft + 1
    r = cell.Row - GridTop + 1
    Require c >= 1 And c <= Scenes(sceneID)("WorldW") And r >= 1 And r <= Scenes(sceneID)("WorldH"), "置きたいマスのセルを、世界の中で選んでください"
    TryPlace sceneID, prefab, c, r
    Exit Sub
problem:
    Application.EnableEvents = events
    ReportError Err.Description
End Sub

' For tests: as ここに置く on cell (c, r); the new ID, or "" after reporting why not.
Public Function PlaceObject(ByVal sceneID As String, ByVal prefab As String, ByVal c As Long, ByVal r As Long) As String
    On Error GoTo problem
    Require ShownScene() = sceneID, sceneID & " は Scene シートに表示していません"
    LoadProject
    Require PrefabTypes.Exists(prefab), prefab & " は Prefabs の Types にない PrefabID です"
    PlaceObject = TryPlace(sceneID, prefab, c, r)
    Exit Function
problem:
    ReportError Err.Description
End Function

' Writes the row, validates, and draws the shape. A row that does not pass is taken away
' again. Returns the new ID.
Private Function TryPlace(ByVal sceneID As String, ByVal prefab As String, ByVal c As Long, ByVal r As Long) As String
    Dim id As String, events As Boolean, reason As String, sh As Worksheet
    events = Application.EnableEvents
    Require Len(FreshScene()) > 0, ""
    id = NewObjectID(prefab)
    ' From here a failure takes the row away again and restores the events.
    On Error GoTo undo
    Application.EnableEvents = False
    With AppendRow(TableOf("Hierarchy", "GameObjects", HierarchyColumns))
        WriteText .Cells(1, 1), id
        WriteText .Cells(1, 2), sceneID
        WriteText .Cells(1, 5), prefab
        .Cells(1, 6).NumberFormat = "General"
        .Cells(1, 6).Value2 = True
        .Cells(1, 8).NumberFormat = "General"
        .Cells(1, 8).Value2 = c
        .Cells(1, 9).NumberFormat = "General"
        .Cells(1, 9).Value2 = r
    End With
    Application.EnableEvents = events
    LoadProject
    Set sh = EditorSheet()
    DrawObject sh, id
    On Error GoTo 0
    WriteText sh.Cells(2, StoreColumn), SceneStamp(sceneID)
    ShowStatus "検証 OK    /    " & id & " を置きました    /    " & ProjectSummary()
    TryPlace = id
    Exit Function
undo:
    reason = Err.Description
    Resume undoing
undoing:
    On Error Resume Next
    Application.EnableEvents = False
    RemoveIDRows TableOf("Hierarchy", "GameObjects", HierarchyColumns), id
    Application.EnableEvents = events
    LoadProject
    On Error GoTo 0
    ' The cell the failure named is gone with the row.
    FailAddress = ""
    Err.Raise vbObjectError + 130, , id & " を置けません：" & reason
End Function

' <PrefabID>_<n>, the smallest n no object uses (IDs differ in more than case).
Private Function NewObjectID(ByVal prefab As String) As String
    Dim used As Object, key As Variant, n As Long
    Set used = Dict()
    For Each key In Objects.Keys
        used(LCase$(key)) = True
    Next
    Do
        n = n + 1
        ' IDs are at most 64 characters: a long PrefabID is cut short.
        NewObjectID = Left$(prefab, 63 - Len(CStr(n))) & "_" & n
    Loop While used.Exists(LCase$(NewObjectID))
End Function

' Every row whose first cell is id; the last row of a table is emptied instead.
Public Sub RemoveIDRows(ByVal tbl As ListObject, ByVal id As String)
    Dim r As Long
    If tbl.DataBodyRange Is Nothing Then Exit Sub
    For r = tbl.DataBodyRange.Rows.Count To 1 Step -1
        If CellText(tbl.DataBodyRange.Cells(r, 1).Value2) = id Then
            If tbl.ListRows.Count = 1 Then
                tbl.DataBodyRange.ClearContents
                tbl.DataBodyRange.NumberFormat = "General"
            Else
                tbl.ListRows(r).Delete
            End If
        End If
    Next
End Sub

Public Sub DeleteSelectedObject()
    Dim events As Boolean
    events = Application.EnableEvents
    On Error GoTo problem
    FreshScene
    RemoveObject SelectedShape()
    Exit Sub
problem:
    Application.EnableEvents = events
    ReportError Err.Description
End Sub

' For tests: as 消す with the object selected. Failures are reported.
Public Sub DeleteObject(ByVal id As String)
    Dim events As Boolean
    events = Application.EnableEvents
    On Error GoTo problem
    RemoveObject id
    Exit Sub
problem:
    Application.EnableEvents = events
    ReportError Err.Description
End Sub

' Its Hierarchy row and its Overrides go; an object other rows point at stays, and the
' places are named.
Private Sub RemoveObject(ByVal id As String)
    Dim sceneID As String, refs As String, events As Boolean, sh As Worksheet
    sceneID = FreshScene()
    LoadProject
    Require Objects.Exists(id), id & " は Hierarchy にない ID です"
    refs = ReferencesTo(id)
    Require Len(refs) = 0, id & " は " & refs & " から指されているので消せません。先にそこを直してください"
    events = Application.EnableEvents
    Application.EnableEvents = False
    RemoveIDRows TableOf("Components", "Overrides", "ObjectID Component Property Value"), id
    RemoveIDRows TableOf("Hierarchy", "GameObjects", HierarchyColumns), id
    Application.EnableEvents = events
    LoadProject
    Set sh = EditorSheet()
    On Error Resume Next
    sh.Shapes(ObjectPrefix & id).Delete
    ' An Inspector still showing it would write its overrides back.
    If CStr(ThisWorkbook.Worksheets("Inspector").Range("B6").Value2) = "表示中の個体：" & id Then ClearInspectorView
    On Error GoTo 0
    WriteText sh.Cells(2, StoreColumn), SceneStamp(sceneID)
    ShowStatus "検証 OK    /    " & id & " を消しました    /    " & ProjectSummary()
End Sub

' The cells naming the object: a child's ParentID, a scene's CameraTarget, and the Target of
' Destroy, SetActive and SetCameraTarget.
Private Function ReferencesTo(ByVal id As String) As String
    Dim key As Variant, row As Variant, found As Collection, i As Long
    Set found = New Collection
    For Each key In Objects.Keys
        If CStr(Objects(key)("ParentID")) = id Then found.Add Objects(key)("@ParentID")
    Next
    For Each key In Scenes.Keys
        If CStr(Scenes(key)("CameraTarget")) = id Then found.Add Scenes(key)("@CameraTarget")
    Next
    For Each key In Rules.Keys
        For Each row In Rules(key)
            If IsOneOf(row("Action"), "Destroy|SetActive|SetCameraTarget") And CStr(row("Target")) = id Then found.Add row("@Target")
        Next
    Next
    For i = 1 To found.Count
        If i > 3 Then
            ReferencesTo = ReferencesTo & " ほか"
            Exit For
        End If
        ReferencesTo = ReferencesTo & IIf(i > 1, "・", "") & found(i)
    Next
End Function

' 消す goes by the shape only: a cell may hold several objects, or be selected for a tile.
Private Function SelectedShape() As String
    Dim name As String
    On Error Resume Next
    name = Selection.ShapeRange(1).Name
    On Error GoTo 0
    Require Left$(name, Len(ObjectPrefix)) = ObjectPrefix And Len(name) > Len(ObjectPrefix), "消す個体の図形を選んでください"
    SelectedShape = Mid$(name, Len(ObjectPrefix) + 1)
End Function

' The selected object shape, or the first object on the selected cell.
Private Function SelectedObject() As String
    Dim name As String, cell As Range, sceneID As String, key As Variant, c As Long, r As Long
    On Error Resume Next
    name = Selection.ShapeRange(1).Name
    On Error GoTo 0
    If Len(name) > 0 Then
        Require Left$(name, Len(ObjectPrefix)) = ObjectPrefix, "個体の図形を選んでください"
        SelectedObject = Mid$(name, Len(ObjectPrefix) + 1)
        Exit Function
    End If
    Require TypeName(Selection) = "Range", "個体の図形か、個体のいるマスのセルを選んでください"
    Set cell = Selection.Cells(1, 1)
    Require cell.Worksheet Is EditorSheet(), "個体の図形か、個体のいるマスのセルを選んでください"
    sceneID = ShownScene()
    c = cell.Column - GridLeft + 1
    r = cell.Row - GridTop + 1
    LoadProject
    For Each key In Objects.Keys
        If Objects(key)("SceneID") = sceneID Then
            If Int(Objects(key)("X") + 0.5) = c And Int(Objects(key)("Y") + 0.5) = r Then
                SelectedObject = key
                Exit Function
            End If
        End If
    Next
    Require False, "選んだマスに個体がいません。個体の図形か、個体のいるマスのセルを選んでください"
End Function

' --- Inspector ------------------------------------------------------------------------------------

Public Sub OpenInspectorFromScene()
    Dim id As String
    On Error GoTo problem
    Require Not (playing Or awaiting), "プレイ中は Scene シートを使えません。Stop してから使ってください"
    Require Len(ShownScene()) > 0, "先に「表示」でシーンを開いてください"
    id = SelectedObject()
    ThisWorkbook.Worksheets("Inspector").Activate
    ShowInspector id
    Exit Sub
problem:
    ReportError Err.Description
End Sub

' The Inspector's Scene で見る: the object's scene on the Scene sheet, its shape selected.
Public Sub ShowObjectInScene(ByVal id As String)
    LoadProject
    Require Objects.Exists(id), id & " は Hierarchy にない ID です"
    ShowScene CStr(Objects(id)("SceneID"))
    If ShownScene() <> Objects(id)("SceneID") Then Exit Sub
    On Error Resume Next
    EditorSheet().Shapes(ObjectPrefix & id).Select
End Sub

' --- For tests --------------------------------------------------------------------------------------

' "SceneID|stamp ok" as the sheet holds it.
Public Function SceneEditorState() As String
    SceneEditorState = ShownScene() & "|" & (CellText(EditorSheet().Cells(2, StoreColumn).Value2) = SceneStamp(ShownScene()))
End Function

' The world place of an object's shape now, "X|Y" as 配置を反映 would write it.
Public Function EditorShapeCell(ByVal id As String) As String
    Dim sh As Worksheet, shp As Shape, parts As Variant, cx As Double, cy As Double
    Set sh = EditorSheet()
    Set shp = sh.Shapes(ObjectPrefix & id)
    parts = Split(shp.Title, "|")
    cx = shp.Left + shp.Width / 2 - Val(parts(2))
    cy = shp.Top + shp.Height / 2 - Val(parts(3))
    EditorShapeCell = Int((cx - sh.Cells(GridTop, GridLeft).Left) / sh.Cells(GridTop, GridLeft).Width + 1) & "|" & Int((cy - sh.Cells(GridTop, GridLeft).Top) / sh.Cells(GridTop, GridLeft).Height + 1)
End Function

' Moves an object's shape by whole cells, as a drag would.
Public Sub NudgeEditorShape(ByVal id As String, ByVal dx As Double, ByVal dy As Double)
    Dim sh As Worksheet, shp As Shape
    Set sh = EditorSheet()
    Set shp = sh.Shapes(ObjectPrefix & id)
    shp.Left = shp.Left + dx * sh.Cells(GridTop, GridLeft).Width
    shp.Top = shp.Top + dy * sh.Cells(GridTop, GridLeft).Height
End Sub

' The grid cell of world (c, r).
Public Function EditorCell(ByVal c As Long, ByVal r As Long) As Range
    Set EditorCell = EditorSheet().Cells(GridTop + r - 1, GridLeft + c - 1)
End Function

' --- The stamp ------------------------------------------------------------------------------------

' Changes when Hierarchy, SceneSettings or the scene's map changes.
Private Function SceneStamp(ByVal sceneID As String) As String
    Dim sh As Worksheet, text As String
    If Len(sceneID) = 0 Then Exit Function
    text = TableText(ThisWorkbook.Worksheets("Hierarchy").ListObjects("GameObjects")) & "#" & TableText(ThisWorkbook.Worksheets("Settings").ListObjects("SceneSettings"))
    On Error Resume Next
    Set sh = ThisWorkbook.Worksheets("Map_" & sceneID)
    If Not sh Is Nothing Then text = text & "#" & TableText(sh.ListObjects("Map_" & sceneID))
    On Error GoTo 0
    SceneStamp = Checksum(text)
End Function

Private Function TableText(ByVal tbl As ListObject) As String
    Dim data As Variant, r As Long, c As Long, parts() As String, v As Variant
    If tbl Is Nothing Then Exit Function
    If tbl.DataBodyRange Is Nothing Then Exit Function
    If tbl.DataBodyRange.Cells.Count = 1 Then
        ReDim data(1 To 1, 1 To 1)
        data(1, 1) = tbl.DataBodyRange.Value2
    Else
        data = tbl.DataBodyRange.Value2
    End If
    ReDim parts(1 To UBound(data, 1) * UBound(data, 2))
    For r = 1 To UBound(data, 1)
        For c = 1 To UBound(data, 2)
            v = data(r, c)
            If IsError(v) Then
                parts((r - 1) * UBound(data, 2) + c) = "!"
            Else
                parts((r - 1) * UBound(data, 2) + c) = TypeName(v) & ":" & CStr(v)
            End If
        Next
    Next
    TableText = UBound(data, 1) & "x" & UBound(data, 2) & "|" & Join(parts, "|")
End Function
