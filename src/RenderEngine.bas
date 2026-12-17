Option Explicit

' The Game sheet is rebuilt on every Play. The viewport starts at B4 with one square cell
' per world unit: ViewW columns by ViewH rows. The side panel sits one column to its right.
Public Const ViewTop As Long = 4
Public Const ViewLeft As Long = 2
Public CellPoints As Double
Private panelColumn As Long, viewW As Long, viewH As Long
' One shape per actor with a Sprite, created at the start of a run and reused every frame.
' The drawn* arrays remember what the shape shows, so a frame only writes what changed.
Private actorShapes() As Shape
Private drawnLeft() As Double, drawnTop() As Double, drawnVisible() As Boolean, drawnFlip() As Boolean
Private drawnSprite() As String
Private masters As Object          ' SpriteID -> its master shape on the Game sheet
Private imageMasters As Object     ' SpriteID -> True when its master is a picture
' The view edges the tiles were last written for.
Private tilesLeft As Double, tilesTop As Double
' Excel rounds row heights and column widths, so the drawing scale is measured from the
' viewport cells rather than taken from CellPoints.
Private originX As Double, originY As Double, unitX As Double, unitY As Double
' HUD rows of this scene in Slot order, and the text each shows.
Private hudRows As Collection, hudShown() As String
Private Const HudTop As Long = ViewTop + 4
' The dialogue box: a row for the speaker, two merged rows for the text, then one row a
' choice. It starts one row below the goal line; dialogueRows is how many rows it paints now.
Private dialogueTop As Long, dialogueRows As Long
Private Const GaugeCells As Long = 10

Public Sub PrepareScreen(ByVal sceneID As String)
    Dim sh As Worksheet, s As Object, w As Long, h As Long, i As Long, title As String, goal As String
    Set sh = GameSheet()
    Set s = Scenes(sceneID)
    w = s("ViewW")
    h = s("ViewH")
    viewW = w
    viewH = h
    title = sceneID
    If SceneLabels.Exists(sceneID) Then
        title = SceneLabels(sceneID)("Title")
        goal = CStr(SceneLabels(sceneID)("Goal"))
    End If
    On Error GoTo problem
    Application.ScreenUpdating = False
    ' Every shape but the masters, which keep their pictures across runs.
    For i = sh.Shapes.Count To 1 Step -1
        If Left$(sh.Shapes(i).Name, 7) <> "Master_" Then sh.Shapes(i).Delete
    Next
    sh.Cells.UnMerge
    sh.Cells.Clear
    sh.Cells.EntireColumn.Hidden = False
    sh.Cells.EntireRow.Hidden = False
    sh.Cells.RowHeight = 18
    sh.Cells.ColumnWidth = 8
    sh.Cells.Font.Name = "Yu Gothic UI"
    sh.Cells.Font.Size = 10
    sh.Columns(1).ColumnWidth = 2
    CellPoints = CellSize(w, h)
    SetColumnPoints sh, ViewLeft, ViewLeft + w - 1, CellPoints
    sh.Range(sh.Rows(ViewTop), sh.Rows(ViewTop + h - 1)).RowHeight = CellPoints
    panelColumn = ViewLeft + w + 1
    sh.Columns(panelColumn - 1).ColumnWidth = 2
    sh.Range(sh.Columns(panelColumn), sh.Columns(panelColumn + 1)).ColumnWidth = 12
    sh.Cells(ViewTop, ViewLeft).Resize(h, w).Interior.Color = RgbOf(s, "BG")
    ' Title row: the scene title over the viewport, Retry and Stop over the panel.
    sh.Rows(2).RowHeight = 30
    With sh.Range(sh.Cells(2, ViewLeft), sh.Cells(2, panelColumn - 1))
        .Merge
        WriteText .Cells(1, 1), title
        .Interior.Color = ColorChrome
        .Font.Size = 13
        .Font.Bold = True
        .HorizontalAlignment = -4131
        .IndentLevel = 1
    End With
    AddButton(sh, sh.Cells(2, panelColumn), ChrW(&H21BB) & "  Retry", "Retry", ColorRaised).Name = "RetryButton"
    AddButton(sh, sh.Cells(2, panelColumn + 1), "■  Stop", "StopGame", ColorHalt).Name = "StopButton"
    With sh.Range(sh.Cells(ViewTop + h + 1, ViewLeft), sh.Cells(ViewTop + h + 1, panelColumn - 1))
        .Merge
        WriteText .Cells(1, 1), goal
        .Font.Color = ColorMuted
        .HorizontalAlignment = -4131
    End With
    With sh.Range(sh.Cells(ViewTop, panelColumn), sh.Cells(ViewTop, panelColumn + 1))
        .Merge
        .Value2 = "MESSAGE"
        .Interior.Color = ColorRaised
        .Font.Color = ColorMuted
        .Font.Size = 9
        .Font.Bold = True
    End With
    With MessageArea()
        .Merge
        .Interior.Color = ColorCard
        .WrapText = True
        .VerticalAlignment = -4160
    End With
    PrepareHud sh, sceneID
    ' Under the goal line, and under the HUD, whose panel the box also spans.
    dialogueTop = ViewTop + h + 3
    If dialogueTop < HudTop + hudRows.Count + 1 Then dialogueTop = HudTop + hudRows.Count + 1
    dialogueRows = 0
    sh.Rows(dialogueTop).Font.Bold = True
    With sh.Range(sh.Cells(dialogueTop + 1, ViewLeft), sh.Cells(dialogueTop + 2, panelColumn + 1))
        .Merge
        .WrapText = True
        .VerticalAlignment = -4160
    End With
    PrepareTiles sh, sceneID
    PrepareMasters sh
    Application.ScreenUpdating = True
    Exit Sub
problem:
    Application.ScreenUpdating = True
    Err.Raise Err.Number, , Err.Description
End Sub

' Create the actor shapes, lowest SortOrder first so higher ones are drawn on top.
' Ties keep table order.
Public Sub CreateActorShapes()
    Dim order() As Long, i As Long, j As Long, k As Long, slots As Long
    slots = ActorCount
    If slots < 1 Then slots = 1
    ReDim actorShapes(1 To slots)
    ReDim drawnLeft(1 To slots)
    ReDim drawnTop(1 To slots)
    ReDim drawnVisible(1 To slots)
    ReDim drawnFlip(1 To slots)
    ReDim drawnSprite(1 To slots)
    With GameSheet()
        originX = .Cells(ViewTop, ViewLeft).Left
        originY = .Cells(ViewTop, ViewLeft).Top
        unitX = (.Cells(ViewTop, ViewLeft + viewW).Left - originX) / viewW
        unitY = (.Cells(ViewTop + viewH, ViewLeft).Top - originY) / viewH
    End With
    If ActorCount = 0 Then Exit Sub
    ReDim order(1 To ActorCount)
    For i = 1 To ActorCount
        k = i
        Do While k > 1
            If Actors(order(k - 1)).SortOrder <= Actors(i).SortOrder Then Exit Do
            order(k) = order(k - 1)
            k = k - 1
        Loop
        order(k) = i
    Next
    For j = 1 To ActorCount
        i = order(j)
        If Actors(i).HasSprite Then Set actorShapes(i) = MakeActorShape(i)
    Next
End Sub

' A copy of the sprite's master, sized to the actor.
Private Function MakeActorShape(ByVal i As Long) As Shape
    Dim shp As Shape
    Set shp = masters(Actors(i).SpriteID).Duplicate
    If Actors(i).Pooled Then shp.Name = "Pool_" & Actors(i).Prefab & "_" & i Else shp.Name = "Actor_" & Actors(i).ID
    shp.AlternativeText = ""
    shp.LockAspectRatio = 0
    shp.Width = Actors(i).SW * unitX
    shp.Height = Actors(i).SH * unitY
    SizeGlyph i, shp
    shp.Visible = False
    If Actors(i).FlipX Then shp.Flip 0
    drawnFlip(i) = Actors(i).FlipX
    drawnSprite(i) = Actors(i).SpriteID
    ' Far from any real position, so the first frame always places the shape.
    drawnLeft(i) = -1E+30
    drawnTop(i) = -1E+30
    Set MakeActorShape = shp
End Function

Private Sub SizeGlyph(ByVal i As Long, ByVal shp As Shape)
    If Len(shp.TextFrame2.TextRange.Text) > 0 Then shp.TextFrame2.TextRange.Font.Size = Application.WorksheetFunction.Max(1, unitY * Actors(i).SH * 0.6)
End Sub

' Another picture. Between two shapes only what differs is written, which is cheap. A picture
' is copied from its master with PickUp and Apply, which carries the fill but not the shape
' type or glyph.
Private Sub ApplySprite(ByVal i As Long)
    Dim shp As Shape, was As Object, fresh As Object, m As Shape
    Set shp = actorShapes(i)
    Set was = Sprites(drawnSprite(i))
    Set fresh = Sprites(Actors(i).SpriteID)
    If imageMasters.Exists(Actors(i).SpriteID) Or imageMasters.Exists(drawnSprite(i)) Then
        Set m = masters(Actors(i).SpriteID)
        m.PickUp
        shp.Apply
        If shp.AutoShapeType <> m.AutoShapeType Then shp.AutoShapeType = m.AutoShapeType
        ' Apply also copies the master's font size.
        SetGlyph shp, m.TextFrame2.TextRange.Text
        SizeGlyph i, shp
    Else
        If RgbOf(fresh, "") <> RgbOf(was, "") Then shp.Fill.ForeColor.RGB = RgbOf(fresh, "")
        If fresh("Shape") <> was("Shape") Then shp.AutoShapeType = ShapeType(fresh("Shape"))
        ' Shape masters are remade whenever the table changes, so the table tells what is drawn.
        If CStr(fresh("Glyph")) <> CStr(was("Glyph")) Then
            shp.TextFrame2.TextRange.Text = CStr(fresh("Glyph"))
            SizeGlyph i, shp
        End If
    End If
    drawnSprite(i) = Actors(i).SpriteID
End Sub

' --- Masters -----------------------------------------------------------------------------------
' One hidden shape per SpriteID on the Game sheet, kept across Play and saved with the book.
' An image is a rectangle filled with the picture, so the book shows it without the file.
' AlternativeText records what the master was made from; a change remakes it.

Private Sub PrepareMasters(ByVal sh As Worksheet)
    Dim i As Long, shp As Shape, key As Variant, path As String, stamp As String, missing As String, kept As Boolean
    Set masters = Dict()
    For i = sh.Shapes.Count To 1 Step -1
        Set shp = sh.Shapes(i)
        If Left$(shp.Name, 7) = "Master_" Then
            If Sprites.Exists(Mid$(shp.Name, 8)) And Not masters.Exists(Mid$(shp.Name, 8)) Then
                masters.Add Mid$(shp.Name, 8), shp
            Else
                shp.Delete
            End If
        End If
    Next
    For Each key In Sprites.Keys
        path = ImageFile(Sprites(key))
        If Len(path) = 0 Then
            KeepMaster sh, CStr(key), ShapeStamp(Sprites(key))
        Else
            stamp = ImageStamp(path)
            kept = False
            If Len(stamp) > 0 Then kept = KeepMaster(sh, CStr(key), stamp & "|" & CStr(Sprites(key)("Glyph")), path)
            If kept Then
            ElseIf HoldsImage(CStr(key)) Then
                ' The file is gone or unreadable: the picture saved in the book stays.
                SetGlyph masters(key), CStr(Sprites(key)("Glyph"))
            Else
                ' No picture at all: draw the shape instead.
                missing = missing & ", " & key
                KeepMaster sh, CStr(key), ShapeStamp(Sprites(key))
            End If
        End If
    Next
    Set imageMasters = Dict()
    For Each key In masters.Keys
        If Left$(masters(key).AlternativeText, 6) = "image|" Then imageMasters.Add key, True
    Next
    If Len(missing) > 0 Then ShowStatus "警告：画像を読み込めないので図形で表示します（" & Mid$(missing, 3) & "）"
End Sub

' Make the master again unless it was made from the same thing. The old master goes only once
' the new one is made, so a picture that cannot be read leaves it in place. False then.
Private Function KeepMaster(ByVal sh As Worksheet, ByVal spriteID As String, ByVal stamp As String, Optional ByVal path As String) As Boolean
    Dim shp As Shape, sprite As Object, failed As Boolean
    KeepMaster = True
    If masters.Exists(spriteID) Then
        If masters(spriteID).AlternativeText = stamp Then Exit Function
    End If
    Set sprite = Sprites(spriteID)
    If Len(path) > 0 Then
        Set shp = sh.Shapes.AddShape(1, 0, 0, 20, 20)
        On Error Resume Next
        shp.Fill.UserPicture path
        failed = (Err.Number <> 0)
        Err.Clear
        On Error GoTo 0
        If failed Then
            shp.Delete
            KeepMaster = False
            Exit Function
        End If
        ' Fill.RotateWithObject is left alone: setting it made Excel crash now and then.
    Else
        Set shp = sh.Shapes.AddShape(1, 0, 0, 20, 20)
    End If
    DrawSprite shp, sprite, Len(path) > 0
    If masters.Exists(spriteID) Then
        masters(spriteID).Delete
        masters.Remove spriteID
    End If
    shp.Name = "Master_" & spriteID
    shp.AlternativeText = stamp
    shp.Visible = False
    masters.Add spriteID, shp
End Function

' Shape type, color, glyph and its look. A picture keeps its fill and its rectangle.
Private Sub DrawSprite(ByVal shp As Shape, ByVal sprite As Object, Optional ByVal picture As Boolean)
    If Not picture Then
        If ShapeType(sprite("Shape")) <> 1 Then shp.AutoShapeType = ShapeType(sprite("Shape"))
        shp.Fill.ForeColor.RGB = RgbOf(sprite, "")
    End If
    shp.Line.Visible = False
    With shp.TextFrame2
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .WordWrap = False
        .TextRange.Font.Bold = True
        .TextRange.Font.Fill.ForeColor.RGB = ColorChrome
    End With
    shp.TextFrame.HorizontalAlignment = -4108
    shp.TextFrame.VerticalAlignment = -4108
    SetGlyph shp, CStr(sprite("Glyph"))
End Sub

Private Sub SetGlyph(ByVal shp As Shape, ByVal glyph As String)
    If shp.TextFrame2.TextRange.Text <> glyph Then shp.TextFrame2.TextRange.Text = glyph
End Sub

Private Function ShapeStamp(ByVal sprite As Object) As String
    ShapeStamp = "shape|" & sprite("Shape") & "|" & RgbOf(sprite, "") & "|" & CStr(sprite("Glyph"))
End Function

Private Function HoldsImage(ByVal spriteID As String) As Boolean
    If masters.Exists(spriteID) Then HoldsImage = (Left$(masters(spriteID).AlternativeText, 6) = "image|")
End Function

' ImagePath relative to the workbook's folder, unless it starts with a drive or \\.
Private Function ImageFile(ByVal sprite As Object) As String
    ImageFile = AssetPath(CStr(sprite("ImagePath")))
End Function

' The file's path, size and time, or "" when it cannot be read or is not a PNG, JPEG, GIF or
' BMP picture. Fill.UserPicture takes any file without an error, so the first bytes are checked.
Private Function ImageStamp(ByVal path As String) As String
    Dim f As Integer, head(0 To 3) As Byte, opened As Boolean
    On Error GoTo unreadable
    If FileLen(path) < 4 Then Exit Function
    f = FreeFile
    Open path For Binary Access Read Shared As #f
    opened = True
    Get #f, 1, head
    Close #f
    opened = False
    If head(0) = &H89 And head(1) = &H50 And head(2) = &H4E And head(3) = &H47 Then
    ElseIf head(0) = &HFF And head(1) = &HD8 Then
    ElseIf head(0) = &H47 And head(1) = &H49 And head(2) = &H46 Then
    ElseIf head(0) = &H42 And head(1) = &H4D Then
    Else
        Exit Function
    End If
    ImageStamp = "image|" & path & "|" & FileLen(path) & "|" & Format$(FileDateTime(path), "yyyymmddhhnnss")
    Exit Function
unreadable:
    If opened Then Close #f
    ImageStamp = ""
End Function

Private Function ShapeType(ByVal kind As String) As Long
    Select Case kind
        Case "RoundedRect": ShapeType = 5
        Case "Oval": ShapeType = 9
        Case "Triangle": ShapeType = 7
        Case Else: ShapeType = 1
    End Select
End Function

' Move each shape to its actor. The fixed camera shows world X 0.5 to ViewW + 0.5 and
' Y 0.5 to ViewH + 0.5; actors wholly outside are hidden.
Public Sub RenderFrame()
    Dim i As Long, l As Double, t As Double, seen As Boolean, cx As Double, cy As Double, edgeL As Double, edgeT As Double
    UpdateHud
    If DialogueDirty Then DrawDialogue
    edgeL = DrawLeft()
    edgeT = DrawTop()
    If HasTiles Then
        If edgeL <> tilesLeft Or edgeT <> tilesTop Then WriteTiles edgeL, edgeT
    End If
    If ActorCount = 0 Then Exit Sub
    For i = 1 To ActorCount
        If Not actorShapes(i) Is Nothing Then
            ' The picture's center: the body's, shifted by the Sprite offset (mirrored with FlipX).
            cx = Actors(i).X + IIf(Actors(i).FlipX, -Actors(i).OffsetX, Actors(i).OffsetX)
            cy = Actors(i).Y + Actors(i).OffsetY
            seen = Actors(i).Alive And cx + Actors(i).SW / 2 > edgeL And cx - Actors(i).SW / 2 < edgeL + viewW _
                And cy + Actors(i).SH / 2 > edgeT And cy - Actors(i).SH / 2 < edgeT + viewH
            ' Invincible after a hit: hidden every other 100 ms.
            If seen And Actors(i).InvincibleLeft > 0 Then seen = (Int(Actors(i).InvincibleLeft / 100) Mod 2 = 0)
            If seen Then
                If Actors(i).SpriteID <> drawnSprite(i) Then ApplySprite i
                l = originX + (cx - Actors(i).SW / 2 - edgeL) * unitX
                t = originY + (cy - Actors(i).SH / 2 - edgeT) * unitY
                If Abs(l - drawnLeft(i)) > 0.05 Then
                    actorShapes(i).Left = l
                    drawnLeft(i) = l
                End If
                If Abs(t - drawnTop(i)) > 0.05 Then
                    actorShapes(i).Top = t
                    drawnTop(i) = t
                End If
                If Actors(i).FlipX <> drawnFlip(i) Then
                    actorShapes(i).Flip 0
                    drawnFlip(i) = Actors(i).FlipX
                End If
            End If
            If seen <> drawnVisible(i) Then
                actorShapes(i).Visible = seen
                drawnVisible(i) = seen
            End If
        End If
    Next
End Sub

' --- Tiles -------------------------------------------------------------------------------------
' The view cells hold each tile's number (TileIndex), hidden by the number format, and one
' conditional format per number paints the cell in its sprite's color. A whole view is one
' write, made only when the view moves to another cell.

Private Sub PrepareTiles(ByVal sh As Worksheet, ByVal sceneID As String)
    Dim view As Range, key As Variant, color As Long
    tilesLeft = -1E+30
    tilesTop = -1E+30
    If Not SceneMaps.Exists(sceneID) Then Exit Sub
    Set view = sh.Cells(ViewTop, ViewLeft).Resize(viewH, viewW)
    view.NumberFormat = ";;;"
    For Each key In TileIndex.Keys
        color = ColorEdge
        If Not IsEmpty(TileKinds(key)("SpriteID")) Then color = RgbOf(Sprites(TileKinds(key)("SpriteID")), "")
        ' Type xlCellValue, Operator xlEqual.
        view.FormatConditions.Add(1, 3, "=" & TileIndex(key)).Interior.Color = color
    Next
End Sub

Private Sub WriteTiles(ByVal edgeL As Double, ByVal edgeT As Double)
    Dim grid As Variant, codes() As Variant, r As Long, c As Long, wr As Long, wc As Long
    grid = SceneMaps(sceneNow)
    ReDim codes(1 To viewH, 1 To viewW)
    For r = 1 To viewH
        wr = CLng(edgeT - 0.5) + r
        For c = 1 To viewW
            wc = CLng(edgeL - 0.5) + c
            If wr >= 1 And wr <= WorldH And wc >= 1 And wc <= WorldW Then
                If Len(grid(wr, wc)) > 0 Then codes(r, c) = TileIndex(grid(wr, wc))
            End If
        Next
    Next
    GameSheet().Cells(ViewTop, ViewLeft).Resize(viewH, viewW).Value2 = codes
    tilesLeft = edgeL
    tilesTop = edgeT
End Sub

' For tests: the tile number drawn in view cell (row, column), counted from 1.
Public Function ViewTile(ByVal r As Long, ByVal c As Long) As Variant
    ViewTile = GameSheet().Cells(ViewTop + r - 1, ViewLeft + c - 1).Value2
End Function

' --- Dialogue ----------------------------------------------------------------------------------

Private Sub DrawDialogue()
    Dim sh As Worksheet, lineID As String, line As Object, k As Long, n As Long, text As String, mark As String
    DialogueDirty = False
    Set sh = GameSheet()
    If dialogueRows > 0 Then
        With sh.Range(sh.Cells(dialogueTop, ViewLeft), sh.Cells(dialogueTop + dialogueRows - 1, panelColumn + 1))
            .ClearContents
            .Interior.Color = ThisWorkbook.Styles("Normal").Interior.Color
        End With
        dialogueRows = 0
    End If
    lineID = DialogueLine()
    If Len(lineID) = 0 Then Exit Sub
    Set line = DialogueLines(lineID)
    If DialogueChoices.Exists(lineID) Then n = DialogueChoices(lineID).Count
    dialogueRows = 3 + n
    sh.Range(sh.Cells(dialogueTop, ViewLeft), sh.Cells(dialogueTop + dialogueRows - 1, panelColumn + 1)).Interior.Color = ColorCard
    WriteText sh.Cells(dialogueTop, ViewLeft), CStr(line("Speaker"))
    text = CStr(line("Text"))
    ' A line without choices goes on with Confirm.
    If n = 0 Then text = text & "  " & ChrW(&H25BC)
    WriteText sh.Cells(dialogueTop + 1, ViewLeft), text
    For k = 1 To n
        If k = DialogueCursor() Then mark = ChrW(&H25B6) & " " Else mark = "    "
        WriteText sh.Cells(dialogueTop + 2 + k, ViewLeft), mark & CStr(DialogueChoices(lineID)(k)("Label"))
    Next
End Sub

' For tests: the dialogue box as drawn, its rows joined by "|"; "" when closed.
Public Function DialogueShown() As String
    Dim sh As Worksheet, k As Long
    If dialogueRows = 0 Then Exit Function
    Set sh = GameSheet()
    DialogueShown = sh.Cells(dialogueTop, ViewLeft).Text & "|" & sh.Cells(dialogueTop + 1, ViewLeft).Text
    For k = 1 To dialogueRows - 3
        DialogueShown = DialogueShown & "|" & sh.Cells(dialogueTop + 2 + k, ViewLeft).Text
    Next
End Function

' One row a slot under MESSAGE: the label, then the value or a gauge.
Private Sub PrepareHud(ByVal sh As Worksheet, ByVal sceneID As String)
    Dim rows As Collection, i As Long, k As Long, row As Variant, pos As Long
    Set hudRows = New Collection
    If Not HudSlots.Exists(sceneID) Then Exit Sub
    Set rows = HudSlots(sceneID)
    ' Slot order, ties impossible: Slot is unique in a scene.
    For i = 1 To 8
        For Each row In rows
            If row("Slot") = i Then hudRows.Add row
        Next
    Next
    ReDim hudShown(1 To hudRows.Count)
    With sh.Range(sh.Cells(HudTop - 1, panelColumn), sh.Cells(HudTop - 1, panelColumn + 1))
        .Merge
        .Value2 = "HUD"
        .Interior.Color = ColorRaised
        .Font.Color = ColorMuted
        .Font.Size = 9
        .Font.Bold = True
    End With
    For k = 1 To hudRows.Count
        pos = HudTop + k - 1
        WriteText sh.Cells(pos, panelColumn), CStr(hudRows(k)("Label"))
        sh.Cells(pos, panelColumn).Font.Color = ColorMuted
        sh.Range(sh.Cells(pos, panelColumn), sh.Cells(pos, panelColumn + 1)).Interior.Color = ColorCard
        hudShown(k) = vbNullChar
    Next
End Sub

' Rewrites only the slots whose text changed, and only after a variable changed.
Private Sub UpdateHud()
    Dim k As Long, text As String, row As Object
    If hudRows Is Nothing Then Exit Sub
    If Not HudDirty Then Exit Sub
    HudDirty = False
    For k = 1 To hudRows.Count
        Set row = hudRows(k)
        text = HudText(row)
        If text <> hudShown(k) Then
            WriteText GameSheet().Cells(HudTop + k - 1, panelColumn + 1), text
            hudShown(k) = text
        End If
    Next
End Sub

Private Function HudText(ByVal row As Object) As String
    Dim v As Variant, top As Double, filled As Long, share As Double
    v = VariableValue(row("Variable"))
    If IsEmpty(row("MaxVariable")) Then
        If VarType(v) = vbBoolean Then HudText = IIf(v, "TRUE", "FALSE") Else HudText = CStr(v)
        Exit Function
    End If
    top = VariableValue(row("MaxVariable"))
    ' Clamp as a Double first: a huge ratio would overflow a Long.
    If top > 0 Then share = GaugeCells * v / top + 0.5
    If share < 0 Then share = 0
    If share > GaugeCells Then share = GaugeCells
    filled = Int(share)
    HudText = Replace(Space$(filled), " ", ChrW(&H25A0)) & Replace(Space$(GaugeCells - filled), " ", ChrW(&H25A1)) & " " & CStr(v) & " / " & CStr(top)
End Function

' For tests: the text of HUD slot k as drawn.
Public Function HudShownText(ByVal k As Long) As String
    HudShownText = GameSheet().Cells(HudTop + k - 1, panelColumn + 1).Text
End Function

Private Function MessageArea() As Range
    With GameSheet()
        Set MessageArea = .Range(.Cells(ViewTop + 1, panelColumn), .Cells(ViewTop + 2, panelColumn + 1))
    End With
End Function

Public Sub ShowMessage(ByVal text As String)
    If panelColumn = 0 Then Exit Sub
    WriteText MessageArea().Cells(1, 1), text
End Sub

Public Function MessageText() As String
    If panelColumn = 0 Then Exit Function
    MessageText = CStr(MessageArea().Cells(1, 1).Value2)
End Function

' Fit the viewport in about 560 x 400 points. Below 12 points a column is narrower than one
' character, where ColumnWidth no longer scales linearly, so large views grow past that box.
Private Function CellSize(ByVal w As Long, ByVal h As Long) As Double
    Dim size As Double
    size = Int(560 / w)
    If Int(400 / h) < size Then size = Int(400 / h)
    If size > 32 Then size = 32
    If size < 12 Then size = 12
    CellSize = size
End Function

' ColumnWidth is in characters of the Normal font; measure two widths to convert points.
Private Sub SetColumnPoints(ByVal sh As Worksheet, ByVal first As Long, ByVal last As Long, ByVal points As Double)
    Dim probe As Range, w10 As Double, w20 As Double, units As Double
    Set probe = sh.Columns(first)
    probe.ColumnWidth = 10
    w10 = probe.Width
    probe.ColumnWidth = 20
    w20 = probe.Width
    units = 10 + (points - w10) * 10 / (w20 - w10)
    If units < 0.5 Then units = 0.5
    sh.Range(sh.Columns(first), sh.Columns(last)).ColumnWidth = units
End Sub
