Option Explicit

' The Game sheet is rebuilt on every Play: the title in row 1, the message in row 2 like a
' formula bar, and the viewport from B4 framed like a selection, with one square cell per world
' unit: ViewW columns by ViewH rows. The side panel sits one column to its right.
Public Const ViewTop As Long = 4
Public Const ViewLeft As Long = 2
Public CellPoints As Double
Private panelColumn As Long, viewW As Long, viewH As Long
' One shape per actor with a Sprite, created at the start of a run and reused every frame.
' The drawn* arrays remember what the shape shows, so a frame only writes what changed.
Private actorShapes() As Shape
Private drawnLeft() As Double, drawnTop() As Double, drawnVisible() As Boolean, drawnFlip() As Boolean
Private drawnSprite() As String
' The picture's size in cells, its rotation and opacity as last written (-1: write it again).
Private drawnW() As Double, drawnH() As Double, drawnAngle() As Double, drawnOpacity() As Double
' PopText and Burst draw from pools made at the start of a run, only for a scene whose rules
' use them; the fade is one rectangle over the view. All sit above the actors.
Private popShapes() As Shape, popText() As String, popOn() As Boolean, popLeft() As Double, popTop() As Double
Private sparkShapes() As Shape, sparkSprite() As String, sparkOn() As Boolean, sparkLeft() As Double, sparkTop() As Double
Private hasPops As Boolean, hasSparks As Boolean
Private fadeShape As Shape, fadeShown As Double
Private Const PopWidth As Double = 6
' Tile pictures (docs/段階9計画.md section 5): one picture shape per tile kind and view cell,
' made when first needed and kept; a view cell shows the one of the tile under it.
Private tilePictures As Object     ' TileCode -> True when its sprite is a picture
Private tileShapes As Object       ' "TileCode|row|column" -> Shape
Private tileShown() As String      ' per view cell: the TileCode whose picture shows, "" for none
Private tileShapeCount As Long, tileWarned As Boolean
Private Const MaxTileShapes As Long = 2048
Public SmoothTiles As Boolean
Private Type MapTile
    x As Long
    y As Long
    code As String
    pic As Shape
    picture As Boolean
    shown As Boolean
    w As Double
    h As Double
End Type
Private mapTiles() As MapTile, mapTileCount As Long
Private masters As Object          ' SpriteID -> its master shape on the Game sheet
Private imageMasters As Object     ' SpriteID -> True when its master is a picture
' The view edges the tiles were last written for.
Private tilesLeft As Double, tilesTop As Double
' Excel rounds row heights and column widths, so the drawing scale is measured from the
' viewport cells rather than taken from CellPoints.
Private originX As Double, originY As Double, unitX As Double, unitY As Double
' HUD rows of this scene in Slot order, and the text each shows.
Private hudRows As Collection, hudShown() As String
' hudStep is the rows a slot takes: two when the view is tall enough for large values.
Private hudStep As Long
' The dialogue box: a row for the speaker, two merged rows for the text, then one row a
' choice. It starts one row below the goal line; dialogueRows is how many rows it paints now.
Private dialogueTop As Long, dialogueRows As Long
Private Const GaugeCells As Long = 6
' The debug panel: four columns right of the side panel, one column apart, from the view's
' top row (docs/段階11計画.md section 5.3). debugKinds holds "head" or "body" for each row drawn.
Private debugColumn As Long, debugRows As Long, debugKinds() As String
Private Const DebugColumns As Long = 4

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
    ' A scene with the mouse left the sheet protected (GuardSheet).
    If sh.ProtectContents Or sh.ProtectDrawingObjects Then sh.Unprotect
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
    sh.Columns(1).ColumnWidth = 3
    CellPoints = CellSize(w, h)
    SetColumnPoints sh, ViewLeft, ViewLeft + w - 1, CellPoints
    sh.Range(sh.Rows(ViewTop), sh.Rows(ViewTop + h - 1)).RowHeight = CellPoints
    panelColumn = ViewLeft + w + 1
    sh.Columns(panelColumn - 1).ColumnWidth = 2
    sh.Columns(panelColumn).ColumnWidth = 14
    sh.Columns(panelColumn + 1).ColumnWidth = 22
    sh.Cells(ViewTop, ViewLeft).Resize(h, w).Interior.Color = RgbOf(s, "BG")
    sh.Rows(1).RowHeight = 34
    CentreGame sh, w, h
    With sh.Range(sh.Cells(1, ViewLeft), sh.Cells(1, panelColumn - 2))
        .Merge
        WriteText .Cells(1, 1), title
        .Font.Size = 18
        .Font.Bold = True
        .HorizontalAlignment = -4131
        ' The row also holds the margin above, so the title sits at its foot.
        .VerticalAlignment = -4107
    End With
    ' The message, over the viewport; Retry and Stop over the panel. Two lines fit.
    sh.Rows(2).RowHeight = 38
    DrawViewFrame sh.Cells(ViewTop, ViewLeft).Resize(h, w)
    With sh.Cells(2, 1)
        .Value2 = "fx"
        .Font.Bold = True
        .Font.Italic = True
        .Font.Color = ColorGo
        .HorizontalAlignment = -4152
        .VerticalAlignment = -4108
    End With
    With MessageArea()
        .Merge
        .Interior.Color = ColorCard
        .WrapText = True
        .HorizontalAlignment = -4131
        .VerticalAlignment = -4108
        .BorderAround LineStyle:=1, Weight:=2, Color:=ColorEdge
    End With
    AddButton(sh, sh.Cells(2, panelColumn), ChrW(&H21BB) & "  Retry", "Retry", ColorRaised).Name = "RetryButton"
    AddButton(sh, sh.Cells(2, panelColumn + 1), "■  Stop", "StopGame", ColorInk).Name = "StopButton"
    ' The debug halt and its step, over the debug panel.
    debugColumn = panelColumn + 3
    debugRows = 0
    sh.Columns(debugColumn - 1).ColumnWidth = 2
    sh.Columns(debugColumn).ColumnWidth = 14
    sh.Columns(debugColumn + 1).ColumnWidth = 12
    sh.Columns(debugColumn + 2).ColumnWidth = 20
    sh.Columns(debugColumn + 3).ColumnWidth = 34
    AddButton(sh, sh.Cells(2, debugColumn), ChrW(&H23F8) & "  調べる", "ToggleHalt", ColorRaised).Name = "HaltButton"
    AddButton(sh, sh.Cells(2, debugColumn + 1), "1 ステップ", "DebugStepButton", ColorRaised).Name = "StepButton"
    With sh.Range(sh.Cells(ViewTop + h + 1, ViewLeft), sh.Cells(ViewTop + h + 1, panelColumn - 1))
        .Merge
        WriteText .Cells(1, 1), goal
        .Font.Color = ColorMuted
        .HorizontalAlignment = -4131
    End With
    PrepareHud sh, sceneID
    DrawControls sh, sceneID
    ' Under the goal line, and under the HUD, whose panel the box also spans.
    dialogueTop = ViewTop + h + 3
    If dialogueTop < ViewTop + hudRows.Count * hudStep + 1 Then dialogueTop = ViewTop + hudRows.Count * hudStep + 1
    dialogueRows = 0
    ' The speaker. Only the box's columns: the debug panel shares its rows.
    With sh.Range(sh.Cells(dialogueTop, ViewLeft), sh.Cells(dialogueTop, panelColumn + 1)).Font
        .Bold = True
        .Color = ColorGo
    End With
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

' --- Centring ----------------------------------------------------------------------------------
' Excel shows a sheet from its top left. Column A and row 1 take up half of the room the window
' leaves, so the screen sits in the middle. Cell addresses stay the same.

' Points of cells the window shows. UsableWidth and UsableHeight leave out the scroll bars and
' the tabs, but not the headings, which Home hides and Game shows.
Public Function RoomAcross(ByVal headings As Boolean) As Double
    RoomAcross = ThisWorkbook.Windows(1).UsableWidth * 100 / ThisWorkbook.Windows(1).Zoom - IIf(headings, 19.5, 0)
End Function

Public Function RoomDown(ByVal headings As Boolean) As Double
    RoomDown = ThisWorkbook.Windows(1).UsableHeight * 100 / ThisWorkbook.Windows(1).Zoom - IIf(headings, 15, 0)
End Function

' The margin before content of this size: 0 when it does not fit.
Public Function CentreMargin(ByVal room As Double, ByVal size As Double) As Double
    If room > size Then CentreMargin = (room - size) / 2
End Function

' The view with the panel at its right. Measured at Play and Retry: a window resized during a
' run keeps its margins until then, because the shapes are placed from them.
Private Sub CentreGame(ByVal sh As Worksheet, ByVal w As Long, ByVal h As Long)
    Dim size As Double, margin As Double, least As Double, room As Double, box As Double
    If ActiveSheet Is sh Then ActiveWindow.ScrollColumn = 1: ActiveWindow.ScrollRow = 1
    least = sh.Columns(1).Width
    size = sh.Cells(1, panelColumn + 2).Left - least
    margin = CentreMargin(RoomAcross(True), size)
    If margin > least Then SetColumnPoints sh, 1, 1, margin
    ' The title, the message, a gap, the view and the goal line. In a project with
    ' dialogues the box opens below them, so its rows stay in the window where they can.
    size = 34 + 38 + 18 + h * CellPoints + 36
    room = RoomDown(True)
    margin = CentreMargin(room, size)
    box = DialogueRoom()
    If margin > room - size - box Then margin = room - size - box
    If margin > 409 - 34 Then margin = 409 - 34
    If margin > 0 Then sh.Rows(1).RowHeight = 34 + margin
End Sub

' Points the tallest dialogue box takes: the blank row above it, the speaker, two rows of text and the choices.
Private Function DialogueRoom() As Double
    Dim key As Variant, most As Long
    If DialogueLines.Count = 0 Then Exit Function
    For Each key In DialogueChoices.Keys
        If DialogueChoices(key).Count > most Then most = DialogueChoices(key).Count
    Next
    DialogueRoom = (4 + most) * 18
End Function

' The viewport's frame and handle, drawn just outside its cells like a selected range.
Private Sub DrawViewFrame(ByVal view As Range)
    Dim shp As Shape
    Set shp = view.Worksheet.Shapes.AddShape(1, view.Left - 1.5, view.Top - 1.5, view.Width + 3, view.Height + 3)
    shp.Name = "ViewFrame"
    shp.Fill.Visible = False
    shp.Line.ForeColor.RGB = ColorGo
    shp.Line.Weight = 2.25
    Set shp = view.Worksheet.Shapes.AddShape(1, view.Left + view.Width, view.Top + view.Height, 7, 7)
    shp.Name = "ViewHandle"
    shp.Fill.ForeColor.RGB = ColorGo
    shp.Line.ForeColor.RGB = ColorCard
    shp.Line.Weight = 0.75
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
    ReDim drawnW(1 To slots)
    ReDim drawnH(1 To slots)
    ReDim drawnAngle(1 To slots)
    ReDim drawnOpacity(1 To slots)
    With GameSheet()
        originX = .Cells(ViewTop, ViewLeft).Left
        originY = .Cells(ViewTop, ViewLeft).Top
        unitX = (.Cells(ViewTop, ViewLeft + viewW).Left - originX) / viewW
        unitY = (.Cells(ViewTop + viewH, ViewLeft).Top - originY) / viewH
    End With
    PrepareTilePictures
    If ActorCount > 0 Then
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
    End If
    PrepareEffects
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
    drawnW(i) = Actors(i).SW
    drawnH(i) = Actors(i).SH
    SizeGlyph i, shp
    shp.Visible = False
    If Actors(i).FlipX Then shp.Flip 0
    drawnFlip(i) = Actors(i).FlipX
    drawnSprite(i) = Actors(i).SpriteID
    ' The master is upright and opaque; a flip is followed by writing the angle again.
    drawnAngle(i) = IIf(Actors(i).FlipX, -1, 0)
    drawnOpacity(i) = 100
    ' Far from any real position, so the first frame always places the shape.
    drawnLeft(i) = -1E+30
    drawnTop(i) = -1E+30
    Set MakeActorShape = shp
End Function

Private Sub SizeGlyph(ByVal i As Long, ByVal shp As Shape)
    If Len(shp.TextFrame2.TextRange.Text) > 0 Then shp.TextFrame2.TextRange.Font.Size = Application.WorksheetFunction.Max(1, unitY * Actors(i).SH * Actors(i).ScaleY * 0.6)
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
        ' Apply also copies the master's font size, and its fill's transparency.
        SetGlyph shp, m.TextFrame2.TextRange.Text
        SizeGlyph i, shp
        drawnOpacity(i) = -1
    Else
        If RgbOf(fresh, "") <> RgbOf(was, "") Then shp.Fill.ForeColor.RGB = RgbOf(fresh, "")
        If fresh("Shape") <> was("Shape") Then shp.AutoShapeType = ShapeType(fresh("Shape"))
        ' Shape masters are remade whenever the table changes, so the table tells what is drawn.
        If CStr(fresh("Glyph")) <> CStr(was("Glyph")) Then
            shp.TextFrame2.TextRange.Text = CStr(fresh("Glyph"))
            SizeGlyph i, shp
        End If
        ' A new color or glyph is drawn opaque: the opacity is written again.
        drawnOpacity(i) = -1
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
        .TextRange.Font.Fill.ForeColor.RGB = ColorInk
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

Public Function ShapeType(ByVal kind As String) As Long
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
    Dim w As Double, h As Double, blink As Double, hw As Double, hh As Double
    ' A line showing {Var.} values is drawn again when a variable changed.
    If HudDirty And DialogueOpen() Then DialogueDirty = True
    UpdateHud
    If DialogueDirty Then DrawDialogue
    edgeL = DrawLeft()
    edgeT = DrawTop()
    If HasTiles Then
        If edgeL <> tilesLeft Or edgeT <> tilesTop Then WriteTiles edgeL, edgeT
    End If
    For i = 1 To ActorCount
        If Not actorShapes(i) Is Nothing Then
            ' The picture's center: the body's, shifted by the Sprite offset (mirrored with FlipX).
            cx = Actors(i).X + IIf(Actors(i).FlipX, -Actors(i).OffsetX, Actors(i).OffsetX)
            cy = Actors(i).Y + Actors(i).OffsetY
            w = Actors(i).SW * Actors(i).ScaleX
            h = Actors(i).SH * Actors(i).ScaleY
            ' A turned picture is seen by the circle around it.
            If Actors(i).Angle = 0 Then
                hw = w / 2
                hh = h / 2
            Else
                hw = Sqr((w * unitX) ^ 2 + (h * unitY) ^ 2) / 2
                hh = hw / unitY
                hw = hw / unitX
            End If
            seen = Actors(i).Alive And Actors(i).Opacity > 0 And cx + hw > edgeL And cx - hw < edgeL + viewW _
                And cy + hh > edgeT And cy - hh < edgeT + viewH
            ' Invincible after a hit, or Blink: hidden every other 100 ms of the longer of the two.
            blink = Actors(i).InvincibleLeft
            If Actors(i).BlinkLeft > blink Then blink = Actors(i).BlinkLeft
            If seen And blink > 0 Then seen = (Int(blink / 100) Mod 2 = 0)
            If seen Then
                If Actors(i).SpriteID <> drawnSprite(i) Then ApplySprite i
                If w <> drawnW(i) Or h <> drawnH(i) Then
                    ' Excel turns a rotated shape about its center when resized; the angle is
                    ' written again after, and the place below.
                    actorShapes(i).Width = w * unitX
                    actorShapes(i).Height = h * unitY
                    If h <> drawnH(i) Then SizeGlyph i, actorShapes(i)
                    drawnW(i) = w
                    drawnH(i) = h
                    drawnLeft(i) = -1E+30
                    drawnTop(i) = -1E+30
                    drawnAngle(i) = -1
                End If
                l = originX + (cx - w / 2 - edgeL) * unitX
                t = originY + (cy - h / 2 - edgeT) * unitY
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
                    ' A flip mirrors the rotation too.
                    drawnAngle(i) = -1
                End If
                If Actors(i).Angle <> drawnAngle(i) Then
                    actorShapes(i).Rotation = Actors(i).Angle
                    drawnAngle(i) = Actors(i).Angle
                End If
                If Actors(i).Opacity <> drawnOpacity(i) Then
                    SetOpacity actorShapes(i), Actors(i).Opacity
                    drawnOpacity(i) = Actors(i).Opacity
                End If
            End If
            If seen <> drawnVisible(i) Then
                actorShapes(i).Visible = seen
                drawnVisible(i) = seen
            End If
        End If
    Next
    If hasSparks Then DrawSparks edgeL, edgeT
    If hasPops Then DrawPops edgeL, edgeT
    If Not fadeShape Is Nothing Then
        If FadeLevel <> fadeShown Then
            If FadeLevel > 0 Then fadeShape.Fill.Transparency = 1 - FadeLevel
            If (FadeLevel > 0) <> (fadeShown > 0) Then fadeShape.Visible = (FadeLevel > 0)
            fadeShown = FadeLevel
        End If
    End If
End Sub

' The fill and the glyph, 100 opaque to 0 clear (0 is drawn by hiding the shape instead).
Private Sub SetOpacity(ByVal shp As Shape, ByVal opacity As Double)
    shp.Fill.Transparency = 1 - opacity / 100
    If Len(shp.TextFrame2.TextRange.Text) > 0 Then shp.TextFrame2.TextRange.Font.Fill.Transparency = 1 - opacity / 100
End Sub

' --- Floating text, particles and the fade -----------------------------------------------------

Private Sub PrepareEffects()
    Dim sh As Worksheet, k As Long, shp As Shape
    Set sh = GameSheet()
    hasSparks = SceneUses(sceneNow, "Burst")
    hasPops = SceneUses(sceneNow, "PopText")
    Set fadeShape = Nothing
    If hasSparks Then
        ReDim sparkShapes(1 To SparkSlots)
        ReDim sparkSprite(1 To SparkSlots)
        ReDim sparkOn(1 To SparkSlots)
        ReDim sparkLeft(1 To SparkSlots)
        ReDim sparkTop(1 To SparkSlots)
        For k = 1 To SparkSlots
            Set shp = sh.Shapes.AddShape(1, 0, 0, SparkSize * unitX, SparkSize * unitY)
            shp.Name = "Spark_" & k
            shp.Line.Visible = False
            shp.Visible = False
            sparkLeft(k) = -1E+30
            sparkTop(k) = -1E+30
            Set sparkShapes(k) = shp
        Next
    End If
    If hasPops Then
        ReDim popShapes(1 To PopSlots)
        ReDim popText(1 To PopSlots)
        ReDim popOn(1 To PopSlots)
        ReDim popLeft(1 To PopSlots)
        ReDim popTop(1 To PopSlots)
        For k = 1 To PopSlots
            ' Horizontal text, centered in a box PopWidth cells wide and one cell high.
            Set shp = sh.Shapes.AddTextbox(1, 0, 0, PopWidth * unitX, unitY)
            shp.Name = "Pop_" & k
            shp.Fill.Visible = False
            shp.Line.Visible = False
            With shp.TextFrame2
                .MarginLeft = 0
                .MarginRight = 0
                .MarginTop = 0
                .MarginBottom = 0
                .WordWrap = False
                .AutoSize = 0
                .VerticalAnchor = 3
                .TextRange.ParagraphFormat.Alignment = 2
                With .TextRange.Font
                    .Bold = True
                    .Size = Application.WorksheetFunction.Max(6, unitY * 0.6)
                    .Fill.ForeColor.RGB = RGB(255, 255, 255)
                    .Line.Visible = True
                    .Line.ForeColor.RGB = RGB(0, 0, 0)
                    .Line.Weight = 0.75
                End With
            End With
            shp.Visible = False
            popLeft(k) = -1E+30
            popTop(k) = -1E+30
            Set popShapes(k) = shp
        Next
    End If
    If SceneUses(sceneNow, "FadeOut") Or SceneUses(sceneNow, "FadeIn") Then
        Set fadeShape = sh.Shapes.AddShape(1, originX, originY, viewW * unitX, viewH * unitY)
        fadeShape.Name = "Fade"
        fadeShape.Fill.ForeColor.RGB = RGB(0, 0, 0)
        fadeShape.Line.Visible = False
        fadeShape.Visible = False
        fadeShown = 0
    End If
End Sub

Private Sub DrawSparks(ByVal edgeL As Double, ByVal edgeT As Double)
    Dim k As Long, seen As Boolean, l As Double, t As Double, sprite As Object
    For k = 1 To SparkSlots
        With Sparks(k)
            seen = .Live And .X >= edgeL And .X <= edgeL + viewW And .Y >= edgeT And .Y <= edgeT + viewH
            If seen Then
                If .SpriteID <> sparkSprite(k) Then
                    Set sprite = Sprites(.SpriteID)
                    sparkShapes(k).AutoShapeType = ShapeType(sprite("Shape"))
                    sparkShapes(k).Fill.ForeColor.RGB = RgbOf(sprite, "")
                    sparkSprite(k) = .SpriteID
                End If
                l = originX + (.X - SparkSize / 2 - edgeL) * unitX
                t = originY + (.Y - SparkSize / 2 - edgeT) * unitY
                If Abs(l - sparkLeft(k)) > 0.05 Then
                    sparkShapes(k).Left = l
                    sparkLeft(k) = l
                End If
                If Abs(t - sparkTop(k)) > 0.05 Then
                    sparkShapes(k).Top = t
                    sparkTop(k) = t
                End If
            End If
        End With
        If seen <> sparkOn(k) Then
            sparkShapes(k).Visible = seen
            sparkOn(k) = seen
        End If
    Next
End Sub

Private Sub DrawPops(ByVal edgeL As Double, ByVal edgeT As Double)
    Dim k As Long, seen As Boolean, l As Double, t As Double, y As Double
    For k = 1 To PopSlots
        y = PopY(k)
        seen = Pops(k).Live And Pops(k).X >= edgeL And Pops(k).X <= edgeL + viewW And y >= edgeT And y <= edgeT + viewH
        If seen Then
            If Pops(k).Text <> popText(k) Or Not popOn(k) Then
                popShapes(k).TextFrame2.TextRange.Text = Pops(k).Text
                popText(k) = Pops(k).Text
            End If
            ' Kept inside the view near its edges.
            l = Pops(k).X - PopWidth / 2
            If l > edgeL + viewW - PopWidth Then l = edgeL + viewW - PopWidth
            If l < edgeL Then l = edgeL
            l = originX + (l - edgeL) * unitX
            t = originY + (y - 0.5 - edgeT) * unitY
            If Abs(l - popLeft(k)) > 0.05 Then
                popShapes(k).Left = l
                popLeft(k) = l
            End If
            If Abs(t - popTop(k)) > 0.05 Then
                popShapes(k).Top = t
                popTop(k) = t
            End If
        End If
        If seen <> popOn(k) Then
            popShapes(k).Visible = seen
            popOn(k) = seen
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
        If Not IsEmpty(TileKinds(key)("SpriteID")) Then
            color = RgbOf(Sprites(TileKinds(key)("SpriteID")), "")
        ElseIf TileKinds(key)("Solid") Then
            color = ColorTile
        Else
            color = RgbOf(Scenes(sceneID), "BG")
        End If
        ' Type xlCellValue, Operator xlEqual.
        view.FormatConditions.Add(1, 3, "=" & TileIndex(key)).Interior.Color = color
    Next
End Sub

Private Sub WriteTiles(ByVal edgeL As Double, ByVal edgeT As Double)
    Dim grid As Variant, codes() As Variant, r As Long, c As Long, wr As Long, wc As Long, code As String
    If SmoothTiles Then
        MoveTiles edgeL, edgeT
        tilesLeft = edgeL
        tilesTop = edgeT
        Exit Sub
    End If
    grid = SceneMaps(sceneNow)
    ReDim codes(1 To viewH, 1 To viewW)
    For r = 1 To viewH
        wr = CLng(edgeT - 0.5) + r
        For c = 1 To viewW
            wc = CLng(edgeL - 0.5) + c
            code = ""
            If wr >= 1 And wr <= WorldH And wc >= 1 And wc <= WorldW Then code = grid(wr, wc)
            If Len(code) > 0 Then codes(r, c) = TileIndex(code)
            If tilePictures.Count > 0 Then
                If Not tilePictures.Exists(code) Then code = ""
                If code <> tileShown(r, c) Then ShowTilePicture r, c, code
            End If
        Next
    Next
    GameSheet().Cells(ViewTop, ViewLeft).Resize(viewH, viewW).Value2 = codes
    tilesLeft = edgeL
    tilesTop = edgeT
End Sub

' The tiles whose sprite is a picture; their shapes are made as the view comes to them.
Private Sub PrepareTilePictures()
    Dim key As Variant, i As Long
    SmoothTiles = False
    Erase mapTiles
    Set tilePictures = Dict()
    Set tileShapes = Dict()
    tileShapeCount = 0
    tileWarned = False
    If Not HasTiles Then Exit Sub
    For i = 1 To ActorCount
        If Actors(i).Control = ControlPlatformer Then
            SmoothTiles = IndexMapTiles()
            If SmoothTiles Then Exit Sub
            Exit For
        End If
    Next
    ReDim tileShown(1 To viewH, 1 To viewW)
    For Each key In TileKinds.Keys
        If Not IsEmpty(TileKinds(key)("SpriteID")) Then
            If imageMasters.Exists(TileKinds(key)("SpriteID")) Then tilePictures.Add key, True
        End If
    Next
End Sub

' Keep a stable shape per world cell whose tile is drawn. A tile with neither a sprite nor Solid
' shows the scene's background, which the view cells already have, so it needs no shape.
' Large maps stay on the bounded cell renderer.
Private Function IndexMapTiles() As Boolean
    Dim grid As Variant, r As Long, c As Long, filled As Long
    grid = SceneMaps(sceneNow)
    ReDim mapTiles(1 To MaxTileShapes)
    mapTileCount = 0
    For r = 1 To WorldH
        For c = 1 To WorldW
            If Len(grid(r, c)) > 0 Then
                If filled = MaxTileShapes Then Exit Function
                filled = filled + 1
                If TileKinds(grid(r, c))("Solid") Or Not IsEmpty(TileKinds(grid(r, c))("SpriteID")) Then
                    mapTileCount = mapTileCount + 1
                    With mapTiles(mapTileCount)
                        .x = c
                        .y = r
                        .code = grid(r, c)
                    End With
                End If
            End If
        Next
    Next
    IndexMapTiles = True
End Function

Private Function MakeMapTile(ByRef tile As MapTile) As Shape
    Dim shp As Shape, id As String
    id = CStr(TileKinds(tile.code)("SpriteID"))
    If imageMasters.Exists(id) Then
        tile.picture = True
        Set shp = masters(id).Duplicate
        shp.AlternativeText = ""
        shp.LockAspectRatio = 0
        If Len(shp.TextFrame2.TextRange.Text) > 0 Then shp.TextFrame2.TextRange.Font.Size = Application.WorksheetFunction.Max(1, unitY * 0.6)
    Else
        Set shp = GameSheet().Shapes.AddShape(1, originX, originY, unitX, unitY)
        shp.Visible = False
        shp.Line.Visible = False
        shp.Fill.Solid
        shp.Fill.ForeColor.RGB = ColorTile
        If Len(id) > 0 Then shp.Fill.ForeColor.RGB = RgbOf(Sprites(id), "")
    End If
    shp.Name = "MapTile_" & tile.x & "_" & tile.y
    shp.ZOrder 1
    Set MakeMapTile = shp
End Function

' Trim the outermost tiles to the viewport. Avoid Excel writes on the stationary axis.
Private Sub MoveTiles(ByVal edgeL As Double, ByVal edgeT As Double)
    Dim i As Long, x As Double, y As Double, w As Double, h As Double
    For i = 1 To mapTileCount
        With mapTiles(i)
            x = .x - 0.5 - edgeL
            y = .y - 0.5 - edgeT
            If x > -1 And x < viewW And y > -1 And y < viewH Then
                If .pic Is Nothing Then Set .pic = MakeMapTile(mapTiles(i))
                If Not .shown Or edgeL <> tilesLeft Then
                    w = 1
                    If x < 0 Then w = 1 + x: x = 0
                    If x + w > viewW Then w = viewW - x
                    If w <> .w Or w < 1 Then
                        .pic.Width = w * unitX
                        ' A resized picture fill stretches. Keep the texture at world scale
                        ' and shift its center toward the edge that lies outside the view.
                        If .picture And (w < 1 Or .w > 0) Then
                            With .pic.PictureFormat.Crop
                                .PictureWidth = unitX
                                .PictureOffsetX = IIf(x = 0, -1, 1) * (1 - w) * unitX / 2
                            End With
                        End If
                    End If
                    .w = w
                    .pic.Left = originX + x * unitX
                End If
                If Not .shown Or edgeT <> tilesTop Then
                    h = 1
                    If y < 0 Then h = 1 + y: y = 0
                    If y + h > viewH Then h = viewH - y
                    If h <> .h Or h < 1 Then
                        .pic.Height = h * unitY
                        If .picture And (h < 1 Or .h > 0) Then
                            With .pic.PictureFormat.Crop
                                .PictureHeight = unitY
                                .PictureOffsetY = IIf(y = 0, -1, 1) * (1 - h) * unitY / 2
                            End With
                        End If
                    End If
                    .h = h
                    .pic.Top = originY + y * unitY
                End If
                If Not .shown Then .pic.Visible = True
                .shown = True
            ElseIf .shown Then
                .pic.Visible = False
                .shown = False
            End If
        End With
    Next
End Sub

' View cell (r, c) shows the picture of tile code, or none for "". The cell keeps its color
' underneath, which also stands in once MaxTileShapes pictures exist.
Private Sub ShowTilePicture(ByVal r As Long, ByVal c As Long, ByVal code As String)
    Dim key As String, shp As Shape
    If Len(tileShown(r, c)) > 0 Then tileShapes(tileShown(r, c) & "|" & r & "|" & c).Visible = False
    tileShown(r, c) = ""
    If Len(code) = 0 Then Exit Sub
    key = code & "|" & r & "|" & c
    If Not tileShapes.Exists(key) Then
        If tileShapeCount >= MaxTileShapes Then
            If Not tileWarned Then ShowStatus "警告：タイルの画像が " & MaxTileShapes & " 個を超えたので、残りは色で表示します"
            tileWarned = True
            Exit Sub
        End If
        Set shp = masters(TileKinds(code)("SpriteID")).Duplicate
        shp.Name = "Tile_" & tileShapeCount + 1
        shp.AlternativeText = ""
        shp.LockAspectRatio = 0
        shp.Left = originX + (c - 1) * unitX
        shp.Top = originY + (r - 1) * unitY
        shp.Width = unitX
        shp.Height = unitY
        If Len(shp.TextFrame2.TextRange.Text) > 0 Then shp.TextFrame2.TextRange.Font.Size = Application.WorksheetFunction.Max(1, unitY * 0.6)
        ' Behind every actor; the cells are behind all shapes anyway.
        shp.ZOrder 1
        tileShapes.Add key, shp
        tileShapeCount = tileShapeCount + 1
    End If
    tileShapes(key).Visible = True
    tileShown(r, c) = code
End Sub

' For tests: the TileCode whose picture view cell (row, column) shows, "" for none; and how
' many tile picture shapes exist.
Public Function ViewTilePicture(ByVal r As Long, ByVal c As Long) As String
    If tilePictures Is Nothing Then Exit Function
    If tilePictures.Count = 0 Then Exit Function
    ViewTilePicture = tileShown(r, c)
End Function

Public Function TilePictureCount() As Long
    TilePictureCount = tileShapeCount
End Function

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
            .Interior.Pattern = -4142
            .Borders.LineStyle = -4142
        End With
        dialogueRows = 0
    End If
    lineID = DialogueLine()
    If Len(lineID) = 0 Then
        ScrollToDialogue
        Exit Sub
    End If
    Set line = DialogueLines(lineID)
    If DialogueChoices.Exists(lineID) Then n = DialogueChoices(lineID).Count
    dialogueRows = 3 + n
    With sh.Range(sh.Cells(dialogueTop, ViewLeft), sh.Cells(dialogueTop + dialogueRows - 1, panelColumn + 1))
        .Interior.Color = ColorCard
        .BorderAround LineStyle:=1, Weight:=2, Color:=ColorInk
    End With
    ScrollToDialogue
    WriteText sh.Cells(dialogueTop, ViewLeft), CStr(line("Speaker"))
    text = Inserted(CStr(line("Text")))
    ' A line without choices goes on with Confirm.
    If n = 0 Then text = text & "  " & ChrW(&H25BC)
    WriteText sh.Cells(dialogueTop + 1, ViewLeft), text
    For k = 1 To n
        If k = DialogueCursor() Then mark = ChrW(&H25B6) & " " Else mark = "    "
        WriteText sh.Cells(dialogueTop + 2 + k, ViewLeft), mark & Inserted(CStr(DialogueChoices(lineID)(k)("Label")))
    Next
End Sub

' In a window too low for the open box, scroll down until all of it shows; back once it closes.
Private Sub ScrollToDialogue()
    Dim sh As Worksheet, r As Long, foot As Double
    Set sh = GameSheet()
    If Not ActiveSheet Is sh Then Exit Sub
    r = 1
    If dialogueRows > 0 Then
        foot = sh.Rows(dialogueTop + dialogueRows).Top
        Do While foot - sh.Rows(r).Top > RoomDown(True) And r < dialogueTop
            r = r + 1
        Loop
    End If
    If ActiveWindow.ScrollRow <> r Then ActiveWindow.ScrollRow = r
End Sub

' {Var.<name>} replaced by the variable's value now (docs/段階10計画.md 2.3).
Private Function Inserted(ByVal text As String) As String
    Dim at As Long, shut As Long, v As Variant, shown As String
    at = InStr(text, "{Var.")
    Do While at > 0
        shut = InStr(at, text, "}")
        v = VariableValue(Mid$(text, at + 5, shut - at - 5))
        If VarType(v) = vbBoolean Then shown = IIf(v, "TRUE", "FALSE") Else shown = CStr(v)
        text = Left$(text, at - 1) & shown & Mid$(text, shut + 1)
        at = InStr(at + Len(shown), text, "{Var.")
    Loop
    Inserted = text
End Function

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

' One or two rows a slot from the view's top: the label, then the value or a gauge.
Private Sub PrepareHud(ByVal sh As Worksheet, ByVal sceneID As String)
    Dim rows As Collection, i As Long, k As Long, c As Long, row As Variant, pos As Long
    Set hudRows = New Collection
    hudStep = 1
    If Not HudSlots.Exists(sceneID) Then Exit Sub
    Set rows = HudSlots(sceneID)
    ' Slot order, ties impossible: Slot is unique in a scene.
    For i = 1 To 8
        For Each row In rows
            If row("Slot") = i Then hudRows.Add row
        Next
    Next
    ReDim hudShown(1 To hudRows.Count)
    ' Large values when the controls still fit under them.
    If viewH >= 2 * hudRows.Count + 5 Then hudStep = 2
    For k = 1 To hudRows.Count
        pos = ViewTop + (k - 1) * hudStep
        For c = panelColumn To panelColumn + 1
            With sh.Cells(pos, c).Resize(hudStep, 1)
                If hudStep > 1 Then .Merge
                .Interior.Color = ColorCard
                .VerticalAlignment = -4108
            End With
        Next
        sh.Cells(pos, panelColumn).Resize(hudStep, 2).BorderAround LineStyle:=1, Weight:=2, Color:=ColorInk
        WriteText sh.Cells(pos, panelColumn), CStr(hudRows(k)("Label"))
        With sh.Cells(pos, panelColumn + 1)
            .HorizontalAlignment = -4152
            .ShrinkToFit = True
            .Font.Bold = True
            .Font.Color = ColorGo
            If hudStep > 1 Then .Font.Size = IIf(IsEmpty(hudRows(k)("MaxVariable")), 20, 12)
        End With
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
            WriteShown GameSheet().Cells(ViewTop + (k - 1) * hudStep, panelColumn + 1), text
            hudShown(k) = text
        End If
    Next
End Sub

Private Function HudText(ByVal row As Object) As String
    Dim v As Variant, top As Double, filled As Long, share As Double, boxes As Long
    v = VariableValue(row("Variable"))
    If IsEmpty(row("MaxVariable")) Then
        If VarType(v) = vbBoolean Then HudText = IIf(v, "TRUE", "FALSE") Else HudText = CStr(v)
        Exit Function
    End If
    top = VariableValue(row("MaxVariable"))
    ' A small whole maximum, such as lives, gets one box each.
    boxes = GaugeCells
    If top >= 1 And top < GaugeCells And top = Int(top) Then boxes = top
    ' Clamp as a Double first: a huge ratio would overflow a Long.
    If top > 0 Then share = boxes * v / top + 0.5
    If share < 0 Then share = 0
    If share > boxes Then share = boxes
    filled = Int(share)
    HudText = Replace(Space$(filled), " ", ChrW(&H25A0)) & Replace(Space$(boxes - filled), " ", ChrW(&H25A1)) & " " & CStr(v) & " / " & CStr(top)
End Function

' For tests: the text of HUD slot k as drawn.
Public Function HudShownText(ByVal k As Long) As String
    HudShownText = GameSheet().Cells(ViewTop + (k - 1) * hudStep, panelColumn + 1).Text
End Function

' The keys of the scene under the HUD, as many lines as the view's rows leave.
Private Sub DrawControls(ByVal sh As Worksheet, ByVal sceneID As String)
    Dim lines As Collection, top As Long, k As Long, n As Long
    Set lines = ControlLines(sceneID)
    top = ViewTop + hudRows.Count * hudStep + IIf(hudRows.Count > 0, 1, 0)
    n = ViewTop + viewH - 1 - top
    If n > lines.Count Then n = lines.Count
    If n < 1 Then Exit Sub
    With sh.Cells(top, panelColumn)
        .Value2 = "操作"
        .Font.Bold = True
        .Font.Size = 9
        .Font.Color = ColorMuted
    End With
    With sh.Cells(top + 1, panelColumn).Resize(n, 2)
        .Interior.Color = ColorCard
        .Borders.Color = ColorEdge
        .Font.Size = 9
        .VerticalAlignment = -4108
        .Columns(1).Font.Bold = True
        .Columns(1).Font.Size = 11
        .Columns(1).Font.Color = ColorGo
    End With
    For k = 1 To n
        WriteText sh.Cells(top + k, panelColumn), CStr(lines(k)(0))
        WriteText sh.Cells(top + k, panelColumn + 1), CStr(lines(k)(1))
    Next
End Sub

' Array(key, what it does) from Bindings: the moves on one line, then the other actions in
' table order. An action with several keys shows the first.
Private Function ControlLines(ByVal sceneID As String) As Collection
    Dim firstKeys As Object, key As Variant, action As Variant, moves As String, lines As Collection
    Set lines = New Collection
    Set ControlLines = lines
    If Not KeyBindings.Exists(sceneID) Then Exit Function
    Set firstKeys = Dict()
    For Each key In KeyBindings(sceneID).Keys
        action = CStr(KeyBindings(sceneID)(key))
        If Not firstKeys.Exists(action) Then firstKeys.Add action, KeyMark(CStr(key))
    Next
    For Each action In Array("MoveLeft", "MoveRight", "MoveUp", "MoveDown")
        If firstKeys.Exists(action) Then
            moves = moves & IIf(Len(moves) > 0, " ", "") & firstKeys(action)
            firstKeys.Remove action
        End If
    Next
    If Len(moves) > 0 Then lines.Add Array(moves, "移動")
    For Each action In firstKeys.Keys
        lines.Add Array(firstKeys(action), ActionLabel(CStr(action)))
    Next
End Function

Private Function KeyMark(ByVal key As String) As String
    Select Case key
        Case "Left": KeyMark = ChrW(&H2190)
        Case "Up": KeyMark = ChrW(&H2191)
        Case "Right": KeyMark = ChrW(&H2192)
        Case "Down": KeyMark = ChrW(&H2193)
        Case "Escape": KeyMark = "Esc"
        Case "MouseLeft": KeyMark = "クリック"
        Case Else: KeyMark = key
    End Select
End Function

' The engine's own action names in Japanese; a name of the project is shown as written.
Private Function ActionLabel(ByVal action As String) As String
    Select Case action
        Case "Jump": ActionLabel = "ジャンプ"
        Case "Fire": ActionLabel = "撃つ"
        Case "Confirm": ActionLabel = "決定"
        Case "Pause": ActionLabel = "一時停止"
        Case "Wait": ActionLabel = "待つ"
        Case Else: ActionLabel = action
    End Select
End Function

' For tests: the lines under 操作, as "key,label|...".
Public Function ControlsText(ByVal sceneID As String) As String
    Dim line As Variant
    For Each line In ControlLines(sceneID)
        ControlsText = ControlsText & IIf(Len(ControlsText) > 0, "|", "") & line(0) & "," & line(1)
    Next
End Function

Private Function MessageArea() As Range
    With GameSheet()
        Set MessageArea = .Range(.Cells(2, ViewLeft), .Cells(2, panelColumn - 2))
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

' --- The debug panel ---------------------------------------------------------------------------

' lines: Array(kind, four cells) from ScriptEngine.DebugRows. Every cell is text.
Public Sub DrawDebugPanel(ByVal lines As Collection)
    Dim sh As Worksheet, data() As Variant, i As Long, c As Long, area As Range, updating As Boolean
    If debugColumn = 0 Then Exit Sub
    updating = Application.ScreenUpdating
    On Error GoTo failed
    Application.ScreenUpdating = False
    ClearDebugPanel
    Set sh = GameSheet()
    ReDim data(1 To lines.Count, 1 To DebugColumns)
    ReDim debugKinds(1 To lines.Count)
    For i = 1 To lines.Count
        debugKinds(i) = lines(i)(0)
        For c = 1 To DebugColumns
            data(i, c) = CStr(lines(i)(c))
        Next
    Next
    Set area = sh.Cells(ViewTop, debugColumn).Resize(lines.Count, DebugColumns)
    area.NumberFormat = "@"
    area.Value2 = data
    area.Interior.Color = ColorCard
    area.Font.Size = 9
    area.HorizontalAlignment = -4131
    For i = 1 To lines.Count
        For c = 1 To DebugColumns
            If CStr(Val(data(i, c))) = data(i, c) Then WriteShown area.Cells(i, c), data(i, c)
        Next
        If debugKinds(i) = "head" Then
            With area.Rows(i)
                .Interior.Color = ColorRaised
                .Font.Bold = True
            End With
        End If
    Next
    debugRows = lines.Count
    ' Without room for the panel at the right, scroll the margin away.
    If ActiveSheet Is sh Then
        If area.Left + area.Width > RoomAcross(True) Then ActiveWindow.ScrollColumn = ViewLeft
    End If
    Application.ScreenUpdating = updating
    Exit Sub
failed:
    Application.ScreenUpdating = updating
    Err.Raise Err.Number, , Err.Description
End Sub

Public Sub ClearDebugPanel()
    If debugColumn = 0 Or debugRows = 0 Then Exit Sub
    With GameSheet().Cells(ViewTop, debugColumn).Resize(debugRows, DebugColumns)
        .Clear
    End With
    debugRows = 0
    If ActiveSheet Is GameSheet() Then ActiveWindow.ScrollColumn = 1
End Sub

' For tests: the lines of one section ("状態", "変数", "フラグ", "タイマー", "個体"), the cells
' of a line joined by commas, the lines by "|". "" when the panel is not shown.
Public Function DebugPanelText(ByVal section As String) As String
    Dim sh As Worksheet, i As Long, c As Long, inside As Boolean, line As String
    If debugRows = 0 Then Exit Function
    Set sh = GameSheet()
    For i = 1 To debugRows
        If debugKinds(i) = "head" Then
            inside = (sh.Cells(ViewTop + i - 1, debugColumn).Value2 = section)
        ElseIf inside Then
            line = ""
            For c = 0 To DebugColumns - 1
                line = line & IIf(c > 0, ",", "") & sh.Cells(ViewTop + i - 1, debugColumn + c).Value2
            Next
            ' Trailing blank cells are left out.
            Do While Right$(line, 1) = ","
                line = Left$(line, Len(line) - 1)
            Loop
            DebugPanelText = DebugPanelText & IIf(Len(DebugPanelText) > 0, "|", "") & line
        End If
    Next
End Function

' --- The mouse ---------------------------------------------------------------------------------

' A scene with the mouse is played on a protected sheet: no cell or shape can be selected,
' so a click never selects or drags a picture. The engine still draws (UserInterfaceOnly),
' and the Retry and Stop buttons still run. PrepareScreen takes the protection off again.
Public Sub GuardSheet(ByVal sceneID As String)
    Dim sh As Worksheet
    If Not MouseScenes.Exists(sceneID) Then Exit Sub
    Set sh = GameSheet()
    sh.Protect DrawingObjects:=True, Contents:=True, UserInterfaceOnly:=True
    sh.EnableSelection = -4142
End Sub

Public Sub ReleaseSheet()
    Dim sh As Worksheet
    On Error Resume Next
    Set sh = GameSheet()
    If sh.ProtectContents Or sh.ProtectDrawingObjects Then sh.Unprotect
End Sub

Public Function SheetGuarded() As Boolean
    SheetGuarded = GameSheet().ProtectContents
End Function

' The world point under screen pixel (px, py), True when it is over the view. The pane
' turns sheet points into screen pixels with the zoom and the scroll.
Public Function ScreenToWorld(ByVal px As Double, ByVal py As Double, ByRef wx As Double, ByRef wy As Double) As Boolean
    Dim pane As Object, x0 As Double, x1 As Double, y0 As Double, y1 As Double
    On Error GoTo done
    If viewW = 0 Or unitX = 0 Then Exit Function
    Set pane = ActiveWindow.ActivePane
    x0 = pane.PointsToScreenPixelsX(originX)
    x1 = pane.PointsToScreenPixelsX(originX + viewW * unitX)
    y0 = pane.PointsToScreenPixelsY(originY)
    y1 = pane.PointsToScreenPixelsY(originY + viewH * unitY)
    If x1 <= x0 Or y1 <= y0 Then Exit Function
    wx = DrawLeft() + (px - x0) / (x1 - x0) * viewW
    wy = DrawTop() + (py - y0) / (y1 - y0) * viewH
    ScreenToWorld = InView(wx, wy)
done:
End Function

Public Function InView(ByVal wx As Double, ByVal wy As Double) As Boolean
    Dim l As Double, t As Double
    l = DrawLeft()
    t = DrawTop()
    InView = wx >= l And wx < l + viewW And wy >= t And wy < t + viewH
End Function

' For tests: the cell under screen pixel (px, py) as "x|y", or "" off the view.
Public Function CellAtPixel(ByVal px As Double, ByVal py As Double) As String
    Dim wx As Double, wy As Double
    If ScreenToWorld(px, py, wx, wy) Then CellAtPixel = Int(wx + 0.5) & "|" & Int(wy + 0.5)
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
Public Sub SetColumnPoints(ByVal sh As Worksheet, ByVal first As Long, ByVal last As Long, ByVal points As Double)
    Dim probe As Range, w10 As Double, w20 As Double, units As Double
    Set probe = sh.Columns(first)
    probe.ColumnWidth = 10
    w10 = probe.Width
    probe.ColumnWidth = 20
    w20 = probe.Width
    units = 10 + (points - w10) * 10 / (w20 - w10)
    If units < 0.5 Then units = 0.5
    If units > 255 Then units = 255
    sh.Range(sh.Columns(first), sh.Columns(last)).ColumnWidth = units
End Sub
