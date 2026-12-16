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
' Excel rounds row heights and column widths, so the drawing scale is measured from the
' viewport cells rather than taken from CellPoints.
Private originX As Double, originY As Double, unitX As Double, unitY As Double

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
    For i = sh.Shapes.Count To 1 Step -1
        sh.Shapes(i).Delete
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

Private Function MakeActorShape(ByVal i As Long) As Shape
    Dim sprite As Object, shp As Shape, glyph As String
    Set sprite = Sprites(Actors(i).SpriteID)
    Set shp = GameSheet().Shapes.AddShape(ShapeType(sprite("Shape")), 0, 0, Actors(i).SW * unitX, Actors(i).SH * unitY)
    shp.Name = "Actor_" & Actors(i).ID
    shp.Fill.ForeColor.RGB = RgbOf(sprite, "")
    shp.Line.Visible = False
    glyph = CStr(sprite("Glyph"))
    If Len(glyph) > 0 Then
        With shp.TextFrame2
            .MarginLeft = 0
            .MarginRight = 0
            .MarginTop = 0
            .MarginBottom = 0
            .WordWrap = False
            .TextRange.Text = glyph
            .TextRange.Font.Size = Application.WorksheetFunction.Max(1, unitY * Actors(i).SH * 0.6)
            .TextRange.Font.Bold = True
            .TextRange.Font.Fill.ForeColor.RGB = ColorChrome
        End With
        shp.TextFrame.HorizontalAlignment = -4108
        shp.TextFrame.VerticalAlignment = -4108
    End If
    shp.Visible = False
    If Actors(i).FlipX Then shp.Flip 0
    drawnFlip(i) = Actors(i).FlipX
    ' Far from any real position, so the first frame always places the shape.
    drawnLeft(i) = -1E+30
    drawnTop(i) = -1E+30
    Set MakeActorShape = shp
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
    Dim i As Long, l As Double, t As Double, seen As Boolean
    If ActorCount = 0 Then Exit Sub
    For i = 1 To ActorCount
        If Not actorShapes(i) Is Nothing Then
            seen = Actors(i).Alive And Actors(i).X + Actors(i).SW / 2 > 0.5 And Actors(i).X - Actors(i).SW / 2 < viewW + 0.5 _
                And Actors(i).Y + Actors(i).SH / 2 > 0.5 And Actors(i).Y - Actors(i).SH / 2 < viewH + 0.5
            If seen Then
                l = originX + (Actors(i).X - Actors(i).SW / 2 - 0.5) * unitX
                t = originY + (Actors(i).Y - Actors(i).SH / 2 - 0.5) * unitY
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
