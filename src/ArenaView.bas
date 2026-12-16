Option Explicit

Private leftPt As Double, topPt As Double, unitX As Double, unitY As Double
Private visuals As Object, mode As String

Public Sub HideActors()
    Dim shp As Shape
    For Each shp In ThisWorkbook.Sheets("Game").Shapes
        If Left$(shp.Name, 6) = "Actor_" Then shp.Visible = 0
    Next
End Sub

Public Sub PrepareArena()
    Dim area As Range, id As Variant, a As Object, shp As Shape, idx As Long
    Set area = screen.Range(Board)
    Set visuals = Dict()
    HideActors
    mode = arenaConfig("Renderer")
    leftPt = area.Left: topPt = area.Top
    unitX = area.Width / Size: unitY = area.Height / Size
    screen.Range("B22").ClearContents
    area.ClearContents
    area.Interior.Color = RGB(19, 34, 57)
    area.Font.Color = RGB(240, 245, 255)
    With screen
        .Range("B2").Value2 = "BREAKOUT    /    ブロック崩し"
        .Range("S2").Value2 = "GAME    /    全ブロックを消そう"
        .Range("S4").Value2 = "← →  移動      ↑  発射      ↓  停止"
        .Range("S6").Value2 = "ステージ"
        .Range("S7").Value2 = "01    /    BREAKOUT"
        .Range("S9").Value2 = "得点"
        .Range("U9").Value2 = "残り"
        .Range("S14").Value2 = "↑ キーでスタート"
    End With
    If mode = "Cell" Or mode = "Off" Then Exit Sub
    For Each id In actors.Keys
        Set a = actors(id)
        idx = idx + 1
        Set shp = Nothing
        On Error Resume Next
        Set shp = screen.Shapes("Actor_" & idx)
        On Error GoTo 0
        If shp Is Nothing Then
            Set shp = screen.Shapes.AddShape(1, 0, 0, 10, 10)
            shp.Name = "Actor_" & idx
        End If
        With shp
            .AutoShapeType = IIf(a("Tag") = "Ball", 9, 5)
            .Width = 2 * a("W") * unitX
            .Height = 2 * a("H") * unitY
            .Fill.ForeColor.RGB = palette(a("Tag"))
            .Line.Visible = 0
            .Visible = -1
        End With
        visuals.Add id, shp
        PlaceSprite shp, a
    Next
End Sub

Private Sub PlaceSprite(ByVal shp As Shape, ByVal a As Object)
    shp.Left = leftPt + (a("X") - 0.5 - a("W")) * unitX
    shp.Top = topPt + (a("Y") - 0.5 - a("H")) * unitY
End Sub

Public Sub PaintArena()
    Dim id As Variant, a As Object, t As Double, delta As Double, pixels(1 To 16, 1 To 16) As Variant
    Dim x As Long, y As Long
    t = ClockSeconds()
    If mode <> "Off" Then
        For Each id In actors.Keys
            Set a = actors(id)
            If mode = "Cell" Then
                If a("Active") Then
                    y = ClampValue(Int(a("Y") + 0.5), 1, 16)
                    For x = 1 To 16
                        If Abs(x - a("X")) <= a("W") Or x = Int(a("X") + 0.5) Then pixels(y, x) = a("Glyph")
                    Next
                End If
            ElseIf a("Tag") = "Brick" Then
                visuals(id).Visible = a("Active")
            Else
                PlaceSprite visuals(id), a
            End If
        Next
        If mode = "Cell" Then screen.Range(Board).Value2 = pixels
    End If
    If Len(scriptMessage) > 0 Then
        screen.Range("S14").Value2 = scriptMessage
        scriptMessage = ""
    End If
    screen.Range("S10").Value2 = points
    screen.Range("U10").Value2 = remaining
    frameCount = frameCount + 1
    delta = (ClockSeconds() - t) * 1000
    drawMs = drawMs + delta
    If delta > peakDraw Then peakDraw = delta
End Sub
