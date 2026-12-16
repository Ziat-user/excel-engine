Option Explicit

Private leftPt As Double, topPt As Double, unitX As Double, unitY As Double
Private visuals As Object, mode As String
Private previousPixels(1 To 16, 1 To 16) As Variant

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
    screen.Range("B22:Q22").ClearContents
    Erase previousPixels
    area.ClearContents
    area.Interior.Color = layers("Background")
    area.Borders.Color = layers("Grid")
    If mode = "Shape" Then
        On Error Resume Next
        Set shp = screen.Shapes("Actor_Backdrop")
        On Error GoTo 0
        If shp Is Nothing Then
            Set shp = screen.Shapes.AddShape(1, leftPt, topPt, area.Width, area.Height)
            shp.Name = "Actor_Backdrop"
        End If
        shp.Fill.ForeColor.RGB = layers("Background")
        shp.Line.Visible = 0
        shp.Visible = -1
        shp.ZOrder 1
    End If
    area.Font.Color = RGB(240, 245, 255)
    With screen

        .Range("S4").Value2 = ButtonFor("MoveLeft") & " " & ButtonFor("MoveRight") & " 移動   " & ButtonFor("Launch") & " 発射   " & ButtonFor("Pause") & " 停止"
        .Range("S6").Value2 = "ステージ"
        .Range("S7").Value2 = "01    /    " & UCase$(arenaScene)

        .Range("S14").Value2 = ButtonFor("Launch") & " キーでスタート"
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
            .Fill.ForeColor.RGB = palette(a("Sprite"))
            .Line.Visible = 0
            .Visible = a("Active")
        End With
        a("Shown") = a("Active")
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
                If a("Shown") <> a("Active") Then
                    visuals(id).Visible = a("Active")
                    a("Shown") = a("Active")
                End If
            Else
                PlaceSprite visuals(id), a
                If a("Tag") = "Ball" And a("Sprite") = "Ball" Then visuals(id).Fill.ForeColor.RGB = AnimationColor()
            End If
        Next
        If mode = "Cell" Then
            For y = 1 To Size
                For x = 1 To Size
                    If pixels(y, x) <> previousPixels(y, x) Then
                        screen.Cells(y + 4, x + 1).Value2 = pixels(y, x)
                        previousPixels(y, x) = pixels(y, x)
                    End If
                Next
            Next
        End If
    End If
    If Len(scriptMessage) > 0 Then
        screen.Range("S14").Value2 = scriptMessage
        scriptMessage = ""
    End If
    DrawGauge
    screen.Range("S10").Value2 = points
    screen.Range("U10").Value2 = remaining
    frameCount = frameCount + 1
    delta = (ClockSeconds() - t) * 1000
    drawMs = drawMs + delta
    If delta > peakDraw Then peakDraw = delta
End Sub
