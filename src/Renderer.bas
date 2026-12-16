Option Explicit

Public Sub DrawStart()
    HideActors
    With screen
        ' Dark viewport: floor tone under the tiles, sheet tone for the grid gaps.
        .Range(Board).Interior.Color = RGB(46, 49, 56)
        .Range(Board).Borders.Color = RGB(30, 31, 34)
        .Range("S6").Value2 = PickupName

        .Range("B22").Value2 = "SCORE    /    " & points
        .Range(Board).Value2 = InitialView
        .Range("S4").Value2 = PlayerGlyph & " " & PlayerName & "    W 壁    " & PickupGlyph & " " & PickupName & "    " & ExitGlyph & " " & ExitName
        .Range("S7").Value2 = "未取得"
        .Range("S10").Value2 = 0
        .Range("U10").Value2 = Best
        .Range("S14").Value2 = "矢印キーで " & PickupName & " " & PickupGlyph & " を探そう"
    End With
End Sub

Public Sub DrawCell(ByVal x As Long, ByVal y As Long, ByVal glyph As String)
    screen.Range(Board).Cells(y, x).Value2 = glyph
End Sub
