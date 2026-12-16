Option Explicit

Public Sub DrawStart()
    With screen
        .Range(Board).Value2 = InitialView
        .Range("S4").Value2 = PlayerGlyph & " 自分    W 本棚    " & PickupGlyph & " 学生証    " & ExitGlyph & " 出口"
        .Range("S7").Value2 = "未取得"
        .Range("S10").Value2 = 0
        .Range("U10").Value2 = Best
        .Range("S14").Value2 = "矢印キーで学生証 " & PickupGlyph & " を探そう"
    End With
End Sub

Public Sub DrawCell(ByVal x As Long, ByVal y As Long, ByVal glyph As String)
    screen.Range(Board).Cells(y, x).Value2 = glyph
End Sub
