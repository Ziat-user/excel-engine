Option Explicit
Option Compare Binary

Public Const Board As String = "B5:Q20"
Public Const Size As Long = 16
Public Tiles As Variant
Public StartX As Long, StartY As Long, Best As Long

Public Function CanEnter(ByVal x As Long, ByVal y As Long, ByVal card As Boolean) As Boolean
    If x < 1 Or x > Size Or y < 1 Or y > Size Then Exit Function
    CanEnter = Tiles(y, x) <> "W" And (card Or Tiles(y, x) <> "G")
End Function

Private Function Distance(ByVal sx As Long, ByVal sy As Long, ByVal target As String) As Long
    Dim qx(1 To 256) As Long, qy(1 To 256) As Long, seen(1 To Size, 1 To Size) As Long
    Dim head As Long, tail As Long, x As Long, y As Long, i As Long, dx, dy
    dx = Array(1, -1, 0, 0)
    dy = Array(0, 0, 1, -1)
    tail = 1
    qx(1) = sx
    qy(1) = sy
    seen(sx, sy) = 1
    Do While head < tail
        head = head + 1
        For i = 0 To 3
            x = qx(head) + dx(i)
            y = qy(head) + dy(i)
            If CanEnter(x, y, target = "G") Then
                If seen(x, y) = 0 Then
                    seen(x, y) = seen(qx(head), qy(head)) + 1
                    If Tiles(y, x) = target Then
                        Distance = seen(x, y) - 1
                        Exit Function
                    End If
                    tail = tail + 1
                    qx(tail) = x
                    qy(tail) = y
                End If
            End If
        Next
    Loop
End Function

Private Sub Reject(ByVal cell As Range, ByVal reason As String)
    ThisWorkbook.Sheets("Debug").Range("B4").Value2 = "Scene!" & cell.Address(False, False) & "  " & reason
    cell.Parent.Range("S14").Value2 = reason
    Application.Goto cell
End Sub

Public Function LoadMap() As Boolean
    Dim ws As Worksheet, tbl As ListObject, area As Range, cell As Range
    Dim x As Long, y As Long, kx As Long, ky As Long, gx As Long, gy As Long
    Dim first As Long, second As Long, code As Variant, counts(1 To 3) As Long, i As Long
    Set ws = ThisWorkbook.Sheets("Scene")
    Set area = ws.Range(Board)
    For Each tbl In ws.ListObjects
        If tbl.Name = "MapTiles" Then Exit For
    Next
    If tbl Is Nothing Then
        Reject ws.Range("B4"), "B4:Q20 に MapTiles を作成してください"
        Exit Function
    End If
    If tbl.Range.Address <> "$B$4:$Q$20" Or Not tbl.ShowHeaders Or tbl.ShowTotals Then
        Reject ws.Range("B4"), "MapTiles は B4:Q20、見出しあり、集計なしです"
        Exit Function
    End If
    For x = 1 To Size
        If tbl.ListColumns(x).Name <> "X" & Format$(x, "00") Then
            Reject ws.Cells(4, x + 1), "見出しを X" & Format$(x, "00") & " に戻してください"
            Exit Function
        End If
    Next
    Tiles = area.Value2
    For y = 1 To Size
        For x = 1 To Size
            Set cell = area.Cells(y, x)
            code = Tiles(y, x)
            If cell.HasFormula Or VarType(code) <> vbString Then
                Reject cell, "F W S K G のいずれかを値で入力してください"
                Exit Function
            End If
            Select Case code
                Case "F", "W"
                Case "S", "K", "G"
                    i = InStr("SKG", code)
                    counts(i) = counts(i) + 1
                    If counts(i) > 1 Then
                        Reject cell, code & " が重複しています。余分なマスを F に変更"
                        Exit Function
                    End If
                    Select Case code
                        Case "S": StartX = x: StartY = y
                        Case "K": kx = x: ky = y
                        Case "G": gx = x: gy = y
                    End Select
                Case Else
                    Reject cell, "未定義「" & Left$(code, 8) & "」。床なら F に変更"
                    Exit Function
            End Select
        Next
    Next
    For i = 1 To 3
        If counts(i) = 0 Then
            Reject area.Cells(1, 1), Mid$("SKG", i, 1) & " を盤内に 1 個置いてください"
            Exit Function
        End If
    Next
    first = Distance(StartX, StartY, "K")
    If first = 0 Then
        Reject area.Cells(ky, kx), "出口を通らず学生証まで進める道を作ってください"
        Exit Function
    End If
    second = Distance(kx, ky, "G")
    If second = 0 Then
        Reject area.Cells(gy, gx), "学生証から出口までの道を作ってください"
        Exit Function
    End If
    Best = first + second
    ws.Range("S14").Value2 = "検証 OK    /    最短 " & Best & " 歩"
    ThisWorkbook.Sheets("Debug").Range("B4").Value2 = "検証 OK    /    最短 " & Best & " 歩"
    LoadMap = True
End Function
