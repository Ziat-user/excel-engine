Option Explicit

Private playing As Boolean, ready As Boolean, bound As Boolean
Private px As Long, py As Long, card As Boolean, steps As Long, bumps As Long
Private started As Date, version As Long
Private screen As Worksheet

Private Sub TrackVersion()
    Dim x As Long, y As Long, signature As String
    For y = 1 To Size
        For x = 1 To Size
            signature = signature & Tiles(y, x)
        Next
    Next
    With ThisWorkbook.Sheets("Debug")
        version = CLng(.Range("J2").Value2)
        If .Range("J3").Value2 <> signature Then
            version = version + 1
            .Range("J2").Value2 = version
            .Range("J3").Value2 = signature
        End If
    End With
End Sub

Private Sub Finish(ByVal result As String)
    ReleaseKeys
    If Not playing Then Exit Sub
    playing = False
    With ThisWorkbook.Sheets("Debug").ListObjects("PlayLog").ListRows.Add.Range
        .Cells(1, 1).Resize(1, 6).Value = Array(started, version, result, steps, Best, bumps)
        .Cells(1, 1).NumberFormat = "yyyy/mm/dd hh:mm:ss"
        .Cells(1, 7).FormulaR1C1 = "=IF(RC[-4]=""Clear"",RC[-3]-RC[-2],"""")"
    End With
End Sub

Private Sub Fail(ByVal reason As String)
    On Error Resume Next
    ReleaseKeys
    playing = False
    ready = False
    ThisWorkbook.Sheets("Scene").Activate
    ThisWorkbook.Sheets("Scene").Range("S14").Value2 = "エラー " & reason
    ThisWorkbook.Sheets("Debug").Range("B4").Value2 = "エラー " & reason
End Sub

Public Sub Play()
    On Error GoTo problem
    If ready Then Exit Sub
    If Not LoadMap() Then Exit Sub
    TrackVersion
    Set screen = ThisWorkbook.Sheets("Game")
    ready = True
    screen.Activate
    BeginRun
    Exit Sub
problem:
    Fail Err.Description
End Sub

Private Sub BeginRun()
    Dim view As Variant
    px = StartX
    py = StartY
    steps = 0
    bumps = 0
    card = False
    started = Now
    view = Tiles
    view(py, px) = "@"
    With screen
        .Range(Board).Value2 = view
        .Range("S7").Value2 = "未取得"
        .Range("S10").Value2 = steps
        .Range("U10").Value2 = Best
        .Range("S14").Value2 = "矢印キーで学生証 K を探そう"
    End With
    playing = True
    ResumeGame
End Sub

Public Sub Retry()
    On Error GoTo problem
    If Not ready Then
        Play
        Exit Sub
    End If
    Finish "Retry"
    BeginRun
    Exit Sub
problem:
    Fail Err.Description
End Sub

Public Sub LeaveGame()
    On Error GoTo problem
    ready = False
    Finish "Stop"
    Exit Sub
problem:
    Fail Err.Description
End Sub

Public Sub StopGame()
    On Error GoTo problem
    LeaveGame
    ThisWorkbook.Sheets("Scene").Activate
    Exit Sub
problem:
    Fail Err.Description
End Sub

Public Sub ReleaseKeys()
    On Error Resume Next
    If Not bound Then Exit Sub
    Application.OnKey "{UP}"
    Application.OnKey "{DOWN}"
    Application.OnKey "{LEFT}"
    Application.OnKey "{RIGHT}"
    bound = False
End Sub

Public Sub ResumeGame()
    Dim prefix As String
    On Error GoTo problem
    If Not playing Then Exit Sub
    If Not ActiveSheet Is screen Then Exit Sub
    prefix = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!"
    bound = True
    Application.OnKey "{UP}", prefix & "GoUp"
    Application.OnKey "{DOWN}", prefix & "GoDown"
    Application.OnKey "{LEFT}", prefix & "GoLeft"
    Application.OnKey "{RIGHT}", prefix & "GoRight"
    Exit Sub
problem:
    Fail Err.Description
End Sub

Public Sub GoUp()
    Walk 0, -1
End Sub
Public Sub GoDown()
    Walk 0, 1
End Sub
Public Sub GoLeft()
    Walk -1, 0
End Sub
Public Sub GoRight()
    Walk 1, 0
End Sub

Private Sub Walk(ByVal dx As Long, ByVal dy As Long)
    Dim x As Long, y As Long, tile As String, message As String
    On Error GoTo problem
    If Not playing Or Not bound Then Exit Sub
    If Not ActiveSheet Is screen Then Exit Sub
    x = px + dx
    y = py + dy
    If x < 1 Or x > Size Or y < 1 Or y > Size Then
        screen.Range("S14").Value2 = "図書館の外には進めません"
        Exit Sub
    End If
    tile = Tiles(y, x)
    If Not CanEnter(x, y, card) Then
        If tile = "W" Then
            bumps = bumps + 1
            screen.Range("S14").Value2 = "本棚で通れません"
        Else
            screen.Range("S14").Value2 = "学生証が必要です"
        End If
        Exit Sub
    End If
    screen.Cells(py + 4, px + 1).Value2 = "F"
    px = x
    py = y
    steps = steps + 1
    If tile = "K" And Not card Then
        card = True
        screen.Range("S7").Value2 = "取得済み"
        message = "学生証を取得！ 出口 G へ"
    ElseIf tile = "G" Then
        message = "脱出成功！    " & steps & " 歩でクリア"
        Finish "Clear"
    Else
        message = IIf(card, "出口 G へ進もう", "学生証 K を探そう")
    End If
    screen.Cells(py + 4, px + 1).Value2 = "@"
    screen.Range("S10").Value2 = steps
    screen.Range("S14").Value2 = message
    Exit Sub
problem:
    Fail Err.Description
End Sub
