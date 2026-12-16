Option Explicit

Public playing As Boolean, screen As Worksheet, sceneNow As String
Private ready As Boolean, launching As Boolean
Private px As Long, py As Long, card As Boolean, steps As Long, bumps As Long
Private started As Date, version As Long
Private origin As Worksheet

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

Public Sub Finish(ByVal result As String)
    ReleaseKeys
    If Not playing Then Exit Sub
    playing = False
    If arcade Then
        RecordArcade result
        Exit Sub
    End If
    With ThisWorkbook.Sheets("Debug").ListObjects("PlayLog").ListRows.Add.Range
        .Cells(1, 1).Resize(1, 6).Value = Array(started, version, result, steps, Best, bumps)
        .Cells(1, 1).NumberFormat = "yyyy/mm/dd hh:mm:ss"
        .Cells(1, 7).FormulaR1C1 = "=IF(RC[-4]=""Clear"",RC[-3]-RC[-2],"""")"
    End With
End Sub

Public Sub Fail(ByVal reason As String)
    On Error Resume Next
    ReleaseKeys
    If arcade Then HideActors
    launching = False
    running = False
    playing = False
    ready = False
    ThisWorkbook.Sheets("Scene").Activate
    ThisWorkbook.Sheets("Scene").Range("S14").Value2 = "エラー " & reason
    ThisWorkbook.Sheets("Debug").Range("B4").Value2 = "エラー " & reason
End Sub

Public Sub Play()
    PlayScene "Library"
End Sub

' Every launcher goes through here. Any Realtime scene runs; Turn still means the Library maze.
Public Sub PlayScene(ByVal sceneID As String)
    Dim mode As String
    On Error GoTo problem
    If launching Or playing Then Exit Sub
    If sceneID = "Library" Then
        ' The maze path reports a missing row or a non-Turn mode itself and opens Scene.
        Launch sceneID, False
        Exit Sub
    End If
    LoadSceneModes
    If SceneModes.Exists(sceneID) Then mode = SceneModes(sceneID)
    If mode = "Realtime" Then
        Launch sceneID, True
    Else
        On Error Resume Next
        ThisWorkbook.Sheets("Home").Range(HomeStatus).Value2 = "未対応のシーン    /    " & sceneID
        ThisWorkbook.Sheets("Debug").Range("B4").Value2 = "未対応のシーン    /    " & sceneID
    End If
    Exit Sub
problem:
    Fail Err.Description
End Sub

Private Sub Launch(ByVal sceneID As String, ByVal realtime As Boolean)
    On Error GoTo problem
    If launching Or playing Then Exit Sub
    sceneNow = sceneID
    Set origin = ThisWorkbook.Sheets("Scene")
    If ActiveSheet.Name = "Home" Then Set origin = ActiveSheet
    arcade = realtime
    If arcade Then
        If Not LoadObjects(Dict()) Then Exit Sub
        LoadArena sceneID
    Else
        If Not LoadMap() Then Exit Sub
        TrackVersion
    End If
    LoadPresentation sceneID
    LoadRules sceneID
    Set screen = ThisWorkbook.Sheets("Game")
    ready = True
    launching = True
    screen.Activate
    launching = False
    BeginRun
    Exit Sub
problem:
    Fail Err.Description
End Sub

Private Sub BeginRun()
    px = StartX
    py = StartY
    steps = 0
    bumps = 0
    card = False
    started = Now
    DrawLabels
    If arcade Then
        ResetArena
    Else
        ResetRules
        DrawStart
    End If
    playing = True
    ResumeGame
End Sub

Public Sub Retry()
    On Error GoTo problem
    If Not ready Then
        PlayScene IIf(Len(sceneNow) > 0, sceneNow, "Library")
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
    If arcade Then HideActors
    Exit Sub
problem:
    Fail Err.Description
End Sub

Public Sub StopGame()
    On Error GoTo problem
    LeaveGame
    If origin Is Nothing Then Set origin = ThisWorkbook.Sheets("Scene")
    origin.Activate
    Exit Sub
problem:
    Fail Err.Description
End Sub

Public Sub Walk(ByVal dx As Long, ByVal dy As Long)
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
    BeginUpdate
    DrawCell px, py, "F"
    px = x
    py = y
    steps = steps + 1
    If tile = "K" And Not card Then
        card = True
        Fire "OnCollisionEnter", "Pickup"
        screen.Range("S7").Value2 = "取得済み"
        message = "学生証を取得！ 出口 " & ExitGlyph & " へ"
    ElseIf tile = "G" Then
        Fire "OnCollisionEnter", "Exit"
        message = "脱出成功！    " & steps & " 歩でクリア"
        Finish "Clear"
    Else
        message = IIf(card, "出口 " & ExitGlyph & " へ進もう", "学生証 " & PickupGlyph & " を探そう")
    End If
    If playing Then Fire "OnAfterUpdate"
    If playing And variablesNow("StepLimit") > 0 And steps >= variablesNow("StepLimit") Then
        Finish "Limit"
        message = "歩数上限に到達しました"
    ElseIf Len(scriptMessage) > 0 And playing Then
        message = scriptMessage
        scriptMessage = ""
    End If
    screen.Range("B22").Value2 = "SCORE    /    " & points
    DrawCell px, py, PlayerGlyph
    screen.Range("S10").Value2 = steps
    screen.Range("S14").Value2 = message
    Exit Sub
problem:
    Fail Err.Description
End Sub

Public Sub CheckProject()
    Dim reason As String, id As Variant
    On Error GoTo problem
    If playing Or ActiveSheet.Name = "Game" Then Exit Sub
    RefreshHome
    arcade = False
    If Not LoadMap() Then
        reason = ThisWorkbook.Sheets("Debug").Range("B4").Value2
        GoTo report
    End If
    LoadPresentation "Library"
    LoadRules "Library"
    reason = "検証 OK    /    Library 最短 " & Best & " 歩"
    arcade = True
    For Each id In SceneModes.Keys
        If SceneModes(id) = "Realtime" Then
            LoadArena id
            LoadPresentation id
            LoadRules id
            reason = reason & "    /    " & id & " " & totalBricks & " 個"
        ElseIf id <> "Library" Then
            Require False, id & " は未対応の Turn シーンです"
        End If
    Next
    With ThisWorkbook.Sheets("Functions")
        .Range("H6:H12").Calculate
        Require Not IsError(.Range("H12").Value2), "Functions!H12 の数式を確認してください"
    End With
report:
    arcade = False
    On Error Resume Next
    ThisWorkbook.Sheets("Home").Range(HomeStatus).Value2 = reason
    ThisWorkbook.Sheets("Debug").Range("B4").Value2 = reason
    Exit Sub
problem:
    reason = "検証エラー    /    " & Err.Description
    Resume report
End Sub
