Option Explicit

Public playing As Boolean, screen As Worksheet, sceneNow As String
Private ready As Boolean, launching As Boolean
Private px As Long, py As Long, card As Boolean, steps As Long, bumps As Long
Private started As Date, version As Long
Private origin As Worksheet

' Debug!J (hidden) holds one "SceneID<Tab>version<Tab>terrain" line per Turn scene from J2 down.
Private Sub TrackVersion(ByVal sceneID As String)
    Dim x As Long, y As Long, r As Long, signature As String, parts As Variant
    For y = 1 To Size
        For x = 1 To Size
            signature = signature & Tiles(y, x)
        Next
    Next
    parts = Array(sceneID, "0", "")
    With ThisWorkbook.Sheets("Debug")
        r = 2
        Do While Len(.Cells(r, 10).Value2) > 0
            If Split(.Cells(r, 10).Value2, vbTab)(0) = sceneID Then
                parts = Split(.Cells(r, 10).Value2, vbTab)
                Exit Do
            End If
            r = r + 1
        Loop
        version = CLng(parts(1))
        If parts(2) <> signature Then
            version = version + 1
            .Cells(r, 10).NumberFormat = "@"
            .Cells(r, 10).Value2 = sceneID & vbTab & version & vbTab & signature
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
        .Cells(1, 8).NumberFormat = "@"
        .Cells(1, 8).Value2 = sceneNow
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
    EditorSheet.Activate
    EditorSheet.Range("S14").Value2 = "エラー " & reason
    ThisWorkbook.Sheets("Debug").Range("B4").Value2 = "エラー " & reason
End Sub

' The first SceneSettings row is the start scene: Game tab, Retry before any run.
Public Sub Play()
    On Error GoTo problem
    If launching Or playing Then Exit Sub
    LoadSceneModes
    Require SceneModes.Count > 0, "Settings の SceneSettings にシーンがありません"
    PlayScene SceneModes.Keys()(0)
    Exit Sub
problem:
    Fail Err.Description
End Sub

' The Play button of a map sheet starts the scene whose Map_ table is on that sheet.
Public Sub PlayMap()
    Dim sceneID As String, id As Variant
    On Error GoTo problem
    sceneID = MapSceneOf(ActiveSheet)
    If Len(sceneID) = 0 Then
        ' A map sheet whose table lost its Map_ name must not start some other scene.
        If TypeName(ActiveSheet) = "Worksheet" Then Reject ActiveSheet.Range("B4"), "B4:Q20 に " & MapPrefix & "<SceneID> のテーブルが必要です"
        Exit Sub
    End If
    ' Table names ignore case, so match the registered spelling of the SceneID.
    LoadSceneModes
    For Each id In SceneModes.Keys
        If StrComp(id, sceneID, vbTextCompare) = 0 Then sceneID = id
    Next
    PlayScene sceneID
    Exit Sub
problem:
    Fail Err.Description
End Sub

' Every launcher goes through here. Turn scenes walk their Map_ terrain; Realtime scenes run physics.
Public Sub PlayScene(ByVal sceneID As String)
    Dim mode As String
    On Error GoTo problem
    If launching Or playing Then Exit Sub
    LoadSceneModes
    If SceneModes.Exists(sceneID) Then mode = SceneModes(sceneID)
    If mode = "Realtime" Then
        Launch sceneID, True
    ElseIf mode = "Turn" Then
        Launch sceneID, False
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
    Set origin = EditorSheet
    If ActiveSheet.Name = "Home" Or Len(MapSceneOf(ActiveSheet)) > 0 Then Set origin = ActiveSheet
    arcade = realtime
    If arcade Then
        If Not LoadObjects(Dict()) Then Exit Sub
        LoadArena sceneID
    Else
        If Not LoadMap(sceneID) Then Exit Sub
        TrackVersion sceneID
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
        If Len(sceneNow) > 0 Then PlayScene sceneNow Else Play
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
    If origin Is Nothing Then Set origin = EditorSheet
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
        screen.Range("S14").Value2 = "マップの外には進めません"
        Exit Sub
    End If
    tile = Tiles(y, x)
    If Not CanEnter(x, y, card) Then
        If tile = "W" Then
            bumps = bumps + 1
            screen.Range("S14").Value2 = "壁で通れません"
        Else
            screen.Range("S14").Value2 = PickupName & "が必要です"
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
        message = PickupName & "を取得！ " & ExitName & " " & ExitGlyph & " へ"
    ElseIf tile = "G" Then
        Fire "OnCollisionEnter", "Exit"
        message = "クリア！    " & steps & " 歩"
        Finish "Clear"
    Else
        message = IIf(card, ExitName & " " & ExitGlyph & " へ進もう", PickupName & " " & PickupGlyph & " を探そう")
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
    LoadSceneModes
    Require SceneModes.Count > 0, "Settings の SceneSettings にシーンがありません"
    reason = "検証 OK"
    For Each id In SceneModes.Keys
        arcade = (SceneModes(id) = "Realtime")
        If arcade Then
            If Not LoadObjects(Dict()) Then GoTo rejected
            LoadArena id
            reason = reason & "    /    " & id & " " & totalBricks & " 個"
        Else
            If Not LoadMap(id) Then GoTo rejected
            reason = reason & "    /    " & id & " 最短 " & Best & " 歩"
        End If
        LoadPresentation id
        LoadRules id
    Next
    With ThisWorkbook.Sheets("Functions")
        .Range("H6:H12").Calculate
        Require Not IsError(.Range("H12").Value2), "Functions!H12 の数式を確認してください"
    End With
    GoTo report
rejected:
    reason = ThisWorkbook.Sheets("Debug").Range("B4").Value2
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
