Option Explicit

' One run of one scene. Play reads and validates every table, then the run works from
' the loaded definitions until Stop; edits made meanwhile apply from the next Play.
Public playing As Boolean, launching As Boolean
Public sceneNow As String, sceneMode As String
Private started As Date, startedClock As Double, origin As String
' Counts runs, so work spread over DoEvents can tell that a Retry began a new one.
Public RunSerial As Long

Public Function GameSheet() As Worksheet
    Set GameSheet = ThisWorkbook.Worksheets("Game")
End Function

' The sheet Stop returns to. Sheet deactivation keeps it current, so opening the Game tab
' directly returns to the tab it was opened from.
Public Sub RememberOrigin(ByVal sheetName As String)
    If Not launching And Not playing Then origin = sheetName
End Sub

' Opening the Game tab directly starts the first SceneSettings row.
Public Sub PlayFirstScene()
    On Error GoTo problem
    If launching Or playing Then Exit Sub
    LoadProject
    PlayScene CStr(Scenes.Keys()(0))
    Exit Sub
problem:
    Fail Err.Description
End Sub

Public Sub PlayScene(ByVal sceneID As String)
    On Error GoTo problem
    If launching Then Exit Sub
    launching = True
    If playing Then EndRun "Stop"
    If ActiveWorkbook Is ThisWorkbook Then
        If Not ActiveSheet Is GameSheet() Then origin = ActiveSheet.Name
    End If
    LoadProject
    Require Scenes.Exists(sceneID), "Settings の SceneSettings に " & sceneID & " がありません"
    sceneNow = sceneID
    sceneMode = Scenes(sceneID)("Mode")
    PrepareScreen sceneID
    ThisWorkbook.Activate
    GameSheet.Activate
    BeginRun
    launching = False
    StartClock
    Exit Sub
problem:
    launching = False
    Fail Err.Description
End Sub

' Build the world from the loaded definitions and draw its first frame.
Private Sub BeginRun()
    RunSerial = RunSerial + 1
    PrepareClock sceneNow
    PrepareInput sceneNow
    ResetWorld sceneNow
    ResetScripts sceneNow
    CreateActorShapes
    StepCount = 0
    ShowMessage "プレイ中"
    ResetShake
    FireStart
    ResetCamera sceneNow
    RenderFrame
    playing = True
    started = Now
    startedClock = ClockSeconds()
    UpdateKeySuppression
    ' OnStart can already end the game.
    If Len(GameResult) > 0 Then FinishRun
End Sub

' Win or GameOver: record the run and stay on the Game sheet with its last frame. Retry
' starts again.
Public Sub FinishRun()
    Dim result As String
    result = GameResult
    RenderFrame
    EndRun result
    If result = "Win" Then ShowMessage "クリア！" Else ShowMessage "ゲームオーバー"
End Sub

' Close the current run and record it. Safe to call when nothing is playing.
Private Sub EndRun(ByVal result As String)
    CancelClock
    ReleaseKeys
    ResetInputState
    If Not playing Then Exit Sub
    playing = False
    With AppendRow(TableOf("Debug", "PlayLog", "StartedAt SceneID Result Steps Seconds"))
        .Cells(1, 1).Value2 = CDbl(started)
        .Cells(1, 1).NumberFormat = "yyyy/mm/dd hh:mm:ss"
        WriteText .Cells(1, 2), sceneNow
        WriteText .Cells(1, 3), result
        .Cells(1, 4).Value2 = StepCount
        .Cells(1, 5).Value2 = Round(ClockSeconds() - startedClock, 2)
    End With
    RecordProfile sceneNow
End Sub

' For tests: Stop while the first frame is still only scheduled. OnTime cannot fire inside
' a running macro, so calling both here avoids a COM call racing the frame loop.
Public Sub PlayThenStop(ByVal sceneID As String)
    PlayScene sceneID
    StopGame
End Sub

Public Sub StopGame()
    On Error GoTo problem
    EndRun "Stop"
    ReturnToEditor
    Exit Sub
problem:
    ReportError Err.Description
End Sub

Private Sub ReturnToEditor()
    Dim target As Worksheet
    On Error Resume Next
    Set target = ThisWorkbook.Worksheets(origin)
    On Error GoTo 0
    If target Is Nothing Or target Is GameSheet() Then Set target = ThisWorkbook.Worksheets("Home")
    target.Activate
End Sub

' Restart the scene from the definitions loaded at Play.
Public Sub Retry()
    On Error GoTo problem
    If Len(sceneNow) = 0 Or launching Or Not ProjectReady Then Exit Sub
    If Not ActiveSheet Is GameSheet() Then Exit Sub
    EndRun "Retry"
    PrepareScreen sceneNow
    BeginRun
    StartClock
    Exit Sub
problem:
    Fail Err.Description
End Sub

' Leaving the Game tab ends the run.
Public Sub LeaveGame()
    On Error GoTo problem
    If launching Then Exit Sub
    EndRun "Stop"
    Exit Sub
problem:
    ReportError Err.Description
End Sub

Public Sub PauseGame()
    CancelClock
    ReleaseKeys
    ResetInputState
End Sub

' Another window of this workbook showing another sheet pauses the run without any sheet
' event; coming back to a window on Game resumes it.
Public Sub WindowChanged()
    On Error Resume Next
    If Not playing Then Exit Sub
    If ActiveSheet Is GameSheet() Then ResumeGame Else PauseGame
End Sub

Public Sub ResumeGame()
    On Error GoTo problem
    If Not playing Then Exit Sub
    UpdateKeySuppression
    StartClock
    Exit Sub
problem:
    Fail Err.Description
End Sub

' Report the original failure even if recording the run fails as well.
Public Sub Fail(ByVal reason As String)
    On Error Resume Next
    CancelClock
    launching = False
    EndRun "Error"
    playing = False
    ReportError reason
End Sub
