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
    CloseAudio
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
    BeginRun "Play"
    launching = False
    StartClock
    Exit Sub
problem:
    launching = False
    Fail Err.Description
End Sub

' Build the world from the loaded definitions and draw its first frame. how is "Play",
' "LoadScene" or "Retry" (docs/v2段階5計画.md section 6.2).
Private Sub BeginRun(ByVal how As String)
    RunSerial = RunSerial + 1
    PrepareClock sceneNow
    PrepareInput sceneNow
    ' A key kept down through a LoadScene is not pressed again in the new scene.
    If how = "LoadScene" Then CarryHeldKeys
    ' A Retry replays the run it retries, random numbers included.
    If how <> "Retry" Or RunSeed = 0 Then RunSeed = SeedFor(sceneNow)
    ResetWorld sceneNow
    ResetScripts sceneNow, how
    CreateActorShapes
    StepCount = 0
    ShowMessage "プレイ中"
    PrepareAudio sceneNow, how = "LoadScene"
    ResetShake
    ResetEffects
    ResetCamera sceneNow
    FireStart
    If sceneMode = "Turn" Then SenseTurnContacts
    SnapCamera
    RenderFrame
    playing = True
    started = Now
    startedClock = ClockSeconds()
    UpdateKeySuppression
    ' OnStart can already end the game. Its LoadScene waits for the end of the first step.
    If Len(GameResult) > 0 Then FinishRun
End Sub

' The scene's Seed, or one from the clock when it is blank, so each play differs.
Private Function SeedFor(ByVal sceneID As String) As Double
    Dim v As Variant, s As Double
    v = Scenes(sceneID)("Seed")
    If Not IsEmpty(v) Then
        SeedFor = v
        Exit Function
    End If
    s = Int(CDbl(Now) * 86400000# + Timer * 1000# + RunSerial * 7919#)
    SeedFor = s - Int(s / 2147483646#) * 2147483646# + 1
    If SeedFor < 1 Or SeedFor > 2147483646# Then SeedFor = 1
End Function

' For tests: the seed the current run started from.
Public Function CurrentSeed() As Double
    CurrentSeed = RunSeed
End Function

' LoadScene at the end of a step: record this scene, then start the next one with the
' Game-scope variables and flags carried over. Called inside the frame loop or StepScene;
' StartClock lets a running loop go on with the new scene.
Public Sub ChangeScene(ByVal sceneID As String)
    EndRun "LoadScene"
    sceneNow = sceneID
    sceneMode = Scenes(sceneID)("Mode")
    PrepareScreen sceneID
    BeginRun "LoadScene"
    StartClock
End Sub

' Win or GameOver: record the run and stay on the Game sheet with its last frame. Retry
' starts again.
Public Sub FinishRun()
    Dim result As String
    result = GameResult
    RenderFrame
    EndRun result
    ' Only the BGM: an SE played in the last step plays out. Stop closes the rest.
    StopMusic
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
    Dim reason As String
    On Error GoTo problem
    EndRun "Stop"
    CloseAudio
    ReturnToEditor
    Exit Sub
problem:
    ' A PlayLog that cannot be written must not leave the music playing. CloseAudio
    ' clears Err, so the reason is kept first.
    reason = Err.Description
    CloseAudio
    ReportError reason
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
    BeginRun "Retry"
    StartClock
    Exit Sub
problem:
    Fail Err.Description
End Sub

' Leaving the Game tab ends the run.
Public Sub LeaveGame()
    Dim reason As String
    On Error GoTo problem
    If launching Then Exit Sub
    EndRun "Stop"
    CloseAudio
    Exit Sub
problem:
    reason = Err.Description
    CloseAudio
    ReportError reason
End Sub

Public Sub PauseGame()
    CancelClock
    ReleaseKeys
    ResetInputState
    PauseAudio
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
    ResumeAudio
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
    CloseAudio
    ReportError reason
End Sub

Public Function CurrentScene() As String
    CurrentScene = sceneNow
End Function
