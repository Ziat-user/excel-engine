Option Explicit

' One run of one scene. Play reads and validates every table, then the run works from
' the loaded definitions until Stop; edits made meanwhile apply from the next Play.
Public playing As Boolean, launching As Boolean
Public sceneNow As String, sceneMode As String
Private started As Date, startedClock As Double, origin As String
' Counts runs, so work spread over DoEvents can tell that a Retry began a new one.
Public RunSerial As Long
' Paused by the Pause key or action; awaiting is the time after Win or GameOver, when Confirm
' goes on to afterEnd (a SceneID) or plays the scene again (docs/段階10計画.md 2 and 3).
Public paused As Boolean, awaiting As Boolean
Private afterEnd As String
' Stopped by the 調べる button (docs/段階11計画.md section 5): the world, its keys and its
' clicks wait while the debug panel shows the state. It lasts through Retry and scene
' changes and ends with Stop. haltMessage is the message the halt covers.
Public halted As Boolean
Private haltMessage As String
Private Const HaltText As String = "調べ中"
' The slot this scene was loaded from: Retry loads it again. Nothing after Play or LoadScene.
Private loadedRows As Collection

Public Function GameSheet() As Worksheet
    Set GameSheet = ThisWorkbook.Worksheets("Game")
End Function

' The sheet Stop returns to. Sheet deactivation keeps it current, so opening the Game tab
' directly returns to the tab it was opened from.
Public Sub RememberOrigin(ByVal sheetName As String)
    If Not launching And Not playing And Not awaiting Then origin = sheetName
End Sub

' Opening the Game tab directly starts the first SceneSettings row.
Public Sub PlayFirstScene()
    On Error GoTo problem
    If launching Or playing Or awaiting Then Exit Sub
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
    If playing Or awaiting Then EndRun "Stop"
    CloseAudio
    If ActiveWorkbook Is ThisWorkbook Then
        If Not ActiveSheet Is GameSheet() Then origin = ActiveSheet.Name
    End If
    LoadProject
    Require Scenes.Exists(sceneID), "Settings の SceneSettings に " & sceneID & " がありません"
    halted = False
    ' Saves and Persistent values as the SaveData sheet holds them now.
    OpenStore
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
' "LoadScene" or "Retry" (docs/v2段階5計画.md section 6.2), or "Load" with the rows of a slot:
' those are written over the new world, and OnStart does not run (docs/段階10計画.md 4.3).
' carry: started from inside the game (the Retry action, LoadGame, Confirm after the end).
Private Sub BeginRun(ByVal how As String, Optional ByVal rows As Collection, Optional ByVal sameSeed As Boolean, Optional ByVal carry As Boolean)
    RunSerial = RunSerial + 1
    paused = False
    awaiting = False
    If how = "Load" Then
        Set loadedRows = rows
    ElseIf how <> "Retry" Then
        Set loadedRows = Nothing
    End If
    PrepareClock sceneNow
    PrepareInput sceneNow
    ' A Retry replays the run it retries, random numbers included.
    If (how <> "Retry" And Not sameSeed) Or RunSeed = 0 Then RunSeed = SeedFor(sceneNow)
    ResetWorld sceneNow
    ResetScripts sceneNow, how
    If how = "Load" Then ApplySaved rows
    CreateActorShapes
    StepCount = 0
    ShowMessage "プレイ中"
    PrepareAudio sceneNow, how = "LoadScene"
    ResetShake
    ResetEffects
    ResetCamera sceneNow
    ' The camera where it starts, so the mouse reads in this scene's view from OnStart on.
    SnapCamera
    ' A key or button that started the new run from inside the game (LoadScene, the Retry
    ' action, LoadGame, Confirm after the end) is held there, not pressed again. Play and the
    ' Retry button read only where the pointer is: a key already down acts on the first step.
    If how = "LoadScene" Or carry Then CarryHeldKeys Else SensePointer
    If how <> "Load" Then FireStart
    If sceneMode = "Turn" Then SenseTurnContacts
    SnapCamera
    RenderFrame
    playing = True
    started = Now
    startedClock = ClockSeconds()
    GuardSheet sceneNow
    UpdateKeySuppression
    ' OnStart can already end the game. Its LoadScene waits for the end of the first step.
    If Len(GameResult) > 0 Then FinishRun
    If halted Then
        ' A run that ended without waiting for Confirm cannot be halted.
        If playing Or awaiting Then ShowHalt Else EndHalt
    End If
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
' starts again; so does Confirm, or it goes on to the scene Win or GameOver named.
Public Sub FinishRun()
    Dim result As String, nextScene As String, message As String, key As String
    result = GameResult
    nextScene = ResultNext
    RenderFrame
    EndRun result
    ' Only the BGM: an SE played in the last step plays out. Stop closes the rest.
    StopMusic
    If result = "Win" Then message = "クリア！" Else message = "ゲームオーバー"
    key = ConfirmKey(sceneNow)
    If Len(key) > 0 Then
        afterEnd = nextScene
        awaiting = True
        message = message & vbLf & key & "：" & IIf(Len(nextScene) > 0, "次へ", "やり直す")
        ' A Confirm still held from the game is not the press that goes on.
        CarryHeldKeys
        UpdateKeySuppression
        StartClock
    End If
    ShowMessage message
End Sub

' The first key the scene binds to Confirm, as shown to the player; "" when none.
Private Function ConfirmKey(ByVal sceneID As String) As String
    Dim key As Variant
    If Not KeyBindings.Exists(sceneID) Then Exit Function
    For Each key In KeyBindings(sceneID).Keys
        If KeyBindings(sceneID)(key) = "Confirm" Then
            If key = "MouseLeft" Then ConfirmKey = "クリック" Else ConfirmKey = CStr(key)
            Exit Function
        End If
    Next
End Function

' Confirm after Win or GameOver.
Public Sub ContinueAfterEnd()
    awaiting = False
    ' A scene gone from the tables meanwhile (a reload) is no place to go: play this one again.
    If Len(afterEnd) > 0 And Scenes.Exists(afterEnd) Then
        sceneNow = afterEnd
        sceneMode = Scenes(sceneNow)("Mode")
        PrepareScreen sceneNow
        BeginRun "LoadScene"
    Else
        PrepareScreen sceneNow
        BeginAgain True
    End If
    StartClock
End Sub

' The Retry action, at the end of a step.
Public Sub RestartScene()
    EndRun "Retry"
    PrepareScreen sceneNow
    BeginAgain True
    StartClock
End Sub

' A scene loaded from a slot is loaded again, with the same seed; any other starts as entered.
Private Sub BeginAgain(Optional ByVal carry As Boolean)
    If loadedRows Is Nothing Then
        BeginRun "Retry", Nothing, False, carry
    Else
        BeginRun "Load", loadedRows, True, carry
    End If
End Sub

' LoadGame at the end of a step. A slot that is gone, or whose scene is, only warns: False.
Public Function LoadSlot(ByVal slot As String) As Boolean
    Dim rows As Collection, item As Variant, target As String
    PendingLoad = ""
    Set rows = SlotRows(slot)
    If rows Is Nothing Then
        ShowStatus "警告：セーブ " & slot & " がないのでロードしません"
        Exit Function
    End If
    For Each item In rows
        If item(0) = "Scene" Then target = item(1)
    Next
    If Not Scenes.Exists(target) Then
        ShowStatus "警告：セーブ " & slot & " のシーン " & target & " がないのでロードしません"
        Exit Function
    End If
    EndRun "LoadGame"
    sceneNow = target
    sceneMode = Scenes(target)("Mode")
    PrepareScreen target
    BeginRun "Load", rows, False, True
    StartClock
    LoadSlot = True
End Function

' The Pause key or action: the world stops and OnPause may open a menu.
Public Sub EnterPause()
    paused = True
    ShowMessage "一時停止"
    FirePause
End Sub

Public Sub LeavePause()
    paused = False
    CloseDialogue
    ShowMessage "プレイ中"
End Sub

' Close the current run and record it. Safe to call when nothing is playing.
Private Sub EndRun(ByVal result As String)
    CancelClock
    ReleaseKeys
    ResetInputState
    awaiting = False
    paused = False
    If Not playing Then Exit Sub
    playing = False
    ' Persistent values changed in this run go to SaveData.
    FlushKept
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
    EndHalt
    EndRun "Stop"
    CloseAudio
    ReleaseSheet
    ReturnToEditor
    Exit Sub
problem:
    ' A PlayLog that cannot be written must not leave the music playing. CloseAudio
    ' clears Err, so the reason is kept first.
    reason = Err.Description
    CloseAudio
    ReleaseSheet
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
    BeginAgain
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
    EndHalt
    EndRun "Stop"
    CloseAudio
    ReleaseSheet
    Exit Sub
problem:
    reason = Err.Description
    CloseAudio
    ReleaseSheet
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
    If Not playing And Not awaiting Then Exit Sub
    If ActiveSheet Is GameSheet() Then ResumeGame Else PauseGame
End Sub

Public Sub ResumeGame()
    On Error GoTo problem
    If Not playing And Not awaiting Then Exit Sub
    UpdateKeySuppression
    If playing Then ResumeAudio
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
    EndHalt
    EndRun "Error"
    playing = False
    CloseAudio
    ReleaseSheet
    ReportError reason
End Sub

' --- The debug halt (docs/段階11計画.md section 5) ------------------------------------------

' The 調べる button: halt, or go on.
Public Sub ToggleHalt()
    On Error GoTo problem
    If Not (playing Or awaiting) Or launching Then Exit Sub
    If halted Then DebugResume Else DebugHalt
    Exit Sub
problem:
    Fail Err.Description
End Sub

Public Sub DebugHalt()
    If Not (playing Or awaiting) Or halted Then Exit Sub
    halted = True
    haltMessage = ""
    ShowHalt
End Sub

Public Sub DebugResume()
    If Not halted Then Exit Sub
    halted = False
    ClearDebugPanel
    ShowMessage haltMessage
    ' Keys held through the halt are held, not pressed now.
    CarryHeldKeys
End Sub

' The 1 ステップ button: one step as if nothing were pressed, then halted again. A Turn scene
' takes one turn of waiting. A step that ends, retries or changes the scene stays halted.
Public Sub DebugStepButton()
    On Error GoTo problem
    If launching Then Exit Sub
    DebugStepOnce
    Exit Sub
problem:
    Fail Err.Description
End Sub

Public Sub DebugStepOnce()
    Dim serial As Long
    If Not halted Or Not (playing Or awaiting) Then Exit Sub
    QuietInput
    serial = RunSerial
    halted = False
    StepHalted
    CarryHeldKeys
    DropLooseLatches
    ' A step that ended the run with nothing to wait for leaves its message and no halt.
    halted = True
    If Not (playing Or awaiting) Then
        EndHalt
        Exit Sub
    End If
    ' A new run (a retry, a load, another scene) has drawn its first frame already.
    If RunSerial = serial And playing Then DrawFrame
    ShowHalt
End Sub

' The halt and its panel go; the message stays.
Private Sub EndHalt()
    If Not halted Then Exit Sub
    halted = False
    On Error Resume Next
    ClearDebugPanel
End Sub

' The message under the halt is kept for the resume; the panel is drawn again.
Private Sub ShowHalt()
    Dim text As String
    text = MessageText()
    If text <> HaltText Then haltMessage = text
    ShowMessage HaltText
    DrawDebugPanel DebugRows()
End Sub

Public Function IsHalted() As Boolean
    IsHalted = halted
End Function

Public Function CurrentScene() As String
    CurrentScene = sceneNow
End Function
