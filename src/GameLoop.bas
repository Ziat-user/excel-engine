Option Explicit

' Scenes advance in fixed steps of StepMs; a Turn scene moves its world only on a turn. StartClock schedules one OnTime entry per
' launch; PumpFrame then loops with DoEvents until the clock is cancelled.
' Never schedule another callback from inside DoEvents.
Public inFrame As Boolean
Public StepCount As Long
Private clockOn As Boolean, pending As Boolean, due As Date, callbackName As String
Private prior As Double, accumulator As Double, stepSeconds As Double, stepMs As Long, maxSteps As Long
' Automated tests must not call into Excel while the loop runs. They either set a budget, so
' every run stops by itself after that many milliseconds however often activation events
' restart it, or switch the clock to manual and advance with StepScene.
' OnTime fires up to a second late, so the budget counts from the first frame.
Private budgetMs As Long, runBudget As Long, stopAt As Double, manualClock As Boolean
' Profiler totals for the current run, in seconds.
Private frames As Long, physicsTime As Double, drawTime As Double, maxDraw As Double

' Called by BeginRun: the step length of the scene and fresh profiler totals.
Public Sub PrepareClock(ByVal sceneID As String)
    stepMs = Scenes(sceneID)("StepMs")
    stepSeconds = stepMs / 1000
    maxSteps = Scenes(sceneID)("MaxSteps")
    StepCount = 0
    frames = 0
    physicsTime = 0
    drawTime = 0
    maxDraw = 0
End Sub

' If the OnTime entry cannot be withdrawn, it still fires later; PumpFrame then finds
' pending False and returns at once, so clearing pending is what stops the clock.
Public Sub CancelClock()
    On Error Resume Next
    clockOn = False
    If pending Then Application.OnTime due, callbackName, , False
    pending = False
End Sub

Private Function CanRunClock() As Boolean
    If Not playing Or manualClock Then Exit Function
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Function
    CanRunClock = ActiveSheet Is GameSheet()
End Function

Public Sub StartClock()
    CancelClock
    If Not CanRunClock() Then Exit Sub
    clockOn = True
    runBudget = budgetMs
    stopAt = 0
    If inFrame And runBudget > 0 Then stopAt = ClockSeconds() + runBudget / 1000
    ' Time spent paused or in another workbook is never replayed.
    prior = ClockSeconds()
    accumulator = 0
    ' Inside a frame the running loop picks up the new state.
    If inFrame Then Exit Sub
    due = Now
    callbackName = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PumpFrame"
    Application.OnTime due, callbackName
    pending = True
End Sub

Public Sub PumpFrame()
    Dim t As Double, wait As Long
    On Error GoTo problem
    If Not pending Or inFrame Then Exit Sub
    pending = False
    If Not clockOn Or Not CanRunClock() Then Exit Sub
    inFrame = True
    ' Ctrl+Break raises error 18 here instead of ending VBA with the keys still switched off.
    Application.EnableCancelKey = 2
    prior = ClockSeconds()
    If runBudget > 0 Then stopAt = prior + runBudget / 1000
    Do While clockOn And playing
        If Not ActiveSheet Is GameSheet() Then
            clockOn = False
            UpdateKeySuppression
            Exit Do
        End If
        ' Count the time the last frame took to draw before deciding how long to sleep.
        t = ClockSeconds()
        accumulator = accumulator + t - prior
        prior = t
        If accumulator < stepSeconds Then
            wait = CLng((stepSeconds - accumulator) * 1000)
            If wait < 1 Then wait = 1
            Sleep wait
            t = ClockSeconds()
            accumulator = accumulator + t - prior
        End If
        ' After a stall, catch up at most MaxSteps steps and drop the rest.
        If accumulator > stepSeconds * maxSteps Then accumulator = stepSeconds * maxSteps
        prior = t
        PollInput
        ' Take the time off before stepping: a step that restarts the clock resets it to 0.
        Do While accumulator >= stepSeconds And clockOn And playing
            accumulator = accumulator - stepSeconds
            StepWorld
        Loop
        If clockOn And playing Then DrawFrame
        If stopAt > 0 And t >= stopAt Then clockOn = False
        If clockOn And playing Then
            DropKeystrokes
            DoEvents
        End If
    Loop
    inFrame = False
    Application.EnableCancelKey = 1
    Exit Sub
problem:
    inFrame = False
    Application.EnableCancelKey = 1
    If Err.Number = 18 Then Fail "Ctrl+Break でプレイを止めました" Else Fail Err.Description
End Sub

' One fixed step of the world, in the order of docs/v2段階5計画.md section 7. An open
' dialogue stops the world; only its keys are read.
Public Sub StepWorld()
    Dim t As Double
    If Not playing Then Exit Sub
    t = ClockSeconds()
    BeginScriptStep
    If DialogueOpen() Then
        LatchHeldKeys
        StepDialogue
    Else
        ' Time passes for clips and shakes before any event, so one started in this step
        ' shows its first frame in full.
        AdvanceAnimations stepSeconds
        StepShake stepSeconds
        If sceneMode = "Turn" Then
            TurnStep
        Else
            StepTimers stepSeconds * 1000
            FireActionDowns
            FireInputEvents
            StepBehaviors stepSeconds
            StepPhysics stepSeconds
            AgeBodies stepSeconds
            FireContacts
            CommitChanges
            FireAfterUpdate
        End If
        StepCamera
    End If
    ' What rules moved this step (MoveTo, Spawn, Destroy, also from OnChoice) is the overlap
    ' the next turn compares with, so leaving a Trigger by MoveTo and stepping back on fires.
    If sceneMode = "Turn" Then RecordTurnContacts
    EndInputStep stepMs
    physicsTime = physicsTime + ClockSeconds() - t
    StepCount = StepCount + 1
    If Len(GameResult) > 0 Then
        FinishRun
    ElseIf Len(PendingScene) > 0 And Not DialogueOpen() Then
        ChangeScene PendingScene
    End If
End Sub

' Input events fire every step; the rest of the world moves only when a GridTurn body
' stepped or Wait was pressed (docs/v2段階5計画.md section 5.3). Physics does not run.
Private Sub TurnStep()
    FireActionDowns
    FireInputEvents
    If StepGridTurn() Then
        CommitChanges
        StepTimers 1
        SenseTurnContacts
        FireContacts
        CommitChanges
        FireTurn
        FireAfterUpdate
    Else
        CommitChanges
    End If
End Sub

Public Sub DrawFrame()
    Dim t As Double, spent As Double
    t = ClockSeconds()
    RenderFrame
    spent = ClockSeconds() - t
    drawTime = drawTime + spent
    If spent > maxDraw Then maxDraw = spent
    frames = frames + 1
End Sub

' One frame of n steps: read input once, step n times, draw once. Tests use it with the
' manual clock, so no frame loop runs at the same time.
Public Sub StepScene(ByVal n As Long)
    Dim i As Long, serial As Long
    On Error GoTo problem
    Require playing, "プレイ中のシーンがありません"
    Require Not inFrame, "時計が動いている間は StepScene を使えません"
    Require n >= 1, "StepScene のステップ数は 1 以上です"
    PollInput
    serial = RunSerial
    ' As in the frame loop, a scene change ends the frame; the new scene reads input first.
    For i = 1 To n
        StepWorld
        If RunSerial <> serial Then Exit For
    Next
    If playing Then DrawFrame
    Exit Sub
problem:
    Fail Err.Description
End Sub

' Replace the Profiler row with this run's totals. It is a diagnostic: a broken Profiler
' table is reported in Debug but never keeps a run from ending.
Public Sub RecordProfile(ByVal sceneID As String)
    Dim tbl As ListObject
    On Error GoTo problem
    Set tbl = TableOf("Profiler", "Measurements", "SceneID Actors Frames Steps AvgPhysicsMs AvgDrawMs MaxDrawMs")
    Do While tbl.ListRows.Count > 1
        tbl.ListRows(tbl.ListRows.Count).Delete
    Loop
    If tbl.ListRows.Count = 0 Then tbl.ListRows.Add
    With tbl.DataBodyRange
        WriteText .Cells(1, 1), sceneID
        .Cells(1, 2).Resize(1, 6).Value2 = Array(ActorCount, frames, StepCount, PerCall(physicsTime, StepCount), PerCall(drawTime, frames), Round(maxDraw * 1000, 3))
    End With
    Exit Sub
problem:
    FailAddress = ""
    ShowStatus "Profiler に記録できません: " & Err.Description
End Sub

Private Function PerCall(ByVal seconds As Double, ByVal count As Long) As Double
    If count > 0 Then PerCall = Round(seconds * 1000 / count, 3)
End Function

' For the performance measurement: run n frames of one step each, drawing every frame, and
' return (frames, avgPhysicsMs, avgDrawMs, maxDrawMs, avgFrameMs). A frame includes the DoEvents
' in which Excel repaints the sheet. Stop or Retry during the measurement ends it.
Public Function MeasureFrames(ByVal n As Long) As Variant
    Dim i As Long, t As Double, serial As Long
    Require playing, "プレイ中のシーンがありません"
    Require Not inFrame, "時計が動いている間は計測できません"
    Require n >= 1, "計測するフレーム数は 1 以上です"
    serial = RunSerial
    ' DoEvents runs inside: closing the workbook meanwhile must wait, as for the frame loop.
    inFrame = True
    On Error GoTo problem
    frames = 0
    physicsTime = 0
    drawTime = 0
    maxDraw = 0
    StepCount = 0
    t = ClockSeconds()
    For i = 1 To n
        If Not playing Or RunSerial <> serial Then Exit For
        PollInput
        StepWorld
        DrawFrame
        DropKeystrokes
        DoEvents
    Next
    inFrame = False
    MeasureFrames = Array(frames, PerCall(physicsTime, StepCount), PerCall(drawTime, frames), Round(maxDraw * 1000, 3), PerCall(ClockSeconds() - t, frames))
    Exit Function
problem:
    inFrame = False
    Err.Raise Err.Number, , Err.Description
End Function

Public Sub SetClockBudget(ByVal ms As Long)
    budgetMs = ms
End Sub

Public Sub SetManualClock(ByVal manual As Boolean)
    manualClock = manual
    If manual Then CancelClock
End Sub

Public Function ClockActive() As Boolean
    ClockActive = clockOn Or pending
End Function

' For test diagnostics: why the clock would or would not start now.
Public Function ClockState() As String
    Dim wbName As String, shName As String
    On Error Resume Next
    wbName = ActiveWorkbook.Name
    shName = ActiveSheet.Name
    ClockState = "playing=" & playing & " mode=" & sceneMode & " workbook=" & wbName & " sheet=" & shName & " on=" & clockOn & " pending=" & pending & " inFrame=" & inFrame
End Function

Public Function CurrentSteps() As Long
    CurrentSteps = StepCount
End Function
