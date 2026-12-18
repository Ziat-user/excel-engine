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
' A debug step of a Turn scene is a turn of waiting, whatever is pressed.
Private forceTurn As Boolean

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
    If Not (playing Or awaiting) Or manualClock Then Exit Function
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
    ' After Win or GameOver the loop goes on reading Confirm (awaiting).
    Do While clockOn And (playing Or awaiting)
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
        Do While accumulator >= stepSeconds And clockOn And (playing Or awaiting)
            accumulator = accumulator - stepSeconds
            StepWorld
        Loop
        If clockOn And playing Then DrawFrame
        If stopAt > 0 And t >= stopAt Then clockOn = False
        If clockOn And (playing Or awaiting) Then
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
' dialogue stops the world; only its keys are read. A pause stops everything but the
' dialogue the pause opened (docs/段階10計画.md section 2).
Public Sub StepWorld()
    Dim t As Double, frozen As Boolean, wasPaused As Boolean
    ' Halted for debugging: nothing moves, no key or click counts.
    ' Presses and releases are dropped and held time does not grow, so a key held through
    ' the halt neither repeats at once nor fires OnActionUp after it.
    If halted Then
        EndInputStep 0
        Exit Sub
    End If
    ' After Win or GameOver, only Confirm: on to the next scene or again.
    If awaiting Then
        If ActionDown("Confirm") Then ContinueAfterEnd Else EndInputStep stepMs
        Exit Sub
    End If
    If Not playing Then Exit Sub
    t = ClockSeconds()
    BeginScriptStep
    wasPaused = paused
    frozen = paused
    ' The Pause key pauses, or resumes; not while a dialogue of the world is open.
    If ActionDown("Pause") Then
        If paused Then
            LeavePause
            frozen = True
        ElseIf Not DialogueOpen() Then
            EnterPause
            frozen = True
        End If
    End If
    If frozen Then
        If wasPaused And paused And DialogueOpen() Then
            LatchHeldKeys
            StepDialogue
        End If
    Else
        StepUnpaused
    End If
    ' What rules moved this step (MoveTo, Spawn, Destroy, also from OnChoice) is the overlap
    ' the next turn compares with, so leaving a Trigger by MoveTo and stepping back on fires.
    If sceneMode = "Turn" Then RecordTurnContacts
    EndInputStep stepMs
    physicsTime = physicsTime + ClockSeconds() - t
    StepCount = StepCount + 1
    SettleRequests
End Sub

' What rules asked for during the step. The end, a load and a retry each start something
' new; a load that finds no slot lets the rest go on. OnPause can ask again (Resume, Win),
' so the pause is taken before the others are looked at once more. A scene change waits for
' the dialogue, also one that OnPause opened.
Private Sub SettleRequests()
    Dim request As String, n As Long
    For n = 1 To 3
        If Len(GameResult) > 0 Then
            FinishRun
            Exit Sub
        End If
        If Len(PendingLoad) > 0 Then
            If LoadSlot(PendingLoad) Then Exit Sub
        End If
        If PendingRetry Then
            RestartScene
            Exit Sub
        End If
        If Len(PauseRequest) = 0 Then Exit For
        request = PauseRequest
        PauseRequest = ""
        If request = "Pause" And Not paused Then
            EnterPause
        ElseIf request = "Resume" And paused Then
            LeavePause
        End If
    Next
    If Len(PendingScene) > 0 And Not DialogueOpen() Then ChangeScene PendingScene
End Sub

Private Sub StepUnpaused()
    ' Text, particles, the fade and the BGM's fade only show; they go on under a dialogue too,
    ' so a scene that opens with FadeIn and a dialogue still lightens.
    StepEffects stepSeconds
    StepAudio stepSeconds
    If DialogueOpen() Then
        LatchHeldKeys
        StepDialogue
    Else
        ' Time passes for clips and shakes before any event, so one started in this step
        ' shows its first frame in full; then the one-shot clips that ended fire OnAnimEnd,
        ' before any other event.
        AdvanceAnimations stepSeconds
        StepShake stepSeconds
        StepActorClocks stepSeconds
        FireAnimEnds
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
        ' Children also go where rules after the physics, a turn of facing or a bump moved
        ' their parents, so they are drawn there; overlaps from it count from the next step.
        FollowParents
        StepCamera
    End If
End Sub

' Input events fire every step; the rest of the world moves only when a GridTurn body
' stepped or Wait was pressed (docs/v2段階5計画.md section 5.3). Physics does not run.
Private Sub TurnStep()
    Dim took As Boolean
    FireActionDowns
    FireInputEvents
    ' Or does not short-circuit: a forced turn must not move a GridTurn body as well.
    If forceTurn Then took = True Else took = StepGridTurn()
    If took Then
        CommitChanges
        ' Then the AI, then the children of whatever moved, before overlaps count.
        StepGridAI
        FollowParents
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

' One step for the debug halt (Session.DebugStepOnce).
Public Sub StepHalted()
    forceTurn = (sceneMode = "Turn")
    On Error GoTo problem
    StepWorld
    forceTurn = False
    Exit Sub
problem:
    forceTurn = False
    Err.Raise Err.Number, , Err.Description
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
    Require playing Or awaiting, "プレイ中のシーンがありません"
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

' For tests: play up to n steps, reading input before each, as frames of one step would.
' mover is steered left or right toward the nearest live body tagged chase; the actions in
' hold ("A|B") are held throughout; those in pulse are pressed on one step in every
' pulseEvery. Stops when the run ends and returns the steps played.
Public Function StepPilot(ByVal n As Long, ByVal mover As String, ByVal chase As String, ByVal hold As String, ByVal pulse As String, ByVal pulseEvery As Long) As Long
    Dim i As Long, action As Variant, m As Long, j As Long, target As Long, dx As Double
    On Error GoTo problem
    Require playing, "プレイ中のシーンがありません"
    Require Not inFrame, "時計が動いている間は StepPilot を使えません"
    For i = 1 To n
        If Not playing Then Exit For
        ClearInjectedActions
        If Len(hold) > 0 Then
            For Each action In Split(hold, "|")
                InjectAction CStr(action), True
            Next
        End If
        If Len(pulse) > 0 And pulseEvery > 0 Then
            If i Mod pulseEvery = 0 Then
                For Each action In Split(pulse, "|")
                    InjectAction CStr(action), True
                Next
            End If
        End If
        If Len(mover) > 0 Then
            m = 0
            If ActorIndex.Exists(mover) Then m = ActorIndex(mover)
            target = 0
            If m > 0 Then
                If Actors(m).Alive Then
                    For j = 1 To ActorCount
                        If Actors(j).Alive And Not Actors(j).Pending And Actors(j).Tag = chase Then
                            If target = 0 Then
                                target = j
                            ElseIf Abs(Actors(j).X - Actors(m).X) < Abs(Actors(target).X - Actors(m).X) Then
                                target = j
                            End If
                        End If
                    Next
                End If
            End If
            If target > 0 Then
                dx = Actors(target).X - Actors(m).X
                If dx > 0.2 Then InjectAction "MoveRight", True
                If dx < -0.2 Then InjectAction "MoveLeft", True
            End If
        End If
        PollInput
        StepWorld
        StepPilot = i
    Next
    ClearInjectedActions
    If playing Then DrawFrame
    Exit Function
problem:
    ClearInjectedActions
    Fail Err.Description
End Function

' For tests of a side-scrolling stage: hold MoveRight with mover and press Jump while it
' stands on the ground and, within 1.5 cells ahead, the ground stops, a solid tile stands at
' its feet, or a live body tagged threat is near its height. Returns the steps played.
Public Function StepRunner(ByVal n As Long, ByVal mover As String, ByVal threat As String) As Long
    Dim i As Long, m As Long, j As Long, ahead As Boolean, front As Double, d As Double, col As Long, ground As Long, rising As Boolean
    On Error GoTo problem
    Require playing, "プレイ中のシーンがありません"
    Require Not inFrame, "時計が動いている間は StepRunner を使えません"
    Require ActorIndex.Exists(mover), mover & " はこのシーンにいません"
    m = ActorIndex(mover)
    For i = 1 To n
        If Not playing Then Exit For
        ClearInjectedActions
        InjectAction "MoveRight", True
        ' A jump is held while it rises, so a release does not cut it short.
        If Actors(m).Grounded Or Actors(m).VY >= 0 Then rising = False
        If rising Then InjectAction "Jump", True
        If Actors(m).Alive And Actors(m).Grounded Then
            ahead = False
            front = Actors(m).X + Actors(m).BW / 2
            ground = Int(Actors(m).Y + Actors(m).BH / 2 + 0.51)
            For d = 0.25 To 1.5 Step 0.25
                col = Int(front + d + 0.5)
                If Not SolidAt(col, ground) Or SolidAt(col, ground - 1) Then ahead = True
            Next
            For j = 1 To ActorCount
                If Actors(j).Alive And Actors(j).Tag = threat Then
                    d = Actors(j).X - Actors(m).X
                    If d > 0 And d < 2.5 And Abs(Actors(j).Y - Actors(m).Y) < 1.5 Then ahead = True
                End If
            Next
            If ahead Then
                InjectAction "Jump", True
                rising = True
            End If
        End If
        PollInput
        StepWorld
        StepRunner = i
    Next
    ClearInjectedActions
    If playing Then DrawFrame
    Exit Function
problem:
    ClearInjectedActions
    Fail Err.Description
End Function

Public Function CurrentSteps() As Long
    CurrentSteps = StepCount
End Function
