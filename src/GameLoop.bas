Option Explicit

' Realtime scenes advance in fixed steps of StepMs. StartClock schedules one OnTime entry per
' launch; PumpFrame then loops with DoEvents until the clock is cancelled.
' Never schedule another callback from inside DoEvents.
Public inFrame As Boolean
Public StepCount As Long
Private clockOn As Boolean, pending As Boolean, due As Date, callbackName As String
Private prior As Double, accumulator As Double, stepSeconds As Double, stepMs As Long, maxSteps As Long
' Automated tests must not call into Excel while the loop runs, so they set a budget: every
' run then stops by itself after that many milliseconds, however often activation events
' restart the clock. OnTime fires up to a second late, so the budget counts from the first frame.
Private budgetMs As Long, runBudget As Long, stopAt As Double

' If the OnTime entry cannot be withdrawn, it still fires later; PumpFrame then finds
' pending False and returns at once, so clearing pending is what stops the clock.
Public Sub CancelClock()
    On Error Resume Next
    clockOn = False
    If pending Then Application.OnTime due, callbackName, , False
    pending = False
End Sub

Private Function CanRunClock() As Boolean
    If Not playing Or sceneMode <> "Realtime" Then Exit Function
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Function
    CanRunClock = ActiveSheet Is GameSheet()
End Function

Public Sub StartClock()
    CancelClock
    If Not CanRunClock() Then Exit Sub
    stepMs = Scenes(sceneNow)("StepMs")
    stepSeconds = stepMs / 1000
    maxSteps = Scenes(sceneNow)("MaxSteps")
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
    prior = ClockSeconds()
    If runBudget > 0 Then stopAt = prior + runBudget / 1000
    Do While clockOn And playing
        If Not ActiveSheet Is GameSheet() Then
            clockOn = False
            Exit Do
        End If
        ' Sleep only until the next step is due.
        wait = CLng((stepSeconds - accumulator) * 1000)
        If wait < 1 Then wait = 1
        If wait > stepMs Then wait = stepMs
        Sleep wait
        t = ClockSeconds()
        accumulator = accumulator + t - prior
        ' After a stall, catch up at most MaxSteps steps and drop the rest.
        If accumulator > stepSeconds * maxSteps Then accumulator = stepSeconds * maxSteps
        prior = t
        ' Take the time off before stepping: a step that restarts the clock resets it to 0.
        Do While accumulator >= stepSeconds And clockOn And playing
            accumulator = accumulator - stepSeconds
            StepWorld
        Loop
        If stopAt > 0 And t >= stopAt Then clockOn = False
        If clockOn And playing Then DoEvents
    Loop
    inFrame = False
    Exit Sub
problem:
    inFrame = False
    Fail Err.Description
End Sub

' One fixed step of the world. Physics, behaviors and rules join here in later stages.
Public Sub StepWorld()
    StepCount = StepCount + 1
End Sub

Public Sub SetClockBudget(ByVal ms As Long)
    budgetMs = ms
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
