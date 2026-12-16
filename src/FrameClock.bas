Option Explicit

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef value As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef value As Currency) As Long

Public inFrame As Boolean
Private pending As Boolean, due As Date, callbackName As String
Private prior As Double, accumulator As Double
Private previewEnd As Double

Public Function ClockSeconds() As Double
    Static frequency As Currency
    Dim value As Currency
    If frequency = 0 Then QueryPerformanceFrequency frequency
    QueryPerformanceCounter value
    ClockSeconds = value / frequency
End Function

Public Sub CancelClock()
    On Error Resume Next
    If pending Then Application.OnTime due, callbackName, , False
    pending = False
    previewEnd = 0
End Sub

Private Sub QueueFrame()
    due = Now
    callbackName = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!PumpFrame"
    Application.OnTime due, callbackName
    pending = True
End Sub

Public Sub StartClock()
    CancelClock
    If Not playing Or Not bound Or Not running Then Exit Sub
    prior = ClockSeconds()
    accumulator = 0
    If Not inFrame Then QueueFrame
End Sub

Public Sub PumpFrame()
    Dim t As Double, dt As Double
    On Error GoTo problem
    If Not pending Or inFrame Then Exit Sub
    pending = False
    If Not playing Or Not bound Or Not running Then Exit Sub
    If Not ActiveSheet Is screen Then Exit Sub
    ' One scheduled entry per launch. Never schedule another callback inside DoEvents.
    inFrame = True
    prior = ClockSeconds()
    If previewEnd < 0 Then previewEnd = prior - previewEnd
    Do While running And playing And bound
        If Not ActiveSheet Is screen Then Exit Do
        Sleep 24
        t = ClockSeconds()
        dt = arenaConfig("StepMs") / 1000
        accumulator = ClampValue(accumulator + t - prior, 0, dt * arenaConfig("MaxSteps"))
        prior = t
        Do While accumulator >= dt And running
            StepArena
            accumulator = accumulator - dt
        Loop
        If running Then PaintArena
        If previewEnd > 0 And t >= previewEnd And running Then ArenaInput 0, 1
        If running Then DoEvents
    Loop
    inFrame = False
    Exit Sub
problem:
    inFrame = False
    Fail Err.Description
End Sub

' Run a short profiling interval, then pause without an external caller interrupting Excel.
Public Sub PreviewClock()
    If Not playing Or Not arcade Or running Then Exit Sub
    ArenaInput 0, -1
    previewEnd = -0.65
End Sub
