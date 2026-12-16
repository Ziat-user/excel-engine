Option Explicit

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef value As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef value As Currency) As Long

Private inFrame As Boolean, pending As Boolean, due As Date, callbackName As String
Private prior As Double, accumulator As Double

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
    ' OnTime only has whole-second precision. Pace one short frame, then yield to Excel.
    inFrame = True
    Sleep 24
    t = ClockSeconds()
    dt = arenaConfig("StepMs") / 1000
    accumulator = ClampValue(accumulator + t - prior, 0, dt * arenaConfig("MaxSteps"))
    prior = t
    Do While accumulator >= dt And running
        StepArena
        accumulator = accumulator - dt
    Loop
    If running Then
        PaintArena
        DoEvents
    End If
    inFrame = False
    If running And playing And bound And Not pending Then QueueFrame
    Exit Sub
problem:
    inFrame = False
    Fail Err.Description
End Sub
