Option Explicit

Public bound As Boolean
Public Sub ReleaseKeys()
    On Error Resume Next
    CancelClock
    If Not bound Then Exit Sub
    Application.OnKey "{UP}"
    Application.OnKey "{DOWN}"
    Application.OnKey "{LEFT}"
    Application.OnKey "{RIGHT}"
    bound = False
End Sub

Public Sub ResumeGame()
    Dim prefix As String
    On Error GoTo problem
    If Not playing Then Exit Sub
    If Not ActiveSheet Is screen Then Exit Sub
    prefix = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!"
    bound = True
    Application.OnKey "{UP}", prefix & "GoUp"
    Application.OnKey "{DOWN}", prefix & "GoDown"
    Application.OnKey "{LEFT}", prefix & "GoLeft"
    Application.OnKey "{RIGHT}", prefix & "GoRight"
    If arcade Then StartClock
    Exit Sub
problem:
    Fail Err.Description
End Sub

Public Sub GoUp()
    HandleKey "Up"
End Sub
Public Sub GoDown()
    HandleKey "Down"
End Sub
Public Sub GoLeft()
    HandleKey "Left"
End Sub
Public Sub GoRight()
    HandleKey "Right"
End Sub

Public Sub OpenScene()
    ThisWorkbook.Sheets("Scene").Activate
End Sub
