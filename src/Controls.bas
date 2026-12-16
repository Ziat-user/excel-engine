Option Explicit

Public bound As Boolean
Public Sub ReleaseKeys()
    On Error Resume Next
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
    Exit Sub
problem:
    Fail Err.Description
End Sub

Public Sub GoUp()
    Walk 0, -1
End Sub
Public Sub GoDown()
    Walk 0, 1
End Sub
Public Sub GoLeft()
    Walk -1, 0
End Sub
Public Sub GoRight()
    Walk 1, 0
End Sub

Public Sub OpenScene()
    ThisWorkbook.Sheets("Scene").Activate
End Sub
