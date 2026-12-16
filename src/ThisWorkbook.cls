Option Explicit

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    If Sh.Name = "Game" Then Play
    If Sh.Name = "Inspector" Then InspectObjects
End Sub

Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    If Sh.Name = "Game" Then LeaveGame
End Sub

Private Sub Workbook_Deactivate()
    ReleaseKeys
End Sub

Private Sub Workbook_Activate()
    ResumeGame
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    If Me.ActiveSheet.Name = "Game" Then
        StopGame
    Else
        ReleaseKeys
    End If
End Sub

Private Sub Workbook_Open()
    If Me.ActiveSheet.Name = "Game" Then Play
End Sub

Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    If Success Then ResumeGame
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Select Case Sh.Name
        Case "Scene"
            If Intersect(Target, Sh.Range("B4:Q20")) Is Nothing Then Exit Sub
        Case "Hierarchy", "Components", "Prefabs"
        Case Else
            Exit Sub
    End Select
    On Error Resume Next
    Me.Sheets("Scene").Range("S14").Value2 = "編集後は Play で再検証してください"
    Me.Sheets("Debug").Range("B4").Value2 = "編集後のマップは未検証です"
End Sub
