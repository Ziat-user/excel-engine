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
    CancelClock
    If inFrame Then
        ' Do not unload the VBA project from a nested DoEvents callback.
        Cancel = True
        StopGame
        Me.Sheets("Home").Range(HomeStatus).Value2 = "プレイを停止しました。もう一度閉じてください。"
        Me.Sheets("Home").Activate
        Exit Sub
    End If
    If Me.ActiveSheet.Name = "Game" Then
        StopGame
    Else
        ReleaseKeys
    End If
End Sub

Private Sub Workbook_Open()
    ' Until a project is chosen, only the Start sheet is shown.
    If StartPending() Then
        ShowStart
        Exit Sub
    End If
    If Me.ActiveSheet.Name = "Game" Then Play
End Sub

Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    If Success Then ResumeGame
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Dim mapEdit As Boolean
    Select Case Sh.Name
        Case "Functions"
            If Intersect(Target, Sh.Range("H12")) Is Nothing Then Exit Sub
        Case "Hierarchy", "Components", "Prefabs", "Settings", "Assets", "Input", "UI", "Scripts", "Variables", "Physics", "Tilemap", "Animation"
        Case Else
            ' Any sheet holding a Map_ table is a map editor.
            If Len(MapSceneOf(Sh)) = 0 Then Exit Sub
            If Intersect(Target, Sh.Range("B4:Q20")) Is Nothing Then Exit Sub
            mapEdit = True
    End Select
    On Error Resume Next
    Me.Sheets("Home").Range(HomeStatus).Value2 = "変更後は再検証してください"
    If mapEdit Then Sh.Range("S14").Value2 = "編集後は Play で再検証してください"
    EditorSheet.Range("S14").Value2 = "編集後は Play で再検証してください"
    Me.Sheets("Debug").Range("B4").Value2 = "編集後のマップは未検証です"
    If Sh.Name = "Settings" Or Sh.Name = "UI" Then RefreshHome
End Sub
