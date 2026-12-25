Option Explicit

Private Sub Workbook_Open()
    ReleaseRememberedKeys
    CloseRememberedAudio
    ' A copy saved mid-play reopens on the editor instead of starting a run.
    If Me.ActiveSheet.Name = "Game" Then Me.Worksheets("Home").Activate
    CentreHome
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    If Sh.Name = "Game" Then PlayFirstScene
    If Sh.Name = "Home" Then CentreHome
End Sub

Private Sub Workbook_WindowResize(ByVal Wn As Window)
    CentreHome
End Sub

Private Sub Workbook_SheetDeactivate(ByVal Sh As Object)
    If Sh.Name = "Game" Then LeaveGame Else RememberOrigin Sh.Name
End Sub

Private Sub Workbook_Deactivate()
    PauseGame
End Sub

Private Sub Workbook_WindowActivate(ByVal Wn As Window)
    WindowChanged
End Sub

Private Sub Workbook_Activate()
    ResumeGame
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    If inFrame Then
        ' Do not unload the VBA project from inside the frame loop's DoEvents.
        Cancel = True
        StopGame
        ShowStatus "プレイを停止しました。もう一度閉じてください。"
        Exit Sub
    End If
    If playing Or awaiting Then StopGame
    ReleaseKeys
    CloseAudio
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    Select Case Sh.Name
        Case "Scene"
            ' Tiles typed on the Scene sheet are painted again; nothing is written yet.
            SceneCellsChanged Target
            Exit Sub
        Case "Settings", "Hierarchy", "Prefabs", "Components", "Assets", "Animation", "UI", "Scripts", "Variables", "Input", "Functions"
        Case Else
            If StrComp(Left$(Sh.Name, 4), "Map_", vbTextCompare) <> 0 Then Exit Sub
    End Select
    MarkStale
    If Sh.Name = "Settings" Or Sh.Name = "UI" Then RefreshHome
End Sub
