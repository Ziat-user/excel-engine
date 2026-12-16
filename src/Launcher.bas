Option Explicit

' Home shows one launcher per SceneSettings row. The shapes are rebuilt from the tables,
' so adding or renaming a scene never requires editing the Home sheet by hand.
Public Const HomeStatus As String = "D7"
Private Const firstRow As Long = 10
' Theme colors as BGR longs: play green, raised gray, outline and text, matching build.ps1.
Private Const launchColor As Long = &H4F8B2E
Private Const demoColor As Long = &H403B38
Private Const outlineColor As Long = &H564E4A
Private Const inkColor As Long = &HE4DFDC

Public Sub RefreshHome()
    Dim titles As Object, seen As Object, entries As Collection, row As Object, id As String
    Dim home As Worksheet, i As Long, caption As String
    On Error GoTo done
    Set titles = Dict()
    For Each row In RowsOf("UI", "Labels", "SceneID Title Goal ScoreLabel CounterLabel")
        If VarType(row("Title")) = vbString And Not titles.Exists(row("SceneID")) Then titles.Add row("SceneID"), row("Title")
    Next
    ' Collect every launcher before touching the sheet so a broken table keeps the old buttons.
    Set seen = Dict()
    Set entries = New Collection
    For Each row In RowsOf("Settings", "SceneSettings", "SceneID Mode StepMs MaxSteps Renderer Sound Effects")
        If VarType(row("SceneID")) = vbString Then
            id = Trim$(row("SceneID"))
            ' Shape names ignore case, so IDs that differ only in case share one launcher.
            If Len(id) > 0 And Not seen.Exists(LCase$(id)) Then
                seen.Add LCase$(id), True
                caption = id
                If titles.Exists(id) Then
                    If Len(titles(id)) > 0 Then caption = titles(id)
                End If
                entries.Add Array("Launch_" & id, caption, id)
                If row("Mode") = "Realtime" Then entries.Add Array("Demo_" & id, caption & "    /    デモ", id)
            End If
        End If
    Next
    Set home = ThisWorkbook.Sheets("Home")
    For i = home.Shapes.Count To 1 Step -1
        If home.Shapes(i).Name Like "Launch_*" Or home.Shapes(i).Name Like "Demo_*" Then home.Shapes(i).Delete
    Next
    For i = 1 To entries.Count
        AddLauncher home, i - 1, entries(i)
    Next
done:
End Sub

Private Sub AddLauncher(ByVal home As Worksheet, ByVal slot As Long, ByVal entry As Variant)
    Dim r As Long, area As Range, shp As Shape
    r = firstRow + (slot \ 3) * 3
    Set area = home.Range(Choose(slot Mod 3 + 1, "B", "D", "F") & r & ":" & Choose(slot Mod 3 + 1, "C", "E", "H") & r + 1)
    Set shp = home.Shapes.AddShape(5, area.Left, area.Top, area.Width, area.Height)
    shp.Name = entry(0)
    shp.AlternativeText = entry(2)
    shp.Adjustments.Item(1) = 0.12
    If Left$(entry(0), 5) = "Demo_" Then
        shp.Fill.ForeColor.RGB = demoColor
        shp.Line.ForeColor.RGB = outlineColor
        shp.Line.Weight = 0.75
    Else
        shp.Fill.ForeColor.RGB = launchColor
        shp.Line.Visible = False
    End If
    ' TextFrame2 has no 255-character limit, so a long title cannot abort the rebuild.
    shp.TextFrame2.TextRange.Text = entry(1)
    With shp.TextFrame2.TextRange.Font
        .Bold = True
        .Size = 11
        .Name = "Segoe UI"
        .NameFarEast = "Yu Gothic UI"
        .Fill.ForeColor.RGB = IIf(Left$(entry(0), 5) = "Demo_", inkColor, vbWhite)
    End With
    shp.TextFrame.HorizontalAlignment = -4108
    shp.TextFrame.VerticalAlignment = -4108
    shp.OnAction = "LaunchFromHome"
End Sub

Public Sub LaunchFromHome()
    Dim caller As String, sceneID As String
    On Error Resume Next
    caller = Application.Caller
    sceneID = ThisWorkbook.Sheets("Home").Shapes(caller).AlternativeText
    On Error GoTo 0
    If Len(sceneID) = 0 Then Exit Sub
    If Left$(caller, 5) = "Demo_" Then DemoScene sceneID Else PlayScene sceneID
End Sub
