Option Explicit

' Home shows the validation status in D4, export and import in row 8, the templates in row 12
' and one launcher per SceneSettings row from row 16. The launchers are rebuilt from the
' tables, so a new scene never needs a hand-made button.
Public Const HomeStatus As String = "D4"
Private Const firstLauncherRow As Long = 16
Private Const xlsxFilter As String = "Excel ブック (*.xlsx),*.xlsx"

Public Sub ShowStatus(ByVal text As String)
    WriteText ThisWorkbook.Worksheets("Debug").Range("B4"), text
    WriteText ThisWorkbook.Worksheets("Home").Range(HomeStatus), text
End Sub

' Show a failure on Home and Debug, then open the cell it names, if any.
Public Sub ReportError(ByVal reason As String)
    Dim target As Range, parts As Variant
    On Error Resume Next
    If Len(FailAddress) > 0 Then
        ShowStatus reason
        parts = Split(FailAddress, "!")
        Set target = ThisWorkbook.Worksheets(parts(0)).Range(parts(1))
    Else
        ShowStatus "エラー " & reason
    End If
    ' The address belongs to this failure only.
    FailAddress = ""
    If target Is Nothing Then
        ThisWorkbook.Worksheets("Home").Activate
    Else
        target.Worksheet.Activate
        target.Select
    End If
End Sub

Public Sub CheckProject()
    On Error GoTo problem
    LoadProject
    ShowStatus "検証 OK    /    " & ProjectSummary()
    Exit Sub
problem:
    ReportError Err.Description
End Sub

Public Sub MarkStale()
    On Error Resume Next
    ShowStatus "変更後は再検証してください"
End Sub

Public Sub RefreshHome()
    Dim titles As Object, seen As Object, entries As Collection, row As Object, id As String
    Dim home As Worksheet, i As Long, caption As String
    On Error GoTo done
    Set titles = Dict()
    For Each row In RowsOf("UI", "Labels", "SceneID Title Goal")
        If VarType(row("SceneID")) = vbString And (VarType(row("Title")) = vbString Or VarType(row("Title")) = vbDouble) Then
            If Not titles.Exists(row("SceneID")) Then titles.Add row("SceneID"), CStr(row("Title"))
        End If
    Next
    ' Collect every launcher before touching the sheet so a broken table keeps the old buttons.
    Set seen = Dict()
    Set entries = New Collection
    For Each row In RowsOf("Settings", "SceneSettings", "SceneID Mode WorldW WorldH ViewW ViewH CameraMode CameraTarget Gravity StepMs MaxSteps Seed BGM AudioEnabled BGRed BGGreen BGBlue")
        If VarType(row("SceneID")) = vbString Then
            id = Trim$(row("SceneID"))
            ' Shape names ignore case, so IDs that differ only in case share one launcher.
            If Len(id) > 0 And Not seen.Exists(LCase$(id)) Then
                seen.Add LCase$(id), True
                caption = id
                If titles.Exists(id) Then caption = titles(id)
                entries.Add Array(id, caption)
            End If
        End If
    Next
    Set home = ThisWorkbook.Worksheets("Home")
    For i = home.Shapes.Count To 1 Step -1
        If home.Shapes(i).Name Like "Launch_*" Then home.Shapes(i).Delete
    Next
    For i = 1 To entries.Count
        AddLauncher home, i - 1, entries(i)
    Next
    Exit Sub
done:
    ' A broken table is reported by the next validation, not by this refresh.
    FailAddress = ""
End Sub

Private Sub AddLauncher(ByVal home As Worksheet, ByVal slot As Long, ByVal entry As Variant)
    Dim r As Long, area As Range, shp As Shape
    r = firstLauncherRow + (slot \ 3) * 3
    Set area = home.Range(Choose(slot Mod 3 + 1, "B", "D", "F") & r & ":" & Choose(slot Mod 3 + 1, "C", "E", "H") & r + 1)
    ' A play mark and the SceneID under the title, so a title such as 新しいシーン does not
    ' read as a command that makes a scene.
    Set shp = AddButton(home, area, ChrW(&H25B6) & " " & entry(1) & vbLf & entry(0), "LaunchFromHome", ColorGo)
    shp.Name = "Launch_" & entry(0)
    shp.AlternativeText = entry(0)
    ' vbLf is a line break, not a paragraph: size the ID line by its characters.
    With shp.TextFrame2.TextRange
        .Font.Size = 11
        .Characters(Len(.Text) - Len(entry(0)) + 1, Len(entry(0))).Font.Size = 8
    End With
End Sub

Public Sub ExportFromHome()
    Dim path As Variant
    path = Application.GetSaveAsFilename(InitialFileName:="ExcelEngine-project.xlsx", FileFilter:=xlsxFilter, Title:="定義を書き出す")
    If VarType(path) = vbBoolean Then Exit Sub
    ExportProject CStr(path)
End Sub

Public Sub ImportFromHome()
    Dim path As Variant
    path = Application.GetOpenFilename(FileFilter:=xlsxFilter, Title:="定義を読み込む")
    If VarType(path) = vbBoolean Then Exit Sub
    If ConfirmReplace(Dir$(CStr(path))) Then ImportProject CStr(path)
End Sub

Public Sub TemplateBreakout()
    ImportTemplateFromHome "Breakout"
End Sub

Public Sub TemplatePlatformer()
    ImportTemplateFromHome "Platformer"
End Sub

Public Sub TemplateShooter()
    ImportTemplateFromHome "TopDownShooter"
End Sub

Public Sub TemplateDungeon()
    ImportTemplateFromHome "DungeonRPG"
End Sub

Private Sub ImportTemplateFromHome(ByVal name As String)
    If ConfirmReplace("テンプレート " & name) Then ImportTemplate name
End Sub

' Importing replaces every definition; the backup path is shown afterwards.
Private Function ConfirmReplace(ByVal what As String) As Boolean
    ConfirmReplace = (MsgBox(what & " を読み込み、今の定義をすべて置き換えます。" & vbLf & "今の定義は一時フォルダにバックアップします。", vbOKCancel + vbExclamation, "Excel Engine") = vbOK)
End Function

Public Sub LaunchFromHome()
    Dim sceneID As String
    On Error Resume Next
    sceneID = ThisWorkbook.Worksheets("Home").Shapes(CStr(Application.Caller)).AlternativeText
    On Error GoTo 0
    If Len(sceneID) > 0 Then PlayScene sceneID
End Sub
