Option Explicit

' scripts/home.ps1 draws Home on square cells: the logo, the validation status in BE3, the
' templates and the file buttons. The launchers, one per SceneSettings row, go down the left
' from row 21 and are rebuilt from the tables, so a new scene never needs a hand-made button.
Public Const HomeStatus As String = "BE3"
Private Const firstLauncherRow As Long = 21
' What scripts/home.ps1 fills: up to BT49, or CD with the parts list, on cells of 12 points.
Private Const homeColumns As Long = 72
Private Const homeColumnsWithParts As Long = 82
Private Const homeRows As Long = 49
Private Const homeCell As Double = 12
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
    RefreshLists
    Exit Sub
done:
    ' A broken table is reported by the next validation, not by this refresh.
    FailAddress = ""
End Sub

Private Sub AddLauncher(ByVal home As Worksheet, ByVal slot As Long, ByVal entry As Variant)
    Dim r As Long, area As Range, shp As Shape
    r = firstLauncherRow + slot * 5
    Set area = home.Range("B" & r & ":X" & r + 3)
    ' A play mark and the SceneID under the title, so a title such as 新しいシーン does not
    ' read as a command that makes a scene.
    Set shp = AddButton(home, area, ChrW(&H25B6) & " " & entry(1) & vbLf & entry(0), "LaunchFromHome", ColorGo)
    shp.Name = "Launch_" & entry(0)
    shp.AlternativeText = entry(0)
    ' vbLf is a line break, not a paragraph: size the ID line by its characters.
    With shp.TextFrame2.TextRange
        .Font.Size = 15
        .Characters(Len(.Text) - Len(entry(0)) + 1, Len(entry(0))).Font.Size = 9
    End With
End Sub

' Home in the middle of the window (RenderEngine, Centring). An open parts list counts too.
' Nothing is written when the margins already fit, which keeps Undo and a copied range.
Public Sub CentreHome()
    Dim home As Worksheet, shp As Shape, last As Long, across As Double, down As Double, saved As Boolean, updating As Boolean
    updating = Application.ScreenUpdating
    saved = ThisWorkbook.Saved
    On Error GoTo done
    Set home = ThisWorkbook.Worksheets("Home")
    If Not ActiveSheet Is home Then Exit Sub
    last = homeColumns
    For Each shp In home.Shapes
        If shp.Name = "PartsImport" Then last = homeColumnsWithParts
    Next
    across = CentreMargin(RoomAcross(False), home.Cells(1, last + 1).Left - home.Cells(1, 2).Left)
    down = CentreMargin(RoomDown(False), home.Cells(homeRows + 1, 1).Top - home.Cells(2, 1).Top)
    If across < homeCell Then across = homeCell
    If down < homeCell Then down = homeCell
    If down > 409 Then down = 409
    If Abs(home.Columns(1).Width - across) < 2 And Abs(home.Rows(1).RowHeight - down) < 2 Then Exit Sub
    Application.ScreenUpdating = False
    SetColumnPoints home, 1, 1, across
    home.Rows(1).RowHeight = down
done:
    Application.ScreenUpdating = updating
    If saved Then ThisWorkbook.Saved = True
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

' --- New scenes (docs/段階11計画.md section 3) -----------------------------------------------

Public Sub NewSceneFromHome()
    Dim answer As Variant
    On Error GoTo problem
    Require Not (playing Or awaiting), "プレイ中はシーンを足せません。Stop してから足してください"
    answer = Application.InputBox("新しいシーンの SceneID（英字で始まる半角英数字と _）", "新しいシーン", FreeSceneID(), Type:=2)
    If VarType(answer) = vbBoolean Then Exit Sub
    NewScene Trim$(CStr(answer))
    Exit Sub
problem:
    ReportError Err.Description
End Sub

' Scene<n>, the smallest n no scene uses.
Private Function FreeSceneID() As String
    Dim used As Object, n As Long
    Set used = SceneIDsInTable()
    Do
        n = n + 1
        FreeSceneID = "Scene" & n
    Loop While used.Exists(LCase$(FreeSceneID))
End Function

' SceneIDs as written, lowercased, even when other tables are broken.
Private Function SceneIDsInTable() As Object
    Dim row As Object, found As Object
    Set found = Dict()
    For Each row In RowsOf("Settings", "SceneSettings", "SceneID Mode WorldW WorldH ViewW ViewH CameraMode CameraTarget Gravity StepMs MaxSteps Seed BGM AudioEnabled BGRed BGGreen BGBlue")
        If VarType(row("SceneID")) = vbString Then found(LCase$(Trim$(row("SceneID")))) = True
    Next
    Set SceneIDsInTable = found
End Function

' A blank Realtime scene with a Labels row, then its launcher and the Scene sheet. Failures
' are reported, not raised.
Public Sub NewScene(ByVal sceneID As String)
    Dim events As Boolean, values As Variant, c As Long, reason As String, written As Boolean
    events = Application.EnableEvents
    On Error GoTo failed
    Require Not (playing Or awaiting), "プレイ中はシーンを足せません。Stop してから足してください"
    Require IsIdentifier(sceneID), "SceneID は英字で始まる半角英数字と _ で指定してください：" & sceneID
    ' Map_<SceneID> must fit Excel's 31 characters for a sheet name.
    Require Len(sceneID) <= 27, "SceneID は 27 文字までにしてください（Map_ シートの名前が 31 文字を超えます）：" & sceneID
    Require Not SceneIDsInTable().Exists(LCase$(sceneID)), sceneID & " はもうあります（大文字・小文字だけの違いも不可）"
    Application.EnableEvents = False
    written = True
    values = Array(sceneID, "Realtime", 20, 15, 20, 15, "Fixed", Empty, 0, 20, 5, Empty, Empty, True, 22, 24, 28)
    With AppendRow(TableOf("Settings", "SceneSettings", "SceneID Mode WorldW WorldH ViewW ViewH CameraMode CameraTarget Gravity StepMs MaxSteps Seed BGM AudioEnabled BGRed BGGreen BGBlue"))
        For c = 0 To UBound(values)
            If VarType(values(c)) = vbString Then
                WriteText .Cells(1, c + 1), CStr(values(c))
            Else
                .Cells(1, c + 1).NumberFormat = "General"
                .Cells(1, c + 1).Value2 = values(c)
            End If
        Next
    End With
    With AppendRow(TableOf("UI", "Labels", "SceneID Title Goal"))
        WriteText .Cells(1, 1), sceneID
        WriteText .Cells(1, 2), sceneID
        WriteText .Cells(1, 3), "Scene シートで地形と個体を置いて Play しましょう"
    End With
    Application.EnableEvents = events
    RefreshHome
    ShowScene sceneID
    Exit Sub
failed:
    reason = Err.Description
    Resume undo
undo:
    ' Half a scene is taken away again: a retry would find its SceneID taken.
    On Error Resume Next
    If written Then
        Application.EnableEvents = False
        RemoveIDRows TableOf("Settings", "SceneSettings", "SceneID Mode WorldW WorldH ViewW ViewH CameraMode CameraTarget Gravity StepMs MaxSteps Seed BGM AudioEnabled BGRed BGGreen BGBlue"), sceneID
        RemoveIDRows TableOf("UI", "Labels", "SceneID Title Goal"), sceneID
        RefreshHome
    End If
    Application.EnableEvents = events
    On Error GoTo 0
    ReportError reason
End Sub

' --- Importing a part (docs/段階11計画.md section 4) -------------------------------------------

Public Sub ListPartsFromHome()
    Dim path As Variant
    path = Application.GetOpenFilename(FileFilter:=xlsxFilter, Title:="一部を読み込む .xlsx を選ぶ")
    If VarType(path) = vbBoolean Then Exit Sub
    ListParts CStr(path)
End Sub

Public Sub ImportPartsFromHome()
    ImportCheckedParts
End Sub

Public Sub LaunchFromHome()
    Dim sceneID As String
    On Error Resume Next
    sceneID = ThisWorkbook.Worksheets("Home").Shapes(CStr(Application.Caller)).AlternativeText
    On Error GoTo 0
    If Len(sceneID) > 0 Then PlayScene sceneID
End Sub
