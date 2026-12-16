Option Explicit
Option Compare Binary

' Definitions are rebuilt on Play. Runtime never writes into these dictionaries.
Public ObjectsByID As Object
' SceneSettings is the scene registry: other tables may only name a SceneID listed there.
Public SceneModes As Object
Private propertySpecs As Object, templates As Object, individual As Object
Private location As String

Public Function Dict() As Object
    Set Dict = CreateObject("Scripting.Dictionary")
End Function

Public Sub Require(ByVal ok As Boolean, ByVal message As String)
    If Not ok Then Err.Raise vbObjectError + 101, , message
End Sub

Public Function RowsOf(ByVal tabName As String, ByVal tableName As String, ByVal headers As String) As Collection
    Dim tbl As ListObject, names, data, r As Long, c As Long, row As Object
    Set RowsOf = New Collection
    location = tabName & " / " & tableName
    Set tbl = ThisWorkbook.Sheets(tabName).ListObjects(tableName)
    names = Split(headers)
    Require tbl.ListColumns.Count = UBound(names) + 1, "列数が違います"
    For c = 1 To tbl.ListColumns.Count
        Require tbl.ListColumns(c).Name = names(c - 1), "列名を " & names(c - 1) & " に戻してください"
    Next
    If tbl.DataBodyRange Is Nothing Then Exit Function
    data = tbl.DataBodyRange.Value2
    For r = 1 To UBound(data, 1)
        Set row = Dict()
        For c = 1 To UBound(data, 2)
            location = tabName & "!" & tbl.DataBodyRange.Cells(r, c).Address(False, False)
            Require Not tbl.DataBodyRange.Cells(r, c).HasFormula And Not IsError(data(r, c)), "数式・エラー値は使えません"
            row.Add names(c - 1), data(r, c)
        Next
        row.Add "Source", tabName & "!" & tbl.DataBodyRange.Cells(r, 1).Address(False, False)
        If Application.CountA(tbl.DataBodyRange.Rows(r)) > 0 Then RowsOf.Add row
    Next
End Function

Private Sub CheckID(ByVal id As Variant)
    Require VarType(id) = vbString And Len(Trim$(id)) > 0 And Trim$(id) = id, "ID を文字列で指定してください"
    Require InStr("=+-@'", Left$(id, 1)) = 0, "ID の先頭文字が無効です"
End Sub

Private Sub CheckValue(ByVal key As String, ByVal v As Variant)
    Dim spec As Object
    Require propertySpecs.Exists(key), "未対応の項目 " & key
    Set spec = propertySpecs(key)
    Select Case key
        Case "Transform.X", "Transform.Y"
            Require VarType(v) = vbDouble, "座標は数値で指定してください"
            Require v = Fix(v) And v >= spec("Min") And v <= spec("Max"), "座標の範囲が不正です"
        Case "ShapeRenderer.Sprite"
            CheckID v
        Case "CellRenderer.Glyph"
            Require VarType(v) = vbString And Len(v) = 1, "表示記号は 1 文字です"
            Require InStr("FW=+-'0123456789", v) = 0 And (AscW(v) And &HFFFF&) > 32, "予約済みの記号です"
    End Select
End Sub

Public Sub LoadSceneModes()
    Dim row As Object, id As Variant, folded As Object
    Set SceneModes = Dict()
    Set folded = Dict()
    For Each row In RowsOf("Settings", "SceneSettings", "SceneID Mode StepMs MaxSteps Renderer Sound Effects")
        ' RowsOf leaves location at the table's last cell; the messages carry the row instead.
        location = "Settings / SceneSettings"
        id = row("SceneID")
        Require VarType(id) = vbString, row("Source") & " SceneID は文字列です"
        Require Len(Trim$(id)) > 0 And Trim$(id) = id And InStr("=+-@'", Left$(id, 1)) = 0, row("Source") & " SceneID が不正です"
        Require Not SceneModes.Exists(id), row("Source") & " SceneID が重複しています"
        ' Home launcher shapes are looked up by name, and Excel shape names ignore case.
        Require Not folded.Exists(LCase$(id)), row("Source") & " 大文字・小文字だけが違う SceneID は使えません"
        folded.Add LCase$(id), True
        Require row("Mode") = "Turn" Or row("Mode") = "Realtime", row("Source") & " Mode は Turn または Realtime です"
        SceneModes.Add id, row("Mode")
    Next
End Sub

Private Sub ReadSchema()
    Dim row As Object, key As String
    Set propertySpecs = Dict()
    For Each row In RowsOf("Components", "Schema", "Component Property Type Default Min Max")
        location = row("Source")
        key = row("Component") & "." & row("Property")
        Select Case key
            Case "Transform.X", "Transform.Y"
                Require row("Type") = "Integer" And row("Min") = 1 And row("Max") = Size, "座標の型・範囲が不正です"
            Case "CellRenderer.Glyph", "ShapeRenderer.Sprite"
                Require row("Type") = "Text", "記号は Text 型です"
            Case Else
                Require False, "未対応の項目 " & key
        End Select
        Require Not propertySpecs.Exists(key), "定義が重複しています"
        propertySpecs.Add key, row
        CheckValue key, row("Default")
    Next
    Require propertySpecs.Count = 4, "Schema に不足があります"
End Sub

Private Function ReadSettings(ByVal tabName As String, ByVal tbl As String, ByVal idName As String) As Object
    Dim row As Object, key As String, id As String, result As Object
    Set result = Dict()
    For Each row In RowsOf(tabName, tbl, idName & " Component Property Value")
        location = row("Source")
        CheckID row(idName)
        id = row(idName)
        If tbl = "Overrides" Then Require ObjectsByID.Exists(id), "個体が存在しません " & id
        key = row("Component") & "." & row("Property")
        CheckValue key, row("Value")
        If Not result.Exists(id) Then result.Add id, Dict()
        Require Not result(id).Exists(key), "同じ項目が重複しています " & key
        result(id).Add key, row("Value")
    Next
    Set ReadSettings = result
End Function

Private Sub ApplyValues(ByVal obj As Object, ByVal settings As Object, ByVal origin As String)
    Dim key As Variant
    For Each key In settings.Keys
        obj(key) = settings(key)
        obj("From:" & key) = origin
    Next
End Sub

Private Sub ResolveObject(ByVal obj As Object, ByVal anchors As Object)
    Dim id As String, parent As String, prefab As String, chain As Object, key As Variant
    id = obj("ID")
    location = obj("Source")
    Set chain = Dict()
    parent = id
    Do While Len(parent) > 0
        Require ObjectsByID.Exists(parent), "親が存在しません " & parent
        Require ObjectsByID(parent)("SceneID") = obj("SceneID"), "親は同一シーンに限ります"
        Require Not chain.Exists(parent), "親子関係が循環しています"
        chain.Add parent, True
        If Not ObjectsByID(parent)("Active") Then obj("Enabled") = False
        parent = ObjectsByID(parent)("ParentID")
    Loop
    For Each key In propertySpecs.Keys
        If key <> "ShapeRenderer.Sprite" Or SceneModes(obj("SceneID")) = "Realtime" Then
            obj(key) = propertySpecs(key)("Default")
            obj("From:" & key) = "Schema"
        End If
    Next
    ' anchors maps SceneID -> Tag -> position read from that scene's own map.
    If anchors.Exists(obj("SceneID")) Then
        If anchors(obj("SceneID")).Exists(obj("Tag")) Then ApplyValues obj, anchors(obj("SceneID"))(obj("Tag")), "Scene"
    End If
    prefab = obj("PrefabID")
    If Len(prefab) > 0 Then
        Require templates.Exists(prefab), "Prefab が存在しません " & prefab
        ApplyValues obj, templates(prefab), "Prefab / " & prefab
    End If
    If individual.Exists(id) Then ApplyValues obj, individual(id), "Override"

End Sub

Public Function LoadObjects(ByVal anchors As Object) As Boolean
    Dim row As Object, id As Variant
    On Error GoTo invalid
    LoadSceneModes
    ReadSchema
    Set ObjectsByID = Dict()
    For Each row In RowsOf("Hierarchy", "GameObjects", "ID SceneID Name ParentID PrefabID Active Tag")
        location = row("Source")
        CheckID row("ID")
        Require Not ObjectsByID.Exists(row("ID")), "ID が重複しています"
        Require SceneModes.Exists(row("SceneID")), "Settings に未登録の SceneID です"
        Require VarType(row("Active")) = vbBoolean, "Active は TRUE または FALSE です"
        row.Add "Enabled", True
        ObjectsByID.Add row("ID"), row
    Next
    Set templates = ReadSettings("Prefabs", "Defaults", "PrefabID")
    Set individual = ReadSettings("Components", "Overrides", "ObjectID")
    For Each id In ObjectsByID.Keys
        ResolveObject ObjectsByID(id), anchors
    Next
    LoadObjects = True
    Exit Function
invalid:
    Reject EditorSheet.Range("B5"), location & "  " & Err.Description
End Function

Public Sub InspectObjects()
    Dim ws As Worksheet, id As Variant, obj As Object, key As Variant, r As Long, anchors As Object
    On Error GoTo problem
    If playing Or ActiveSheet.Name = "Game" Then Exit Sub
    Set ws = ThisWorkbook.Sheets("Inspector")
    If Not ActiveSheet Is ws Then
        ws.Activate
        Exit Sub
    End If
    ws.Range("H6").ClearContents
    ws.Range("B6:G" & Application.Max(6, ws.Cells(ws.Rows.Count, 2).End(xlUp).Row)).ClearContents
    Set anchors = ReadAllAnchors()
    If anchors Is Nothing Then Exit Sub
    If Not LoadObjects(anchors) Then Exit Sub
    r = 6
    For Each id In ObjectsByID.Keys
        Set obj = ObjectsByID(id)
        For Each key In propertySpecs.Keys
            If obj.Exists(key) Then
                ws.Cells(r, 2).Resize(1, 5).Value2 = Array(id, obj("Enabled"), key, obj(key), obj("From:" & key))
                r = r + 1
            End If
        Next
    Next
    Exit Sub
problem:
    Fail Err.Description
End Sub

' G holds a proposed value only until Apply. Overrides remains the sole source of truth.
Public Sub ApplySetting()
    Dim ws As Worksheet, tbl As ListObject, r As Long, id As String, key As String
    Dim row As ListRow, found As ListRow, parts As Variant, proposal As Variant, a As Object
    On Error GoTo problem
    Set ws = ThisWorkbook.Sheets("Inspector")
    If Not ActiveSheet Is ws Or playing Then Exit Sub
    r = ActiveCell.Row
    Require r >= 6 And ActiveCell.Column = 7, "G 列の変更したい行を選択してください"
    id = ws.Cells(r, 2).Value2
    key = ws.Cells(r, 4).Value2
    Require ObjectsByID.Exists(id) And propertySpecs.Exists(key), "再検証してから行を選択してください"
    Set a = ObjectsByID(id)
    Require a.Exists(key), "対象にない部品です"
    Require Not ws.Cells(r, 7).HasFormula, "数式は使えません"
    proposal = ws.Cells(r, 7).Value2
    If Not IsEmpty(proposal) Then CheckValue key, proposal
    Set tbl = ThisWorkbook.Sheets("Components").ListObjects("Overrides")
    For Each row In tbl.ListRows
        With row.Range
            If .Cells(1, 1).Value2 = id And .Cells(1, 2).Value2 & "." & .Cells(1, 3).Value2 = key Then Set found = row
        End With
    Next
    If IsEmpty(proposal) Then
        If Not found Is Nothing Then found.Delete
    Else
        parts = Split(key, ".")
        If found Is Nothing Then Set found = tbl.ListRows.Add
        found.Range.Value2 = Array(id, parts(0), parts(1), proposal)
    End If
    ws.Cells(r, 7).ClearContents
    InspectObjects
    Exit Sub
problem:
    ws.Range("H6").Value2 = "入力エラー " & Err.Description
End Sub
