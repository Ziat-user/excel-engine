Option Explicit
Option Compare Binary

' The Inspector sheet: the effective value of every Schema property of one object, where it
' comes from, and an override column written back to Components!Overrides
' (docs/v2段階6計画.md section 6).

Private Const IdCell As String = "C4"
Private Const HeadRow As Long = 7
Private Const FirstColumn As Long = 2
Private Const InspectorColumns As Long = 6         ' Component, Property, 実効値, 出所, 上書き, 説明

Private Function InspectorSheet() As Worksheet
    Set InspectorSheet = ThisWorkbook.Worksheets("Inspector")
End Function

Public Sub ShowInspectorFromSheet()
    ShowInspector Trim$(CStr(InspectorSheet().Range(IdCell).Value2))
End Sub

Public Sub ShowInspector(ByVal objectID As String)
    Dim key As Variant, parts As Variant, prefab As String, data() As Variant, i As Long, c As Long, area As Range
    On Error GoTo problem
    LoadProject
    ClearInspector
    Require Len(objectID) > 0, "Inspector の " & IdCell & " に ObjectID を書いてください"
    Require Objects.Exists(objectID), objectID & " は Hierarchy にない ID です"
    WriteText InspectorSheet().Range(IdCell), objectID
    prefab = CStr(Objects(objectID)("PrefabID"))
    ReDim data(1 To Schema.Count + 1, 1 To InspectorColumns)
    data(1, 1) = "Component"
    data(1, 2) = "Property"
    data(1, 3) = "実効値"
    data(1, 4) = "出所"
    data(1, 5) = "上書き"
    data(1, 6) = "説明"
    i = 1
    For Each key In Schema.Keys
        i = i + 1
        parts = Split(key, ".")
        data(i, 1) = parts(0)
        data(i, 2) = parts(1)
        data(i, 4) = SourceOf(objectID, prefab, CStr(key))
        If data(i, 4) <> "部品なし" Then data(i, 3) = ComponentValue(objectID, prefab, CStr(key))
        If ObjectOverrides.Exists(objectID) Then
            If ObjectOverrides(objectID).Exists(key) Then data(i, 5) = ObjectOverrides(objectID)(key)
        End If
        data(i, 6) = Schema(key)("Description")
    Next
    Set area = InspectorSheet().Cells(HeadRow, FirstColumn).Resize(UBound(data, 1), InspectorColumns)
    ' Text stays text, as in the tables.
    For i = 1 To UBound(data, 1)
        For c = 1 To InspectorColumns
            If VarType(data(i, c)) = vbString Then area.Cells(i, c).NumberFormat = "@" Else area.Cells(i, c).NumberFormat = "General"
        Next
    Next
    area.Value2 = data
    area.Interior.Color = ColorCard
    With area.Rows(1)
        .Font.Bold = True
        .Interior.Color = ColorRaised
    End With
    ' The override column is the one to edit.
    area.Columns(5).Offset(1).Resize(UBound(data, 1) - 1).Interior.Color = ColorRaised
    ShowStatus "検証 OK    /    Inspector：" & objectID & "    /    " & ProjectSummary()
    Exit Sub
problem:
    ReportError Err.Description
End Sub

' For tests: the effective value of "Component.Property" for an object, as loaded.
Public Function EffectiveValue(ByVal objectID As String, ByVal key As String) As Variant
    EffectiveValue = ComponentValue(objectID, CStr(Objects(objectID)("PrefabID")), key)
End Function

' "上書き", "Prefab <PrefabID>", "Schema", or "部品なし" for a component the object lacks.
Public Function SourceOf(ByVal objectID As String, ByVal prefab As String, ByVal key As String) As String
    If Not HasComponent(objectID, prefab, Split(key, ".")(0)) Then
        SourceOf = "部品なし"
        Exit Function
    End If
    If ObjectOverrides.Exists(objectID) Then
        If ObjectOverrides(objectID).Exists(key) Then
            SourceOf = "上書き"
            Exit Function
        End If
    End If
    If Len(prefab) > 0 Then
        If PrefabDefaults.Exists(prefab) Then
            If PrefabDefaults(prefab).Exists(key) Then
                SourceOf = "Prefab " & prefab
                Exit Function
            End If
        End If
    End If
    SourceOf = "Schema"
End Function

' Each row with an override makes or changes its Overrides row; an empty one removes it.
Public Sub ApplyInspector()
    Dim objectID As String, r As Long, component As String, propName As String, value As Variant
    Dim tbl As ListObject, found As Long
    On Error GoTo problem
    objectID = Trim$(CStr(InspectorSheet().Range(IdCell).Value2))
    Require Len(objectID) > 0, "Inspector の " & IdCell & " に ObjectID を書いてください"
    Require InspectorSheet().Cells(HeadRow, FirstColumn).Value2 = "Component", "先に「表示」で Inspector を開いてください"
    Set tbl = TableOf("Components", "Overrides", "ObjectID Component Property Value")
    r = HeadRow + 1
    Do While Len(CStr(InspectorSheet().Cells(r, FirstColumn).Value2)) > 0
        component = CStr(InspectorSheet().Cells(r, FirstColumn).Value2)
        propName = CStr(InspectorSheet().Cells(r, FirstColumn + 1).Value2)
        value = InspectorSheet().Cells(r, FirstColumn + 4).Value2
        If VarType(value) = vbString Then
            If Len(value) = 0 Then value = Empty
        End If
        found = OverrideRow(tbl, objectID, component, propName)
        If IsEmpty(value) Then
            If found > 0 Then RemoveRow tbl, found
        Else
            If found = 0 Then
                With AppendRow(tbl)
                    WriteText .Cells(1, 1), objectID
                    WriteText .Cells(1, 2), component
                    WriteText .Cells(1, 3), propName
                End With
                found = OverrideRow(tbl, objectID, component, propName)
            End If
            WriteValue tbl.DataBodyRange.Cells(found, 4), value
        End If
        r = r + 1
    Loop
    ShowInspector objectID
    Exit Sub
problem:
    ReportError Err.Description
End Sub

Private Function OverrideRow(ByVal tbl As ListObject, ByVal objectID As String, ByVal component As String, ByVal propName As String) As Long
    Dim data As Variant, r As Long
    If tbl.DataBodyRange Is Nothing Then Exit Function
    If tbl.DataBodyRange.Rows.Count = 1 Then
        If CStr(tbl.DataBodyRange.Cells(1, 1).Value2) = objectID And CStr(tbl.DataBodyRange.Cells(1, 2).Value2) = component And CStr(tbl.DataBodyRange.Cells(1, 3).Value2) = propName Then OverrideRow = 1
        Exit Function
    End If
    data = tbl.DataBodyRange.Resize(, 3).Value2
    For r = 1 To UBound(data, 1)
        If CStr(data(r, 1)) = objectID And CStr(data(r, 2)) = component And CStr(data(r, 3)) = propName Then
            OverrideRow = r
            Exit Function
        End If
    Next
End Function

' The last row is emptied instead, so the table keeps a row to type into.
Private Sub RemoveRow(ByVal tbl As ListObject, ByVal r As Long)
    If tbl.ListRows.Count = 1 Then
        tbl.DataBodyRange.ClearContents
    Else
        tbl.ListRows(r).Delete
    End If
End Sub

Private Sub WriteValue(ByVal cell As Range, ByVal value As Variant)
    If VarType(value) = vbString Then
        WriteText cell, CStr(value)
    Else
        cell.NumberFormat = "General"
        cell.Value2 = value
    End If
End Sub

Private Sub ClearInspector()
    With InspectorSheet()
        .Range(.Cells(HeadRow, FirstColumn), .Cells(HeadRow + 200, FirstColumn + InspectorColumns - 1)).Clear
    End With
End Sub
