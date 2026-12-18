Option Explicit

' Saves and Persistent variables in SaveData / Saves (docs/段階10計画.md sections 4 and 5).
' One value a row: Slot, Kind, Name, Value. A slot holds its Scene row (Name the SceneID,
' Value the time it was saved), then Var, Flag and Timer rows, and Actor rows named
' "<ObjectID>.<field>". Persistent rows have no Slot. The table is read once a Play, kept
' here, and written again whole whenever it changes; the engine never saves the workbook.
Private slots As Object       ' slot -> Collection of Array(kind, name, value)
Private kept As Object        ' Persistent variable -> value
Private keptDirty As Boolean

Private Function Store() As ListObject
    Set Store = TableOf("SaveData", "Saves", "Slot Kind Name Value")
End Function

' Called by PlayScene: what the table holds now.
Public Sub OpenStore()
    Dim tbl As ListObject, data As Variant, r As Long, slot As String
    Set slots = Dict()
    Set kept = Dict()
    keptDirty = False
    Set tbl = Store()
    If tbl.ListRows.Count = 0 Then Exit Sub
    data = tbl.DataBodyRange.Value2
    For r = 1 To UBound(data, 1)
        If Not IsEmpty(data(r, 2)) And Not IsEmpty(data(r, 3)) Then
            slot = CStr(data(r, 1))
            If Len(slot) = 0 Then
                If CStr(data(r, 2)) = "Persistent" Then kept(CStr(data(r, 3))) = data(r, 4)
            Else
                If Not slots.Exists(slot) Then slots.Add slot, New Collection
                slots(slot).Add Array(CStr(data(r, 2)), CStr(data(r, 3)), data(r, 4))
            End If
        End If
    Next
End Sub

Private Sub EnsureOpen()
    If slots Is Nothing Then OpenStore
End Sub

Public Function SlotExists(ByVal slot As String) As Boolean
    EnsureOpen
    SlotExists = slots.Exists(slot)
End Function

' The rows of a slot, or Nothing.
Public Function SlotRows(ByVal slot As String) As Collection
    EnsureOpen
    If slots.Exists(slot) Then Set SlotRows = slots(slot)
End Function

Public Sub WriteSlot(ByVal slot As String, ByVal rows As Collection)
    EnsureOpen
    If slots.Exists(slot) Then slots.Remove slot
    slots.Add slot, rows
    WriteStore
End Sub

Public Sub DeleteSlot(ByVal slot As String)
    EnsureOpen
    If Not slots.Exists(slot) Then Exit Sub
    slots.Remove slot
    WriteStore
End Sub

' A Persistent variable's stored value; Empty when none is stored.
Public Function KeptValue(ByVal name As String) As Variant
    EnsureOpen
    If kept.Exists(name) Then KeptValue = kept(name)
End Function

Public Sub KeepValue(ByVal name As String, ByVal value As Variant)
    EnsureOpen
    If kept.Exists(name) Then
        If VarType(kept(name)) = VarType(value) Then
            If kept(name) = value Then Exit Sub
        End If
    End If
    kept(name) = value
    keptDirty = True
End Sub

' Written when a run ends or a slot is saved, not at every change.
Public Sub FlushKept()
    If Not keptDirty Then Exit Sub
    WriteStore
End Sub

' Rewrite the whole table from what is kept here. Text goes in behind an apostrophe, so a
' value such as "=1" or "007" reads back as written; numbers and TRUE / FALSE stay as they are.
Private Sub WriteStore()
    Dim tbl As ListObject, n As Long, data() As Variant, r As Long, key As Variant, item As Variant, old As Range
    Set tbl = Store()
    n = kept.Count
    For Each key In slots.Keys
        n = n + slots(key).Count
    Next
    Set old = tbl.DataBodyRange
    If Not old Is Nothing Then old.ClearContents
    If n = 0 Then
        tbl.Resize tbl.HeaderRowRange.Resize(2)
        keptDirty = False
        Exit Sub
    End If
    ReDim data(1 To n, 1 To 4)
    For Each key In kept.Keys
        r = r + 1
        data(r, 2) = "Persistent"
        data(r, 3) = Literal(key)
        data(r, 4) = Literal(kept(key))
    Next
    For Each key In slots.Keys
        For Each item In slots(key)
            r = r + 1
            data(r, 1) = Literal(key)
            data(r, 2) = item(0)
            data(r, 3) = Literal(item(1))
            data(r, 4) = Literal(item(2))
        Next
    Next
    tbl.Resize tbl.HeaderRowRange.Resize(n + 1)
    ' The cells under the header, not DataBodyRange: a table cut down to one emptied row has
    ' only its insert row, and no body to write to.
    tbl.HeaderRowRange.Offset(1, 0).Resize(n).Value2 = data
    keptDirty = False
End Sub

Private Function Literal(ByVal value As Variant) As Variant
    If VarType(value) = vbString Then Literal = "'" & value Else Literal = value
End Function
