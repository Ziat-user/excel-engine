Option Explicit
Option Compare Binary

Public Const Board As String = "B5:Q20"
Public Const Size As Long = 16
Public Const MapPrefix As String = "Map_"
Public Tiles As Variant, mapSheet As Worksheet


Public Sub Reject(ByVal cell As Range, ByVal reason As String)
    ThisWorkbook.Sheets("Debug").Range("B4").Value2 = cell.Parent.Name & "!" & cell.Address(False, False) & "  " & reason
    cell.Parent.Range("S14").Value2 = reason
    Application.Goto cell
End Sub

' Each Turn scene keeps its terrain in a table named Map_<SceneID>, on any sheet.
Public Function MapTable(ByVal sceneID As String) As ListObject
    Dim ws As Worksheet, tbl As ListObject
    For Each ws In ThisWorkbook.Worksheets
        For Each tbl In ws.ListObjects
            If StrComp(tbl.Name, MapPrefix & sceneID, vbTextCompare) = 0 Then
                Set MapTable = tbl
                Exit Function
            End If
        Next
    Next
End Function

' Where map errors and the Scene button go: the Scene tab, else the first map sheet, else Home.
' No On Error here: callers use it inside error handlers, and that would clear Err.
Public Function EditorSheet() As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = "Scene" Then
            Set EditorSheet = ws
            Exit Function
        End If
    Next
    For Each ws In ThisWorkbook.Worksheets
        If Len(MapSceneOf(ws)) > 0 Then
            Set EditorSheet = ws
            Exit Function
        End If
    Next
    Set EditorSheet = ThisWorkbook.Worksheets("Home")
End Function

' The SceneID whose map is on this sheet, or "" for any other sheet.
Public Function MapSceneOf(ByVal sh As Object) As String
    Dim tbl As ListObject
    If TypeName(sh) <> "Worksheet" Then Exit Function
    For Each tbl In sh.ListObjects
        If StrComp(Left$(tbl.Name, Len(MapPrefix)), MapPrefix, vbTextCompare) = 0 Then
            MapSceneOf = Mid$(tbl.Name, Len(MapPrefix) + 1)
            Exit Function
        End If
    Next
End Function

Public Function ReadTerrain(ByVal sceneID As String) As Boolean
    Dim ws As Worksheet, tbl As ListObject, area As Range, cell As Range
    Dim x As Long, y As Long
    Dim code As Variant
    Set tbl = MapTable(sceneID)
    If tbl Is Nothing Then
        Reject EditorSheet.Range("B4"), "B4:Q20 に " & MapPrefix & sceneID & " を作成してください"
        Exit Function
    End If
    Set ws = tbl.Parent
    Set mapSheet = ws
    Set area = ws.Range(Board)
    If tbl.Range.Address <> "$B$4:$Q$20" Or Not tbl.ShowHeaders Or tbl.ShowTotals Then
        Reject ws.Range("B4"), tbl.Name & " は B4:Q20、見出しあり、集計なしです"
        Exit Function
    End If
    For x = 1 To Size
        If tbl.ListColumns(x).Name <> "X" & Format$(x, "00") Then
            Reject ws.Cells(4, x + 1), "見出しを X" & Format$(x, "00") & " に戻してください"
            Exit Function
        End If
    Next
    Tiles = area.Value2
    For y = 1 To Size
        For x = 1 To Size
            Set cell = area.Cells(y, x)
            code = Tiles(y, x)
            If cell.HasFormula Or VarType(code) <> vbString Then
                Reject cell, "F W S K G のいずれかを値で入力してください"
                Exit Function
            End If
            If Len(code) <> 1 Then
                Reject cell, "タイルは 1 文字で入力してください"
                Exit Function
            End If
        Next
    Next
    ReadTerrain = True
End Function
