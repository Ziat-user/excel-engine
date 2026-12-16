Option Explicit
Option Compare Binary

Public Const Board As String = "B5:Q20"
Public Const Size As Long = 16
Public Tiles As Variant


Public Sub Reject(ByVal cell As Range, ByVal reason As String)
    ThisWorkbook.Sheets("Debug").Range("B4").Value2 = "Scene!" & cell.Address(False, False) & "  " & reason
    cell.Parent.Range("S14").Value2 = reason
    Application.Goto cell
End Sub

Public Function ReadTerrain() As Boolean
    Dim ws As Worksheet, tbl As ListObject, area As Range, cell As Range
    Dim x As Long, y As Long
    Dim code As Variant
    Set ws = ThisWorkbook.Sheets("Scene")
    Set area = ws.Range(Board)
    For Each tbl In ws.ListObjects
        If tbl.Name = "MapTiles" Then Exit For
    Next
    If tbl Is Nothing Then
        Reject ws.Range("B4"), "B4:Q20 に MapTiles を作成してください"
        Exit Function
    End If
    If tbl.Range.Address <> "$B$4:$Q$20" Or Not tbl.ShowHeaders Or tbl.ShowTotals Then
        Reject ws.Range("B4"), "MapTiles は B4:Q20、見出しあり、集計なしです"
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
