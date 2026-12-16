Option Explicit

' A new workbook opens on the Start sheet with every other tab hidden, like a project hub.
' Choosing a template or an empty scene reveals the editor and hides Start for good.
Public Const StartSheet As String = "Start"
Private Const emptyScene As String = "Main"
Private Const emptyTitle As String = "新しいシーン"
' Set when StartEmpty failed after it began rewriting tables: the samples are no longer intact.
Private damaged As Boolean

' True while no project has been chosen: Start is the visible entry tab.
Public Function StartPending() As Boolean
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = StartSheet Then
            StartPending = (ws.Visible = xlSheetVisible)
            Exit Function
        End If
    Next
End Function

' Very hidden, so the editor tabs cannot be unhidden and edited before the choice.
Public Sub ShowStart()
    Dim ws As Worksheet
    If Not StartPending() Then Exit Sub
    ThisWorkbook.Sheets(StartSheet).Activate
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> StartSheet Then ws.Visible = xlSheetVeryHidden
    Next
End Sub

' Keep the bundled scenes: Library (Turn) and Breakout (Realtime).
Public Sub StartFromTemplate()
    If Not StartPending() Or damaged Then Exit Sub
    OpenProject "Home"
End Sub

' Replace the sample scenes with one Turn scene: a floor-only map holding the required S, K and G.
Public Sub StartEmpty()
    Dim events As Boolean, fills As Collection, fill As Variant
    If Not StartPending() Or damaged Then Exit Sub
    events = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo problem
    Set fills = EmptyTables()
    ' Check every table before the first write, so a refusal leaves the template untouched.
    For Each fill In fills
        CheckFill fill(0), fill(1), fill(2)
    Next
    Require Len(MapSceneOf(ThisWorkbook.Sheets("Scene"))) > 0, "Scene に Map_ のテーブルがありません"
    damaged = True
    For Each fill In fills
        FillTable fill(0), fill(1), fill(2)
    Next
    ClearSamples
    damaged = False
    Application.EnableEvents = events
    OpenProject "Scene"
    Exit Sub
problem:
    Application.EnableEvents = events
    If damaged Then
        ThisWorkbook.Sheets(StartSheet).Range("B18").Value2 = "エラー " & Err.Description & "    /    保存せずに閉じて開き直してください"
    Else
        ThisWorkbook.Sheets(StartSheet).Range("B18").Value2 = "エラー " & Err.Description
    End If
End Sub

Private Sub OpenProject(ByVal landing As String)
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> StartSheet Then ws.Visible = xlSheetVisible
    Next
    ThisWorkbook.Sheets(landing).Activate
    ThisWorkbook.Sheets(StartSheet).Visible = xlSheetVeryHidden
    RefreshHome
End Sub

' Rewrite a table's data rows in place. The table shrinks instead of deleting rows, so the
' captions under it stay put. A table with no rows keeps Excel's blank insert row.
Private Sub CheckFill(ByVal tabName As String, ByVal tableName As String, ByVal rows As Variant)
    Dim tbl As ListObject, n As Long, i As Long
    Set tbl = ThisWorkbook.Sheets(tabName).ListObjects(tableName)
    n = UBound(rows) - LBound(rows) + 1
    ' Growing would write over whatever sits under the table.
    Require n <= Application.Max(tbl.ListRows.Count, 1), tabName & " / " & tableName & " の行が不足しています"
    For i = 0 To n - 1
        Require UBound(rows(LBound(rows) + i)) + 1 = tbl.ListColumns.Count, tabName & " / " & tableName & " の列数が違います"
    Next
End Sub

Private Sub FillTable(ByVal tabName As String, ByVal tableName As String, ByVal rows As Variant)
    Dim tbl As ListObject, n As Long, i As Long
    Set tbl = ThisWorkbook.Sheets(tabName).ListObjects(tableName)
    n = UBound(rows) - LBound(rows) + 1
    If Not tbl.DataBodyRange Is Nothing Then tbl.DataBodyRange.ClearContents
    tbl.Resize tbl.Range.Resize(Application.Max(n, 1) + 1)
    ' Offset from the header: an emptied table may have no DataBodyRange.
    For i = 0 To n - 1
        tbl.HeaderRowRange.Offset(i + 1).Value2 = rows(LBound(rows) + i)
    Next
End Sub

' The rows of the empty project: tab, table and data rows for each table that changes.
' Prefabs, Schema, Physics, Assets, Animation, Backdrop and Variables are shared definitions and stay.
Private Function EmptyTables() As Collection
    Set EmptyTables = New Collection
    With EmptyTables
        .Add Array("Settings", "SceneSettings", Array(Array(emptyScene, "Turn", 20, 5, "Cell", False, False)))
        .Add Array("UI", "Labels", Array(Array(emptyScene, emptyTitle, "K を拾って G へ", "歩数", "最短")))
        .Add Array("Hierarchy", "GameObjects", Array( _
            Array("Player", emptyScene, "プレイヤー", "", "Hero", True, "Player"), _
            Array("Item", emptyScene, "アイテム", "", "Collectible", True, "Pickup"), _
            Array("Goal", emptyScene, "ゴール", "", "Gateway", True, "Exit")))
        .Add Array("Input", "Bindings", Array( _
            Array(emptyScene, "Left", "MoveLeft"), Array(emptyScene, "Right", "MoveRight"), _
            Array(emptyScene, "Up", "MoveUp"), Array(emptyScene, "Down", "MoveDown")))
        .Add Array("Components", "Overrides", Array())
        .Add Array("Scripts", "Rules", Array())
        .Add Array("Debug", "PlayLog", Array())
        .Add Array("Debug", "ArcadeLog", Array())
    End With
End Function

' Map, titles and records outside the definition tables.
Private Sub ClearSamples()
    Dim scene As Worksheet, tbl As ListObject, area As Range
    Set scene = ThisWorkbook.Sheets("Scene")
    For Each tbl In scene.ListObjects
        If StrComp(Left$(tbl.Name, Len(MapPrefix)), MapPrefix, vbTextCompare) = 0 Then tbl.Name = MapPrefix & emptyScene
    Next
    Set area = scene.Range(Board)
    area.Value2 = "F"
    area.Cells(1, 1).Value2 = "S"
    area.Cells(8, 8).Value2 = "K"
    area.Cells(Size, Size).Value2 = "G"
    scene.Range("B2").Value2 = emptyTitle
    scene.Range("S14").Value2 = "Play でマップを検証します"
    With ThisWorkbook.Sheets("Game")
        .Range("B2").Value2 = emptyTitle
        .Range(Board).Value2 = area.Value2
    End With
    With ThisWorkbook.Sheets("Scripts")
        .Range("B3").Value2 = "RuleID ごとに条件を一度判定し、Order 順に実行します。"
        .Range("B14").Value2 = "Copilot 依頼例    /    Main で G に入ったとき Score に 100 を加えるルールを Rules に 1 行追加してください。"
    End With
    With ThisWorkbook.Sheets("Debug")
        .Range("B4").Value2 = "未検証"
        .Range("J2:J" & .Rows.Count).ClearContents
    End With
    ThisWorkbook.Sheets("Profiler").Range("B6:H6").Value2 = Array("", 0, 0, 0, 0, 0, 0)
    ThisWorkbook.Sheets("Home").Range(HomeStatus).Value2 = ""
End Sub
