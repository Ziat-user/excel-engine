Option Explicit

' The Game sheet is rebuilt on every Play. The viewport starts at B4 with one square cell
' per world unit: ViewW columns by ViewH rows. The side panel sits one column to its right.
Public Const ViewTop As Long = 4
Public Const ViewLeft As Long = 2
Public CellPoints As Double
Private panelColumn As Long

Public Sub PrepareScreen(ByVal sceneID As String)
    Dim sh As Worksheet, s As Object, w As Long, h As Long, i As Long, title As String, goal As String
    Set sh = GameSheet()
    Set s = Scenes(sceneID)
    w = s("ViewW")
    h = s("ViewH")
    title = sceneID
    If SceneLabels.Exists(sceneID) Then
        title = SceneLabels(sceneID)("Title")
        goal = CStr(SceneLabels(sceneID)("Goal"))
    End If
    On Error GoTo problem
    Application.ScreenUpdating = False
    For i = sh.Shapes.Count To 1 Step -1
        sh.Shapes(i).Delete
    Next
    sh.Cells.UnMerge
    sh.Cells.Clear
    sh.Cells.EntireColumn.Hidden = False
    sh.Cells.EntireRow.Hidden = False
    sh.Cells.RowHeight = 18
    sh.Cells.ColumnWidth = 8
    sh.Cells.Font.Name = "Yu Gothic UI"
    sh.Cells.Font.Size = 10
    sh.Columns(1).ColumnWidth = 2
    CellPoints = CellSize(w, h)
    SetColumnPoints sh, ViewLeft, ViewLeft + w - 1, CellPoints
    sh.Range(sh.Rows(ViewTop), sh.Rows(ViewTop + h - 1)).RowHeight = CellPoints
    panelColumn = ViewLeft + w + 1
    sh.Columns(panelColumn - 1).ColumnWidth = 2
    sh.Range(sh.Columns(panelColumn), sh.Columns(panelColumn + 1)).ColumnWidth = 12
    sh.Cells(ViewTop, ViewLeft).Resize(h, w).Interior.Color = RgbOf(s, "BG")
    ' Title row: the scene title over the viewport, Retry and Stop over the panel.
    sh.Rows(2).RowHeight = 30
    With sh.Range(sh.Cells(2, ViewLeft), sh.Cells(2, panelColumn - 1))
        .Merge
        WriteText .Cells(1, 1), title
        .Interior.Color = ColorChrome
        .Font.Size = 13
        .Font.Bold = True
        .HorizontalAlignment = -4131
        .IndentLevel = 1
    End With
    AddButton(sh, sh.Cells(2, panelColumn), ChrW(&H21BB) & "  Retry", "Retry", ColorRaised).Name = "RetryButton"
    AddButton(sh, sh.Cells(2, panelColumn + 1), "■  Stop", "StopGame", ColorHalt).Name = "StopButton"
    With sh.Range(sh.Cells(ViewTop + h + 1, ViewLeft), sh.Cells(ViewTop + h + 1, panelColumn - 1))
        .Merge
        WriteText .Cells(1, 1), goal
        .Font.Color = ColorMuted
        .HorizontalAlignment = -4131
    End With
    With sh.Range(sh.Cells(ViewTop, panelColumn), sh.Cells(ViewTop, panelColumn + 1))
        .Merge
        .Value2 = "MESSAGE"
        .Interior.Color = ColorRaised
        .Font.Color = ColorMuted
        .Font.Size = 9
        .Font.Bold = True
    End With
    With MessageArea()
        .Merge
        .Interior.Color = ColorCard
        .WrapText = True
        .VerticalAlignment = -4160
    End With
    Application.ScreenUpdating = True
    Exit Sub
problem:
    Application.ScreenUpdating = True
    Err.Raise Err.Number, , Err.Description
End Sub

Private Function MessageArea() As Range
    With GameSheet()
        Set MessageArea = .Range(.Cells(ViewTop + 1, panelColumn), .Cells(ViewTop + 2, panelColumn + 1))
    End With
End Function

Public Sub ShowMessage(ByVal text As String)
    If panelColumn = 0 Then Exit Sub
    WriteText MessageArea().Cells(1, 1), text
End Sub

Public Function MessageText() As String
    If panelColumn = 0 Then Exit Function
    MessageText = CStr(MessageArea().Cells(1, 1).Value2)
End Function

' Fit the viewport in about 560 x 400 points. Below 12 points a column is narrower than one
' character, where ColumnWidth no longer scales linearly, so large views grow past that box.
Private Function CellSize(ByVal w As Long, ByVal h As Long) As Double
    Dim size As Double
    size = Int(560 / w)
    If Int(400 / h) < size Then size = Int(400 / h)
    If size > 32 Then size = 32
    If size < 12 Then size = 12
    CellSize = size
End Function

' ColumnWidth is in characters of the Normal font; measure two widths to convert points.
Private Sub SetColumnPoints(ByVal sh As Worksheet, ByVal first As Long, ByVal last As Long, ByVal points As Double)
    Dim probe As Range, w10 As Double, w20 As Double, units As Double
    Set probe = sh.Columns(first)
    probe.ColumnWidth = 10
    w10 = probe.Width
    probe.ColumnWidth = 20
    w20 = probe.Width
    units = 10 + (points - w10) * 10 / (w20 - w10)
    If units < 0.5 Then units = 0.5
    sh.Range(sh.Columns(first), sh.Columns(last)).ColumnWidth = units
End Sub
