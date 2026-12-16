Option Explicit

Private labels As Object, frames As Collection, cycleMs As Long, previousCount As Long
Public layers As Object
Private Const maxCycle As Long = 600000

Private Function Swatch(ByVal row As Object) As Long
    Swatch = RGB(NumericField(row, "Red", 0, 255), NumericField(row, "Green", 0, 255), NumericField(row, "Blue", 0, 255))
End Function

Public Sub LoadPresentation(ByVal sceneID As String)
    Dim row As Object, key As Variant, duration As Double, sceneFound As Boolean
    Set labels = Nothing
    For Each row In RowsOf("UI", "Labels", "SceneID Title Goal ScoreLabel CounterLabel")
        Require SceneModes.Exists(row("SceneID")), row("Source") & " Settings に未登録の SceneID です"
        If row("SceneID") = sceneID Then
            Require labels Is Nothing, row("Source") & " UI が重複しています"
            Set labels = row
            For Each key In Array("Title", "Goal", "ScoreLabel", "CounterLabel")
                Require VarType(row(key)) = vbString And InStr("=+-@", Left$(row(key), 1)) = 0, row("Source") & " ラベルが不正です"
            Next
        End If
    Next
    Require Not labels Is Nothing, "UI に " & sceneID & " がありません"
    If Not arcade Then
        For Each row In RowsOf("Settings", "SceneSettings", "SceneID Mode StepMs MaxSteps Renderer Sound Effects")
            If row("SceneID") = sceneID Then
                Require Not sceneFound And row("Mode") = "Turn" And row("Renderer") = "Cell", row("Source") & " " & sceneID & " は Turn・Cell です"
                sceneFound = True
            End If
        Next
        Require sceneFound, sceneID & " の設定がありません"
        Exit Sub
    End If
    Set layers = Dict()
    For Each row In RowsOf("Tilemap", "Backdrop", "Layer Red Green Blue")
        Require Not layers.Exists(row("Layer")), row("Source") & " 背景が重複しています"
        layers.Add row("Layer"), Swatch(row)
    Next
    Require layers.Exists("Background") And layers.Exists("Grid"), "背景の設定が不足しています"
    Set frames = New Collection
    cycleMs = 0
    For Each row In RowsOf("Animation", "Frames", "Tag DurationMs Red Green Blue")
        Require row("Tag") = "Ball", row("Source") & " Ball にのみ対応しています"
        duration = NumericField(row, "DurationMs", 10, 10000)
        cycleMs = cycleMs + CLng(duration)
        Require cycleMs <= maxCycle, "アニメーションが長すぎます"
        row.Add "EndMs", cycleMs
        row.Add "RGB", Swatch(row)
        frames.Add row
    Next
    Require ThisWorkbook.Sheets("Functions").Range("H12").HasFormula, "Functions!H12 の残量式を復元してください"
End Sub

Public Sub DrawLabels()
    previousCount = -1
    With screen
        .Range("B2").Value2 = labels("Title")
        .Range("S2").Value2 = "GAME    /    " & labels("Goal")
        .Range("S9").Value2 = labels("ScoreLabel")
        .Range("U9").Value2 = labels("CounterLabel")
        .Range("S21").NumberFormat = "@"
        .Range("S21").Value2 = UCase$(sceneNow)
    End With
End Sub

Public Function AnimationColor() As Long
    Dim ms As Long, row As Object
    AnimationColor = palette("Ball")
    If cycleMs = 0 Or Not arenaConfig("Effects") Then Exit Function
    ms = CLng(CDbl(ticks) * arenaConfig("StepMs")) Mod cycleMs
    For Each row In frames
        If ms < row("EndMs") Then
            AnimationColor = row("RGB")
            Exit Function
        End If
    Next
End Function

Public Sub DrawGauge()
    Dim fraction As Variant, filled As Long
    If remaining = previousCount Then Exit Sub
    With ThisWorkbook.Sheets("Functions")
        .Range("C12:D12").Value2 = Array(remaining, totalBricks)
        .Range("H12").Calculate
        fraction = .Range("H12").Value2
    End With
    Require VarType(fraction) = vbDouble, "Functions!H12 には 0〜1 の数値が必要です"
    Require fraction >= 0 And fraction <= 1, "Functions!H12 は 0〜1 の範囲外です"
    filled = CLng(fraction * 20)
    screen.Range("B22").Value2 = String$(filled, "■") & String$(20 - filled, "□") & "    " & Format$(fraction, "0%")

    If previousCount > remaining And arenaConfig("Sound") Then Beep
    previousCount = remaining
End Sub
