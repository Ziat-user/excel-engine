Option Explicit

Public arcade As Boolean, running As Boolean
Public arenaConfig As Object, bodies As Object, palette As Object
Public actors As Object, orb As Object, bat As Object
Public points As Double, remaining As Long, totalBricks As Long, arenaScene As String
Public ticks As Long, frameCount As Long, inputMs As Double, physicsMs As Double, drawMs As Double, peakDraw As Double
Private arenaStart As Date
Private definitions As Object, deferred As Object

Public Function NumericField(ByVal row As Object, ByVal key As String, ByVal lo As Double, ByVal hi As Double) As Double
    Dim v As Variant
    v = row(key)
    Require VarType(v) = vbDouble, row("Source") & " " & key & " は数値です"
    Require v >= lo And v <= hi, row("Source") & " " & key & " が範囲外です"
    NumericField = v
End Function

Private Function MakeActor(ByVal obj As Object) As Object
    Dim a As Object, tag As String, spec As Object
    Set a = Dict()
    tag = obj("Tag")
    Require bodies.Exists(tag) And palette.Exists(obj("ShapeRenderer.Sprite")), obj("Source") & " 物理・素材が未登録です " & tag
    Set spec = bodies(tag)
    a.Add "ID", obj("ID")
    a.Add "Tag", tag
    a.Add "Sprite", obj("ShapeRenderer.Sprite")
    a.Add "Glyph", obj("CellRenderer.Glyph")
    a.Add "X", CDbl(obj("Transform.X"))
    a.Add "Y", CDbl(obj("Transform.Y"))
    a.Add "W", spec("Width") / 2
    a.Add "H", spec("Height") / 2
    a.Add "VX", spec("VX")
    a.Add "VY", spec("VY")
    a.Add "Active", obj("Enabled")
    Require a("X") >= 0.5 + a("W") And a("X") <= 16.5 - a("W") And a("Y") >= 0.5 + a("H") And a("Y") <= 16.5 - a("H"), obj("ID") & " が盤外です"
    Set MakeActor = a
End Function

' Any SceneSettings row with Mode Realtime runs here, using the objects of that SceneID.
Public Sub LoadArena(ByVal sceneID As String)
    Dim row As Object, id As Variant, tag As String, obj As Object, actor As Object, other As Variant
    Dim ballCount As Long, batCount As Long
    Set bodies = Dict()
    Set palette = Dict()
    Set definitions = Dict()
    Set arenaConfig = Nothing
    arenaScene = sceneID
    For Each row In RowsOf("Settings", "SceneSettings", "SceneID Mode StepMs MaxSteps Renderer Sound Effects")
        If row("SceneID") = sceneID Then
            Require arenaConfig Is Nothing, sceneID & " の設定が重複しています"
            Set arenaConfig = row
            Require row("Mode") = "Realtime", sceneID & " は Realtime ではありません"
            NumericField row, "StepMs", 10, 50
            NumericField row, "MaxSteps", 1, 12
            Require Fix(row("MaxSteps")) = row("MaxSteps"), "MaxSteps は整数です"
            Require VarType(row("Sound")) = vbBoolean And VarType(row("Effects")) = vbBoolean, "Sound と Effects は TRUE / FALSE です"
            Select Case row("Renderer")
                Case "Hybrid", "Shape", "Cell", "Off"
                Case Else: Require False, "Renderer が不正です"
            End Select
        End If
    Next
    Require Not arenaConfig Is Nothing, "Settings に " & sceneID & " がありません"
    For Each row In RowsOf("Physics", "Bodies", "Tag Width Height VX VY Gravity Bounce")
        tag = row("Tag")
        Require Not bodies.Exists(tag), row("Source") & " Tag 重複"
        NumericField row, "Width", 0.2, 16
        NumericField row, "Height", 0.2, 16
        NumericField row, "VX", -60, 60
        NumericField row, "VY", -60, 60
        NumericField row, "Gravity", -30, 30
        NumericField row, "Bounce", IIf(tag = "Ball", 0.2, 0), 1
        If tag = "Ball" Then Require row("VY") < 0, "Ball の VY は負数です"
        bodies.Add tag, row
    Next
    For Each row In RowsOf("Assets", "Sprites", "Tag Red Green Blue")
        tag = row("Tag")
        Require Not palette.Exists(tag), row("Source") & " 素材重複"
        palette.Add tag, RGB(NumericField(row, "Red", 0, 255), NumericField(row, "Green", 0, 255), NumericField(row, "Blue", 0, 255))
    Next
    totalBricks = 0
    For Each id In ObjectsByID.Keys
        Set obj = ObjectsByID(id)
        If obj("SceneID") = sceneID And (obj("Enabled") Or obj("Tag") = "Brick") Then
            Set actor = MakeActor(obj)
            Select Case obj("Tag")
                Case "Ball": ballCount = ballCount + 1
                Case "Paddle": batCount = batCount + 1
                Case "Brick": If actor("Active") Then totalBricks = totalBricks + 1
                Case Else: Require False, "未対応の Tag " & obj("Tag")
            End Select
            For Each other In definitions.Keys
                If actor("Active") And definitions(other)("Active") Then Require Not Overlaps(actor, definitions(other)), id & " と " & other & " が重なっています"
            Next
            definitions.Add id, actor
        End If
    Next
    Require palette.Exists("Ball"), "Assets に Ball が必要です"
    Require ballCount = 1 And batCount = 1 And totalBricks > 0, sceneID & " には Ball・Paddle 各 1 個と Brick が必要です"
End Sub

Public Sub ResetArena()
    Dim id As Variant, a As Object, key As Variant
    Set actors = Dict()
    Set deferred = Dict()
    For Each id In definitions.Keys
        Set a = Dict()
        For Each key In definitions(id).Keys
            a.Add key, definitions(id)(key)
        Next
        actors.Add id, a
        If a("Tag") = "Ball" Then Set orb = a
        If a("Tag") = "Paddle" Then Set bat = a
    Next
    running = False
    remaining = totalBricks
    points = 0
    frameCount = 0: ticks = 0
    inputMs = 0: physicsMs = 0: drawMs = 0: peakDraw = 0
    arenaStart = Now
    ResetRules
    PrepareArena
    PaintArena
End Sub

Public Function ClampValue(ByVal v As Double, ByVal lo As Double, ByVal hi As Double) As Double
    If v < lo Then v = lo
    If v > hi Then v = hi
    ClampValue = v
End Function

Public Sub ArenaInput(ByVal dx As Long, ByVal dy As Long)
    Dim t As Double
    On Error GoTo problem
    If Not playing Or Not bound Or Not arcade Then Exit Sub
    If Not ActiveSheet Is screen Then Exit Sub
    t = ClockSeconds()
    If dy <> 0 Then
        running = (dy < 0)
        If running Then
            screen.Range("S14").Value2 = ButtonFor("MoveLeft") & " " & ButtonFor("MoveRight") & " で移動    /    " & ButtonFor("Pause") & " で一時停止"
            StartClock
        Else
            CancelClock
            screen.Range("S14").Value2 = "一時停止    /    " & ButtonFor("Launch") & " で再開"
        End If
    Else
        bat("X") = ClampValue(bat("X") + dx, 0.5 + bat("W"), 16.5 - bat("W"))
        PaintArena
    End If
    inputMs = inputMs + (ClockSeconds() - t) * 1000
    Exit Sub
problem:
    Fail Err.Description
End Sub

Private Function Overlaps(ByVal a As Object, ByVal b As Object) As Boolean
    Overlaps = Abs(a("X") - b("X")) < a("W") + b("W") And Abs(a("Y") - b("Y")) < a("H") + b("H")
End Function

Private Sub BounceAxis(ByVal axis As String, ByVal direction As Long)
    orb("V" & axis) = direction * Abs(orb("V" & axis))
    If axis = "Y" And Abs(orb("VY")) < 1 Then orb("VY") = direction
End Sub

Private Sub Impact(ByVal other As Object, ByVal oldX As Double, ByVal oldY As Double)
    Dim dx As Double, dy As Double, w As Double, h As Double
    dx = oldX - other("X")
    dy = oldY - other("Y")
    w = orb("W") + other("W")
    h = orb("H") + other("H")
    If other("Tag") = "Paddle" Then
        If orb("VY") <= 0 Or dy > 0 Then Exit Sub
        orb("Y") = other("Y") - h
        orb("VX") = ClampValue(orb("VX") + 3 * dx / w, -10, 10)
        orb("VY") = orb("VY") * bodies("Ball")("Bounce")
        BounceAxis "Y", -1
        If orb("VY") > bodies("Ball")("VY") Then orb("VY") = bodies("Ball")("VY")
        Fire "OnCollisionEnter", "Paddle", other("ID")
        Exit Sub
    End If
    If dy = 0 Then dy = -Sgn(orb("VY")) * h
    If Abs(dx) >= w And Abs(dy) < h Then
        orb("X") = other("X") + Sgn(dx) * w
        BounceAxis "X", Sgn(dx)
    Else
        orb("Y") = other("Y") + Sgn(dy) * h
        BounceAxis "Y", Sgn(dy)
    End If
    Fire "OnCollisionEnter", "Brick", other("ID")
End Sub

Public Sub SetBrick(ByVal id As String, ByVal enabled As Boolean)
    Dim key As Variant
    If actors(id)("Active") = enabled Then Exit Sub
    If enabled Then
        For Each key In actors.Keys
            If actors(key)("Active") Then
                If Overlaps(actors(id), actors(key)) Then
                    If actors(key)("Tag") = "Brick" Then Require False, "生成位置が重なります " & id
                    deferred(id) = True
                    Exit Sub
                End If
            End If
        Next
    End If
    If deferred.Exists(id) Then deferred.Remove id
    actors(id)("Active") = enabled
    remaining = remaining + IIf(enabled, 1, -1)
End Sub

' Axis-aligned rectangles. Substeps limit travel to half the smallest supported width.
Public Sub StepArena()
    Dim dt As Double, n As Long, i As Long, id As Variant, a As Object
    Dim oldX As Double, oldY As Double, leftEdge As Double, rightEdge As Double
    Dim t As Double
    t = ClockSeconds()
    For Each id In deferred.Keys
        SetBrick CStr(id), True
    Next
    BeginUpdate
    ticks = ticks + 1
    dt = arenaConfig("StepMs") / 1000
    orb("VY") = ClampValue(orb("VY") + bodies("Ball")("Gravity") * dt, -60, 60)
    n = 1 + Fix((Abs(orb("VX")) + Abs(orb("VY"))) * dt * 10)
    leftEdge = 0.5 + orb("W")
    rightEdge = 16.5 - orb("W")
    For i = 1 To n
        oldX = orb("X"): oldY = orb("Y")
        orb("X") = oldX + orb("VX") * dt / n
        orb("Y") = oldY + orb("VY") * dt / n
        If orb("X") < leftEdge Then
            orb("X") = leftEdge
            BounceAxis "X", 1
        ElseIf orb("X") > rightEdge Then
            orb("X") = rightEdge
            BounceAxis "X", -1
        End If
        If orb("Y") < 0.5 + orb("H") Then
            orb("Y") = 0.5 + orb("H")
            BounceAxis "Y", 1
        End If
        For Each id In actors.Keys
            Set a = actors(id)
            If a("Active") And a("Tag") <> "Ball" Then
                If Overlaps(orb, a) Then
                    Impact a, oldX, oldY
                    Exit For
                End If
            End If
        Next
        If remaining = 0 Or orb("Y") > 16.5 Then Exit For
    Next
    If deferred.Count = 0 Then Fire "OnAfterUpdate"
    physicsMs = physicsMs + (ClockSeconds() - t) * 1000
    If resultRequested Or orb("Y") > 16.5 Then
        running = False
        PaintArena
        screen.Range("S7").Value2 = "RESULT"
        screen.Range("S14").Value2 = IIf(resultRequested, "CLEAR", "GAME OVER") & "    /    " & points & " 点"
        Finish IIf(resultRequested, "Clear", "Miss")
    End If
End Sub

Public Sub RecordArcade(ByVal result As String)
    running = False
    ' Text format keeps a SceneID such as 001 from being stored as the number 1.
    With ThisWorkbook.Sheets("Profiler")
        .Range("B6").NumberFormat = "@"
        .Range("B6:H6").Value2 = Array(arenaScene, frameCount, ticks, inputMs, physicsMs, drawMs, peakDraw)
    End With
    With ThisWorkbook.Sheets("Debug").ListObjects("ArcadeLog").ListRows.Add.Range
        .Cells(1, 2).NumberFormat = "@"
        .Value = Array(arenaStart, arenaScene, result, points, remaining, ticks)
        .Cells(1, 1).NumberFormat = "yyyy/mm/dd hh:mm:ss"
    End With
End Sub

' A repeatable demo drives the same fixed-step simulation without wall-clock delays.
Public Sub DemoScene(ByVal sceneID As String)
    Dim before As Long, target As Double, dx As Long
    On Error GoTo problem
    If playing Then Exit Sub
    PlayScene sceneID
    If Not playing Or Not arcade Then Exit Sub
    Do While playing And ticks < 12000
        before = remaining
        If orb("VY") > 0 Then
            target = orb("X") + IIf((ticks \ 100) Mod 2 = 0, 0.7, -0.7)
            dx = Sgn(target - bat("X"))
            If Abs(target - bat("X")) > 0.5 Then bat("X") = ClampValue(bat("X") + dx, 0.5 + bat("W"), 16.5 - bat("W"))
        End If
        StepArena
        If playing And (remaining <> before Or ticks Mod 50 = 0) Then PaintArena
    Loop
    If playing Then screen.Range("S14").Value2 = "デモ上限に到達。" & ButtonFor("Launch") & " で手動再開"
    Exit Sub
problem:
    Fail Err.Description
End Sub
