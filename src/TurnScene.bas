Option Explicit

Public StartX As Long, StartY As Long, Best As Long
Public PlayerGlyph As String, PickupGlyph As String, ExitGlyph As String
Public PlayerName As String, PickupName As String, ExitName As String
Public InitialView As Variant

' Convert the original markers to default coordinates without modifying Scene.
Private Function ReadAnchors(ByVal area As Range) As Object
    Dim result As Object, pos As Object, x As Long, y As Long, code As String, role As Variant
    Set result = CreateObject("Scripting.Dictionary")
    For y = 1 To Size
        For x = 1 To Size
            code = Tiles(y, x)
            Select Case code
                Case "F", "W": role = ""
                Case "S": role = "Player"
                Case "K": role = "Pickup"
                Case "G": role = "Exit"
                Case Else
                    Reject area.Cells(y, x), "未定義「" & code & "」。床なら F に変更"
                    Exit Function
            End Select
            If role <> "" Then
                If result.Exists(role) Then
                    Reject area.Cells(y, x), code & " が重複しています。余分なマスを F に変更"
                    Exit Function
                End If
                Set pos = CreateObject("Scripting.Dictionary")
                pos.Add "Transform.X", x
                pos.Add "Transform.Y", y
                result.Add role, pos
                Tiles(y, x) = "F"
            End If
        Next
    Next
    If result.Count <> 3 Then
        Reject area.Cells(1, 1), "S・K・G を各 1 個置いてください"
        Exit Function
    End If
    Set ReadAnchors = result
End Function

' S, K and G of every Turn scene's map, keyed by SceneID. Nothing when a map is invalid.
Public Function ReadAllAnchors() As Object
    Dim result As Object, id As Variant, roles As Object
    LoadSceneModes
    Set result = Dict()
    For Each id In SceneModes.Keys
        If SceneModes(id) = "Turn" Then
            If Not ReadTerrain(id) Then Exit Function
            Set roles = ReadAnchors(mapSheet.Range(Board))
            If roles Is Nothing Then Exit Function
            result.Add id, roles
        End If
    Next
    Set ReadAllAnchors = result
End Function

Private Function NameOf(ByVal obj As Object) As String
    NameOf = obj("ID")
    If VarType(obj("Name")) = vbString Then
        If Len(obj("Name")) > 0 Then NameOf = obj("Name")
    End If
    ' Names are written into Game cells and messages, so they must not read as a formula.
    Require InStr("=+-@'", Left$(NameOf, 1)) = 0, obj("Source") & " Name の先頭に = + - @ ' は使えません"
End Function

Public Function LoadMap(ByVal sceneID As String) As Boolean
    Dim ws As Worksheet, area As Range, anchors As Object, roles As Object, obj As Object, id As Variant
    Dim x As Long, y As Long, kx As Long, ky As Long, gx As Long, gy As Long
    Dim first As Long, second As Long, glyph As String
    If Not ReadTerrain(sceneID) Then Exit Function
    Set ws = mapSheet
    Set area = ws.Range(Board)
    Set roles = ReadAnchors(area)
    If roles Is Nothing Then Exit Function
    Set anchors = Dict()
    anchors.Add sceneID, roles
    If Not LoadObjects(anchors) Then Exit Function
    InitialView = Tiles
    StartX = 0
    For Each id In ObjectsByID.Keys
        Set obj = ObjectsByID(id)
        If obj("Enabled") And obj("SceneID") = sceneID Then
            x = obj("Transform.X")
            y = obj("Transform.Y")
            glyph = obj("CellRenderer.Glyph")
            If Tiles(y, x) <> "F" Then
                Reject area.Cells(y, x), id & " が壁または個体と重なっています"
                Exit Function
            End If
            Select Case obj("Tag")
                Case "Player"
                    If StartX <> 0 Then GoTo duplicate
                    StartX = x: StartY = y: PlayerGlyph = glyph: PlayerName = NameOf(obj)
                    Tiles(y, x) = "S"
                Case "Pickup"
                    If kx <> 0 Then GoTo duplicate
                    kx = x: ky = y: PickupGlyph = glyph: PickupName = NameOf(obj)
                    Tiles(y, x) = "K"
                Case "Exit"
                    If gx <> 0 Then GoTo duplicate
                    gx = x: gy = y: ExitGlyph = glyph: ExitName = NameOf(obj)
                    Tiles(y, x) = "G"
                Case "Barrier"
                    Tiles(y, x) = "W"
                Case Else
                    Reject area.Cells(y, x), id & " の Tag が未定義です"
                    Exit Function
            End Select
            InitialView(y, x) = glyph
        End If
    Next
    If StartX = 0 Or kx = 0 Or gx = 0 Then GoTo duplicate
    first = Distance(StartX, StartY, "K")
    If first = 0 Then
        Reject area.Cells(ky, kx), ExitName & " を通らず " & PickupName & " まで進める道を作ってください"
        Exit Function
    End If
    second = Distance(kx, ky, "G")
    If second = 0 Then
        Reject area.Cells(gy, gx), PickupName & " から " & ExitName & " までの道を作ってください"
        Exit Function
    End If
    Best = first + second
    ws.Range("S14").Value2 = "検証 OK    /    最短 " & Best & " 歩"
    ThisWorkbook.Sheets("Debug").Range("B4").Value2 = ws.Range("S14").Value2
    LoadMap = True
    Exit Function
duplicate:
    Reject area.Cells(1, 1), "Player・Pickup・Exit は各 1 個有効にしてください"
End Function
Public Function CanEnter(ByVal x As Long, ByVal y As Long, ByVal card As Boolean) As Boolean
    If x < 1 Or x > Size Or y < 1 Or y > Size Then Exit Function
    CanEnter = Tiles(y, x) <> "W" And (card Or Tiles(y, x) <> "G")
End Function

Private Function Distance(ByVal sx As Long, ByVal sy As Long, ByVal target As String) As Long
    Dim qx(1 To 256) As Long, qy(1 To 256) As Long, seen(1 To Size, 1 To Size) As Long
    Dim head As Long, tail As Long, x As Long, y As Long, i As Long, dx, dy
    dx = Array(1, -1, 0, 0)
    dy = Array(0, 0, 1, -1)
    tail = 1
    qx(1) = sx
    qy(1) = sy
    seen(sx, sy) = 1
    Do While head < tail
        head = head + 1
        For i = 0 To 3
            x = qx(head) + dx(i)
            y = qy(head) + dy(i)
            If CanEnter(x, y, target = "G") Then
                If seen(x, y) = 0 Then
                    seen(x, y) = seen(qx(head), qy(head)) + 1
                    If Tiles(y, x) = target Then
                        Distance = seen(x, y) - 1
                        Exit Function
                    End If
                    tail = tail + 1
                    qx(tail) = x
                    qy(tail) = y
                End If
            End If
        Next
    Loop
End Function
