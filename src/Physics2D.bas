Option Explicit

' Axis-aligned boxes that do not rotate. Each mover moves in strides, X first and then Y, and
' stops at the nearest solid face it reaches. A stride is never longer than the thinnest
' body in the scene, so no body can step over another.
' Bounces slower than this stop, so a body coming to rest does not jitter forever.
Private Const RestSpeed As Double = 0.5
' Speeds are capped so a body falling forever does not need ever more strides.
Public Const MaxSpeed As Double = 100
' Faces closer than this count as touching.
Private Const Contact As Double = 0.000001
Private stride As Double
' The length of this step in seconds, for a one-way floor that rose under a falling body.
Private stepDt As Double
' Pairs in contact this step and the last, keyed "low|high" by actor index, valued
' ContactCollision or ContactTrigger. Rules fire on pairs new this step.
Public Const ContactCollision As Long = 1
Public Const ContactTrigger As Long = 2
Public ContactNow As Object, ContactBefore As Object
' The side of the lower-indexed actor that touched the other, for pairs recorded this step:
' "Top", "Bottom", "Left" or "Right", taken where the contact was first recorded.
Private contactSides As Object
' Tiles with a Tag each actor touches, this step and the last, keyed "index|Tag".
Public TileNow As Object, TileBefore As Object
' Broad phase: a grid of cells CellSize across over the world, each listing the live bodies
' whose boxes reach into it, kept up to date as bodies move. cells(cell, 0) is the count.
' Gather lists the bodies in the cells around a box, in table order, into found(); every
' check after it is the same as over all bodies. A loop over found() must not Gather again.
Private Const CellSize As Double = 2
Private Const GatherMargin As Double = 0.01
Private gridW As Long, gridH As Long, cellCap As Long
Private cells() As Long
Private inGrid() As Boolean, gc0() As Long, gc1() As Long, gr0() As Long, gr1() As Long
Private stamp() As Long, stampNow As Long
Private found() As Long, foundCount As Long

' Called by ResetWorld once the actors exist.
Public Sub PreparePhysics()
    Dim i As Long
    Set ContactNow = Dict()
    Set ContactBefore = Dict()
    Set contactSides = Dict()
    Set TileNow = Dict()
    Set TileBefore = Dict()
    stride = 0.5
    PrepareGrid
    For i = 1 To ActorCount
        If Actors(i).HasBody Then
            If Actors(i).BW < stride Then stride = Actors(i).BW
            If Actors(i).BH < stride Then stride = Actors(i).BH
        End If
    Next
    ' A body placed on the floor can jump on the first step.
    For i = 1 To ActorCount
        If Actors(i).HasBody And Actors(i).BodyKind <> BodyStatic Then Actors(i).Grounded = Supported(i)
    Next
End Sub

Public Sub StepPhysics(ByVal dt As Double)
    Dim i As Long
    stepDt = dt
    SwapContacts
    ' Rules, spawns and removals since the last step.
    GridSync
    For i = 1 To ActorCount
        If Actors(i).Alive And Actors(i).HasBody Then
            If Actors(i).BodyKind <> BodyStatic Then MoveBody i, dt
        End If
    Next
    ' Children that do not move themselves go where their parents went, before overlaps count.
    FollowParents
    GridSync
    SenseTriggers
    KeepRestingContacts
    SenseTiles False
End Sub

' Swap the dictionaries of this step and the last: creating them every step costs more
' than the step itself.
Private Sub SwapContacts()
    Dim spare As Object
    Set spare = ContactBefore
    Set ContactBefore = ContactNow
    spare.RemoveAll
    Set ContactNow = spare
    Set spare = TileBefore
    Set TileBefore = TileNow
    spare.RemoveAll
    Set TileNow = spare
    contactSides.RemoveAll
End Sub

' Turn scenes do not run physics: after a turn only Trigger overlaps are recorded, so a
' body that stepped onto one fires OnTriggerEnter once. BeginRun calls it once as well, so
' an overlap at the start never fires.
Public Sub SenseTurnContacts()
    SwapContacts
    GridSync
    SenseTriggers
    SenseTiles True
End Sub

' The overlaps as they stand, without firing anything: the baseline for the next turn.
Public Sub RecordTurnContacts()
    ContactNow.RemoveAll
    TileNow.RemoveAll
    contactSides.RemoveAll
    GridSync
    SenseTriggers
    SenseTiles True
End Sub

Private Sub PrepareGrid()
    gridW = Int((WorldW + 1) / CellSize) + 1
    gridH = Int((WorldH + 1) / CellSize) + 1
    cellCap = 8
    ReDim cells(0 To gridW * gridH - 1, 0 To cellCap)
    ReDim inGrid(0 To ActorCount)
    ReDim gc0(0 To ActorCount)
    ReDim gc1(0 To ActorCount)
    ReDim gr0(0 To ActorCount)
    ReDim gr1(0 To ActorCount)
    ReDim stamp(0 To ActorCount)
    ReDim found(0 To ActorCount + 1)
    stampNow = 0
    GridSync
End Sub

' The cell of a coordinate; anything off the world falls in the edge cells.
Private Function CellOf(ByVal v As Double, ByVal count As Long) As Long
    Dim c As Double
    c = Int((v + 0.5) / CellSize)
    If c < 0 Then c = 0
    If c > count - 1 Then c = count - 1
    CellOf = c
End Function

Private Sub GridSync()
    Dim i As Long
    For i = 1 To ActorCount
        GridUpdate i
    Next
End Sub

' Body i in the cells its box reaches now; out of the grid when not a live body.
Private Sub GridUpdate(ByVal i As Long)
    Dim c0 As Long, c1 As Long, r0 As Long, r1 As Long
    If Actors(i).Alive And Actors(i).HasBody Then
        c0 = CellOf(Actors(i).X - Actors(i).BW / 2, gridW)
        c1 = CellOf(Actors(i).X + Actors(i).BW / 2, gridW)
        r0 = CellOf(Actors(i).Y - Actors(i).BH / 2, gridH)
        r1 = CellOf(Actors(i).Y + Actors(i).BH / 2, gridH)
        If inGrid(i) Then
            If c0 = gc0(i) And c1 = gc1(i) And r0 = gr0(i) And r1 = gr1(i) Then Exit Sub
            GridRemove i
        End If
        gc0(i) = c0
        gc1(i) = c1
        gr0(i) = r0
        gr1(i) = r1
        GridAdd i
    ElseIf inGrid(i) Then
        GridRemove i
    End If
End Sub

Private Sub GridAdd(ByVal i As Long)
    Dim r As Long, c As Long, k As Long, n As Long
    For r = gr0(i) To gr1(i)
        For c = gc0(i) To gc1(i)
            k = r * gridW + c
            n = cells(k, 0) + 1
            If n > cellCap Then
                cellCap = cellCap * 2
                ReDim Preserve cells(0 To gridW * gridH - 1, 0 To cellCap)
            End If
            cells(k, n) = i
            cells(k, 0) = n
        Next
    Next
    inGrid(i) = True
End Sub

Private Sub GridRemove(ByVal i As Long)
    Dim r As Long, c As Long, k As Long, n As Long, m As Long
    For r = gr0(i) To gr1(i)
        For c = gc0(i) To gc1(i)
            k = r * gridW + c
            n = cells(k, 0)
            For m = 1 To n
                If cells(k, m) = i Then
                    cells(k, m) = cells(k, n)
                    cells(k, 0) = n - 1
                    Exit For
                End If
            Next
        Next
    Next
    inGrid(i) = False
End Sub

' The bodies in the cells around the box, each once, in table order, into found(1 To foundCount).
Private Sub Gather(ByVal x0 As Double, ByVal x1 As Double, ByVal y0 As Double, ByVal y1 As Double)
    Dim r As Long, c As Long, k As Long, m As Long, j As Long, p As Long, c0 As Long, c1 As Long
    stampNow = stampNow + 1
    foundCount = 0
    c0 = CellOf(x0 - GatherMargin, gridW)
    c1 = CellOf(x1 + GatherMargin, gridW)
    For r = CellOf(y0 - GatherMargin, gridH) To CellOf(y1 + GatherMargin, gridH)
        For c = c0 To c1
            k = r * gridW + c
            For m = 1 To cells(k, 0)
                j = cells(k, m)
                If stamp(j) <> stampNow Then
                    stamp(j) = stampNow
                    p = foundCount
                    Do While p > 0
                        If found(p) < j Then Exit Do
                        found(p + 1) = found(p)
                        p = p - 1
                    Loop
                    found(p + 1) = j
                    foundCount = foundCount + 1
                End If
            Next
        Next
    Next
End Sub

' The bodies around body i's box.
Private Sub GatherAround(ByVal i As Long)
    Gather Actors(i).X - Actors(i).BW / 2, Actors(i).X + Actors(i).BW / 2, Actors(i).Y - Actors(i).BH / 2, Actors(i).Y + Actors(i).BH / 2
End Sub

' Which side of a faces b: the axis on which the boxes overlap least (or touch), toward b.
Public Function SideOf(ByVal a As Long, ByVal b As Long) As String
    Dim gapX As Double, gapY As Double
    gapX = Abs(Actors(b).X - Actors(a).X) - (Actors(a).BW + Actors(b).BW) / 2
    gapY = Abs(Actors(b).Y - Actors(a).Y) - (Actors(a).BH + Actors(b).BH) / 2
    If gapY >= gapX Then
        If Actors(b).Y > Actors(a).Y Then SideOf = "Bottom" Else SideOf = "Top"
    Else
        If Actors(b).X > Actors(a).X Then SideOf = "Right" Else SideOf = "Left"
    End If
End Function

' The side of self that touched other when their contact began this step.
Public Function ContactSide(ByVal self As Long, ByVal other As Long) As String
    Dim key As String, side As String
    If self < other Then key = self & "|" & other Else key = other & "|" & self
    If contactSides.Exists(key) Then side = contactSides(key) Else side = SideOf(IIf(self < other, self, other), IIf(self < other, other, self))
    If self < other Then
        ContactSide = side
    Else
        Select Case side
            Case "Top": ContactSide = "Bottom"
            Case "Bottom": ContactSide = "Top"
            Case "Left": ContactSide = "Right"
            Case Else: ContactSide = "Left"
        End Select
    End If
End Function

' Every Tag of the tiles each live body touches. Realtime: a tile that is not solid when
' the body overlaps its cell, a solid one when the body rests against one of its faces.
' Turn: the tile of the cell under the body's center.
Private Sub SenseTiles(ByVal turn As Boolean)
    Dim i As Long, c As Long, r As Long, tag As String, gapX As Double, gapY As Double, touched As Boolean
    If Not HasTileTags Then Exit Sub
    For i = 1 To ActorCount
        If Actors(i).Alive And Actors(i).HasBody And NearMap(i) Then
            If turn Then
                tag = TileTagAt(Int(Actors(i).X + 0.5), Int(Actors(i).Y + 0.5))
                If Len(tag) > 0 Then TileNow(i & "|" & tag) = True
            Else
                For r = Int(Actors(i).Y - Actors(i).BH / 2) To Int(Actors(i).Y + Actors(i).BH / 2) + 1
                    For c = Int(Actors(i).X - Actors(i).BW / 2) To Int(Actors(i).X + Actors(i).BW / 2) + 1
                        tag = TileTagAt(c, r)
                        If Len(tag) > 0 Then
                            gapX = Abs(Actors(i).X - c) - (Actors(i).BW + 1) / 2
                            gapY = Abs(Actors(i).Y - r) - (Actors(i).BH + 1) / 2
                            touched = (gapX < -Contact And gapY < -Contact)
                            If SolidAt(c, r) And Not touched Then
                                touched = (Abs(gapX) <= Contact * 10 And gapY < -Contact) Or (Abs(gapY) <= Contact * 10 And gapX < -Contact)
                            End If
                            If touched Then TileNow(i & "|" & tag) = True
                        End If
                    Next
                Next
            End If
        End If
    Next
End Sub

' Within a cell of the map, so the cells around it can be counted in a Long.
Private Function NearMap(ByVal i As Long) As Boolean
    NearMap = Actors(i).X > -Actors(i).BW And Actors(i).X < WorldW + 1 + Actors(i).BW _
        And Actors(i).Y > -Actors(i).BH And Actors(i).Y < WorldH + 1 + Actors(i).BH
End Function

' A body that stopped against another and stays touching it without pushing again is still
' in contact, so its Enter does not fire a second time.
Private Sub KeepRestingContacts()
    Dim key As Variant, parts As Variant, a As Long, b As Long, resting As Boolean
    For Each key In ContactBefore.Keys
        If ContactBefore(key) = ContactCollision Then
            If Not ContactNow.Exists(key) Then
                parts = Split(key, "|")
                a = CLng(parts(0))
                b = CLng(parts(1))
                If Actors(a).Alive And Actors(b).Alive And Actors(a).HasBody And Actors(b).HasBody Then
                    ' On a one-way floor, only standing on it keeps the contact.
                    If Actors(a).OneWay Then
                        resting = Touching(a, b, False) And OnTopOf(b, a)
                    ElseIf Actors(b).OneWay Then
                        resting = Touching(a, b, False) And OnTopOf(a, b)
                    Else
                        resting = Touching(a, b, True) Or Touching(a, b, False)
                    End If
                    If resting Then ContactNow.Add key, ContactCollision
                End If
            End If
        End If
    Next
End Sub

Private Sub RecordContact(ByVal a As Long, ByVal b As Long, ByVal kind As Long)
    Dim key As String
    If a < b Then key = a & "|" & b Else key = b & "|" & a
    If Not ContactNow.Exists(key) Then
        ContactNow.Add key, kind
        ' A hit keeps the side it had when the bodies met; a Trigger's side is read when its
        ' event fires, after any rule run before it moved them.
        If kind = ContactCollision Then
            If a < b Then contactSides(key) = SideOf(a, b) Else contactSides(key) = SideOf(b, a)
        End If
    End If
End Sub

' A Trigger touches every live body it overlaps at the end of the step.
Private Sub SenseTriggers()
    Dim i As Long, j As Long, n As Long
    For i = 1 To ActorCount
        If Actors(i).Alive And Actors(i).HasBody Then
            If Actors(i).BodyKind = BodyTrigger Then
                GatherAround i
                For n = 1 To foundCount
                    j = found(n)
                    If j <> i And Actors(j).Alive And Actors(j).HasBody Then
                        If Overlaps(i, j) Then
                            If Not Ignores(i, j) Then RecordContact i, j, ContactTrigger
                        End If
                    End If
                Next
            End If
        End If
    Next
End Sub

' A reused Spawn slot starts with no contacts from its previous life.
Public Sub ForgetContacts(ByVal i As Long)
    Dim key As Variant, parts As Variant
    If ContactNow Is Nothing Then Exit Sub
    For Each key In ContactNow.Keys
        parts = Split(key, "|")
        If CLng(parts(0)) = i Or CLng(parts(1)) = i Then ContactNow.Remove key
    Next
    For Each key In TileNow.Keys
        If CLng(Split(key, "|")(0)) = i Then TileNow.Remove key
    Next
End Sub

Private Sub MoveBody(ByVal i As Long, ByVal dt As Double)
    Dim strides As Long, s As Long, reach As Double, factor As Double, carrying As Boolean, riders As Collection, wasX As Double, wasY As Double
    If Actors(i).BodyKind = BodyDynamic Then
        ' Drag first, as a factor that never reaches 0, so even strong drag leaves gravity.
        If Actors(i).Drag > 0 Then
            factor = 1 / (1 + Actors(i).Drag * dt)
            Actors(i).VX = Actors(i).VX * factor
            Actors(i).VY = Actors(i).VY * factor
        End If
        If Not Actors(i).NoGravity Then Actors(i).VY = Actors(i).VY + Gravity * Actors(i).GravityScale * dt
    End If
    Actors(i).VX = Capped(Actors(i).VX)
    Actors(i).VY = Capped(Actors(i).VY)
    Actors(i).BlockedX = False
    reach = Abs(Actors(i).VX * dt)
    If Abs(Actors(i).VY * dt) > reach Then reach = Abs(Actors(i).VY * dt)
    strides = -Int(-reach / stride)
    If strides < 1 Then strides = 1
    ' Each stride uses the current velocity, so a bounce mid-step turns the rest of the move.
    ' A Kinematic body takes the Dynamic bodies standing on it along: across and down, and up
    ' too for a one-way floor, which does not push.
    ' The riders move by where the floor ended, after the edges of the world.
    carrying = (Actors(i).BodyKind = BodyKinematic)
    For s = 1 To strides
        If carrying Then Set riders = RidersOf(i)
        wasX = Actors(i).X
        wasY = Actors(i).Y
        MoveAxis i, Actors(i).VX * dt / strides, True
        MoveAxis i, Actors(i).VY * dt / strides, False
        KeepInWorld i
        If carrying Then
            MoveRiders riders, Actors(i).X - wasX, True
            If Actors(i).Y > wasY Or Actors(i).OneWay Then MoveRiders riders, Actors(i).Y - wasY, False
        End If
        If Actors(i).Pending Then Exit Sub
    Next
    Actors(i).Grounded = Supported(i)
    ' A body dropping through one-way floors stops dropping once clear of them all.
    If Actors(i).Dropping Then
        If Not NearOneWay(i) Then Actors(i).Dropping = False
    End If
End Sub

' The Dynamic bodies standing on top of body p.
Private Function RidersOf(ByVal p As Long) As Collection
    Dim j As Long, n As Long, top As Double
    Set RidersOf = New Collection
    top = Actors(p).Y - Actors(p).BH / 2
    Gather Actors(p).X - Actors(p).BW / 2, Actors(p).X + Actors(p).BW / 2, top, top
    For n = 1 To foundCount
        j = found(n)
        If j <> p And Actors(j).Alive And Actors(j).HasBody Then
            ' One that jumped off this step is no longer a rider.
            If Actors(j).BodyKind = BodyDynamic And Actors(j).VY >= 0 And Not Ignores(p, j) Then
                If Not (Actors(p).OneWay And Actors(j).Dropping) Then
                    If Abs(Actors(j).Y + Actors(j).BH / 2 - (Actors(p).Y - Actors(p).BH / 2)) <= Contact * 10 _
                        And Abs(Actors(j).X - Actors(p).X) < (Actors(j).BW + Actors(p).BW) / 2 - Contact Then RidersOf.Add j
                End If
            End If
        End If
    Next
End Function

' Carried, a rider stops at what it meets but keeps its own speed.
Private Sub MoveRiders(ByVal riders As Collection, ByVal delta As Double, ByVal horizontal As Boolean)
    Dim r As Variant, vx As Double, vy As Double
    If delta = 0 Then Exit Sub
    For Each r In riders
        If Actors(r).Alive And Not Actors(r).Pending Then
            vx = Actors(r).VX
            vy = Actors(r).VY
            MoveAxis CLng(r), delta, horizontal
            KeepInWorld CLng(r)
            Actors(r).VX = vx
            Actors(r).VY = vy
        End If
    Next
End Sub

' True if body i overlaps or touches from above any one-way floor across its width.
Private Function NearOneWay(ByVal i As Long) As Boolean
    Dim j As Long, n As Long
    GatherAround i
    For n = 1 To foundCount
        j = found(n)
        If j <> i And Actors(j).OneWay And Actors(j).Alive And Actors(j).HasBody And Not Ignores(i, j) Then
            If Abs(Actors(i).X - Actors(j).X) < (Actors(i).BW + Actors(j).BW) / 2 - Contact _
                And Abs(Actors(i).Y - Actors(j).Y) <= (Actors(i).BH + Actors(j).BH) / 2 + Contact * 10 Then
                NearOneWay = True
                Exit Function
            End If
        End If
    Next
End Function

' True if one body names the other's Tag in its Body.Ignore: the pair passes through each
' other and never counts as touching.
Public Function Ignores(ByVal a As Long, ByVal b As Long) As Boolean
    If Len(Actors(a).Ignore) > 0 And Len(Actors(b).Tag) > 0 Then
        If InStr(Actors(a).Ignore, " " & Actors(b).Tag & " ") > 0 Then
            Ignores = True
            Exit Function
        End If
    End If
    If Len(Actors(b).Ignore) > 0 And Len(Actors(a).Tag) > 0 Then Ignores = (InStr(Actors(b).Ignore, " " & Actors(a).Tag & " ") > 0)
End Function

' Whether other stops mover on this move. A one-way floor stops only a body coming down
' that was not below its top before the move, and not one dropping through. A floor rising
' this step may have come up past the body's feet first: its rise counts as above.
Private Function Stops(ByVal mover As Long, ByVal other As Long, ByVal delta As Double, ByVal horizontal As Boolean) As Boolean
    Dim rise As Double
    If Not Actors(other).OneWay Then
        Stops = True
    ElseIf Not horizontal And delta > 0 And Not Actors(mover).Dropping Then
        If Actors(other).BodyKind = BodyKinematic And Actors(other).VY < 0 Then rise = -Actors(other).VY * stepDt
        Stops = (Actors(mover).Y - delta + Actors(mover).BH / 2 <= Actors(other).Y - Actors(other).BH / 2 + Contact * 10 + rise)
    End If
End Function

' Resting on a one-way floor: on top of it and not dropping.
Private Function OnTopOf(ByVal i As Long, ByVal j As Long) As Boolean
    OnTopOf = Not Actors(i).Dropping And Actors(i).Y + Actors(i).BH / 2 <= Actors(j).Y - Actors(j).BH / 2 + Contact * 10
End Function

Private Function Capped(ByVal speed As Double) As Double
    Capped = speed
    If Capped > MaxSpeed Then Capped = MaxSpeed
    If Capped < -MaxSpeed Then Capped = -MaxSpeed
End Function

' Which bodies stop a mover: Dynamic bodies hit every other solid body, Kinematic bodies
' only Static ones, and Triggers pass through everything.
Private Function Blocks(ByVal mover As Long, ByVal other As Long) As Boolean
    If other = mover Then Exit Function
    If Not Actors(other).Alive Or Not Actors(other).HasBody Then Exit Function
    If Actors(other).BodyKind = BodyTrigger Then Exit Function
    If Len(Actors(mover).Ignore) > 0 Or Len(Actors(other).Ignore) > 0 Then
        If Ignores(mover, other) Then Exit Function
    End If
    Select Case Actors(mover).BodyKind
        Case BodyDynamic: Blocks = True
        Case BodyKinematic: Blocks = (Actors(other).BodyKind = BodyStatic)
    End Select
End Function

' Solid tiles the mover entered: each is a Static box of one unit centered on its cell.
' Only the cells under the mover are looked at, so a large map costs no more.
Private Sub TileStop(ByVal i As Long, ByVal delta As Double, ByVal horizontal As Boolean, ByRef hit As Boolean, ByRef stopAt As Double)
    Dim c As Long, r As Long, edge As Double, tag As String
    If Not NearMap(i) Then Exit Sub
    For r = Int(Actors(i).Y - Actors(i).BH / 2 + 0.5) To Int(Actors(i).Y + Actors(i).BH / 2 + 0.5)
        For c = Int(Actors(i).X - Actors(i).BW / 2 + 0.5) To Int(Actors(i).X + Actors(i).BW / 2 + 0.5)
            If SolidAt(c, r) Then
                If Abs(Actors(i).X - c) < (Actors(i).BW + 1) / 2 - Contact And Abs(Actors(i).Y - r) < (Actors(i).BH + 1) / 2 - Contact Then
                    If horizontal Then
                        edge = c - Sgn(delta) * (Actors(i).BW + 1) / 2
                    Else
                        edge = r - Sgn(delta) * (Actors(i).BH + 1) / 2
                    End If
                    If Not hit Then
                        stopAt = edge
                    ElseIf (edge - stopAt) * Sgn(delta) < 0 Then
                        stopAt = edge
                    End If
                    hit = True
                    ' A body that bounces off within the step is no longer against the tile
                    ' when the step ends; it touched it all the same.
                    tag = TileTagAt(c, r)
                    If Len(tag) > 0 Then TileNow(i & "|" & tag) = True
                End If
            End If
        Next
    Next
End Sub

' Standing on a solid tile: its top face meets the bottom of the body.
Private Function OnTile(ByVal i As Long) As Boolean
    Dim c As Long, r As Long, bottom As Double
    bottom = Actors(i).Y + Actors(i).BH / 2
    r = Int(bottom + 1)
    If Abs(bottom - (r - 0.5)) > Contact * 10 Then Exit Function
    For c = Int(Actors(i).X - Actors(i).BW / 2 + 0.5) To Int(Actors(i).X + Actors(i).BW / 2 + 0.5)
        If SolidAt(c, r) Then
            If Abs(Actors(i).X - c) < (Actors(i).BW + 1) / 2 - Contact Then
                OnTile = True
                Exit Function
            End If
        End If
    Next
End Function

' Faces meet on this axis and the boxes overlap across the other.
Private Function Touching(ByVal a As Long, ByVal b As Long, ByVal horizontal As Boolean) As Boolean
    If horizontal Then
        Touching = Abs(Abs(Actors(a).X - Actors(b).X) - (Actors(a).BW + Actors(b).BW) / 2) <= Contact * 10 _
            And Abs(Actors(a).Y - Actors(b).Y) < (Actors(a).BH + Actors(b).BH) / 2 - Contact
    Else
        Touching = Abs(Abs(Actors(a).Y - Actors(b).Y) - (Actors(a).BH + Actors(b).BH) / 2) <= Contact * 10 _
            And Abs(Actors(a).X - Actors(b).X) < (Actors(a).BW + Actors(b).BW) / 2 - Contact
    End If
End Function

' Touching faces do not overlap.
Public Function Overlaps(ByVal a As Long, ByVal b As Long) As Boolean
    Overlaps = Abs(Actors(a).X - Actors(b).X) < (Actors(a).BW + Actors(b).BW) / 2 - Contact _
        And Abs(Actors(a).Y - Actors(b).Y) < (Actors(a).BH + Actors(b).BH) / 2 - Contact
End Function

Private Sub MoveAxis(ByVal i As Long, ByVal delta As Double, ByVal horizontal As Boolean)
    Dim j As Long, n As Long, hit As Boolean, stopAt As Double, edge As Double
    If delta = 0 Then Exit Sub
    If horizontal Then Actors(i).X = Actors(i).X + delta Else Actors(i).Y = Actors(i).Y + delta
    If Actors(i).BodyKind = BodyTrigger Then
        GridUpdate i
        Exit Sub
    End If
    ' Stop at the nearest face among everything entered, whatever the table order.
    GatherAround i
    For n = 1 To foundCount
        j = found(n)
        If Blocks(i, j) Then
            If Overlaps(i, j) And Stops(i, j, delta, horizontal) Then
                If horizontal Then
                    edge = Actors(j).X - Sgn(delta) * (Actors(i).BW + Actors(j).BW) / 2
                Else
                    edge = Actors(j).Y - Sgn(delta) * (Actors(i).BH + Actors(j).BH) / 2
                End If
                If Not hit Then
                    stopAt = edge
                ElseIf (edge - stopAt) * Sgn(delta) < 0 Then
                    stopAt = edge
                End If
                hit = True
            End If
        End If
    Next
    If HasTiles Then TileStop i, delta, horizontal, hit, stopAt
    If hit Then
        If horizontal Then
            Actors(i).BlockedX = True
            Actors(i).X = stopAt
            Actors(i).VX = Rebound(Actors(i).VX, Actors(i).Bounce)
        Else
            Actors(i).Y = stopAt
            Actors(i).VY = Rebound(Actors(i).VY, Actors(i).Bounce)
        End If
        ' Everything the mover now rests against on this axis.
        GatherAround i
        For n = 1 To foundCount
            j = found(n)
            If Blocks(i, j) Then
                If Touching(i, j, horizontal) Then
                    If Not Actors(j).OneWay Then
                        RecordContact i, j, ContactCollision
                    ElseIf Not horizontal Then
                        If OnTopOf(i, j) Then RecordContact i, j, ContactCollision
                    End If
                End If
            End If
        Next
    End If
    GridUpdate i
    ' A one-way floor carries what stands on it (MoveBody) and pushes nothing.
    If Actors(i).BodyKind = BodyKinematic And Not Actors(i).OneWay Then Carry i, horizontal, Sgn(delta)
End Sub

' A Kinematic body pushes the Dynamic bodies it enters out of its way.
Private Sub Carry(ByVal mover As Long, ByVal horizontal As Boolean, ByVal direction As Long)
    Dim j As Long, n As Long, hit As Boolean, stopAt As Double
    GatherAround mover
    For n = 1 To foundCount
        j = found(n)
        If j <> mover And Actors(j).Alive And Actors(j).HasBody Then
            If Actors(j).BodyKind = BodyDynamic And Not Ignores(mover, j) Then
                If Overlaps(mover, j) Then
                    If horizontal Then
                        Actors(j).X = Actors(mover).X + direction * (Actors(mover).BW + Actors(j).BW) / 2
                    Else
                        Actors(j).Y = Actors(mover).Y + direction * (Actors(mover).BH + Actors(j).BH) / 2
                    End If
                    ' Recorded with the faces meeting, so the side is the one pushed.
                    RecordContact mover, j, ContactCollision
                    ' A pushed body stops at a solid tile rather than entering it.
                    If HasTiles Then
                        hit = False
                        TileStop j, direction, horizontal, hit, stopAt
                        If hit Then
                            If horizontal Then Actors(j).X = stopAt Else Actors(j).Y = stopAt
                        End If
                    End If
                    GridUpdate j
                End If
            End If
        End If
    Next
End Sub

' A perfectly elastic body (Bounce 1) keeps every speed.
Private Function Rebound(ByVal speed As Double, ByVal bounce As Double) As Double
    Rebound = -speed * bounce
    If bounce < 1 And Abs(Rebound) < RestSpeed Then Rebound = 0
End Function

' Standing on a solid body or on the floor of the world.
Private Function Supported(ByVal i As Long) As Boolean
    Supported = (SupportKind(i) > 0)
End Function

' For Platformer's drop: standing on one-way floors and on nothing else.
Public Function OnOneWayOnly(ByVal i As Long) As Boolean
    ' Asked before physics: rules may have moved bodies since.
    GridSync
    OnOneWayOnly = (SupportKind(i) = 2)
End Function

' 0: nothing underfoot. 1: the world's floor, a tile or a solid body. 2: one-way floors only.
Private Function SupportKind(ByVal i As Long) As Long
    Dim j As Long, n As Long, bottom As Double
    bottom = Actors(i).Y + Actors(i).BH / 2
    If Actors(i).Bounds = BoundsClamp Or Actors(i).Bounds = BoundsBounce Then
        If bottom >= WorldH + 0.5 - Contact Then
            SupportKind = 1
            Exit Function
        End If
    End If
    If Actors(i).BodyKind = BodyTrigger Then Exit Function
    If HasTiles Then
        If OnTile(i) Then
            SupportKind = 1
            Exit Function
        End If
    End If
    Gather Actors(i).X - Actors(i).BW / 2, Actors(i).X + Actors(i).BW / 2, bottom, bottom
    For n = 1 To foundCount
        j = found(n)
        If Blocks(i, j) Then
            If Abs(bottom - (Actors(j).Y - Actors(j).BH / 2)) <= Contact * 10 Then
                If Abs(Actors(i).X - Actors(j).X) < (Actors(i).BW + Actors(j).BW) / 2 - Contact Then
                    If Not Actors(j).OneWay Then
                        SupportKind = 1
                        Exit Function
                    ElseIf Not Actors(i).Dropping Then
                        SupportKind = 2
                    End If
                End If
            End If
        End If
    Next
End Function

' The world spans 0.5 to WorldW + 0.5 across and 0.5 to WorldH + 0.5 down.
Private Sub KeepInWorld(ByVal i As Long)
    If Actors(i).Bounds = BoundsNone Then Exit Sub
    If Actors(i).Bounds = BoundsDestroy Then
        ' Removed once wholly outside.
        If Actors(i).X + Actors(i).BW / 2 <= 0.5 Or Actors(i).X - Actors(i).BW / 2 >= WorldW + 0.5 _
            Or Actors(i).Y + Actors(i).BH / 2 <= 0.5 Or Actors(i).Y - Actors(i).BH / 2 >= WorldH + 0.5 Then Actors(i).Pending = True
        Exit Sub
    End If
    If KeepOnAxis(Actors(i).X, Actors(i).VX, Actors(i).BW, WorldW, Actors(i).Bounds) Then Actors(i).BlockedX = True
    KeepOnAxis Actors(i).Y, Actors(i).VY, Actors(i).BH, WorldH, Actors(i).Bounds
    GridUpdate i
End Sub

' Clamp stops at the edge. Bounce mirrors the overshoot back inside, so no distance is lost.
' A body wider than the world stays centered. True if the edge was reached.
Private Function KeepOnAxis(ByRef pos As Double, ByRef speed As Double, ByVal size As Double, ByVal span As Double, ByVal mode As Long) As Boolean
    Dim low As Double, high As Double
    low = 0.5 + size / 2
    high = span + 0.5 - size / 2
    If low > high Then
        pos = (span + 1) / 2
        speed = 0
        Exit Function
    End If
    KeepOnAxis = (pos < low Or pos > high)
    If pos < low Then
        If mode = BoundsBounce Then
            pos = 2 * low - pos
            speed = Abs(speed)
        Else
            pos = low
            If speed < 0 Then speed = 0
        End If
    ElseIf pos > high Then
        If mode = BoundsBounce Then
            pos = 2 * high - pos
            speed = -Abs(speed)
        Else
            pos = high
            If speed > 0 Then speed = 0
        End If
    End If
    ' An overshoot longer than the free span ends at the edge.
    If pos < low Then pos = low
    If pos > high Then pos = high
End Function
