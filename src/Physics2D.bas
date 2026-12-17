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

' Called by ResetWorld once the actors exist.
Public Sub PreparePhysics()
    Dim i As Long
    Set ContactNow = Dict()
    Set ContactBefore = Dict()
    Set contactSides = Dict()
    Set TileNow = Dict()
    Set TileBefore = Dict()
    stride = 0.5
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
    SwapContacts
    For i = 1 To ActorCount
        If Actors(i).Alive And Actors(i).HasBody Then
            If Actors(i).BodyKind <> BodyStatic Then MoveBody i, dt
        End If
    Next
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
    SenseTriggers
    SenseTiles True
End Sub

' The overlaps as they stand, without firing anything: the baseline for the next turn.
Public Sub RecordTurnContacts()
    ContactNow.RemoveAll
    TileNow.RemoveAll
    contactSides.RemoveAll
    SenseTriggers
    SenseTiles True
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
    Dim key As Variant, parts As Variant, a As Long, b As Long
    For Each key In ContactBefore.Keys
        If ContactBefore(key) = ContactCollision Then
            If Not ContactNow.Exists(key) Then
                parts = Split(key, "|")
                a = CLng(parts(0))
                b = CLng(parts(1))
                If Actors(a).Alive And Actors(b).Alive And Actors(a).HasBody And Actors(b).HasBody Then
                    If Touching(a, b, True) Or Touching(a, b, False) Then ContactNow.Add key, ContactCollision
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
    Dim i As Long, j As Long
    For i = 1 To ActorCount
        If Actors(i).Alive And Actors(i).HasBody Then
            If Actors(i).BodyKind = BodyTrigger Then
                For j = 1 To ActorCount
                    If j <> i And Actors(j).Alive And Actors(j).HasBody Then
                        If Overlaps(i, j) Then RecordContact i, j, ContactTrigger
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
    Dim strides As Long, s As Long, reach As Double, factor As Double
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
    For s = 1 To strides
        MoveAxis i, Actors(i).VX * dt / strides, True
        MoveAxis i, Actors(i).VY * dt / strides, False
        KeepInWorld i
        If Actors(i).Pending Then Exit Sub
    Next
    Actors(i).Grounded = Supported(i)
End Sub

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
    Dim j As Long, hit As Boolean, stopAt As Double, edge As Double
    If delta = 0 Then Exit Sub
    If horizontal Then Actors(i).X = Actors(i).X + delta Else Actors(i).Y = Actors(i).Y + delta
    If Actors(i).BodyKind = BodyTrigger Then Exit Sub
    ' Stop at the nearest face among everything entered, whatever the table order.
    For j = 1 To ActorCount
        If Blocks(i, j) Then
            If Overlaps(i, j) Then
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
        For j = 1 To ActorCount
            If Blocks(i, j) Then
                If Touching(i, j, horizontal) Then RecordContact i, j, ContactCollision
            End If
        Next
    End If
    If Actors(i).BodyKind = BodyKinematic Then Carry i, horizontal, Sgn(delta)
End Sub

' A Kinematic body pushes the Dynamic bodies it enters out of its way.
Private Sub Carry(ByVal mover As Long, ByVal horizontal As Boolean, ByVal direction As Long)
    Dim j As Long, hit As Boolean, stopAt As Double
    For j = 1 To ActorCount
        If j <> mover And Actors(j).Alive And Actors(j).HasBody Then
            If Actors(j).BodyKind = BodyDynamic Then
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
    Dim j As Long, bottom As Double
    bottom = Actors(i).Y + Actors(i).BH / 2
    If Actors(i).Bounds = BoundsClamp Or Actors(i).Bounds = BoundsBounce Then
        If bottom >= WorldH + 0.5 - Contact Then
            Supported = True
            Exit Function
        End If
    End If
    If Actors(i).BodyKind = BodyTrigger Then Exit Function
    If HasTiles Then
        If OnTile(i) Then
            Supported = True
            Exit Function
        End If
    End If
    For j = 1 To ActorCount
        If Blocks(i, j) Then
            If Abs(bottom - (Actors(j).Y - Actors(j).BH / 2)) <= Contact * 10 Then
                If Abs(Actors(i).X - Actors(j).X) < (Actors(i).BW + Actors(j).BW) / 2 - Contact Then
                    Supported = True
                    Exit Function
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
