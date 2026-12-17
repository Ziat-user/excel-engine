Option Explicit

' Controllers set velocities from input or simple AI; Physics then moves the bodies.
' Sprites are drawn facing right, so a body facing left shows FlipX.
Public Const ControlTypes As String = "None|Platformer|TopDown|GridTurn|Paddle|Patrol|Chase|Projectile|Wander|Seek"
Public Const ControlNone As Long = 0
Public Const ControlPlatformer As Long = 1
Public Const ControlTopDown As Long = 2
Public Const ControlGridTurn As Long = 3
Public Const ControlPaddle As Long = 4
Public Const ControlPatrol As Long = 5
Public Const ControlChase As Long = 6
Public Const ControlProjectile As Long = 7
Public Const ControlWander As Long = 8
Public Const ControlSeek As Long = 9

Public Sub StepBehaviors(ByVal dt As Double)
    Dim i As Long
    For i = 1 To ActorCount
        If Actors(i).Alive Then
            Select Case Actors(i).Control
                Case ControlPlatformer: Platformer i, dt
                Case ControlTopDown: TopDown i
                Case ControlPaddle: Paddle i
                Case ControlPatrol: Patrol i, dt
                Case ControlChase: Chase i, dt
                Case ControlProjectile: Projectile i, dt
            End Select
        End If
    Next
End Sub

' +1, -1 or 0 from a pair of opposite actions.
Private Function Axis(ByVal negative As String, ByVal positive As String) As Long
    If ActionHeld(positive) Then Axis = Axis + 1
    If ActionHeld(negative) Then Axis = Axis - 1
End Function

Private Sub Face(ByVal i As Long, ByVal vx As Double)
    If vx > 0 Then
        Actors(i).Facing = 1
    ElseIf vx < 0 Then
        Actors(i).Facing = -1
    End If
    Actors(i).FlipX = (Actors(i).Facing < 0)
End Sub

' Grounded comes from the previous step's physics. A jump also counts CoyoteMs after walking
' off a ledge (falling, not after a jump), and a Jump pressed in the air at most BufferMs
' before landing jumps on landing. Jump with MoveDown held on one-way floors alone drops
' through them instead.
Private Sub Platformer(ByVal i As Long, ByVal dt As Double)
    Dim pressed As Boolean, canJump As Boolean
    With Actors(i)
        .VX = .Speed * Axis("MoveLeft", "MoveRight")
        Face i, .VX
        If .Grounded Then
            .AirMs = 0
            .NoCoyote = False
        Else
            .AirMs = .AirMs + dt * 1000
        End If
        pressed = ActionDown("Jump")
        If pressed And .Grounded And ActionHeld("MoveDown") Then
            If OnOneWayOnly(i) Then
                .Dropping = True
                .Grounded = False
                .NoCoyote = True
                .Buffered = False
                Exit Sub
            End If
        End If
        If pressed Then
            .Buffered = (.BufferMs > 0)
            .BufferLeft = .BufferMs
        End If
        canJump = .Grounded
        If Not canJump And Not .NoCoyote And .CoyoteMs > 0 And .VY >= 0 Then canJump = (.AirMs <= .CoyoteMs + 0.000001)
        If (pressed Or .Buffered) And canJump Then
            .VY = -.JumpSpeed
            .NoCoyote = True
            .Buffered = False
        ElseIf .Buffered And Not pressed Then
            ' Counted from the step after the press, so a landing BufferMs later still jumps.
            .BufferLeft = .BufferLeft - dt * 1000
            If .BufferLeft < -0.000001 Then .Buffered = False
        End If
    End With
End Sub

' Eight directions at one speed: diagonals are divided by the square root of 2.
Private Sub TopDown(ByVal i As Long)
    Dim ax As Long, ay As Long, speed As Double
    ax = Axis("MoveLeft", "MoveRight")
    ay = Axis("MoveUp", "MoveDown")
    speed = Actors(i).Speed
    If ax <> 0 And ay <> 0 Then speed = speed / Sqr(2)
    Actors(i).VX = ax * speed
    Actors(i).VY = ay * speed
    Face i, Actors(i).VX
End Sub

Private Sub Paddle(ByVal i As Long)
    Actors(i).VX = Actors(i).Speed * Axis("MoveLeft", "MoveRight")
    Actors(i).VY = 0
    Face i, Actors(i).VX
End Sub

' Walk between HomeX - Range and HomeX + Range (anywhere if Range is 0), and turn back
' when the last step ran into something across: a body or the world edge.
Private Sub Patrol(ByVal i As Long, ByVal dt As Double)
    With Actors(i)
        If .BlockedX Then
            .Facing = -.Facing
        ElseIf .Range > 0 Then
            If .X >= .HomeX + .Range Then .Facing = -1
            If .X <= .HomeX - .Range Then .Facing = 1
        End If
        .VX = .Facing * .Speed
        .FlipX = (.Facing < 0)
    End With
End Sub

' Head for the nearest body tagged TargetTag within Range. A body under gravity only
' walks; others fly straight at it. The last stride lands on the target, not past it.
Private Sub Chase(ByVal i As Long, ByVal dt As Double)
    Dim j As Long, target As Long, best As Double, dx As Double, dy As Double, d As Double, walking As Boolean
    walking = (Actors(i).BodyKind = BodyDynamic And Not Actors(i).NoGravity And Gravity * Actors(i).GravityScale <> 0)
    best = Actors(i).Range
    For j = 1 To ActorCount
        If j <> i And Actors(j).Alive Then
            If Actors(j).Tag = Actors(i).TargetTag Then
                d = Sqr((Actors(j).X - Actors(i).X) ^ 2 + (Actors(j).Y - Actors(i).Y) ^ 2)
                ' Ties keep the first in table order.
                If d < best Or (target = 0 And d <= best) Then
                    best = d
                    target = j
                End If
            End If
        End If
    Next
    If target = 0 Then
        Actors(i).VX = 0
        If Not walking Then Actors(i).VY = 0
        Exit Sub
    End If
    dx = Actors(target).X - Actors(i).X
    dy = Actors(target).Y - Actors(i).Y
    If walking Then
        Actors(i).VX = Toward(dx, Actors(i).Speed, dt)
    Else
        d = Sqr(dx * dx + dy * dy)
        If d > 0 Then
            Actors(i).VX = Toward(d, Actors(i).Speed, dt) * dx / d
            Actors(i).VY = Toward(d, Actors(i).Speed, dt) * dy / d
        Else
            Actors(i).VX = 0
            Actors(i).VY = 0
        End If
    End If
    Face i, Actors(i).VX
End Sub

' The speed along a signed distance, slowed so one step does not pass it.
Private Function Toward(ByVal distance As Double, ByVal speed As Double, ByVal dt As Double) As Double
    If Abs(distance) <= speed * dt Then
        Toward = distance / dt
    Else
        Toward = Sgn(distance) * speed
    End If
End Function

' Fly the way the body faces if it starts still.
Private Sub Projectile(ByVal i As Long, ByVal dt As Double)
    With Actors(i)
        If .AgeMs = 0 And .VX = 0 And .VY = 0 Then .VX = .Facing * .Speed
    End With
End Sub

' After Physics: a projectile moves through its last step, then vanishes once LifetimeMs
' (0 = never) has passed.
Public Sub AgeBodies(ByVal dt As Double)
    Dim i As Long
    For i = 1 To ActorCount
        If Actors(i).Alive And Actors(i).Control = ControlProjectile Then
            Actors(i).AgeMs = Actors(i).AgeMs + dt * 1000
            If Actors(i).LifetimeMs > 0 And Actors(i).AgeMs >= Actors(i).LifetimeMs - 0.000001 Then Actors(i).Pending = True
        End If
    Next
End Sub

' --- Turn scenes ---------------------------------------------------------------------------------

' One move for every live GridTurn body, from the first of MoveLeft, MoveRight, MoveUp and
' MoveDown that pulses (pressed now, or held past the repeat delay). True when a turn passes:
' a body moved or Wait was pressed. A body walked into is talked to (OnInteract) instead.
Public Function StepGridTurn() As Boolean
    Dim i As Long, dx As Long, dy As Long, hit As Long
    If ActionPulse("MoveLeft") Then
        dx = -1
    ElseIf ActionPulse("MoveRight") Then
        dx = 1
    ElseIf ActionPulse("MoveUp") Then
        dy = -1
    ElseIf ActionPulse("MoveDown") Then
        dy = 1
    End If
    If dx <> 0 Or dy <> 0 Then
        For i = 1 To ActorCount
            If Actors(i).Alive And Not Actors(i).Pending And Actors(i).Control = ControlGridTurn Then
                If dx <> 0 Then Face i, dx
                hit = GridBlocker(i, Actors(i).X + dx, Actors(i).Y + dy)
                If hit = 0 Then
                    Actors(i).X = Actors(i).X + dx
                    Actors(i).Y = Actors(i).Y + dy
                    StepGridTurn = True
                ElseIf hit > 0 Then
                    FireInteract hit, i
                End If
            End If
        Next
    End If
    If ActionDown("Wait") Then StepGridTurn = True
End Function

' After the player's turn, every Wander and Seek body takes one step, in table order.
Public Sub StepGridAI()
    Dim i As Long
    For i = 1 To ActorCount
        If Actors(i).Alive And Not Actors(i).Pending Then
            Select Case Actors(i).Control
                Case ControlWander: WanderStep i
                Case ControlSeek: SeekStep i
            End Select
        End If
    Next
End Sub

' Stay or step to a free neighbour, each as likely.
Private Sub WanderStep(ByVal i As Long)
    Dim dx As Variant, dy As Variant, k As Long, n As Long, pick As Long, openX(0 To 4) As Long, openY(0 To 4) As Long
    dx = Array(-1, 1, 0, 0)
    dy = Array(0, 0, -1, 1)
    n = 1
    For k = 0 To 3
        If GridBlocker(i, Actors(i).X + dx(k), Actors(i).Y + dy(k)) = 0 Then
            openX(n) = dx(k)
            openY(n) = dy(k)
            n = n + 1
        End If
    Next
    pick = Int(NextRandom() * n)
    If pick = 0 Then Exit Sub
    StepTo i, openX(pick), openY(pick)
End Sub

' Breadth first over the cells Range steps around, toward the nearest live body tagged
' TargetTag. The first step of the shortest way is taken; a target next to it is bumped.
Private Sub SeekStep(ByVal i As Long)
    Dim w As Long, h As Long, cameFrom() As Long, depth() As Long, queueX() As Long, queueY() As Long
    Dim head As Long, tail As Long, x As Long, y As Long, nx As Long, ny As Long, k As Long, j As Long
    Dim dx As Variant, dy As Variant, goal As Long, targets As Object, key As String, blocker As Long
    w = WorldW
    h = WorldH
    Set targets = Dict()
    For j = 1 To ActorCount
        If j <> i And Actors(j).Alive And Not Actors(j).Pending Then
            If Actors(j).Tag = Actors(i).TargetTag And Not Ignores(i, j) Then
                key = CLng(Actors(j).X) & "|" & CLng(Actors(j).Y)
                If Not targets.Exists(key) Then targets.Add key, j
            End If
        End If
    Next
    If targets.Count = 0 Then
        WanderStep i
        Exit Sub
    End If
    dx = Array(-1, 1, 0, 0)
    dy = Array(0, 0, -1, 1)
    ReDim cameFrom(1 To w, 1 To h)
    ReDim depth(1 To w, 1 To h)
    ReDim queueX(1 To w * h)
    ReDim queueY(1 To w * h)
    x = CLng(Actors(i).X)
    y = CLng(Actors(i).Y)
    If x < 1 Or y < 1 Or x > w Or y > h Then Exit Sub
    ' cameFrom holds the direction taken into a cell, plus 1; -1 marks the start.
    cameFrom(x, y) = -1
    head = 1
    tail = 1
    queueX(1) = x
    queueY(1) = y
    Do While head <= tail And goal = 0
        x = queueX(head)
        y = queueY(head)
        head = head + 1
        ' A neighbour is one step further; it counts only within Range steps.
        If depth(x, y) + 1 <= Actors(i).Range + 0.000001 Then
            For k = 0 To 3
                nx = x + dx(k)
                ny = y + dy(k)
                If nx >= 1 And ny >= 1 And nx <= w And ny <= h Then
                    If cameFrom(nx, ny) = 0 Then
                        key = nx & "|" & ny
                        If targets.Exists(key) Then
                            cameFrom(nx, ny) = k + 1
                            goal = targets(key)
                            Exit For
                        End If
                        blocker = GridBlocker(i, nx, ny)
                        If blocker = 0 Then
                            cameFrom(nx, ny) = k + 1
                            depth(nx, ny) = depth(x, y) + 1
                            tail = tail + 1
                            queueX(tail) = nx
                            queueY(tail) = ny
                        End If
                    End If
                End If
            Next
        End If
    Loop
    If goal = 0 Then
        WanderStep i
        Exit Sub
    End If
    ' Walk back from the goal to the cell next to the start.
    x = nx
    y = ny
    Do
        k = cameFrom(x, y) - 1
        If cameFrom(x - dx(k), y - dy(k)) = -1 Then Exit Do
        x = x - dx(k)
        y = y - dy(k)
    Loop
    If x = CLng(Actors(goal).X) And y = CLng(Actors(goal).Y) Then
        Face i, dx(k)
        FireInteract goal, i
    Else
        StepTo i, dx(k), dy(k)
    End If
End Sub

Private Sub StepTo(ByVal i As Long, ByVal dx As Long, ByVal dy As Long)
    If dx <> 0 Then Face i, dx
    Actors(i).X = Actors(i).X + dx
    Actors(i).Y = Actors(i).Y + dy
End Sub

' 0 if body i can stand at (x, y); -1 for the world edge or a solid tile; otherwise the
' first live body, other than a Trigger, whose box it would overlap.
Private Function GridBlocker(ByVal i As Long, ByVal x As Double, ByVal y As Double) As Long
    Dim j As Long
    If x < 1 Or y < 1 Or x > WorldW Or y > WorldH Then
        GridBlocker = -1
        Exit Function
    End If
    If SolidAt(CLng(x), CLng(y)) Then
        GridBlocker = -1
        Exit Function
    End If
    For j = 1 To ActorCount
        If j <> i And Actors(j).Alive And Actors(j).HasBody Then
            If Actors(j).BodyKind <> BodyTrigger And Not Actors(j).Pending And Not Ignores(i, j) Then
                If Abs(x - Actors(j).X) < (Actors(i).BW + Actors(j).BW) / 2 - 0.000001 And Abs(y - Actors(j).Y) < (Actors(i).BH + Actors(j).BH) / 2 - 0.000001 Then
                    GridBlocker = j
                    Exit Function
                End If
            End If
        End If
    Next
End Function
