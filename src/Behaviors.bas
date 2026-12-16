Option Explicit

' Controllers set velocities from input or simple AI; Physics then moves the bodies.
' Sprites are drawn facing right, so a body facing left shows FlipX.
Public Const ControlTypes As String = "None|Platformer|TopDown|GridTurn|Paddle|Patrol|Chase|Projectile"
Public Const ControlNone As Long = 0
Public Const ControlPlatformer As Long = 1
Public Const ControlTopDown As Long = 2
Public Const ControlGridTurn As Long = 3
Public Const ControlPaddle As Long = 4
Public Const ControlPatrol As Long = 5
Public Const ControlChase As Long = 6
Public Const ControlProjectile As Long = 7

Public Sub StepBehaviors(ByVal dt As Double)
    Dim i As Long
    For i = 1 To ActorCount
        If Actors(i).Alive Then
            Select Case Actors(i).Control
                Case ControlPlatformer: Platformer i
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

Private Sub Platformer(ByVal i As Long)
    Actors(i).VX = Actors(i).Speed * Axis("MoveLeft", "MoveRight")
    Face i, Actors(i).VX
    ' Grounded comes from the previous step's physics.
    If ActionDown("Jump") And Actors(i).Grounded Then Actors(i).VY = -Actors(i).JumpSpeed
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
            If Actors(j).BodyKind <> BodyTrigger And Not Actors(j).Pending Then
                If Abs(x - Actors(j).X) < (Actors(i).BW + Actors(j).BW) / 2 - 0.000001 And Abs(y - Actors(j).Y) < (Actors(i).BH + Actors(j).BH) / 2 - 0.000001 Then
                    GridBlocker = j
                    Exit Function
                End If
            End If
        End If
    Next
End Function
