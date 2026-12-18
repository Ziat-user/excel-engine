Option Explicit

' The state of the running scene. ResetWorld rebuilds it from the loaded definitions, so a
' Retry with the same definitions and Seed replays the same steps.
Public Const BodyStatic As Long = 0
Public Const BodyDynamic As Long = 1
Public Const BodyKinematic As Long = 2
Public Const BodyTrigger As Long = 3
Public Const BoundsNone As Long = 0
Public Const BoundsClamp As Long = 1
Public Const BoundsBounce As Long = 2
Public Const BoundsDestroy As Long = 3

' Positions are the center of the object in world units; +Y points down.
Public Type ActorState
    ID As String
    Tag As String
    Alive As Boolean
    X As Double
    Y As Double
    VX As Double
    VY As Double
    HasBody As Boolean
    BodyKind As Long
    BW As Double
    BH As Double
    GravityScale As Double
    Drag As Double
    Bounce As Double
    Bounds As Long
    Grounded As Boolean
    Ignore As String        ' Body.Ignore as " Tag Tag ", "" for none
    OneWay As Boolean       ' stops only bodies coming down onto its top
    Dropping As Boolean     ' passing down through one-way floors after MoveDown and Jump
    ' Followers: a child that does not move itself keeps its start offset from its parent.
    Follows As Boolean
    FollowDX As Double
    FollowDY As Double
    FollowFacing As Long    ' the parent's facing the offset was taken at
    OwnFacing As Long       ' this child's facing at that time
    HasSprite As Boolean
    SpriteID As String
    SW As Double
    SH As Double
    FlipX As Boolean
    SortOrder As Long
    OffsetX As Double       ' the picture's shift from the body's center
    OffsetY As Double
    Angle As Double         ' degrees clockwise, kept in 0 to 360
    Spin As Double          ' degrees a second
    Opacity As Double       ' 0 to 100
    ScaleX As Double        ' the picture's size is SW * ScaleX by SH * ScaleY
    ScaleY As Double
    BlinkLeft As Double     ' Blink: hidden every other 100 ms while this lasts
    ' Camera, read when this actor is the camera target.
    LeadX As Double
    DeadW As Double
    DeadH As Double
    ' Controller
    Control As Long
    Speed As Double
    JumpSpeed As Double
    Range As Double
    TargetTag As String
    LifetimeMs As Double
    AgeMs As Double
    NoGravity As Boolean
    Facing As Long          ' +1 right, -1 left
    HomeX As Double         ' where Patrol was placed
    BlockedX As Boolean     ' the last step ran into something across
    CoyoteMs As Double      ' Platformer: a jump still counts this long after walking off
    BufferMs As Double      ' Platformer: a jump pressed this long before landing counts
    AirMs As Double         ' time since last on the ground
    NoCoyote As Boolean     ' not walked off the ground: jumped, or never stood yet
    Buffered As Boolean     ' a Jump pressed in the air waits for the ground
    BufferLeft As Double    ' and has this long left
    ' Rules
    HasHealth As Boolean
    HP As Double
    MaxHP As Double         ' Heal stops here; Health.MaxHP, or the starting HP when that is 0
    InvincibleMs As Double  ' Damage is ignored this long after it lands
    InvincibleLeft As Double
    Locals As Object        ' Actor-scope variables: name -> value
    Timers As Object        ' this actor's timers: name -> time left
    Pending As Boolean      ' Destroy reserved; gone at the next commit
    Destroyed As Boolean
    DestroyedAt As Long     ' the step it was removed in, for tests
    ActiveSelf As Boolean   ' its own Active column; Alive also needs every ancestor active
    ParentIndex As Long
    Prefab As String
    Pooled As Boolean       ' a Spawn slot; free while not Alive
    Spawning As Boolean     ' Spawn reserved; live from the next commit
    ' Animation: SpriteID above is the picture shown now.
    AnimID As String        ' the clip playing, "" for none
    AnimFrame As Long
    AnimMs As Double        ' time spent in the current frame
    AnimMode As Long        ' AnimLoop, or AnimOnce until the last frame ends, then AnimHeld
End Type

Public Const AnimLoop As Long = 0
Public Const AnimOnce As Long = 1
Public Const AnimHeld As Long = 2

' Floating text (PopText) and particles (Burst) live in the world, so a Retry replays them.
' Each is a ring: with one lifetime for all, the next slot is always the oldest.
Public Const PopSlots As Long = 16
Public Const PopMs As Double = 800
Public Const PopRise As Double = 1.5
Public Const SparkSlots As Long = 64
Public Const SparkMs As Double = 500
Public Const SparkSize As Double = 0.3
Public Type PopState
    Live As Boolean
    Text As String
    X As Double
    Y As Double
    AgeMs As Double
End Type
Public Type SparkState
    Live As Boolean
    SpriteID As String
    X As Double
    Y As Double
    VX As Double
    VY As Double
    AgeMs As Double
End Type
Public Pops(1 To PopSlots) As PopState
Public Sparks(1 To SparkSlots) As SparkState
Private popNext As Long, sparkNext As Long
' One-shot clips that ended at the start of this step: "index|AnimID", in actor order.
Public AnimEnded As Collection
' The view's cover: 0 clear to 1 black, moving toward fadeGoal by fadeRate a millisecond.
Public FadeLevel As Double
Private fadeGoal As Double, fadeRate As Double

Public Actors() As ActorState
Public ActorCount As Long
Public ActorIndex As Object        ' ID -> index into Actors
Public WorldW As Double, WorldH As Double, Gravity As Double
Private randomState As Double
' The seed of this run: the scene's Seed, or one taken from the clock when it is blank.
' Session sets it before ResetWorld; a Retry keeps it.
Public RunSeed As Double
' Followers in order of depth (see PrepareFollowers).
Private followOrder() As Long, followCount As Long
' Tiles of Map_<SceneID>: solid cells block bodies like Static boxes of one unit.
Public HasTiles As Boolean, TileSolid() As Boolean
' The Tag of each tile ("" for none); HasTileTags when any tile of this map has one.
Public HasTileTags As Boolean, TileTags() As String
' Camera: the world coordinates of the left and top edges of the view.
Public CamLeft As Double, CamTop As Double
Private camTarget As Long, viewCols As Long, viewRows As Long
Private shakeMs As Double, shakeAmpX As Double, shakeAmpY As Double, shakeX As Double, shakeY As Double
Private Const CameraEase As Double = 0.2
Private Const CameraSnap As Double = 0.01

Public Sub ResetWorld(ByVal sceneID As String)
    Dim s As Object, key As Variant, i As Long, k As Long, n As Long
    Set s = Scenes(sceneID)
    WorldW = s("WorldW")
    WorldH = s("WorldH")
    Gravity = s("Gravity")
    randomState = RunSeed
    ActorCount = 0
    ReDim Actors(1 To 16)
    Set ActorIndex = Dict()
    ' Objects keep table order, which fixes the order of every later update. Inactive
    ' objects get a slot too, so SetActive can show them.
    For Each key In Objects.Keys
        If Objects(key)("SceneID") = sceneID Then
            n = NewActor()
            FillActor n, CStr(key), CStr(Objects(key)("PrefabID")), Objects(key)
            Actors(n).ActiveSelf = Objects(key)("Active")
            ActorIndex.Add CStr(key), n
        End If
    Next
    For i = 1 To ActorCount
        If Len(Objects(Actors(i).ID)("ParentID")) > 0 Then Actors(i).ParentIndex = ActorIndex(CStr(Objects(Actors(i).ID)("ParentID")))
    Next
    For i = 1 To ActorCount
        Actors(i).Alive = ChainActive(i)
    Next
    PrepareFollowers
    LoadTileGrid sceneID
    ' Spawn slots: PoolSize hidden actors for every prefab this scene's rules spawn.
    If ScenePools.Exists(sceneID) Then
        For Each key In ScenePools(sceneID).Keys
            For k = 1 To ScenePools(sceneID)(key)
                n = NewActor()
                FillActor n, "", CStr(key), Nothing
                Actors(n).Pooled = True
                Actors(n).Alive = False
            Next
        Next
    End If
    PreparePhysics
End Sub

' Children that do not move themselves follow their parent: no Body, or a Static or Trigger
' one. They are kept in order of depth, so a grandchild moves after its parent.
Private Sub PrepareFollowers()
    Dim i As Long, j As Long, depth() As Long, walk As Long, n As Long, k As Long
    followCount = 0
    ReDim followOrder(1 To ActorCount + 1)
    ReDim depth(1 To ActorCount + 1)
    For i = 1 To ActorCount
        With Actors(i)
            If .ParentIndex > 0 And (Not .HasBody Or .BodyKind = BodyStatic Or .BodyKind = BodyTrigger) Then
                .Follows = True
                .FollowDX = .X - Actors(.ParentIndex).X
                .FollowDY = .Y - Actors(.ParentIndex).Y
                .FollowFacing = Actors(.ParentIndex).Facing
                .OwnFacing = .Facing
                walk = i
                n = 0
                Do While Actors(walk).ParentIndex > 0 And n <= ActorCount
                    walk = Actors(walk).ParentIndex
                    n = n + 1
                Loop
                ' Insertion by depth keeps table order among equals.
                k = followCount + 1
                Do While k > 1
                    If depth(k - 1) <= n Then Exit Do
                    followOrder(k) = followOrder(k - 1)
                    depth(k) = depth(k - 1)
                    k = k - 1
                Loop
                followOrder(k) = i
                depth(k) = n
                followCount = followCount + 1
            End If
        End With
    Next
End Sub

' Each follower to its parent's position plus its offset, mirrored when the parent faces the
' other way from when the offset was taken.
Public Sub FollowParents()
    Dim k As Long, i As Long, p As Long, sign As Long
    For k = 1 To followCount
        i = followOrder(k)
        If Actors(i).Alive Then
            p = Actors(i).ParentIndex
            sign = IIf(Actors(p).Facing = Actors(i).FollowFacing, 1, -1)
            Actors(i).X = Actors(p).X + sign * Actors(i).FollowDX
            Actors(i).Y = Actors(p).Y + Actors(i).FollowDY
            Actors(i).Facing = sign * Actors(i).OwnFacing
            Actors(i).FlipX = (Actors(i).Facing < 0)
        End If
    Next
End Sub

' A follower moved by a rule keeps its new offset from then on.
Public Sub Refollow(ByVal i As Long)
    Dim p As Long, sign As Long
    If Not Actors(i).Follows Then Exit Sub
    p = Actors(i).ParentIndex
    sign = IIf(Actors(p).Facing = Actors(i).FollowFacing, 1, -1)
    Actors(i).FollowDX = sign * (Actors(i).X - Actors(p).X)
    Actors(i).FollowDY = Actors(i).Y - Actors(p).Y
End Sub

' Per-actor clocks that run in every mode, in real step time.
Public Sub StepActorClocks(ByVal dt As Double)
    Dim i As Long
    For i = 1 To ActorCount
        If Actors(i).InvincibleLeft > 0 Then
            Actors(i).InvincibleLeft = Actors(i).InvincibleLeft - dt * 1000
            If Actors(i).InvincibleLeft < 0.000001 Then Actors(i).InvincibleLeft = 0
        End If
        If Actors(i).BlinkLeft > 0 Then
            Actors(i).BlinkLeft = Actors(i).BlinkLeft - dt * 1000
            If Actors(i).BlinkLeft < 0.000001 Then Actors(i).BlinkLeft = 0
        End If
    Next
End Sub

Private Function NewActor() As Long
    ActorCount = ActorCount + 1
    If ActorCount > UBound(Actors) Then ReDim Preserve Actors(1 To 2 * UBound(Actors))
    NewActor = ActorCount
End Function

' True if the actor and every ancestor have Active set and none of them was destroyed.
Public Function ChainActive(ByVal i As Long) As Boolean
    Dim walk As Long, hops As Long
    walk = i
    Do While walk > 0 And hops <= ActorCount
        If Not Actors(walk).ActiveSelf Or Actors(walk).Destroyed Then Exit Function
        walk = Actors(walk).ParentIndex
        hops = hops + 1
    Loop
    ChainActive = True
End Function

' Fill slot n from a Hierarchy row, or from the prefab alone for a Spawn slot (row Nothing).
' Values follow Schema default, prefab, then the object's overrides.
Public Sub FillActor(ByVal n As Long, ByVal id As String, ByVal prefab As String, ByVal row As Object)
    Dim blank As ActorState, ownOrder As Boolean
    Actors(n) = blank
    With Actors(n)
        .ID = id
        .Prefab = prefab
        .ActiveSelf = True
        If Not row Is Nothing Then .Tag = CStr(row("Tag"))
        If Len(.Tag) = 0 And Len(prefab) > 0 Then .Tag = PrefabTypes(prefab)("Tag")
        ' An explicit 0 in Hierarchy wins over the prefab; only a blank falls back to it.
        If Not row Is Nothing Then
            If Not IsEmpty(row("SortOrder")) Then
                .SortOrder = row("SortOrder")
                ownOrder = True
            End If
        End If
        If Not ownOrder And Len(prefab) > 0 Then
            If Not IsEmpty(PrefabTypes(prefab)("SortOrder")) Then .SortOrder = PrefabTypes(prefab)("SortOrder")
        End If
        If Not row Is Nothing Then
            .X = row("X")
            .Y = row("Y")
        End If
        .HasBody = HasComponent(id, prefab, "Body")
        If .HasBody Then
            .BodyKind = IndexOf(ComponentValue(id, prefab, "Body.Type"), "Static|Dynamic|Kinematic|Trigger")
            .BW = ComponentValue(id, prefab, "Body.W")
            .BH = ComponentValue(id, prefab, "Body.H")
            .VX = ComponentValue(id, prefab, "Body.VX")
            .VY = ComponentValue(id, prefab, "Body.VY")
            .GravityScale = ComponentValue(id, prefab, "Body.GravityScale")
            .Drag = ComponentValue(id, prefab, "Body.Drag")
            .Bounce = ComponentValue(id, prefab, "Body.Bounce")
            .Bounds = IndexOf(ComponentValue(id, prefab, "Body.Bounds"), "None|Clamp|Bounce|Destroy")
            .Ignore = Trim$(CStr(ComponentValue(id, prefab, "Body.Ignore")))
            If Len(.Ignore) > 0 Then .Ignore = " " & .Ignore & " "
            .OneWay = ComponentValue(id, prefab, "Body.OneWay")
        End If
        .HasSprite = HasComponent(id, prefab, "Sprite")
        If .HasSprite Then
            .SpriteID = ComponentValue(id, prefab, "Sprite.SpriteID")
            .SW = ComponentValue(id, prefab, "Sprite.W")
            .SH = ComponentValue(id, prefab, "Sprite.H")
            .FlipX = ComponentValue(id, prefab, "Sprite.FlipX")
            .OffsetX = ComponentValue(id, prefab, "Sprite.OffsetX")
            .OffsetY = ComponentValue(id, prefab, "Sprite.OffsetY")
            .Angle = NormalAngle(ComponentValue(id, prefab, "Sprite.Angle"))
            .Spin = ComponentValue(id, prefab, "Sprite.Spin")
            .Opacity = ComponentValue(id, prefab, "Sprite.Opacity")
            .ScaleX = 1
            .ScaleY = 1
            If HasComponent(id, prefab, "Animator") Then
                .AnimID = CStr(ComponentValue(id, prefab, "Animator.AnimID"))
                If Len(.AnimID) > 0 Then
                    .AnimFrame = 1
                    .SpriteID = AnimClips(.AnimID)(1)("SpriteID")
                End If
            End If
        End If
        .Facing = IIf(.FlipX, -1, 1)
        .HomeX = .X
        If HasComponent(id, prefab, "Camera") Then
            .LeadX = ComponentValue(id, prefab, "Camera.LeadX")
            .DeadW = ComponentValue(id, prefab, "Camera.DeadW")
            .DeadH = ComponentValue(id, prefab, "Camera.DeadH")
        End If
        If HasComponent(id, prefab, "Controller") Then
            .Control = IndexOf(ComponentValue(id, prefab, "Controller.Type"), ControlTypes)
            .Speed = ComponentValue(id, prefab, "Controller.Speed")
            .JumpSpeed = ComponentValue(id, prefab, "Controller.JumpSpeed")
            .Range = ComponentValue(id, prefab, "Controller.Range")
            .TargetTag = CStr(ComponentValue(id, prefab, "Controller.TargetTag"))
            .LifetimeMs = ComponentValue(id, prefab, "Controller.LifetimeMs")
            .CoyoteMs = ComponentValue(id, prefab, "Controller.CoyoteMs")
            .NoCoyote = True
            .BufferMs = ComponentValue(id, prefab, "Controller.BufferMs")
            .NoGravity = (.Control = ControlTopDown Or .Control = ControlPaddle Or .Control = ControlProjectile)
        End If
        .HasHealth = HasComponent(id, prefab, "Health")
        If .HasHealth Then
            .HP = ComponentValue(id, prefab, "Health.HP")
            .MaxHP = ComponentValue(id, prefab, "Health.MaxHP")
            If .MaxHP <= 0 Then .MaxHP = .HP
            .InvincibleMs = ComponentValue(id, prefab, "Health.InvincibleMs")
        End If
        Set .Locals = NewLocals()
        Set .Timers = Dict()
    End With
End Sub

Private Function IndexOf(ByVal value As String, ByVal options As String) As Long
    Dim items As Variant, i As Long
    items = Split(options, "|")
    For i = 0 To UBound(items)
        If items(i) = value Then
            IndexOf = i
            Exit Function
        End If
    Next
    Require False, value & " は " & options & " のいずれかです"
End Function

' Park-Miller minimal standard generator: exact in Double arithmetic, never 0 for a seed
' in 1 to 2^31 - 2. Returns a value in [0, 1).
Public Function NextRandom() As Double
    Dim product As Double
    If randomState < 1 Then randomState = 1
    product = randomState * 16807#
    randomState = product - Int(product / 2147483647#) * 2147483647#
    ' The division can round across an integer; fold the remainder back into range.
    If randomState < 0 Then randomState = randomState + 2147483647#
    If randomState >= 2147483647# Then randomState = randomState - 2147483647#
    NextRandom = (randomState - 1) / 2147483646#
End Function

' --- Save and load (docs/段階10計画.md section 4.2) ---------------------------------------------

' What a save keeps of a placed actor: field -> value.
Public Function ActorSnapshot(ByVal i As Long) As Object
    Dim d As Object, key As Variant
    Set d = Dict()
    With Actors(i)
        d.Add "Gone", .Destroyed Or .Pending
        d.Add "Active", .ActiveSelf
        d.Add "X", .X
        d.Add "Y", .Y
        d.Add "VX", .VX
        d.Add "VY", .VY
        d.Add "Facing", CDbl(.Facing)
        If .HasHealth Then d.Add "HP", .HP
        For Each key In .Locals.Keys
            d.Add "Var." & key, .Locals(key)
        Next
    End With
    Set ActorSnapshot = d
End Function

' A saved actor back over the one ResetWorld made. A field of another type is left alone.
Public Sub RestoreActor(ByVal i As Long, ByVal d As Object)
    Dim key As Variant, name As String
    With Actors(i)
        If IsKind(d, "Gone", vbBoolean) Then
            If d("Gone") Then .Destroyed = True
        End If
        If IsKind(d, "Active", vbBoolean) Then .ActiveSelf = d("Active")
        If IsKind(d, "X", vbDouble) Then .X = d("X")
        If IsKind(d, "Y", vbDouble) Then .Y = d("Y")
        If IsKind(d, "VX", vbDouble) Then .VX = d("VX")
        If IsKind(d, "VY", vbDouble) Then .VY = d("VY")
        If IsKind(d, "Facing", vbDouble) Then
            .Facing = IIf(d("Facing") < 0, -1, 1)
            .FlipX = (.Facing < 0)
        End If
        If .HasHealth And IsKind(d, "HP", vbDouble) Then .HP = d("HP")
        For Each key In d.Keys
            If Left$(key, 4) = "Var." Then
                name = Mid$(key, 5)
                If .Locals.Exists(name) Then
                    If VarType(.Locals(name)) = VarType(d(key)) Then
                        .Locals(name) = d(key)
                    ElseIf VarType(.Locals(name)) = vbString And IsEmpty(d(key)) Then
                        .Locals(name) = ""
                    End If
                End If
            End If
        Next
    End With
End Sub

Private Function IsKind(ByVal d As Object, ByVal key As String, ByVal kind As VbVarType) As Boolean
    If d.Exists(key) Then IsKind = (VarType(d(key)) = kind)
End Function

' After every saved actor is back: who is live follows Active and the removals, as at a start.
Public Sub SettleRestored()
    Dim i As Long
    For i = 1 To ActorCount
        If Not Actors(i).Pooled Then
            If Actors(i).Destroyed Then
                Actors(i).Alive = False
            Else
                Actors(i).Alive = ChainActive(i)
            End If
        End If
    Next
    ' A follower moved by a rule before the save keeps that offset, as after MoveTo.
    For i = 1 To ActorCount
        If Not Actors(i).Pooled Then Refollow i
    Next
End Sub

' For tests: the state of one actor.
Public Function ActorValue(ByVal id As String, ByVal field As String) As Variant
    Dim i As Long
    Require Not ActorIndex Is Nothing, "プレイしたシーンがありません"
    Require ActorIndex.Exists(id), id & " はこのシーンにいません"
    i = ActorIndex(id)
    Select Case field
        Case "X": ActorValue = Actors(i).X
        Case "Y": ActorValue = Actors(i).Y
        Case "VX": ActorValue = Actors(i).VX
        Case "VY": ActorValue = Actors(i).VY
        Case "Grounded": ActorValue = Actors(i).Grounded
        Case "Alive": ActorValue = Actors(i).Alive
        Case "FlipX": ActorValue = Actors(i).FlipX
        Case "HP": ActorValue = Actors(i).HP
        Case "MaxHP": ActorValue = Actors(i).MaxHP
        Case "Invincible": ActorValue = (Actors(i).InvincibleLeft > 0)
        Case "Dropping": ActorValue = Actors(i).Dropping
        Case "Facing": ActorValue = Actors(i).Facing
        Case "DestroyedAt": ActorValue = Actors(i).DestroyedAt
        Case "Tag": ActorValue = Actors(i).Tag
        Case "SpriteID": ActorValue = Actors(i).SpriteID
        Case "AnimID": ActorValue = Actors(i).AnimID
        Case "AnimFrame": ActorValue = Actors(i).AnimFrame
        Case "Angle": ActorValue = Actors(i).Angle
        Case "Opacity": ActorValue = Actors(i).Opacity
        Case "ScaleX": ActorValue = Actors(i).ScaleX
        Case "ScaleY": ActorValue = Actors(i).ScaleY
        Case "Blinking": ActorValue = (Actors(i).BlinkLeft > 0)
        Case Else: Require False, field & " は読めません"
    End Select
End Function

Private Sub LoadTileGrid(ByVal sceneID As String)
    Dim grid As Variant, c As Long, r As Long
    HasTiles = SceneMaps.Exists(sceneID)
    HasTileTags = False
    If Not HasTiles Then Exit Sub
    grid = SceneMaps(sceneID)
    ReDim TileSolid(1 To WorldW, 1 To WorldH)
    ReDim TileTags(1 To WorldW, 1 To WorldH)
    For r = 1 To WorldH
        For c = 1 To WorldW
            If Len(grid(r, c)) > 0 Then
                TileSolid(c, r) = TileKinds(grid(r, c))("Solid")
                TileTags(c, r) = CStr(TileKinds(grid(r, c))("Tag"))
                If Len(TileTags(c, r)) > 0 Then HasTileTags = True
            End If
        Next
    Next
End Sub

' The Tag of the tile at (c, r), "" for none or outside the map.
Public Function TileTagAt(ByVal c As Long, ByVal r As Long) As String
    If Not HasTileTags Then Exit Function
    If c < 1 Or r < 1 Or c > WorldW Or r > WorldH Then Exit Function
    TileTagAt = TileTags(c, r)
End Function

' True if the cell (c, r) holds a solid tile. Outside the map there are none.
Public Function SolidAt(ByVal c As Long, ByVal r As Long) As Boolean
    If Not HasTiles Then Exit Function
    If c < 1 Or r < 1 Or c > WorldW Or r > WorldH Then Exit Function
    SolidAt = TileSolid(c, r)
End Function

' --- Animation ---------------------------------------------------------------------------------

' Frames advance by the step length, so a Retry shows the same picture at the same step.
' A one-shot clip stops on its last frame once that frame's time is up and is listed in
' AnimEnded for OnAnimEnd. Spin turns the picture here too.
Public Sub AdvanceAnimations(ByVal dt As Double)
    Dim i As Long, clip As Collection
    Set AnimEnded = New Collection
    For i = 1 To ActorCount
        If Actors(i).Alive And Actors(i).Spin <> 0 Then Actors(i).Angle = NormalAngle(Actors(i).Angle + Actors(i).Spin * dt)
        If Actors(i).Alive And Len(Actors(i).AnimID) > 0 And Actors(i).AnimMode <> AnimHeld Then
            Set clip = AnimClips(Actors(i).AnimID)
            With Actors(i)
                .AnimMs = .AnimMs + dt * 1000
                Do While .AnimMs >= clip(.AnimFrame)("DurationMs") - 0.000001
                    If .AnimMode = AnimOnce And .AnimFrame = clip.Count Then
                        .AnimMs = clip(.AnimFrame)("DurationMs")
                        .AnimMode = AnimHeld
                        AnimEnded.Add i & "|" & .AnimID
                        Exit Do
                    End If
                    .AnimMs = .AnimMs - clip(.AnimFrame)("DurationMs")
                    .AnimFrame = .AnimFrame Mod clip.Count + 1
                Loop
                .SpriteID = clip(.AnimFrame)("SpriteID")
            End With
        End If
    Next
End Sub

' The same clip keeps playing; another one starts from its first frame.
Public Sub PlayAnimation(ByVal i As Long, ByVal animID As String)
    If Not Actors(i).HasSprite Then Exit Sub
    If Actors(i).AnimID = animID And Actors(i).AnimMode = AnimLoop Then Exit Sub
    StartClip i, animID, AnimLoop
End Sub

' Once from the first frame, even if the clip is the one playing.
Public Sub PlayAnimationOnce(ByVal i As Long, ByVal animID As String)
    If Not Actors(i).HasSprite Then Exit Sub
    StartClip i, animID, AnimOnce
End Sub

Private Sub StartClip(ByVal i As Long, ByVal animID As String, ByVal mode As Long)
    Actors(i).AnimID = animID
    Actors(i).AnimMode = mode
    Actors(i).AnimFrame = 1
    Actors(i).AnimMs = 0
    Actors(i).SpriteID = AnimClips(animID)(1)("SpriteID")
End Sub

Public Sub ShowSprite(ByVal i As Long, ByVal spriteID As String)
    If Not Actors(i).HasSprite Then Exit Sub
    Actors(i).AnimID = ""
    Actors(i).AnimMode = AnimLoop
    Actors(i).SpriteID = spriteID
End Sub

Public Function NormalAngle(ByVal degrees As Double) As Double
    NormalAngle = degrees - 360 * Int(degrees / 360)
    If NormalAngle >= 360 Then NormalAngle = 0
End Function

' --- Floating text, particles and the fade -------------------------------------------------------

' Before OnStart, like the shake.
Public Sub ResetEffects()
    Dim k As Long, noPop As PopState, noSpark As SparkState
    For k = 1 To PopSlots
        Pops(k) = noPop
    Next
    For k = 1 To SparkSlots
        Sparks(k) = noSpark
    Next
    popNext = 1
    sparkNext = 1
    FadeLevel = 0
    fadeGoal = 0
    fadeRate = 0
    Set AnimEnded = New Collection
End Sub

Public Sub AddPop(ByVal text As String, ByVal x As Double, ByVal y As Double)
    With Pops(popNext)
        .Live = True
        .Text = text
        .X = x
        .Y = y
        .AgeMs = 0
    End With
    popNext = popNext Mod PopSlots + 1
End Sub

' count particles from (x, y), each in a random direction at half to full speed.
Public Sub AddBurst(ByVal spriteID As String, ByVal x As Double, ByVal y As Double, ByVal count As Long, ByVal speed As Double)
    Const TwoPi As Double = 6.28318530717959
    Dim k As Long, angle As Double, v As Double
    For k = 1 To count
        angle = NextRandom() * TwoPi
        v = speed * (0.5 + NextRandom() / 2)
        With Sparks(sparkNext)
            .Live = True
            .SpriteID = spriteID
            .X = x
            .Y = y
            .VX = v * Cos(angle)
            .VY = v * Sin(angle)
            .AgeMs = 0
        End With
        sparkNext = sparkNext Mod SparkSlots + 1
    Next
End Sub

' FadeOut covers the view from where it is, in ms whatever is left; FadeIn starts black.
Public Sub StartFade(ByVal toBlack As Boolean, ByVal ms As Double)
    If toBlack Then
        fadeGoal = 1
    Else
        FadeLevel = 1
        fadeGoal = 0
    End If
    fadeRate = Abs(fadeGoal - FadeLevel) / ms
End Sub

' Time passes for text, particles and the fade with the animations, at the start of a step.
Public Sub StepEffects(ByVal dt As Double)
    Dim k As Long, ms As Double
    ms = dt * 1000
    For k = 1 To PopSlots
        If Pops(k).Live Then
            Pops(k).AgeMs = Pops(k).AgeMs + ms
            If Pops(k).AgeMs >= PopMs - 0.000001 Then Pops(k).Live = False
        End If
    Next
    For k = 1 To SparkSlots
        With Sparks(k)
            If .Live Then
                .AgeMs = .AgeMs + ms
                If .AgeMs >= SparkMs - 0.000001 Then
                    .Live = False
                Else
                    .X = .X + .VX * dt
                    .Y = .Y + .VY * dt
                End If
            End If
        End With
    Next
    If FadeLevel < fadeGoal Then
        FadeLevel = FadeLevel + fadeRate * ms
        If FadeLevel > fadeGoal - 0.000001 Then FadeLevel = fadeGoal
    ElseIf FadeLevel > fadeGoal Then
        FadeLevel = FadeLevel - fadeRate * ms
        If FadeLevel < fadeGoal + 0.000001 Then FadeLevel = fadeGoal
    End If
End Sub

' Where a pop is drawn: it rises PopRise cells over its life.
Public Function PopY(ByVal k As Long) As Double
    PopY = Pops(k).Y - PopRise * Pops(k).AgeMs / PopMs
End Function

' For tests: the live pops as "text@x,y" and the live particles as "x,y", joined by "|", in slot
' order, rounded to 3 places.
Public Function PopsShown() As String
    Dim k As Long
    For k = 1 To PopSlots
        If Pops(k).Live Then PopsShown = PopsShown & IIf(Len(PopsShown) > 0, "|", "") & Pops(k).Text & "@" & Round(Pops(k).X, 3) & "," & Round(PopY(k), 3)
    Next
End Function

Public Function SparksShown() As String
    Dim k As Long
    For k = 1 To SparkSlots
        If Sparks(k).Live Then SparksShown = SparksShown & IIf(Len(SparksShown) > 0, "|", "") & Round(Sparks(k).X, 3) & "," & Round(Sparks(k).Y, 3)
    Next
End Function

Public Function CurrentFade() As Double
    CurrentFade = FadeLevel
End Function

' --- Camera ------------------------------------------------------------------------------------

' Called by BeginRun before OnStart, so SetCameraTarget there holds: the target of the scene.
Public Sub ResetCamera(ByVal sceneID As String)
    Dim s As Object
    Set s = Scenes(sceneID)
    viewCols = s("ViewW")
    viewRows = s("ViewH")
    camTarget = 0
    If s("CameraMode") = "Follow" Then camTarget = ActorIndex(CStr(s("CameraTarget")))
    CamLeft = 0.5
    CamTop = 0.5
End Sub

' After OnStart: the camera starts where it is headed, with the target's focus in the middle.
Public Sub SnapCamera()
    Dim l As Double, t As Double
    If DesiredCamera(l, t, True) Then
        CamLeft = l
        CamTop = t
    End If
End Sub

' SetCameraTarget: follow this actor from now on, in a Fixed scene too.
Public Sub FollowActor(ByVal i As Long)
    camTarget = i
End Sub

' A target removed is let go, so a later Spawn into its slot is not followed.
Public Sub UntrackCamera(ByVal i As Long)
    If camTarget = i Then camTarget = 0
End Sub

' The focus is the target's X shifted by LeadX the way it faces. While it stays in the box of
' DeadW by DeadH around the view's center the camera stays; once out, the camera heads to
' where the box's edge meets it. Never past the edges of the world. False without a live target.
Private Function DesiredCamera(ByRef l As Double, ByRef t As Double, Optional ByVal centered As Boolean) As Boolean
    Dim fx As Double, fy As Double, cx As Double, cy As Double
    If camTarget = 0 Then Exit Function
    If Not Actors(camTarget).Alive Then Exit Function
    With Actors(camTarget)
        fx = .X + .Facing * .LeadX
        fy = .Y
        If centered Then
            cx = fx
            cy = fy
        Else
            cx = Toward(CamLeft + viewCols / 2, fx, .DeadW / 2)
            cy = Toward(CamTop + viewRows / 2, fy, .DeadH / 2)
        End If
    End With
    l = Within(cx - viewCols / 2, 0.5, WorldW + 0.5 - viewCols)
    t = Within(cy - viewRows / 2, 0.5, WorldH + 0.5 - viewRows)
    DesiredCamera = True
End Function

' The center moved just enough to have focus within half of it.
Private Function Toward(ByVal center As Double, ByVal focus As Double, ByVal half As Double) As Double
    Toward = center
    If focus > center + half Then
        Toward = focus - half
    ElseIf focus < center - half Then
        Toward = focus + half
    End If
End Function

Private Function Within(ByVal v As Double, ByVal low As Double, ByVal high As Double) As Double
    Within = v
    If Within > high Then Within = high
    If Within < low Then Within = low
End Function

' Each step the camera covers a fifth of the way to its goal and snaps on when close.
Public Sub StepCamera()
    Dim l As Double, t As Double
    If Not DesiredCamera(l, t) Then Exit Sub
    CamLeft = Approach(CamLeft, l)
    CamTop = Approach(CamTop, t)
End Sub

Private Function Approach(ByVal current As Double, ByVal goal As Double) As Double
    If Abs(goal - current) < CameraSnap Then Approach = goal Else Approach = current + (goal - current) * CameraEase
End Function

' Before OnStart, so a shake started there is kept.
Public Sub ResetShake()
    shakeMs = 0
    shakeX = 0
    shakeY = 0
End Sub

Public Sub StartShake(ByVal ms As Double, ByVal ampX As Double, ByVal ampY As Double)
    shakeMs = ms
    shakeAmpX = ampX
    shakeAmpY = ampY
End Sub

' A fresh random offset every step while shaking, drawn from the scene's seeded sequence.
' It runs at the start of a step, so a shake of 200 ms started in any event of step k is
' drawn in steps k+1 to k+10.
Public Sub StepShake(ByVal dt As Double)
    If shakeMs <= 0.000001 Then
        shakeMs = 0
        shakeX = 0
        shakeY = 0
        Exit Sub
    End If
    shakeX = (NextRandom() * 2 - 1) * shakeAmpX
    shakeY = (NextRandom() * 2 - 1) * shakeAmpY
    shakeMs = shakeMs - dt * 1000
End Sub

' Where the view is drawn from. Tiles move in whole cells, so with tiles the edge is rounded
' to a cell boundary and actors are drawn against the same edge.
Public Function DrawLeft() As Double
    DrawLeft = CamLeft + shakeX
    If HasTiles Then DrawLeft = 0.5 + Int(DrawLeft)
End Function

Public Function DrawTop() As Double
    DrawTop = CamTop + shakeY
    If HasTiles Then DrawTop = 0.5 + Int(DrawTop)
End Function

' For tests.
Public Function CameraValue(ByVal field As String) As Double
    Select Case field
        Case "Left": CameraValue = CamLeft
        Case "Top": CameraValue = CamTop
        Case "DrawLeft": CameraValue = DrawLeft()
        Case "DrawTop": CameraValue = DrawTop()
        Case Else: Require False, field & " は読めません"
    End Select
End Function

' For tests: the ID names a live actor of the running scene.
Public Function HasActor(ByVal id As String) As Boolean
    If ActorIndex Is Nothing Then Exit Function
    If Not ActorIndex.Exists(id) Then Exit Function
    HasActor = Actors(ActorIndex(id)).Alive
End Function

Public Function RandomSample() As Double
    RandomSample = NextRandom()
End Function
