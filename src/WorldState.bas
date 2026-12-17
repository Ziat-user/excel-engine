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
End Type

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
Private follow As Boolean, camTarget As Long, viewCols As Long, viewRows As Long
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
Public Sub AdvanceAnimations(ByVal dt As Double)
    Dim i As Long, clip As Collection
    For i = 1 To ActorCount
        If Actors(i).Alive And Len(Actors(i).AnimID) > 0 Then
            Set clip = AnimClips(Actors(i).AnimID)
            With Actors(i)
                .AnimMs = .AnimMs + dt * 1000
                Do While .AnimMs >= clip(.AnimFrame)("DurationMs") - 0.000001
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
    If Actors(i).AnimID = animID Then Exit Sub
    Actors(i).AnimID = animID
    Actors(i).AnimFrame = 1
    Actors(i).AnimMs = 0
    Actors(i).SpriteID = AnimClips(animID)(1)("SpriteID")
End Sub

Public Sub ShowSprite(ByVal i As Long, ByVal spriteID As String)
    If Not Actors(i).HasSprite Then Exit Sub
    Actors(i).AnimID = ""
    Actors(i).SpriteID = spriteID
End Sub

' --- Camera ------------------------------------------------------------------------------------

' Called by BeginRun after OnStart: a Follow camera starts on its target.
Public Sub ResetCamera(ByVal sceneID As String)
    Dim s As Object, l As Double, t As Double
    Set s = Scenes(sceneID)
    viewCols = s("ViewW")
    viewRows = s("ViewH")
    follow = (s("CameraMode") = "Follow")
    camTarget = 0
    If follow Then camTarget = ActorIndex(CStr(s("CameraTarget")))
    CamLeft = 0.5
    CamTop = 0.5
    If DesiredCamera(l, t) Then
        CamLeft = l
        CamTop = t
    End If
End Sub

' Centered on the target, but never past the edges of the world. False without a live target.
Private Function DesiredCamera(ByRef l As Double, ByRef t As Double) As Boolean
    If camTarget = 0 Then Exit Function
    If Not Actors(camTarget).Alive Then Exit Function
    l = Within(Actors(camTarget).X - viewCols / 2, 0.5, WorldW + 0.5 - viewCols)
    t = Within(Actors(camTarget).Y - viewRows / 2, 0.5, WorldH + 0.5 - viewRows)
    DesiredCamera = True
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
