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
    HasSprite As Boolean
    SpriteID As String
    SW As Double
    SH As Double
    FlipX As Boolean
    SortOrder As Long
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
    ' Rules
    HasHealth As Boolean
    HP As Double
    Pending As Boolean      ' Destroy reserved; gone at the next commit
    Destroyed As Boolean
    DestroyedAt As Long     ' the step it was removed in, for tests
    ActiveSelf As Boolean   ' its own Active column; Alive also needs every ancestor active
    ParentIndex As Long
    Prefab As String
    Pooled As Boolean       ' a Spawn slot; free while not Alive
    Spawning As Boolean     ' Spawn reserved; live from the next commit
End Type

Public Actors() As ActorState
Public ActorCount As Long
Public ActorIndex As Object        ' ID -> index into Actors
Public WorldW As Double, WorldH As Double, Gravity As Double
Private randomState As Double

Public Sub ResetWorld(ByVal sceneID As String)
    Dim s As Object, key As Variant, i As Long, k As Long, n As Long
    Set s = Scenes(sceneID)
    WorldW = s("WorldW")
    WorldH = s("WorldH")
    Gravity = s("Gravity")
    randomState = s("Seed")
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
        End If
        .HasSprite = HasComponent(id, prefab, "Sprite")
        If .HasSprite Then
            .SpriteID = ComponentValue(id, prefab, "Sprite.SpriteID")
            .SW = ComponentValue(id, prefab, "Sprite.W")
            .SH = ComponentValue(id, prefab, "Sprite.H")
            .FlipX = ComponentValue(id, prefab, "Sprite.FlipX")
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
            .NoGravity = (.Control = ControlTopDown Or .Control = ControlPaddle Or .Control = ControlProjectile)
        End If
        .HasHealth = HasComponent(id, prefab, "Health")
        If .HasHealth Then .HP = ComponentValue(id, prefab, "Health.HP")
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
        Case "DestroyedAt": ActorValue = Actors(i).DestroyedAt
        Case "Tag": ActorValue = Actors(i).Tag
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
