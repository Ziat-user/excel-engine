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
End Type

Public Actors() As ActorState
Public ActorCount As Long
Public ActorIndex As Object        ' ID -> index into Actors
Public WorldW As Double, WorldH As Double, Gravity As Double
Private randomState As Double

Public Sub ResetWorld(ByVal sceneID As String)
    Dim s As Object, key As Variant
    Set s = Scenes(sceneID)
    WorldW = s("WorldW")
    WorldH = s("WorldH")
    Gravity = s("Gravity")
    randomState = s("Seed")
    ActorCount = 0
    ReDim Actors(1 To 16)
    Set ActorIndex = Dict()
    ' Objects keep table order, which fixes the order of every later update.
    For Each key In Objects.Keys
        If Objects(key)("SceneID") = sceneID Then
            If ObjectActive(CStr(key)) Then AddActor Objects(key)
        End If
    Next
    PreparePhysics
End Sub

Private Sub AddActor(ByVal row As Object)
    Dim id As String, prefab As String, n As Long
    id = row("ID")
    prefab = CStr(row("PrefabID"))
    ActorCount = ActorCount + 1
    n = ActorCount
    If n > UBound(Actors) Then ReDim Preserve Actors(1 To 2 * UBound(Actors))
    With Actors(n)
        .ID = id
        .Tag = CStr(row("Tag"))
        If Len(.Tag) = 0 And Len(prefab) > 0 Then .Tag = PrefabTypes(prefab)("Tag")
        .SortOrder = 0
        If Not IsEmpty(row("SortOrder")) Then
            .SortOrder = row("SortOrder")
        ElseIf Len(prefab) > 0 Then
            If Not IsEmpty(PrefabTypes(prefab)("SortOrder")) Then .SortOrder = PrefabTypes(prefab)("SortOrder")
        End If
        .Alive = True
        .X = row("X")
        .Y = row("Y")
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
    End With
    ActorIndex.Add id, n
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
        Case Else: Require False, field & " は読めません"
    End Select
End Function

Public Function RandomSample() As Double
    RandomSample = NextRandom()
End Function
