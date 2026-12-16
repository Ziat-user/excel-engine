Option Explicit
Option Compare Binary

' LoadProject reads every definition table, validates it and fills these dictionaries.
' The runtime reads them and never writes back. Rows keep their "@" cell addresses.
Public Scenes As Object            ' SceneID -> row
Public Sprites As Object           ' SpriteID -> row
Public AudioClips As Object        ' AudioID -> row
Public TileKinds As Object         ' TileCode -> row
Public AnimClips As Object         ' AnimID -> Collection of frame rows in FrameIndex order
Public Schema As Object            ' "Component.Property" -> row
Public PrefabTypes As Object       ' PrefabID -> row
Public PrefabDefaults As Object    ' PrefabID -> Dictionary("Component.Property" -> value)
Public Objects As Object           ' ObjectID -> row
Public ObjectOverrides As Object   ' ObjectID -> Dictionary("Component.Property" -> value)
Public Variables As Object         ' Name -> row
Public SceneLabels As Object       ' SceneID -> row
Public HudSlots As Object          ' SceneID -> Collection of rows
Public DialogueLines As Object     ' LineID -> row
Public DialogueChoices As Object   ' LineID -> Collection of rows
Public KeyBindings As Object       ' SceneID -> Dictionary(Key -> Action)
Public Rules As Object             ' RuleID -> Collection of rows in Order order
Public RuleConditions As Object    ' RuleID -> Collection of rows
' False from the start of LoadProject until every table has passed. The dictionaries are
' filled one table at a time, so after a failure they mix old and new definitions.
Public ProjectReady As Boolean

Public Const Modes As String = "Turn|Realtime"
Public Const CameraModes As String = "Fixed|Follow"
Public Const ShapeKinds As String = "Rect|RoundedRect|Oval|Triangle"
Public Const AudioKinds As String = "BGM|SE"
Public Const VariableTypes As String = "Number|Text|Bool"
Public Const Scopes As String = "Game|Scene"
Public Const Operators As String = "EQ|NE|LT|LE|GT|GE"
Public Const RuleEvents As String = "OnStart|OnAfterUpdate|OnTurn|OnActionDown|OnActionHeld|OnCollisionEnter|OnTriggerEnter|OnInteract|OnChoice|OnTimer|OnDestroy"
Public Const RuleActions As String = "SetVariable|AddVariable|SetFlag|ClearFlag|SetVelocity|AddVelocity|MoveTo|Jump|Spawn|Destroy|SetActive|Damage|PlaySE|PlayBGM|StopBGM|PlayAnim|SetSprite|CameraShake|ShowText|ShowDialogue|SetTimer|LoadScene|Win|GameOver"
' Stage 1 measured 50 FPS with 64 colliding bodies and 36 FPS with 128 (docs/v2実装計画.md 4.4).
Public Const MaxObjectsPerScene As Long = 128
Private Const MaxViewW As Long = 64
Private Const MaxViewH As Long = 48

Public Sub LoadProject()
    ProjectReady = False
    FailAddress = ""
    LoadScenes
    LoadSprites
    LoadAudio
    LoadTiles
    LoadClips
    LoadSchema
    LoadPrefabTypes
    Set PrefabDefaults = LoadComponentValues("Prefabs", "Defaults", "PrefabID")
    LoadObjects
    Set ObjectOverrides = LoadComponentValues("Components", "Overrides", "ObjectID")
    CheckControllers
    LoadVariables
    LoadLabels
    LoadHud
    LoadDialogues
    LoadBindings
    LoadRules
    CheckSceneReferences
    ProjectReady = True
End Sub

' Effective component values: Schema default, then the prefab, then the object's override.
' An object has a component only if its prefab or its overrides name it.
Public Function HasComponent(ByVal objectID As String, ByVal prefabID As String, ByVal component As String) As Boolean
    HasComponent = NamesComponent(ObjectOverrides, objectID, component) Or NamesComponent(PrefabDefaults, prefabID, component)
End Function

Private Function NamesComponent(ByVal values As Object, ByVal owner As String, ByVal component As String) As Boolean
    Dim key As Variant
    If Len(owner) = 0 Then Exit Function
    If Not values.Exists(owner) Then Exit Function
    For Each key In values(owner).Keys
        If Left$(key, Len(component) + 1) = component & "." Then
            NamesComponent = True
            Exit Function
        End If
    Next
End Function

Public Function ComponentValue(ByVal objectID As String, ByVal prefabID As String, ByVal key As String) As Variant
    If Len(objectID) > 0 Then
        If ObjectOverrides.Exists(objectID) Then
            If ObjectOverrides(objectID).Exists(key) Then
                ComponentValue = ObjectOverrides(objectID)(key)
                Exit Function
            End If
        End If
    End If
    If Len(prefabID) > 0 Then
        If PrefabDefaults.Exists(prefabID) Then
            If PrefabDefaults(prefabID).Exists(key) Then
                ComponentValue = PrefabDefaults(prefabID)(key)
                Exit Function
            End If
        End If
    End If
    ComponentValue = Schema(key)("Default")
End Function

' An object is active only if it and every ancestor are.
Public Function ObjectActive(ByVal objectID As String) As Boolean
    Dim walk As String, hops As Long
    walk = objectID
    Do While Len(walk) > 0 And hops <= Objects.Count
        If Not Objects.Exists(walk) Then Exit Function
        If Not Objects(walk)("Active") Then Exit Function
        walk = CStr(Objects(walk)("ParentID"))
        hops = hops + 1
    Loop
    ObjectActive = True
End Function

Public Function ProjectSummary() As String
    ProjectSummary = "シーン " & Scenes.Count & " ・オブジェクト " & Objects.Count & " ・ルール " & Rules.Count
End Function

' The component properties this VBA implements: key -> Array(Type, Options).
Private Function KnownProperties() As Object
    Dim d As Object
    Set d = Dict()
    d.Add "Sprite.SpriteID", Array("SpriteID", "")
    d.Add "Sprite.W", Array("Number", "")
    d.Add "Sprite.H", Array("Number", "")
    d.Add "Sprite.FlipX", Array("Bool", "")
    d.Add "Body.Type", Array("Enum", "Static|Dynamic|Kinematic|Trigger")
    d.Add "Body.W", Array("Number", "")
    d.Add "Body.H", Array("Number", "")
    d.Add "Body.VX", Array("Number", "")
    d.Add "Body.VY", Array("Number", "")
    d.Add "Body.GravityScale", Array("Number", "")
    d.Add "Body.Drag", Array("Number", "")
    d.Add "Body.Bounce", Array("Number", "")
    d.Add "Body.Bounds", Array("Enum", "None|Clamp|Bounce|Destroy")
    d.Add "Controller.Type", Array("Enum", "None|Platformer|TopDown|GridTurn|Paddle|Patrol|Chase|Projectile")
    d.Add "Controller.Speed", Array("Number", "")
    d.Add "Controller.JumpSpeed", Array("Number", "")
    d.Add "Controller.Range", Array("Number", "")
    d.Add "Controller.TargetTag", Array("Tag", "")
    d.Add "Controller.LifetimeMs", Array("Integer", "")
    d.Add "Health.HP", Array("Integer", "")
    d.Add "Animator.AnimID", Array("AnimID", "")
    Set KnownProperties = d
End Function

Private Sub LoadScenes()
    Dim row As Object, id As String, folded As Object
    Set Scenes = Dict()
    Set folded = Dict()
    For Each row In RowsOf("Settings", "SceneSettings", "SceneID Mode WorldW WorldH ViewW ViewH CameraMode CameraTarget Gravity StepMs MaxSteps Seed BGM AudioEnabled BGRed BGGreen BGBlue")
        id = IdField(row, "SceneID")
        ' Home launcher shapes are looked up by name.
        ClaimID folded, row, "SceneID"
        ChoiceField row, "Mode", Modes
        NumberField row, "WorldW", 1, 256, True
        NumberField row, "WorldH", 1, 256, True
        NumberField row, "ViewW", 1, MaxViewW, True
        RequireAt row("ViewW") <= row("WorldW"), row, "ViewW", "ViewW は WorldW 以下にしてください"
        NumberField row, "ViewH", 1, MaxViewH, True
        RequireAt row("ViewH") <= row("WorldH"), row, "ViewH", "ViewH は WorldH 以下にしてください"
        ChoiceField row, "CameraMode", CameraModes
        IdField row, "CameraTarget", False
        RequireAt row("CameraMode") = "Fixed" Or Not IsEmpty(row("CameraTarget")), row, "CameraTarget", "CameraMode が Follow のときは追従する ObjectID を指定してください"
        NumberField row, "Gravity", -100, 100
        NumberField row, "StepMs", 10, 50, True
        NumberField row, "MaxSteps", 1, 12, True
        ' The Park-Miller generator works modulo 2^31 - 1 and never leaves the zero state.
        NumberField row, "Seed", 1, 2147483646, True
        IdField row, "BGM", False
        BoolField row, "AudioEnabled"
        RgbOf row, "BG"
        Scenes.Add id, row
    Next
    Require Scenes.Count > 0, "Settings の SceneSettings にシーンを 1 行以上登録してください"
End Sub

Private Sub LoadSprites()
    Dim row As Object, id As String, folded As Object
    Set Sprites = Dict()
    Set folded = Dict()
    For Each row In RowsOf("Assets", "Sprites", "SpriteID ImagePath Shape Red Green Blue Glyph")
        id = IdField(row, "SpriteID")
        ClaimID folded, row, "SpriteID"
        TextField row, "ImagePath"
        ChoiceField row, "Shape", ShapeKinds
        RgbOf row, ""
        RequireAt Len(TextField(row, "Glyph")) <= 1, row, "Glyph", "Glyph は 1 文字です"
        Sprites.Add id, row
    Next
End Sub

Private Sub LoadAudio()
    Dim row As Object, id As String, folded As Object
    Set AudioClips = Dict()
    Set folded = Dict()
    For Each row In RowsOf("Assets", "Audio", "AudioID Kind FilePath Volume Loop")
        id = IdField(row, "AudioID")
        ClaimID folded, row, "AudioID"
        ChoiceField row, "Kind", AudioKinds
        TextField row, "FilePath", True
        NumberField row, "Volume", 0, 100, True
        BoolField row, "Loop"
        AudioClips.Add id, row
    Next
End Sub

Private Sub LoadTiles()
    Dim row As Object, code As Variant
    Set TileKinds = Dict()
    For Each row In RowsOf("Assets", "Tiles", "TileCode Name Solid SpriteID Tag")
        code = TextField(row, "TileCode", True)
        RequireAt Len(code) = 1 And code <> " ", row, "TileCode", "TileCode は空白以外の 1 文字です"
        RequireAt Not TileKinds.Exists(code), row, "TileCode", "TileCode が重複しています"
        TextField row, "Name"
        BoolField row, "Solid"
        If Not IsEmpty(row("SpriteID")) Then RequireAt Sprites.Exists(row("SpriteID")), row, "SpriteID", "Assets の Sprites にない SpriteID です"
        IdField row, "Tag", False
        TileKinds.Add code, row
    Next
End Sub

Private Sub LoadClips()
    Dim row As Object, id As String, frames As Object, key As Variant, i As Long, ordered As Collection
    Set frames = Dict()
    For Each row In RowsOf("Animation", "Clips", "AnimID FrameIndex SpriteID DurationMs")
        id = IdField(row, "AnimID")
        NumberField row, "FrameIndex", 1, 1000, True
        RequireAt Sprites.Exists(row("SpriteID")), row, "SpriteID", "Assets の Sprites にない SpriteID です"
        NumberField row, "DurationMs", 10, 10000, True
        If Not frames.Exists(id) Then frames.Add id, Dict()
        RequireAt Not frames(id).Exists(row("FrameIndex")), row, "FrameIndex", "同じ AnimID の FrameIndex が重複しています"
        frames(id).Add row("FrameIndex"), row
    Next
    Set AnimClips = Dict()
    For Each key In frames.Keys
        Set ordered = New Collection
        For i = 1 To frames(key).Count
            ' Frames run 1, 2, 3 ... so a gap means a missing row.
            RequireAt frames(key).Exists(CDbl(i)), frames(key).Items()(0), "FrameIndex", key & " の FrameIndex " & i & " がありません（1 からの連番にしてください）"
            ordered.Add frames(key)(CDbl(i))
        Next
        AnimClips.Add key, ordered
    Next
End Sub

Private Sub LoadSchema()
    Dim known As Object, row As Object, key As Variant, spec As Variant, numeric As Boolean
    Set known = KnownProperties()
    Set Schema = Dict()
    For Each row In RowsOf("Components", "Schema", "Component Property Type Default Min Max Options Description")
        key = TextField(row, "Component", True) & "." & TextField(row, "Property", True)
        RequireAt known.Exists(key), row, "Property", key & " はエンジンが対応していない項目です"
        RequireAt Not Schema.Exists(key), row, "Property", key & " が重複しています"
        spec = known(key)
        RequireAt row("Type") = spec(0), row, "Type", key & " の Type は " & spec(0) & " です"
        RequireAt CStr(row("Options")) = spec(1), row, "Options", key & " の Options を変更しないでください"
        numeric = (spec(0) = "Number" Or spec(0) = "Integer")
        If numeric Then
            NumberField row, "Min", -1000000, 1000000, spec(0) = "Integer"
            NumberField row, "Max", -1000000, 1000000, spec(0) = "Integer"
            RequireAt row("Min") <= row("Max"), row, "Max", "Max は Min 以上にしてください"
            ' Physics strides by the thinnest body, so sizes keep a floor.
            If IsOneOf(key, "Body.W|Body.H|Sprite.W|Sprite.H") Then RequireAt row("Min") >= 0.05, row, "Min", key & " の Min は 0.05 以上にしてください"
            ' A bounce above 1 would speed a body up past the stride it was given.
            If key = "Body.Bounce" Then RequireAt row("Max") <= 1, row, "Max", key & " の Max は 1 以下にしてください"
        Else
            RequireAt IsEmpty(row("Min")), row, "Min", key & " に Min は指定できません"
            RequireAt IsEmpty(row("Max")), row, "Max", key & " に Max は指定できません"
        End If
        TextField row, "Description"
        Schema.Add key, row
        CheckValue key, row, "Default"
    Next
    For Each key In known.Keys
        Require Schema.Exists(key), "Components の Schema に " & key & " の行がありません"
    Next
End Sub

' Check a component value against its Schema row.
Private Sub CheckValue(ByVal key As String, ByVal row As Object, ByVal column As String)
    Dim spec As Object, v As Variant
    Set spec = Schema(key)
    v = row(column)
    Select Case spec("Type")
        Case "Number", "Integer"
            RequireAt VarType(v) = vbDouble, row, column, key & " は数値です"
            RequireAt v >= spec("Min") And v <= spec("Max"), row, column, key & " は " & spec("Min") & "～" & spec("Max") & " です"
            RequireAt spec("Type") = "Number" Or v = Fix(v), row, column, key & " は整数です"
        Case "Bool"
            RequireAt VarType(v) = vbBoolean, row, column, key & " は TRUE か FALSE です"
        Case "Text"
            RequireAt VarType(v) <> vbBoolean, row, column, key & " は文字列です"
        Case "Enum"
            RequireAt IsOneOf(v, spec("Options")), row, column, key & " は " & Replace(spec("Options"), "|", " / ") & " のいずれかです"
        Case "SpriteID"
            RequireAt Sprites.Exists(v), row, column, key & " は Assets の Sprites にある SpriteID です"
        Case "AnimID"
            RequireAt IsEmpty(v) Or AnimClips.Exists(v), row, column, key & " は Animation の Clips にある AnimID です"
        Case "Tag"
            RequireAt IsEmpty(v) Or IsIdentifier(v), row, column, key & " は英字で始まる半角英数字と _ で指定してください"
    End Select
End Sub

Private Sub LoadPrefabTypes()
    Dim row As Object, id As String, folded As Object
    Set PrefabTypes = Dict()
    Set folded = Dict()
    For Each row In RowsOf("Prefabs", "Types", "PrefabID Tag SortOrder PoolSize")
        id = IdField(row, "PrefabID")
        ClaimID folded, row, "PrefabID"
        IdField row, "Tag"
        NumberOr row, "SortOrder", 0, -1000, 1000, True
        NumberField row, "PoolSize", 0, 256, True
        PrefabTypes.Add id, row
    Next
End Sub

' Prefabs / Defaults and Components / Overrides share one layout: owner, component, property, value.
Private Function LoadComponentValues(ByVal sheetName As String, ByVal tableName As String, ByVal ownerColumn As String) As Object
    Dim row As Object, owner As String, key As String, result As Object
    Set result = Dict()
    For Each row In RowsOf(sheetName, tableName, ownerColumn & " Component Property Value")
        owner = IdField(row, ownerColumn)
        If ownerColumn = "PrefabID" Then
            RequireAt PrefabTypes.Exists(owner), row, ownerColumn, "Prefabs の Types にない PrefabID です"
        Else
            RequireAt Objects.Exists(owner), row, ownerColumn, "Hierarchy の GameObjects にない ObjectID です"
        End If
        RequireAt Not IsOneOf(row("Property"), "X|Y"), row, "Property", "配置座標は Hierarchy の GameObjects の X・Y で指定します"
        key = TextField(row, "Component", True) & "." & TextField(row, "Property", True)
        RequireAt Schema.Exists(key), row, "Property", key & " は Components の Schema にない項目です"
        If Not result.Exists(owner) Then result.Add owner, Dict()
        RequireAt Not result(owner).Exists(key), row, "Property", owner & " の " & key & " が重複しています"
        CheckValue key, row, "Value"
        result(owner).Add key, row("Value")
    Next
    Set LoadComponentValues = result
End Function

Private Sub LoadObjects()
    Dim row As Object, id As String, folded As Object, scene As Object, key As Variant, walk As String, hops As Long
    Dim perScene As Object
    Set Objects = Dict()
    Set folded = Dict()
    Set perScene = Dict()
    For Each row In RowsOf("Hierarchy", "GameObjects", "ID SceneID Name ParentID PrefabID Active Tag X Y SortOrder")
        id = IdField(row, "ID")
        ' Every object may own a shape.
        ClaimID folded, row, "ID"
        RequireAt Scenes.Exists(IdField(row, "SceneID")), row, "SceneID", "Settings の SceneSettings に登録されていない SceneID です"
        Set scene = Scenes(row("SceneID"))
        TextField row, "Name"
        IdField row, "ParentID", False
        If Not IsEmpty(row("PrefabID")) Then RequireAt PrefabTypes.Exists(IdField(row, "PrefabID")), row, "PrefabID", "Prefabs の Types にない PrefabID です"
        BoolField row, "Active"
        IdField row, "Tag", False
        NumberField row, "X", 0.5, scene("WorldW") + 0.5
        NumberField row, "Y", 0.5, scene("WorldH") + 0.5
        NumberOr row, "SortOrder", 0, -1000, 1000, True
        perScene(row("SceneID")) = perScene(row("SceneID")) + 1
        RequireAt perScene(row("SceneID")) <= MaxObjectsPerScene, row, "ID", "1 つのシーンに置ける個体は " & MaxObjectsPerScene & " 個までです"
        Objects.Add id, row
    Next
    For Each key In Objects.Keys
        Set row = Objects(key)
        If Not IsEmpty(row("ParentID")) Then
            RequireAt Objects.Exists(row("ParentID")), row, "ParentID", "ParentID の個体がありません"
            RequireAt Objects(row("ParentID"))("SceneID") = row("SceneID"), row, "ParentID", "親は同じシーンの個体にしてください"
            walk = row("ParentID")
            hops = 0
            ' A missing ancestor is reported on its own row; Objects(missing) would add a key.
            Do While Len(walk) > 0 And hops <= Objects.Count
                RequireAt walk <> key, row, "ParentID", "親子関係が循環しています"
                If Not Objects.Exists(walk) Then Exit Do
                walk = CStr(Objects(walk)("ParentID"))
                hops = hops + 1
            Loop
        End If
    Next
End Sub

' A Controller sets the velocity of a moving body; Platformer and Patrol also need gravity
' and grounding, and Chase needs something to chase. Reported on the object's ID cell.
Private Sub CheckControllers()
    Dim key As Variant, row As Object, prefab As String, kind As String, body As String
    For Each key In Objects.Keys
        Set row = Objects(key)
        prefab = CStr(row("PrefabID"))
        If HasComponent(CStr(key), prefab, "Controller") Then
            kind = ComponentValue(CStr(key), prefab, "Controller.Type")
            If kind <> "None" Then
                RequireAt kind <> "GridTurn", row, "ID", "Controller の GridTurn は Turn モードと一緒に対応する予定で、まだ使えません"
                RequireAt HasComponent(CStr(key), prefab, "Body"), row, "ID", key & " の Controller には Body が必要です"
                body = ComponentValue(CStr(key), prefab, "Body.Type")
                RequireAt body = "Dynamic" Or body = "Kinematic", row, "ID", key & " の Controller は Body.Type が Dynamic か Kinematic のときだけ使えます"
                If kind = "Platformer" Or kind = "Patrol" Then RequireAt body = "Dynamic", row, "ID", key & " の " & kind & " は重力を使うので Body.Type を Dynamic にしてください"
                If kind = "Chase" Then RequireAt Len(CStr(ComponentValue(CStr(key), prefab, "Controller.TargetTag"))) > 0, row, "ID", key & " の Chase には Controller.TargetTag が必要です"
            End If
        End If
    Next
End Sub

Private Sub LoadVariables()
    Dim row As Object, id As String, v As Variant
    Set Variables = Dict()
    For Each row In RowsOf("Variables", "GameVariables", "Name Type Initial Scope")
        id = IdField(row, "Name")
        RequireAt Not Variables.Exists(id), row, "Name", "変数名が重複しています"
        v = row("Initial")
        Select Case ChoiceField(row, "Type", VariableTypes)
            Case "Number": RequireAt IsEmpty(v) Or VarType(v) = vbDouble, row, "Initial", "Number 型の初期値は数値です"
            Case "Bool": RequireAt IsEmpty(v) Or VarType(v) = vbBoolean, row, "Initial", "Bool 型の初期値は TRUE か FALSE です"
            Case "Text"
                RequireAt VarType(v) <> vbBoolean, row, "Initial", "Text 型の初期値は文字列です"
                ' A number typed as a Text initial value is kept as text.
                If Not IsEmpty(v) Then row("Initial") = CStr(v)
        End Select
        ChoiceField row, "Scope", Scopes
        Variables.Add id, row
    Next
End Sub

Private Function SceneOf(ByVal row As Object) As String
    SceneOf = IdField(row, "SceneID")
    RequireAt Scenes.Exists(SceneOf), row, "SceneID", "Settings の SceneSettings に登録されていない SceneID です"
End Function

Private Sub LoadLabels()
    Dim row As Object, id As String
    Set SceneLabels = Dict()
    For Each row In RowsOf("UI", "Labels", "SceneID Title Goal")
        id = SceneOf(row)
        RequireAt Not SceneLabels.Exists(id), row, "SceneID", "同じシーンの行が重複しています"
        TextField row, "Title", True
        TextField row, "Goal"
        SceneLabels.Add id, row
    Next
End Sub

Private Sub LoadHud()
    Dim row As Object, id As String, slots As Object
    Set HudSlots = Dict()
    Set slots = Dict()
    For Each row In RowsOf("UI", "HUD", "SceneID Slot Label Variable MaxVariable")
        id = SceneOf(row)
        NumberField row, "Slot", 1, 8, True
        RequireAt Not slots.Exists(id & "|" & row("Slot")), row, "Slot", "同じシーンの Slot が重複しています"
        slots.Add id & "|" & row("Slot"), True
        TextField row, "Label"
        RequireAt Variables.Exists(IdField(row, "Variable")), row, "Variable", "Variables の GameVariables に宣言されていない変数です"
        If Not IsEmpty(row("MaxVariable")) Then
            RequireAt Variables(row("Variable"))("Type") = "Number", row, "Variable", "ゲージに表示する変数は Number 型です"
            RequireAt Variables.Exists(IdField(row, "MaxVariable")), row, "MaxVariable", "Variables の GameVariables に宣言されていない変数です"
            RequireAt Variables(row("MaxVariable"))("Type") = "Number", row, "MaxVariable", "ゲージの上限は Number 型の変数です"
        End If
        If Not HudSlots.Exists(id) Then HudSlots.Add id, New Collection
        HudSlots(id).Add row
    Next
End Sub

Private Sub LoadDialogues()
    Dim row As Object, id As String, choiceIDs As Object, key As Variant, groups As Object, i As Long
    Set DialogueLines = Dict()
    Set DialogueChoices = Dict()
    Set choiceIDs = Dict()
    Set groups = Dict()
    For Each row In RowsOf("UI", "Dialogues", "LineID Speaker Text NextID")
        id = IdField(row, "LineID")
        RequireAt Not DialogueLines.Exists(id), row, "LineID", "LineID が重複しています"
        TextField row, "Speaker"
        TextField row, "Text", True
        IdField row, "NextID", False
        DialogueLines.Add id, row
    Next
    For Each key In DialogueLines.Keys
        Set row = DialogueLines(key)
        If Not IsEmpty(row("NextID")) Then RequireAt DialogueLines.Exists(row("NextID")), row, "NextID", "UI の Dialogues にない LineID です"
    Next
    For Each row In RowsOf("UI", "Choices", "LineID Order ChoiceID Label NextID")
        id = IdField(row, "LineID")
        RequireAt DialogueLines.Exists(id), row, "LineID", "UI の Dialogues にない LineID です"
        ' A line either continues to NextID or branches by choice, never both.
        RequireAt IsEmpty(DialogueLines(id)("NextID")), row, "LineID", "選択肢を付ける行は Dialogues の NextID を空欄にしてください"
        NumberField row, "Order", 1, 16, True
        IdField row, "ChoiceID"
        ClaimID choiceIDs, row, "ChoiceID"
        TextField row, "Label", True
        If Not IsEmpty(row("NextID")) Then RequireAt DialogueLines.Exists(IdField(row, "NextID")), row, "NextID", "UI の Dialogues にない LineID です"
        If Not groups.Exists(id) Then groups.Add id, Dict()
        RequireAt Not groups(id).Exists(row("Order")), row, "Order", "同じ LineID の Order が重複しています"
        groups(id).Add row("Order"), row
    Next
    For Each key In groups.Keys
        DialogueChoices.Add key, New Collection
        For i = 1 To groups(key).Count
            RequireAt groups(key).Exists(CDbl(i)), groups(key).Items()(0), "Order", key & " の選択肢の Order " & i & " がありません（1 からの連番にしてください）"
            DialogueChoices(key).Add groups(key)(CDbl(i))
        Next
    Next
End Sub

Private Sub LoadBindings()
    Dim row As Object, id As String
    Set KeyBindings = Dict()
    For Each row In RowsOf("Input", "Bindings", "SceneID Action Key")
        id = SceneOf(row)
        IdField row, "Action"
        RequireAt KeyCode(row("Key")) > 0, row, "Key", "Key は Left / Right / Up / Down / Space / Enter / Shift / Ctrl / Escape / Tab、英大文字 1 字、数字 1 字のいずれかです"
        ' A digit typed into the cell is a number; keep it as its key name.
        TextField row, "Key"
        If Not KeyBindings.Exists(id) Then KeyBindings.Add id, Dict()
        RequireAt Not KeyBindings(id).Exists(row("Key")), row, "Key", "同じシーンで 1 つのキーに複数の操作は割り当てられません"
        KeyBindings(id).Add row("Key"), row("Action")
    Next
End Sub

Private Sub LoadRules()
    Dim row As Object, id As String, first As Object, groups As Object, key As Variant, i As Long, ordered As Collection
    Set groups = Dict()
    For Each row In RowsOf("Scripts", "Rules", "RuleID SceneID Order Event Source Action Target Value X Y")
        id = IdField(row, "RuleID")
        SceneOf row
        NumberField row, "Order", 1, 256, True
        ChoiceField row, "Event", RuleEvents
        IdField row, "Source", False
        ChoiceField row, "Action", RuleActions
        RequireAt IsEmpty(row("X")) Or VarType(row("X")) = vbDouble, row, "X", "X は数値か空欄です"
        RequireAt IsEmpty(row("Y")) Or VarType(row("Y")) = vbDouble, row, "Y", "Y は数値か空欄です"
        If groups.Exists(id) Then
            Set first = groups(id).Items()(0)
            RequireAt row("SceneID") = first("SceneID"), row, "SceneID", "同じ RuleID の行は SceneID をそろえてください"
            RequireAt row("Event") = first("Event"), row, "Event", "同じ RuleID の行は Event をそろえてください"
            RequireAt CStr(row("Source")) = CStr(first("Source")), row, "Source", "同じ RuleID の行は Source をそろえてください"
            RequireAt Not groups(id).Exists(row("Order")), row, "Order", "同じ RuleID の Order が重複しています"
        Else
            groups.Add id, Dict()
        End If
        groups(id).Add row("Order"), row
    Next
    Set Rules = Dict()
    For Each key In groups.Keys
        Set ordered = New Collection
        For i = 1 To groups(key).Count
            RequireAt groups(key).Exists(CDbl(i)), groups(key).Items()(0), "Order", key & " の Order " & i & " がありません（1 からの連番にしてください）"
            ordered.Add groups(key)(CDbl(i))
        Next
        Rules.Add key, ordered
    Next
    Set RuleConditions = Dict()
    For Each row In RowsOf("Scripts", "Conditions", "RuleID Left Op Right")
        id = IdField(row, "RuleID")
        RequireAt Rules.Exists(id), row, "RuleID", "Scripts の Rules にない RuleID です"
        CheckLeft row
        RequireAt Left$(row("Left"), 5) <> "Self." Or Not IsEmpty(Rules(id)(1)("Source")), row, "Left", "Self は Rules の Source に Tag を指定したルールでだけ使えます"
        ChoiceField row, "Op", Operators
        If Not RuleConditions.Exists(id) Then RuleConditions.Add id, New Collection
        RuleConditions(id).Add row
    Next
End Sub

Private Sub CheckLeft(ByVal row As Object)
    Dim v As Variant
    v = row("Left")
    RequireAt VarType(v) = vbString, row, "Left", "Left に参照名を指定してください"
    If IsOneOf(v, "Self.Tag|Other.Tag|Self.HP|Other.HP|Self.Grounded|Action|Timer|Choice") Then Exit Sub
    If Left$(v, 4) = "Var." Then
        RequireAt Variables.Exists(Mid$(v, 5)), row, "Left", Mid$(v, 5) & " は Variables の GameVariables に宣言されていない変数です"
    ElseIf Left$(v, 5) = "Flag." Then
        RequireAt IsIdentifier(Mid$(v, 6)), row, "Left", "Flag. の後にフラグ名を指定してください"
    ElseIf Left$(v, 6) = "Count." Then
        RequireAt IsIdentifier(Mid$(v, 7)), row, "Left", "Count. の後に Tag を指定してください"
    Else
        RequireAt False, row, "Left", "Left は Self.Tag / Other.Tag / Self.HP / Other.HP / Self.Grounded / Var.<変数名> / Flag.<名前> / Count.<Tag> / Action / Timer / Choice のいずれかです"
    End If
End Sub

' References from SceneSettings into tables loaded after it.
Private Sub CheckSceneReferences()
    Dim key As Variant, row As Object
    For Each key In Scenes.Keys
        Set row = Scenes(key)
        If Not IsEmpty(row("CameraTarget")) Then
            RequireAt Objects.Exists(row("CameraTarget")), row, "CameraTarget", "Hierarchy の GameObjects にない ObjectID です"
            RequireAt Objects(row("CameraTarget"))("SceneID") = key, row, "CameraTarget", "同じシーンの個体を指定してください"
        End If
        If Not IsEmpty(row("BGM")) Then
            RequireAt AudioClips.Exists(row("BGM")), row, "BGM", "Assets の Audio にない AudioID です"
            RequireAt AudioClips(row("BGM"))("Kind") = "BGM", row, "BGM", "Kind が BGM の AudioID を指定してください"
        End If
    Next
End Sub
