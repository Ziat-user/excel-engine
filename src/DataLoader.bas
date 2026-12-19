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
Public MouseScenes As Object       ' SceneID -> True when it reads the mouse (docs/段階10計画.md 6.3)
Public Rules As Object             ' RuleID -> Collection of rows in Order order
Public RuleConditions As Object    ' RuleID -> Collection of rows
Public ScenePools As Object        ' SceneID -> Dictionary(PrefabID -> PoolSize) for prefabs its rules spawn
Public SceneMaps As Object         ' SceneID -> TileCode grid (1 To WorldH, 1 To WorldW), "" for none
Public TileIndex As Object         ' TileCode -> 1, 2, ... in Tiles order, written into the view
' The author's own tables on the Functions sheet (docs/段階11計画.md section 6): table name ->
' Dictionary of "Names" (column names, 0-based), "Index" (column -> 1-based number), "Kinds"
' (column -> "Number", "Text", "Bool" or "" when it holds no value), "Data" (the rows with a
' key, 1-based 2D, Empty when none), "Rows", and "WeightSum" for a table with a Weight column.
Public FunctionTables As Object
' False from the start of LoadProject until every table has passed. The dictionaries are
' filled one table at a time, so after a failure they mix old and new definitions.
Public ProjectReady As Boolean

Public Const Modes As String = "Turn|Realtime"
Public Const CameraModes As String = "Fixed|Follow"
Public Const ShapeKinds As String = "Rect|RoundedRect|Oval|Triangle"
Public Const AudioKinds As String = "BGM|SE"
Public Const VariableTypes As String = "Number|Text|Bool"
Public Const Scopes As String = "Game|Scene|Actor|Persistent"
Public Const Operators As String = "EQ|NE|LT|LE|GT|GE"
Public Const RuleEvents As String = "OnStart|OnAfterUpdate|OnTurn|OnActionDown|OnActionHeld|OnActionUp|OnCollisionEnter|OnCollisionExit|OnTriggerEnter|OnTriggerExit|OnTileEnter|OnTileExit|OnInteract|OnChoice|OnTimer|OnDestroy|OnAnimEnd|OnPause|OnClick"
Public Const RuleActions As String = "SetVariable|AddVariable|MulVariable|DivVariable|ClampVariable|RandomInt|SetFlag|ClearFlag|SetVelocity|AddVelocity|Launch|Aim|MoveTo|Jump|Spawn|Destroy|SetActive|Damage|Heal|PlaySE|PlayBGM|StopBGM|SetVolume|FadeBGM|PlayAnim|PlayAnimOnce|SetSprite|Blink|SetAngle|SetOpacity|SetScale|PopText|Burst|CameraShake|SetCameraTarget|FadeOut|FadeIn|ShowText|ShowDialogue|SetTimer|CancelTimer|LoadScene|Win|GameOver|Pause|Resume|Retry|SaveGame|LoadGame|DeleteSave|Lookup|LookupFloor|PickRow"
' Actions that read a Functions table into a variable.
Private Const TableActions As String = "Lookup|LookupFloor|PickRow"
' Tables on the Functions sheet start at this row; the rows above are the sheet's own heading.
Public Const FunctionsTop As Long = 5
' Stage 1 measured 50 FPS with 64 colliding bodies and 36 FPS with 128 (docs/v2実装計画.md 4.4).
Public Const MaxObjectsPerScene As Long = 128
Private Const MaxViewW As Long = 64
Private Const MaxViewH As Long = 48
' Events where Other is the second body: the contacts, and OnInteract's mover.
Private Const PairEvents As String = "OnCollisionEnter|OnTriggerEnter|OnInteract|OnCollisionExit|OnTriggerExit"
' Events that need a Source and have no Other: the tiles an actor touches.
Private Const TileEvents As String = "OnTileEnter|OnTileExit"
' Events that happen to one actor, so they need a Source.
' Physics does not run in Turn scenes (docs/v2段階5計画.md section 5.4).
Private Const PhysicsActions As String = "SetVelocity|AddVelocity|Jump|Launch|Aim"
' Actions whose Value may be Var.<name> (docs/段階7計画.md section 2.1).
' Actions whose Target may be Spawned, the actor an earlier row of the rule made.
Private Const SpawnedActions As String = "SetVelocity|AddVelocity|Launch|Aim|SetSprite|PlayAnim|PlayAnimOnce|Blink|SetAngle|SetOpacity|SetScale|PopText|Burst|SetCameraTarget"
Private Const VarValueActions As String = "SetVariable|AddVariable|MulVariable|DivVariable|Damage|Heal|Jump|SetTimer|ShowText|PopText"
' Condition references that are numbers.
Private Const NumberRefs As String = "Self.HP|Other.HP|Self.MaxHP|Other.MaxHP|Self.X|Self.Y|Self.VX|Self.VY|Other.X|Other.Y|Other.VX|Other.VY|Random|Mouse.X|Mouse.Y"
' Every Left a condition may name; the last three take a name after the dot.
' Controllers that step on the grid of a Turn scene.
Private Const GridControls As String = "GridTurn|Wander|Seek"
Private Const BoolRefs As String = "Self.Grounded|Self.Invincible|Other.Invincible|Mouse.InView"
Public Const ConditionRefs As String = "Self.Tag|Other.Tag|Action|Timer|Choice|Side|TileTag|Anim|" & BoolRefs & "|" & NumberRefs & "|Var.|Other.Var.|Flag.|Count.|Timer.|Self.Timer.|Saved."
Private objectCounts As Object     ' SceneID -> objects placed in it

Public Sub LoadProject()
    ProjectReady = False
    FailAddress = ""
    LoadScenes
    LoadSprites
    LoadAudio
    LoadTiles
    LoadMaps
    LoadClips
    LoadSchema
    LoadPrefabTypes
    Set PrefabDefaults = LoadComponentValues("Prefabs", "Defaults", "PrefabID")
    LoadObjects
    Set ObjectOverrides = LoadComponentValues("Components", "Overrides", "ObjectID")
    CheckControllers
    CheckHealth
    LoadVariables
    LoadFunctions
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
    d.Add "Sprite.OffsetX", Array("Number", "")
    d.Add "Sprite.OffsetY", Array("Number", "")
    d.Add "Sprite.Angle", Array("Number", "")
    d.Add "Sprite.Spin", Array("Number", "")
    d.Add "Sprite.Opacity", Array("Integer", "")
    d.Add "Body.Type", Array("Enum", "Static|Dynamic|Kinematic|Trigger")
    d.Add "Body.W", Array("Number", "")
    d.Add "Body.H", Array("Number", "")
    d.Add "Body.VX", Array("Number", "")
    d.Add "Body.VY", Array("Number", "")
    d.Add "Body.GravityScale", Array("Number", "")
    d.Add "Body.Drag", Array("Number", "")
    d.Add "Body.Bounce", Array("Number", "")
    d.Add "Body.Bounds", Array("Enum", "None|Clamp|Bounce|Destroy")
    d.Add "Body.Ignore", Array("Tags", "")
    d.Add "Body.OneWay", Array("Bool", "")
    d.Add "Controller.Type", Array("Enum", ControlTypes)
    d.Add "Controller.Speed", Array("Number", "")
    d.Add "Controller.JumpSpeed", Array("Number", "")
    d.Add "Controller.Range", Array("Number", "")
    d.Add "Controller.TargetTag", Array("Tag", "")
    d.Add "Controller.LifetimeMs", Array("Integer", "")
    d.Add "Controller.CoyoteMs", Array("Integer", "")
    d.Add "Controller.BufferMs", Array("Integer", "")
    d.Add "Health.HP", Array("Integer", "")
    d.Add "Health.MaxHP", Array("Integer", "")
    d.Add "Health.InvincibleMs", Array("Integer", "")
    d.Add "Animator.AnimID", Array("AnimID", "")
    d.Add "Camera.LeadX", Array("Number", "")
    d.Add "Camera.DeadW", Array("Number", "")
    d.Add "Camera.DeadH", Array("Number", "")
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
        ' Blank: a seed from the clock at every Play and LoadScene.
        NumberOr row, "Seed", 0, 1, 2147483646, True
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
        ' Nothing could stop a looping SE.
        If BoolField(row, "Loop") Then RequireAt row("Kind") = "BGM", row, "Loop", "Loop は BGM にだけ使えます（SE は止められないため）"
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

' Map_<SceneID> is optional: a sheet of that name with a table of the same name, columns
' X01 to X<WorldW> and WorldH rows of TileCodes.
Private Sub LoadMaps()
    Dim key As Variant, sh As Worksheet, name As String, tbl As ListObject, body As Range
    Dim w As Long, h As Long, headers As String, c As Long, r As Long, data As Variant, grid() As String, v As Variant, formulas As Variant
    Set SceneMaps = Dict()
    Set TileIndex = Dict()
    For Each key In TileKinds.Keys
        TileIndex.Add key, TileIndex.Count + 1
    Next
    For Each key In Scenes.Keys
        name = "Map_" & key
        Set sh = Nothing
        On Error Resume Next
        Set sh = BookFor(name, name).Worksheets(name)
        On Error GoTo 0
        If Not sh Is Nothing Then
            w = Scenes(key)("WorldW")
            h = Scenes(key)("WorldH")
            headers = ""
            For c = 1 To w
                headers = headers & IIf(c > 1, " ", "") & MapColumn(c)
            Next
            Set tbl = TableOf(name, name, headers)
            Set body = tbl.DataBodyRange
            If body Is Nothing Then RequireCell False, tbl.HeaderRowRange.Cells(1, 1), name & " の行数は WorldH（" & h & "）にしてください"
            RequireCell body.Rows.Count = h, body.Cells(1, 1), name & " の行数は WorldH（" & h & "）にしてください"
            If body.Cells.Count = 1 Then
                ReDim data(1 To 1, 1 To 1)
                data(1, 1) = body.Value2
            Else
                data = body.Value2
            End If
            ReDim grid(1 To h, 1 To w)
            ' HasFormula is Null when only some cells hold one; then find the first.
            formulas = body.HasFormula
            If IsNull(formulas) Then formulas = True
            For r = 1 To h
                For c = 1 To w
                    v = data(r, c)
                    If formulas Then
                        If body.Cells(r, c).HasFormula Then RequireCell False, body.Cells(r, c), "数式は使えません。TileCode を入力してください"
                    End If
                    RequireCell Not IsError(v), body.Cells(r, c), "エラー値は使えません"
                    ' A cell holding "" counts as blank, as in the other tables.
                    If Not IsEmpty(v) Then If Len(CStr(v)) = 0 Then v = Empty
                    If Not IsEmpty(v) Then
                        ' A digit typed as a code is stored as a number.
                        grid(r, c) = CStr(v)
                        RequireCell TileKinds.Exists(grid(r, c)), body.Cells(r, c), grid(r, c) & " は Assets の Tiles にない TileCode です"
                    End If
                Next
            Next
            SceneMaps.Add key, grid
        End If
    Next
End Sub

Private Function MapColumn(ByVal c As Long) As String
    MapColumn = "X" & Format$(c, "00")
End Function

Private Sub RequireCell(ByVal ok As Boolean, ByVal cell As Range, ByVal message As String)
    If ok Then Exit Sub
    FailAddress = cell.Worksheet.Name & "!" & cell.Address(False, False)
    Err.Raise vbObjectError + 102, , FailAddress & " " & message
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
            ' Opacity is drawn as a transparency of 0 to 1; a negative lead or box would run away.
            If key = "Sprite.Opacity" Then
                RequireAt row("Min") >= 0, row, "Min", key & " の Min は 0 以上にしてください"
                RequireAt row("Max") <= 100, row, "Max", key & " の Max は 100 以下にしてください"
            End If
            If IsOneOf(key, "Camera.LeadX|Camera.DeadW|Camera.DeadH") Then RequireAt row("Min") >= 0, row, "Min", key & " の Min は 0 以上にしてください"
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

' Tags separated by single or repeated spaces.
Private Function AreIdentifiers(ByVal v As Variant) As Boolean
    Dim part As Variant
    If VarType(v) <> vbString Then Exit Function
    If Len(Trim$(v)) = 0 Then Exit Function
    For Each part In Split(Trim$(v), " ")
        If Len(part) > 0 Then
            If Not IsIdentifier(part) Then Exit Function
        End If
    Next
    AreIdentifiers = True
End Function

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
        Case "Tags"
            RequireAt IsEmpty(v) Or AreIdentifiers(v), row, column, key & " は Tag を半角の空白で区切って並べます（Tag は英字で始まる半角英数字と _）"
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
    Set Objects = Dict()
    Set folded = Dict()
    Set objectCounts = Dict()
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
        objectCounts(row("SceneID")) = objectCounts(row("SceneID")) + 1
        RequireAt objectCounts(row("SceneID")) <= MaxObjectsPerScene, row, "ID", "1 つのシーンに置ける個体は " & MaxObjectsPerScene & " 個までです"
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
    Dim key As Variant
    For Each key In Objects.Keys
        CheckController CStr(key), CStr(Objects(key)("PrefabID")), Objects(key), "ID", CStr(key), Scenes(Objects(key)("SceneID"))("Mode")
    Next
    ' Prefabs alone, as Spawn makes them. The scene's mode is checked where a rule spawns them.
    For Each key In PrefabTypes.Keys
        CheckController "", CStr(key), PrefabTypes(key), "PrefabID", CStr(key), ""
    Next
    ' A one-way floor is a Static or Kinematic body, in a Realtime scene.
    For Each key In Objects.Keys
        CheckOneWay CStr(key), CStr(Objects(key)("PrefabID")), Objects(key), "ID", CStr(key), Scenes(Objects(key)("SceneID"))("Mode")
    Next
    For Each key In PrefabTypes.Keys
        CheckOneWay "", CStr(key), PrefabTypes(key), "PrefabID", CStr(key), ""
    Next
    ' An Animator changes the picture, so it needs a Sprite to show it.
    For Each key In Objects.Keys
        If HasComponent(CStr(key), CStr(Objects(key)("PrefabID")), "Animator") Then RequireAt HasComponent(CStr(key), CStr(Objects(key)("PrefabID")), "Sprite"), Objects(key), "ID", key & " の Animator には Sprite が必要です"
    Next
    For Each key In PrefabTypes.Keys
        If HasComponent("", CStr(key), "Animator") Then RequireAt HasComponent("", CStr(key), "Sprite"), PrefabTypes(key), "PrefabID", key & " の Animator には Sprite が必要です"
    Next
End Sub

Private Sub CheckOneWay(ByVal objectID As String, ByVal prefab As String, ByVal row As Object, ByVal column As String, ByVal name As String, ByVal mode As String)
    If Not HasComponent(objectID, prefab, "Body") Then Exit Sub
    If Not ComponentValue(objectID, prefab, "Body.OneWay") Then Exit Sub
    RequireAt IsOneOf(ComponentValue(objectID, prefab, "Body.Type"), "Static|Kinematic"), row, column, name & " の Body.OneWay は、Body.Type が Static か Kinematic のときだけ使えます"
    RequireAt mode <> "Turn", row, column, name & " の Body.OneWay は Turn のシーンでは使えません"
End Sub

' MaxHP 0 means the starting HP; any other cap must not be below it.
Private Sub CheckHealth()
    Dim key As Variant
    For Each key In Objects.Keys
        CheckMaxHP CStr(key), CStr(Objects(key)("PrefabID")), Objects(key), "ID", CStr(key)
    Next
    ' A prefab is checked as it is spawned; one with no slots only lends its values.
    For Each key In PrefabTypes.Keys
        If PrefabTypes(key)("PoolSize") >= 1 Then CheckMaxHP "", CStr(key), PrefabTypes(key), "PrefabID", CStr(key)
    Next
End Sub

Private Sub CheckMaxHP(ByVal objectID As String, ByVal prefab As String, ByVal row As Object, ByVal column As String, ByVal name As String)
    Dim hp As Double, cap As Double
    If Not HasComponent(objectID, prefab, "Health") Then Exit Sub
    hp = ComponentValue(objectID, prefab, "Health.HP")
    cap = ComponentValue(objectID, prefab, "Health.MaxHP")
    RequireAt cap = 0 Or cap >= hp, row, column, name & " の Health.MaxHP（" & cap & "）が HP（" & hp & "）より小さいです。0（HP の初期値が上限）か HP 以上にしてください"
End Sub

Private Sub CheckController(ByVal objectID As String, ByVal prefab As String, ByVal row As Object, ByVal column As String, ByVal name As String, ByVal mode As String)
    Dim kind As String, body As String
    kind = ControllerKind(objectID, prefab)
    If kind = "None" Then Exit Sub
    If Len(mode) > 0 Then CheckControllerMode kind, mode, row, column, name
    ' A grid body steps from cell center to cell center.
    If IsOneOf(kind, GridControls) And Len(objectID) > 0 Then
        RequireAt row("X") = Int(row("X")), row, "X", name & " は " & kind & " なので X と Y を整数（マスの中心）にしてください"
        RequireAt row("Y") = Int(row("Y")), row, "Y", name & " は " & kind & " なので X と Y を整数（マスの中心）にしてください"
    End If
    ' Only the cell under its center is checked for walls.
    If IsOneOf(kind, GridControls) And HasComponent(objectID, prefab, "Body") Then
        RequireAt ComponentValue(objectID, prefab, "Body.W") <= 1 And ComponentValue(objectID, prefab, "Body.H") <= 1, row, column, name & " は " & kind & " なので Body の W と H を 1 以下にしてください"
    End If
    RequireAt HasComponent(objectID, prefab, "Body"), row, column, name & " の Controller には Body が必要です"
    body = ComponentValue(objectID, prefab, "Body.Type")
    If kind = "Projectile" Then
        RequireAt body <> "Static", row, column, name & " の Projectile は動くので Body.Type を Dynamic・Kinematic・Trigger のどれかにしてください"
    Else
        RequireAt body = "Dynamic" Or body = "Kinematic", row, column, name & " の Controller は Body.Type が Dynamic か Kinematic のときだけ使えます"
    End If
    If kind = "Platformer" Then RequireAt body = "Dynamic", row, column, name & " の Platformer は重力を使うので Body.Type を Dynamic にしてください"
    If kind = "Wander" Or kind = "Seek" Then RequireAt body = "Kinematic", row, column, name & " の " & kind & " はマスを歩くので Body.Type を Kinematic にしてください"
    If kind = "Chase" Or kind = "Seek" Then RequireAt Len(CStr(ComponentValue(objectID, prefab, "Controller.TargetTag"))) > 0, row, column, name & " の " & kind & " には Controller.TargetTag が必要です"
End Sub

Private Function ControllerKind(ByVal objectID As String, ByVal prefab As String) As String
    ControllerKind = "None"
    If HasComponent(objectID, prefab, "Controller") Then ControllerKind = ComponentValue(objectID, prefab, "Controller.Type")
End Function

' Turn scenes step on a grid and run no physics; Realtime scenes have no grid steps.
Private Sub CheckControllerMode(ByVal kind As String, ByVal mode As String, ByVal row As Object, ByVal column As String, ByVal name As String)
    If kind = "None" Then Exit Sub
    If mode = "Turn" Then
        RequireAt IsOneOf(kind, GridControls), row, column, name & " の Controller は " & kind & " ですが、Turn のシーンで使える Controller は GridTurn・Wander・Seek だけです"
    Else
        RequireAt Not IsOneOf(kind, GridControls), row, column, name & " の Controller の " & kind & " は Turn のシーンでだけ使えます"
    End If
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

' Every ListObject on the Functions sheet is a table (docs/段階11計画.md section 6). Its cells
' may hold formulas: the results are read, so a parameter changed on the sheet applies from
' the next Play. A source being imported without a Functions sheet keeps this workbook's.
Private Sub LoadFunctions()
    Dim sh As Worksheet, tbl As ListObject, entry As Object
    Set FunctionTables = Dict()
    Set sh = FunctionSheet()
    If sh Is Nothing Then Exit Sub
    If sh.Parent Is ThisWorkbook Then sh.Calculate
    For Each tbl In sh.ListObjects
        Set entry = FunctionTable(tbl)
        FunctionTables.Add tbl.Name, entry
    Next
End Sub

Public Function FunctionSheet() As Worksheet
    On Error Resume Next
    If Not SourceBook Is Nothing Then Set FunctionSheet = SourceBook.Worksheets("Functions")
    If FunctionSheet Is Nothing Then Set FunctionSheet = ThisWorkbook.Worksheets("Functions")
End Function

' True for a formula with a sheet reference (Sheet!A1) to a sheet other than Functions. A "!"
' inside a quoted text counts too.
Private Function OtherSheetFormula(ByVal formula As String) As Boolean
    Dim p As Long, before As String, ch As String
    If Left$(formula, 1) <> "=" Then Exit Function
    p = InStr(formula, "!")
    Do While p > 0
        before = Left$(formula, p - 1)
        If Right$(before, 11) = "'Functions'" Then
            ' Quoted: the name is whole.
        ElseIf Right$(before, 9) = "Functions" Then
            ch = Mid$(before, Len(before) - 9, 1)
            If ch Like "[A-Za-z0-9_.]" Or ch = "]" Then
                OtherSheetFormula = True
                Exit Function
            End If
        Else
            OtherSheetFormula = True
            Exit Function
        End If
        p = InStr(p + 1, formula, "!")
    Loop
End Function

Private Function FunctionTable(ByVal tbl As ListObject) As Object
    Dim entry As Object, names() As String, c As Long, r As Long, n As Long, head As Range, body As Range
    Dim data As Variant, kept As Variant, kinds As Object, index As Object, keys As Object, v As Variant, kind As String, weight As Long, sum As Double
    Dim formulas As Variant
    Set head = tbl.HeaderRowRange
    RequireCell tbl.ShowHeaders, tbl.Range.Cells(1, 1), "Functions の表 " & tbl.Name & " は見出し行を表示してください"
    RequireCell IsIdentifier(tbl.Name), head.Cells(1, 1), "Functions の表の名前 " & tbl.Name & " は、英字で始まる半角英数字と _ にしてください（テーブル デザインのテーブル名で変えられます）"
    RequireCell head.Row >= FunctionsTop, head.Cells(1, 1), "Functions の表は " & FunctionsTop & " 行目から下に置いてください"
    RequireCell StrComp(tbl.Name, "Var", vbTextCompare) <> 0, head.Cells(1, 1), "Functions の表の名前に Var は使えません（Var. は変数を指します）"
    RequireCell Not tbl.ShowTotals, head.Cells(1, 1), "Functions の表 " & tbl.Name & " の集計行を消してください"
    RequireCell tbl.ListColumns.Count >= 2, head.Cells(1, 1), "Functions の表 " & tbl.Name & " には、鍵の列と値の列が要ります（2 列以上）"
    ReDim names(0 To tbl.ListColumns.Count - 1)
    Set kinds = Dict()
    Set index = Dict()
    For c = 1 To tbl.ListColumns.Count
        names(c - 1) = tbl.ListColumns(c).Name
        RequireCell IsIdentifier(names(c - 1)), head.Cells(1, c), "列名 " & names(c - 1) & " は、英字で始まる半角英数字と _ にしてください"
        kinds.Add names(c - 1), ""
        index.Add names(c - 1), c
    Next
    Set body = tbl.DataBodyRange
    Set keys = Dict()
    If Not body Is Nothing Then
        If body.Cells.Count = 1 Then
            ReDim data(1 To 1, 1 To 1)
            data(1, 1) = body.Value2
        Else
            data = body.Value2
        End If
        ' The export carries this sheet alone, so a formula may only look at this sheet.
        If body.Cells.Count = 1 Then
            ReDim formulas(1 To 1, 1 To 1)
            formulas(1, 1) = body.Formula
        Else
            formulas = body.Formula
        End If
        For r = 1 To UBound(formulas, 1)
            For c = 1 To UBound(formulas, 2)
                RequireCell Not OtherSheetFormula(CStr(formulas(r, c))), body.Cells(r, c), "Functions の数式は Functions シートのセルだけを参照してください（ほかのシートやブックは書き出すと切れます）"
            Next
        Next
        ReDim kept(1 To UBound(data, 1), 1 To UBound(data, 2))
        For r = 1 To UBound(data, 1)
            v = data(r, 1)
            RequireCell Not IsError(v), body.Cells(r, 1), "エラー値は使えません（数式の結果を確かめてください）"
            If VarType(v) = vbString Then If Len(v) = 0 Then v = Empty
            ' A row without a key is not read.
            If Not IsEmpty(v) Then
                RequireCell VarType(v) = vbDouble Or VarType(v) = vbString, body.Cells(r, 1), "鍵（1 列目）は数値か文字列です"
                RequireCell Not keys.Exists(TypeName(v) & "|" & CStr(v)), body.Cells(r, 1), "鍵 " & CStr(v) & " が重複しています"
                keys.Add TypeName(v) & "|" & CStr(v), True
                n = n + 1
                For c = 1 To UBound(data, 2)
                    v = data(r, c)
                    RequireCell Not IsError(v), body.Cells(r, c), "エラー値は使えません（数式の結果を確かめてください）"
                    If VarType(v) = vbString Then If Len(v) = 0 Then v = Empty
                    If Not IsEmpty(v) Then
                        Select Case VarType(v)
                            Case vbDouble: kind = "Number"
                            Case vbBoolean: kind = "Bool"
                            Case Else: kind = "Text"
                        End Select
                        RequireCell kinds(names(c - 1)) = "" Or kinds(names(c - 1)) = kind, body.Cells(r, c), "列 " & names(c - 1) & " の値の種類がそろっていません（数値・文字列・TRUE / FALSE のどれかにそろえてください）"
                        kinds(names(c - 1)) = kind
                    End If
                    kept(n, c) = v
                Next
            End If
        Next
    End If
    ' PickRow draws rows by the Weight column.
    If index.Exists("Weight") And n > 0 Then
        weight = index("Weight")
        For r = 1 To UBound(data, 1)
            v = data(r, 1)
            If VarType(v) = vbString Then If Len(v) = 0 Then v = Empty
            If Not IsEmpty(v) Then
                v = data(r, weight)
                If VarType(v) = vbString Then If Len(v) = 0 Then v = Empty
                RequireCell IsEmpty(v) Or VarType(v) = vbDouble, body.Cells(r, weight), "Weight は 0 以上の数値です"
                If Not IsEmpty(v) Then
                    RequireCell v >= 0, body.Cells(r, weight), "Weight は 0 以上の数値です"
                    sum = sum + v
                End If
            End If
        Next
    End If
    Set entry = Dict()
    entry.Add "Names", names
    entry.Add "Index", index
    entry.Add "Kinds", kinds
    entry.Add "Rows", n
    entry.Add "WeightSum", sum
    If n > 0 Then
        ' Only the rows read, in table order.
        ReDim data(1 To n, 1 To UBound(kept, 2))
        For r = 1 To n
            For c = 1 To UBound(kept, 2)
                data(r, c) = kept(r, c)
            Next
        Next
        entry.Add "Data", data
    Else
        entry.Add "Data", Empty
    End If
    Set FunctionTable = entry
End Function

' Lookup, LookupFloor and PickRow: Target a variable, Value <table>.<column>; Lookup and
' LookupFloor take the key in X and the key column in Y (blank: the first column).
Private Sub CheckTableAction(ByVal row As Object)
    Dim act As String, parts As Variant, tbl As Object, kind As String, keyColumn As String, keyKind As String, v As Variant, target As String
    act = row("Action")
    target = IdField(row, "Target")
    RequireAt Variables.Exists(target), row, "Target", "Variables の GameVariables に宣言されていない変数です"
    If Variables(target)("Scope") = "Actor" Then RequireAt Not IsEmpty(row("Source")), row, "Target", target & " は Scope が Actor の変数なので、Source のあるルールでだけ使えます"
    v = row("Value")
    RequireAt VarType(v) = vbString, row, "Value", act & " の Value は <表名>.<列名> です（Functions シートの表）"
    parts = Split(v, ".")
    RequireAt UBound(parts) = 1, row, "Value", act & " の Value は <表名>.<列名> です（Functions シートの表）"
    RequireAt FunctionTables.Exists(parts(0)), row, "Value", parts(0) & " は Functions シートにない表です"
    Set tbl = FunctionTables(parts(0))
    RequireAt tbl("Kinds").Exists(parts(1)), row, "Value", parts(1) & " は表 " & parts(0) & " の列にありません"
    kind = tbl("Kinds")(parts(1))
    RequireAt kind = "" Or kind = Variables(target)("Type"), row, "Target", parts(0) & "." & parts(1) & " の値は " & kind & " なので、Target は " & kind & " 型の変数にしてください"
    If act = "PickRow" Then
        RequireAt IsEmpty(row("X")) And IsEmpty(row("Y")), row, "X", "PickRow の X と Y は空欄です（Weight の列の重みで行を選びます）"
        RequireAt tbl("Index").Exists("Weight"), row, "Value", "表 " & parts(0) & " に Weight の列（重み）がないので、PickRow で引けません"
        RequireAt tbl("WeightSum") > 0, row, "Value", "表 " & parts(0) & " の Weight の合計が 0 なので、行を選べません"
        Exit Sub
    End If
    keyColumn = tbl("Names")(0)
    If Not IsEmpty(row("Y")) Then
        RequireAt VarType(row("Y")) = vbString, row, "Y", "Y は鍵を探す列の名前です（空欄なら 1 列目）"
        RequireAt tbl("Kinds").Exists(row("Y")), row, "Y", row("Y") & " は表 " & parts(0) & " の列にありません"
        keyColumn = row("Y")
    End If
    keyKind = tbl("Kinds")(keyColumn)
    If act = "LookupFloor" Then RequireAt keyKind = "Number" Or keyKind = "", row, IIf(IsEmpty(row("Y")), "Value", "Y"), "LookupFloor の鍵の列（" & keyColumn & "）は数値の列にしてください"
    If act = "LookupFloor" Then keyKind = "Number"
    v = row("X")
    RequireAt Not IsEmpty(v), row, "X", act & " には X（探す鍵）が必要です"
    If IsVarRef(v) Then
        If keyKind <> "" Then RequireAt RefType(row, "X", Not IsEmpty(row("Source"))) = keyKind, row, "X", "鍵の列 " & keyColumn & " は " & keyKind & " なので、X の変数も " & keyKind & " 型にしてください"
        RefType row, "X", Not IsEmpty(row("Source"))
    ElseIf keyKind = "Number" Then
        RequireAt VarType(v) = vbDouble, row, "X", "鍵の列 " & keyColumn & " は数値なので、X も数値にしてください"
    ElseIf keyKind = "Bool" Then
        RequireAt VarType(v) = vbBoolean, row, "X", "鍵の列 " & keyColumn & " は TRUE / FALSE なので、X も TRUE か FALSE にしてください"
    Else
        RequireAt VarType(v) <> vbBoolean, row, "X", "鍵の列 " & keyColumn & " は文字列なので、X も文字列にしてください"
        ' A number typed as a text key is compared as text.
        If keyKind = "Text" Then row("X") = CStr(v)
    End If
End Sub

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
        RequireAt Variables(row("Variable"))("Scope") <> "Actor", row, "Variable", "Scope が Actor の変数は個体ごとの値なので、HUD には表示できません"
        If Not IsEmpty(row("MaxVariable")) Then
            RequireAt Variables(row("Variable"))("Type") = "Number", row, "Variable", "ゲージに表示する変数は Number 型です"
            RequireAt Variables.Exists(IdField(row, "MaxVariable")), row, "MaxVariable", "Variables の GameVariables に宣言されていない変数です"
            RequireAt Variables(row("MaxVariable"))("Type") = "Number", row, "MaxVariable", "ゲージの上限は Number 型の変数です"
            RequireAt Variables(row("MaxVariable"))("Scope") <> "Actor", row, "MaxVariable", "Scope が Actor の変数は個体ごとの値なので、HUD には表示できません"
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
        CheckInsertions row, "Text"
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
        CheckInsertions row, "Label"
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

' {Var.<name>} in a dialogue's text shows the variable's value when drawn (docs/段階10計画.md 2.3).
Private Sub CheckInsertions(ByVal row As Object, ByVal column As String)
    Dim text As String, at As Long, shut As Long, name As String
    text = CStr(row(column))
    at = InStr(text, "{Var.")
    Do While at > 0
        shut = InStr(at, text, "}")
        RequireAt shut > 0, row, column, "{Var. の後を } で閉じてください（{Var.<変数名>}）"
        name = Mid$(text, at + 5, shut - at - 5)
        RequireAt Variables.Exists(name), row, column, name & " は Variables の GameVariables に宣言されていない変数です"
        RequireAt Variables(name)("Scope") <> "Actor", row, column, "Scope が Actor の変数は個体ごとの値なので、会話には差し込めません"
        at = InStr(shut, text, "{Var.")
    Loop
End Sub

Private Sub LoadBindings()
    Dim row As Object, id As String
    Set KeyBindings = Dict()
    For Each row In RowsOf("Input", "Bindings", "SceneID Action Key")
        id = SceneOf(row)
        IdField row, "Action"
        RequireAt KeyCode(row("Key")) > 0, row, "Key", "Key は Left / Right / Up / Down / Space / Enter / Shift / Ctrl / Escape / Tab / MouseLeft、英大文字 1 字、数字 1 字のいずれかです"
        ' A digit typed into the cell is a number; keep it as its key name.
        TextField row, "Key"
        If Not KeyBindings.Exists(id) Then KeyBindings.Add id, Dict()
        RequireAt Not KeyBindings(id).Exists(row("Key")), row, "Key", "同じシーンで 1 つのキーに複数の操作は割り当てられません"
        KeyBindings(id).Add row("Key"), row("Action")
    Next
End Sub

Private Sub LoadRules()
    Dim row As Object, id As String, first As Object, groups As Object, key As Variant, i As Long, ordered As Collection, mode As String
    Dim spawned As Boolean, item As Variant
    Set groups = Dict()
    For Each row In RowsOf("Scripts", "Rules", "RuleID SceneID Order Event Source Action Target Value X Y")
        id = IdField(row, "RuleID")
        SceneOf row
        NumberField row, "Order", 1, 256, True
        ChoiceField row, "Event", RuleEvents
        mode = Scenes(row("SceneID"))("Mode")
        If IsOneOf(row("Event"), "OnTurn|OnInteract") Then RequireAt mode = "Turn", row, "Event", row("Event") & " は Turn のシーンのルールでだけ使えます"
        If mode = "Turn" Then RequireAt Not IsOneOf(row("Event"), "OnCollisionEnter|OnCollisionExit"), row, "Event", "Turn のシーンでは物理が動かないので " & row("Event") & " は起きません。ぶつかったときは OnInteract を使ってください"
        IdField row, "Source", False
        RequireAt Not IsOneOf(row("Event"), PairEvents) Or Not IsEmpty(row("Source")), row, "Source", row("Event") & " のルールには Source（当たった・話しかけられた個体の Tag）が必要です"
        RequireAt Not IsOneOf(row("Event"), TileEvents) Or Not IsEmpty(row("Source")), row, "Source", row("Event") & " のルールには Source（タイルに触れる個体の Tag）が必要です"
        RequireAt row("Event") <> "OnAnimEnd" Or Not IsEmpty(row("Source")), row, "Source", "OnAnimEnd のルールには Source（アニメーションを終えた個体の Tag）が必要です"
        RequireAt row("Event") <> "OnChoice" Or IsEmpty(row("Source")), row, "Source", "OnChoice はシーン全体のルールなので Source を空欄にしてください"
        RequireAt row("Event") <> "OnPause" Or IsEmpty(row("Source")), row, "Source", "OnPause はシーン全体のルールなので Source を空欄にしてください"
        ChoiceField row, "Action", RuleActions
        If mode = "Turn" Then RequireAt Not IsOneOf(row("Action"), PhysicsActions), row, "Action", "Turn のシーンでは物理が動かないので " & row("Action") & " は使えません"
        CheckPlace row, "X"
        CheckPlace row, "Y"
        CheckRuleArguments row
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
        ' Spawned is the actor an earlier row of the rule made.
        spawned = False
        For Each item In ordered
            If CStr(item("Target")) = "Spawned" And IsOneOf(item("Action"), SpawnedActions) Then RequireAt spawned, item, "Target", "Spawned は、同じルールのそれより前の行（Order の小さい行）で Spawn したときだけ使えます"
            If item("Action") = "Spawn" Then spawned = True
        Next
    Next
    Set RuleConditions = Dict()
    For Each row In RowsOf("Scripts", "Conditions", "RuleID Left Op Right")
        id = IdField(row, "RuleID")
        RequireAt Rules.Exists(id), row, "RuleID", "Scripts の Rules にない RuleID です"
        CheckLeft row
        RequireAt Left$(row("Left"), 5) <> "Self." Or Not IsEmpty(Rules(id)(1)("Source")), row, "Left", "Self は Rules の Source に Tag を指定したルールでだけ使えます"
        ChoiceField row, "Op", Operators
        CheckCondition row, Rules(id)(1)("Event"), Not IsEmpty(Rules(id)(1)("Source"))
        If Not RuleConditions.Exists(id) Then RuleConditions.Add id, New Collection
        RuleConditions(id).Add row
    Next
    CountPools
    FindMouseScenes
End Sub

' X and Y are numbers. MoveTo and Spawn may also take a place from the mouse or a Number
' variable (docs/段階10計画.md 6.2).
Private Sub CheckPlace(ByVal row As Object, ByVal column As String)
    Dim v As Variant
    v = row(column)
    If IsEmpty(v) Or VarType(v) = vbDouble Then Exit Sub
    ' A key and a key column, checked with the table.
    If IsOneOf(row("Action"), TableActions) Then Exit Sub
    RequireAt IsOneOf(row("Action"), "MoveTo|Spawn") And VarType(v) = vbString, row, column, column & " は数値か空欄です（MoveTo と Spawn では Mouse.X・Mouse.Y・Var.<変数名> も書けます）"
    If IsVarRef(v) Then
        RequireAt RefType(row, column, Not IsEmpty(row("Source"))) = "Number", row, column, column & " に書く変数は Number 型にしてください"
    Else
        RequireAt IsOneOf(v, "Mouse.X|Mouse.Y"), row, column, column & " は数値か、Mouse.X・Mouse.Y・Var.<変数名> です"
    End If
End Sub

' A scene reads the mouse when MouseLeft is bound, a rule clicks, or a rule reads Mouse.
Private Sub FindMouseScenes()
    Dim key As Variant, row As Variant, scene As String
    Set MouseScenes = Dict()
    For Each key In KeyBindings.Keys
        If KeyBindings(key).Exists("MouseLeft") Then MouseScenes(key) = True
    Next
    For Each key In Rules.Keys
        scene = Rules(key)(1)("SceneID")
        If Rules(key)(1)("Event") = "OnClick" Then MouseScenes(scene) = True
        For Each row In Rules(key)
            If IsOneOf(row("Action"), "MoveTo|Spawn") Then
                If Left$(CStr(row("X")), 6) = "Mouse." Or Left$(CStr(row("Y")), 6) = "Mouse." Then MouseScenes(scene) = True
            End If
        Next
        If RuleConditions.Exists(key) Then
            For Each row In RuleConditions(key)
                If Left$(row("Left"), 6) = "Mouse." Then MouseScenes(scene) = True
            Next
        End If
    Next
End Sub

' What a condition can see depends on its event, and how it compares on the type of Left.
Private Sub CheckCondition(ByVal row As Object, ByVal eventName As String, ByVal sourced As Boolean)
    Dim ref As String, kind As String, v As Variant
    ref = row("Left")
    ' An Actor-scope variable is Self's, so it needs a rule with Self.
    If Left$(ref, 4) = "Var." Then
        If Variables(Mid$(ref, 5))("Scope") = "Actor" Then RequireAt sourced, row, "Left", Mid$(ref, 5) & " は Scope が Actor の変数なので、Source のあるルールでだけ使えます"
    End If
    If Left$(ref, 6) = "Other." Then RequireAt IsOneOf(eventName, PairEvents), row, "Left", "Other は OnCollisionEnter・OnCollisionExit・OnTriggerEnter・OnTriggerExit・OnInteract のルールでだけ使えます"
    If ref = "Action" Then RequireAt IsOneOf(eventName, "OnActionDown|OnActionHeld|OnActionUp"), row, "Left", "Action は OnActionDown・OnActionHeld・OnActionUp のルールでだけ使えます"
    If ref = "Timer" Then RequireAt eventName = "OnTimer", row, "Left", "Timer は OnTimer のルールでだけ使えます"
    If ref = "Choice" Then RequireAt eventName = "OnChoice", row, "Left", "Choice は OnChoice のルールでだけ使えます"
    If ref = "Side" Then RequireAt IsOneOf(eventName, "OnCollisionEnter|OnTriggerEnter|OnInteract"), row, "Left", "Side は OnCollisionEnter・OnTriggerEnter・OnInteract のルールでだけ使えます"
    If ref = "TileTag" Then RequireAt IsOneOf(eventName, TileEvents), row, "Left", "TileTag は OnTileEnter と OnTileExit のルールでだけ使えます"
    If ref = "Anim" Then RequireAt eventName = "OnAnimEnd", row, "Left", "Anim は OnAnimEnd のルールでだけ使えます"
    kind = LeftKind(ref)
    v = row("Right")
    ' A variable on the right compares with its value now; it must have the type of Left.
    If VarType(v) = vbString Then
        If Left$(v, 10) = "Other.Var." Then
            RequireAt IsOneOf(eventName, PairEvents), row, "Right", "Other は OnCollisionEnter・OnCollisionExit・OnTriggerEnter・OnTriggerExit・OnInteract のルールでだけ使えます"
            RequireAt Variables.Exists(Mid$(v, 11)), row, "Right", Mid$(v, 11) & " は Variables の GameVariables に宣言されていない変数です"
            RequireAt Variables(Mid$(v, 11))("Scope") = "Actor", row, "Right", "Other.Var. で読めるのは Scope が Actor の変数だけです"
            RequireAt Variables(Mid$(v, 11))("Type") = kind, row, "Right", ref & " と比べる変数は " & kind & " 型にしてください"
            If kind <> "Number" Then RequireAt IsOneOf(row("Op"), "EQ|NE"), row, "Op", ref & " は数値ではないので EQ か NE で比べてください"
            Exit Sub
        End If
    End If
    If IsVarRef(v) Then
        RequireAt RefType(row, "Right", sourced) = kind, row, "Right", ref & " と比べる変数は " & kind & " 型にしてください"
        If kind <> "Number" Then RequireAt IsOneOf(row("Op"), "EQ|NE"), row, "Op", ref & " は数値ではないので EQ か NE で比べてください"
        Exit Sub
    End If
    If ref = "Side" Then RequireAt IsOneOf(CStr(v), "Top|Bottom|Left|Right"), row, "Right", "Side と比べる値は Top / Bottom / Left / Right です"
    Select Case kind
        Case "Number"
            RequireAt VarType(v) = vbDouble, row, "Right", ref & " と比べる値は数値です"
        Case "Bool"
            RequireAt IsOneOf(row("Op"), "EQ|NE"), row, "Op", ref & " は TRUE / FALSE なので EQ か NE で比べてください"
            RequireAt VarType(v) = vbBoolean, row, "Right", ref & " と比べる値は TRUE か FALSE です"
        Case Else
            RequireAt IsOneOf(row("Op"), "EQ|NE"), row, "Op", ref & " は文字列なので EQ か NE で比べてください"
            RequireAt VarType(v) <> vbBoolean, row, "Right", ref & " と比べる値は文字列です（空欄は空の文字列）"
            ' A blank Right compares with the empty string.
            row("Right") = CStr(v)
    End Select
End Sub

Private Function LeftKind(ByVal ref As String) As String
    If IsOneOf(ref, NumberRefs) Or Left$(ref, 6) = "Count." Or Left$(ref, 6) = "Timer." Or Left$(ref, 11) = "Self.Timer." Then
        LeftKind = "Number"
    ElseIf IsOneOf(ref, BoolRefs) Or Left$(ref, 5) = "Flag." Or Left$(ref, 6) = "Saved." Then
        LeftKind = "Bool"
    ElseIf Left$(ref, 4) = "Var." Then
        LeftKind = Variables(Mid$(ref, 5))("Type")
    ElseIf Left$(ref, 10) = "Other.Var." Then
        LeftKind = Variables(Mid$(ref, 11))("Type")
    Else
        LeftKind = "Text"
    End If
End Function

' Target, Value, X and Y of one rule row, by action.
Private Sub CheckRuleArguments(ByVal row As Object)
    Dim act As String, v As Variant, target As String, kind As String, contact As Boolean
    act = row("Action")
    v = row("Value")
    ' A number or TRUE in Target is no subject name; compare as text so it is reported.
    If VarType(row("Target")) = vbString Then target = row("Target")
    contact = IsOneOf(row("Event"), PairEvents)
    ' Var.<name> stands for a variable's value, only where a value may come from one.
    If IsVarRef(v) Then
        RequireAt IsOneOf(act, VarValueActions), row, "Value", act & " の Value には Var. を書けません"
        If Not IsOneOf(act, "SetVariable|ShowText|PopText") Then RequireAt RefType(row, "Value", Not IsEmpty(row("Source"))) = "Number", row, "Value", act & " の Value に書く変数は Number 型にしてください"
        ' Text shows a variable of any type.
        If act = "ShowText" Or act = "PopText" Then RefType row, "Value", Not IsEmpty(row("Source"))
    End If
    ' GridTurn bodies stand on cell centers.
    If Scenes(row("SceneID"))("Mode") = "Turn" And (act = "MoveTo" Or act = "Spawn") Then
        ' A place read from the mouse or a variable is rounded to a cell when used.
        If VarType(row("X")) <> vbString Then RequireAt IsEmpty(row("X")) Or row("X") = Int(Nz0(row("X"))), row, "X", "Turn のシーンでは座標をマスの中心（整数）で指定してください"
        If VarType(row("Y")) <> vbString Then RequireAt IsEmpty(row("Y")) Or row("Y") = Int(Nz0(row("Y"))), row, "Y", "Turn のシーンでは座標をマスの中心（整数）で指定してください"
    End If
    Select Case act
        Case "SetVariable", "AddVariable", "MulVariable", "DivVariable", "ClampVariable", "RandomInt"
            RequireAt Variables.Exists(IdField(row, "Target")), row, "Target", "Variables の GameVariables に宣言されていない変数です"
            kind = Variables(row("Target"))("Type")
            If Variables(row("Target"))("Scope") = "Actor" Then RequireAt Not IsEmpty(row("Source")), row, "Target", row("Target") & " は Scope が Actor の変数なので、Source のあるルールでだけ使えます"
            If act <> "SetVariable" Then
                RequireAt kind = "Number", row, "Target", act & " は Number 型の変数にだけ使えます"
                CheckArithmetic row
            ElseIf IsVarRef(v) Then
                RequireAt RefType(row, "Value", Not IsEmpty(row("Source"))) = kind, row, "Value", "Target と同じ型（" & kind & "）の変数を指定してください"
            ElseIf kind = "Number" Then
                RequireAt VarType(v) = vbDouble, row, "Value", "Number 型の変数に設定する値は数値です"
            ElseIf kind = "Bool" Then
                RequireAt VarType(v) = vbBoolean, row, "Value", "Bool 型の変数に設定する値は TRUE か FALSE です"
            Else
                RequireAt VarType(v) <> vbBoolean, row, "Value", "Text 型の変数に設定する値は文字列です"
                row("Value") = CStr(v)
            End If
        Case "SetFlag", "ClearFlag", "SetTimer", "CancelTimer"
            ' Self.<name> is a timer of Self's own.
            If act <> "SetFlag" And act <> "ClearFlag" And Left$(target, 5) = "Self." Then
                RequireAt IsIdentifier(Mid$(target, 6)), row, "Target", "Self. の後にタイマー名を指定してください"
                RequireAt Not IsEmpty(row("Source")), row, "Target", "Self のタイマーは、Source のあるルールでだけ使えます"
            Else
                IdField row, "Target"
            End If
            If act = "CancelTimer" Then RequireAt IsEmpty(v), row, "Value", "CancelTimer の Value は空欄です"
            If act = "SetTimer" And Not IsVarRef(v) Then
                RequireAt VarType(v) = vbDouble, row, "Value", "SetTimer の Value はミリ秒の数値です"
                RequireAt v > 0, row, "Value", "SetTimer の Value は 1 以上のミリ秒です"
                If Scenes(row("SceneID"))("Mode") = "Turn" Then RequireAt v = Int(v), row, "Value", "Turn のシーンの SetTimer の Value はターン数（整数）です"
            End If
        Case "PlayAnim", "PlayAnimOnce", "SetSprite"
            CheckSubject row, True, contact, True
            If act <> "SetSprite" Then
                RequireAt AnimClips.Exists(v), row, "Value", "Animation の Clips にない AnimID です"
            Else
                RequireAt Sprites.Exists(v), row, "Value", "Assets の Sprites にない SpriteID です"
            End If
        Case "Blink", "SetAngle", "SetOpacity"
            CheckSubject row, True, contact, True
            RequireAt VarType(v) = vbDouble, row, "Value", act & " の Value は数値です"
            If act = "Blink" Then RequireAt v >= 1 And v <= 60000, row, "Value", "Blink の Value は 1〜60000 のミリ秒です"
            If act = "SetAngle" Then RequireAt Abs(v) <= 3600, row, "Value", "SetAngle の Value は -3600〜3600 の角度（度）です"
            If act = "SetOpacity" Then RequireAt v >= 0 And v <= 100, row, "Value", "SetOpacity の Value は 0〜100 です"
        Case "SetScale"
            CheckSubject row, True, contact, True
            RequireAt IsEmpty(v), row, "Value", "SetScale の Value は空欄です（X が幅、Y が高さの倍率）"
            RequireAt Not IsEmpty(row("X")) Or Not IsEmpty(row("Y")), row, "X", "SetScale には X（幅の倍率）か Y（高さの倍率）が必要です"
            RequireAt IsEmpty(row("X")) Or (Nz0(row("X")) >= 0.1 And Nz0(row("X")) <= 10), row, "X", "倍率は 0.1〜10 です"
            RequireAt IsEmpty(row("Y")) Or (Nz0(row("Y")) >= 0.1 And Nz0(row("Y")) <= 10), row, "Y", "倍率は 0.1〜10 です"
        Case "PopText"
            CheckSubject row, True, contact, True
            RequireAt Not IsEmpty(v), row, "Value", "出す文を Value に書いてください"
            If Not IsVarRef(v) Then row("Value") = CStr(v)
        Case "Burst"
            CheckSubject row, True, contact, True
            RequireAt Sprites.Exists(v), row, "Value", "Burst の Value は粒の見た目（Assets の Sprites の SpriteID）です"
            RequireAt Not IsEmpty(row("X")), row, "X", "Burst には X（粒の数）が必要です"
            RequireAt row("X") = Int(Nz0(row("X"))) And row("X") >= 1 And row("X") <= 32, row, "X", "粒の数は 1〜32 の整数です"
            RequireAt Not IsEmpty(row("Y")), row, "Y", "Burst には Y（速さ）が必要です"
            RequireAt row("Y") > 0 And row("Y") <= 100, row, "Y", "粒の速さは 0 より大きく 100 以下です"
        Case "SetCameraTarget"
            If IsOneOf(target, "Self|Other|Spawned") Then
                CheckSubject row, True, contact, True
            Else
                CheckObjectTarget row
            End If
            RequireAt IsEmpty(v), row, "Value", "SetCameraTarget の Value は空欄です"
        Case "FadeOut", "FadeIn"
            RequireAt IsEmpty(row("Target")), row, "Target", act & " の Target は空欄です"
            RequireAt VarType(v) = vbDouble, row, "Value", act & " の Value はミリ秒の数値です"
            RequireAt v >= 1 And v <= 60000, row, "Value", act & " の Value は 1〜60000 のミリ秒です"
        Case "SetVolume"
            RequireAt AudioClips.Exists(IdField(row, "Target")), row, "Target", "Assets の Audio にない AudioID です"
            RequireAt VarType(v) = vbDouble, row, "Value", "SetVolume の Value は 0〜100 の音量です"
            RequireAt v >= 0 And v <= 100, row, "Value", "SetVolume の Value は 0〜100 の音量です"
        Case "FadeBGM"
            RequireAt IsEmpty(row("Target")), row, "Target", "FadeBGM の Target は空欄です（鳴っている BGM が変わります）"
            RequireAt VarType(v) = vbDouble, row, "Value", "FadeBGM の Value はミリ秒の数値です"
            RequireAt v >= 1 And v <= 60000, row, "Value", "FadeBGM の Value は 1〜60000 のミリ秒です"
            RequireAt IsEmpty(row("X")) Or (Nz0(row("X")) >= 0 And Nz0(row("X")) <= 100), row, "X", "FadeBGM の X は行き先の音量（0〜100）です"
        Case "CameraShake"
            RequireAt VarType(v) = vbDouble, row, "Value", "CameraShake の Value は揺らすミリ秒の数値です"
            RequireAt v > 0, row, "Value", "CameraShake の Value は 1 以上のミリ秒です"
            RequireAt Not IsEmpty(row("X")) Or Not IsEmpty(row("Y")), row, "X", "CameraShake には X か Y の揺れ幅（マス）が必要です"
            RequireAt Nonnegative(row("X")), row, "X", "揺れ幅は 0 以上です"
            RequireAt Nonnegative(row("Y")), row, "Y", "揺れ幅は 0 以上です"
        Case "SetVelocity", "AddVelocity", "MoveTo", "Jump", "Damage", "Heal"
            CheckSubject row, act <> "Jump", contact, act = "SetVelocity" Or act = "AddVelocity"
            If act = "MoveTo" Then RequireAt Not IsEmpty(row("X")) And Not IsEmpty(row("Y")), row, "X", "MoveTo には X と Y の座標が必要です"
            If act = "SetVelocity" Or act = "AddVelocity" Then RequireAt Not IsEmpty(row("X")) Or Not IsEmpty(row("Y")), row, "X", act & " には X か Y の速度が必要です"
            If (act = "Jump" Or act = "Damage" Or act = "Heal") And Not IsVarRef(v) Then
                RequireAt VarType(v) = vbDouble, row, "Value", act & " の Value は数値です"
                RequireAt v > 0, row, "Value", act & " の Value は正の数です"
            End If
        Case "Launch", "Aim"
            CheckSubject row, True, contact, True
            If act = "Launch" Then
                RequireAt IsEmpty(v), row, "Value", "Launch の Value は空欄です（X が速さ、Y が角度）"
            Else
                IdField row, "Value"
            End If
            RequireAt Not IsEmpty(row("X")), row, "X", act & " には X（速さ）が必要です"
            RequireAt row("X") >= 0, row, "X", "速さは 0 以上です"
            If act = "Launch" Then RequireAt Not IsEmpty(row("Y")), row, "Y", "Launch には Y（角度。0 が右、90 が下、-90 が上）が必要です"
        Case "Spawn"
            RequireAt PrefabTypes.Exists(IdField(row, "Target")), row, "Target", "Prefabs の Types にない PrefabID です"
            RequireAt PrefabTypes(row("Target"))("PoolSize") >= 1, row, "Target", row("Target") & " の PoolSize が 0 なので Spawn できません（Prefabs の Types で 1 以上にしてください）"
            RequireAt IsEmpty(v) Or VarType(v) = vbDouble, row, "Value", "Spawn の Value は速さの数値か空欄です"
            If IsEmpty(row("Source")) Then RequireAt Not IsEmpty(row("X")) And Not IsEmpty(row("Y")), row, "X", "Source のないルールの Spawn には X と Y の座標が必要です"
        Case "Destroy"
            If target = "Self" Or target = "Other" Then
                CheckSubject row, True, contact
            Else
                CheckObjectTarget row
            End If
        Case "SetActive"
            CheckObjectTarget row
            RequireAt VarType(v) = vbBoolean, row, "Value", "SetActive の Value は TRUE か FALSE です"
        Case "ShowText"
            RequireAt Not IsEmpty(v), row, "Value", "表示する文を Value に書いてください"
            row("Value") = CStr(v)
        Case "PlaySE", "PlayBGM"
            RequireAt AudioClips.Exists(IdField(row, "Target")), row, "Target", "Assets の Audio にない AudioID です"
            kind = Mid$(act, 5)
            RequireAt AudioClips(row("Target"))("Kind") = kind, row, "Target", act & " には Kind が " & kind & " の AudioID を指定してください"
        Case "LoadScene"
            RequireAt Scenes.Exists(IdField(row, "Target")), row, "Target", "Settings の SceneSettings にない SceneID です"
        Case "StopBGM"
            RequireAt IsEmpty(row("Target")), row, "Target", "StopBGM の Target は空欄です"
        Case "Pause", "Resume", "Retry"
            RequireAt IsEmpty(row("Target")), row, "Target", act & " の Target は空欄です"
            RequireAt IsEmpty(v), row, "Value", act & " の Value は空欄です"
        Case "SaveGame", "LoadGame", "DeleteSave"
            IdField row, "Target"
            RequireAt IsEmpty(v), row, "Value", act & " の Value は空欄です（スロット名は Target に書きます）"
        Case "Win", "GameOver"
            ' The scene Confirm goes on to after the end; blank retries.
            If Not IsEmpty(row("Target")) Then RequireAt Scenes.Exists(IdField(row, "Target")), row, "Target", "Settings の SceneSettings にない SceneID です（空欄なら Confirm でやり直します）"
        Case "Lookup", "LookupFloor", "PickRow"
            CheckTableAction row
        Case "ShowDialogue"
            RequireAt IsEmpty(row("Target")), row, "Target", "ShowDialogue の Target は空欄です（LineID は Value に書きます）"
            RequireAt DialogueLines.Exists(IdField(row, "Value")), row, "Value", "UI の Dialogues にない LineID です"
            CheckDialogueKeys row
    End Select
End Sub

' A dialogue is read with Confirm; one that reaches a line with choices also needs MoveUp
' and MoveDown to pick one.
Private Sub CheckDialogueKeys(ByVal row As Object)
    Dim scene As String, todo As Collection, seen As Object, lineID As String, choice As Variant, choices As Boolean, k As Variant
    scene = row("SceneID")
    RequireAt BindsAction(scene, "Confirm"), row, "Value", "会話を進めるため、Input の Bindings でこのシーンに Confirm を割り当ててください"
    Set todo = New Collection
    Set seen = Dict()
    todo.Add CStr(row("Value"))
    Do While todo.Count > 0
        lineID = todo(1)
        todo.Remove 1
        If Len(lineID) > 0 And Not seen.Exists(lineID) Then
            seen.Add lineID, True
            If DialogueChoices.Exists(lineID) Then
                choices = True
                For Each choice In DialogueChoices(lineID)
                    todo.Add CStr(choice("NextID"))
                Next
            Else
                todo.Add CStr(DialogueLines(lineID)("NextID"))
            End If
        End If
    Loop
    If choices Then
        For Each k In Array("MoveUp", "MoveDown")
            RequireAt BindsAction(scene, CStr(k)), row, "Value", "選択肢を選ぶため、Input の Bindings でこのシーンに MoveUp と MoveDown を割り当ててください"
        Next
    End If
End Sub

Private Function BindsAction(ByVal scene As String, ByVal action As String) As Boolean
    Dim key As Variant
    If Not KeyBindings.Exists(scene) Then Exit Function
    For Each key In KeyBindings(scene).Keys
        If KeyBindings(scene)(key) = action Then
            BindsAction = True
            Exit Function
        End If
    Next
End Function

' Mul, Div, Clamp and RandomInt: Value, X and Y by action.
Private Sub CheckArithmetic(ByVal row As Object)
    Dim act As String, v As Variant
    act = row("Action")
    v = row("Value")
    Select Case act
        Case "AddVariable", "MulVariable", "DivVariable"
            If Not IsVarRef(v) Then
                RequireAt VarType(v) = vbDouble, row, "Value", act & " の Value は数値です"
                If act = "DivVariable" Then RequireAt v <> 0, row, "Value", "0 では割れません"
            End If
        Case "ClampVariable"
            RequireAt IsEmpty(v), row, "Value", "ClampVariable の Value は空欄です（X が下限、Y が上限）"
            RequireAt Not IsEmpty(row("X")) Or Not IsEmpty(row("Y")), row, "X", "ClampVariable には X（下限）か Y（上限）が必要です"
            If Not IsEmpty(row("X")) And Not IsEmpty(row("Y")) Then RequireAt row("X") <= row("Y"), row, "Y", "上限 Y は下限 X 以上にしてください"
        Case "RandomInt"
            RequireAt IsEmpty(v), row, "Value", "RandomInt の Value は空欄です（X が最小、Y が最大）"
            RequireAt Not IsEmpty(row("X")) And Not IsEmpty(row("Y")), row, "X", "RandomInt には X（最小）と Y（最大）の整数が必要です"
            RequireAt row("X") = Int(row("X")), row, "X", "X は整数です"
            RequireAt row("Y") = Int(row("Y")), row, "Y", "Y は整数です"
            RequireAt row("X") <= row("Y"), row, "Y", "最大 Y は最小 X 以上にしてください"
    End Select
End Sub

Private Function IsVarRef(ByVal v As Variant) As Boolean
    If VarType(v) = vbString Then IsVarRef = (Left$(v, 4) = "Var.")
End Function

' The type of the variable a Var.<name> value names; the variable must be declared.
Private Function RefType(ByVal row As Object, ByVal column As String, ByVal sourced As Boolean) As String
    Dim name As String
    name = Mid$(row(column), 5)
    RequireAt Variables.Exists(name), row, column, name & " は Variables の GameVariables に宣言されていない変数です"
    If Variables(name)("Scope") = "Actor" Then RequireAt sourced, row, column, name & " は Scope が Actor の変数なので、Source のあるルールでだけ使えます"
    RefType = Variables(name)("Type")
End Function

Private Function Nz0(ByVal v As Variant) As Double
    If Not IsEmpty(v) Then Nz0 = v
End Function

Private Function Nonnegative(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then
        Nonnegative = True
    Else
        Nonnegative = (v >= 0)
    End If
End Function

' Self needs a Source; Other only exists in contact events and OnInteract. Spawned, where
' allowed, is checked against the rule's earlier rows once the rule is complete.
Private Sub CheckSubject(ByVal row As Object, ByVal otherAllowed As Boolean, ByVal contact As Boolean, Optional ByVal spawnedAllowed As Boolean = False)
    Dim target As String
    If VarType(row("Target")) = vbString Then target = row("Target")
    If spawnedAllowed Then
        If target = "Spawned" Then Exit Sub
        RequireAt target = "Self" Or target = "Other", row, "Target", row("Action") & " の Target は Self・Other・Spawned のいずれかです"
    End If
    If otherAllowed Then
        RequireAt target = "Self" Or target = "Other", row, "Target", row("Action") & " の Target は Self か Other です"
    Else
        RequireAt target = "Self", row, "Target", row("Action") & " の Target は Self です"
    End If
    If target = "Self" Then RequireAt Not IsEmpty(row("Source")), row, "Target", "Self は Rules の Source に Tag を指定したルールでだけ使えます"
    If target = "Other" Then RequireAt contact, row, "Target", "Other は OnCollisionEnter・OnCollisionExit・OnTriggerEnter・OnTriggerExit・OnInteract のルールでだけ使えます"
End Sub

Private Sub CheckObjectTarget(ByVal row As Object)
    RequireAt VarType(row("Target")) = vbString, row, "Target", "Target に ObjectID を指定してください"
    RequireAt Objects.Exists(row("Target")), row, "Target", "Hierarchy の GameObjects にない ObjectID です"
    RequireAt Objects(row("Target"))("SceneID") = row("SceneID"), row, "Target", "同じシーンの個体を指定してください"
End Sub

' A scene gets PoolSize slots for every prefab its rules spawn; with its placed objects they
' must stay within the per-scene limit.
Private Sub CountPools()
    Dim key As Variant, row As Variant, scene As String, prefab As String, total As Long, p As Variant
    Set ScenePools = Dict()
    For Each key In Rules.Keys
        For Each row In Rules(key)
            If row("Action") = "Spawn" Then
                scene = row("SceneID")
                prefab = row("Target")
                If Not ScenePools.Exists(scene) Then ScenePools.Add scene, Dict()
                If Not ScenePools(scene).Exists(prefab) Then
                    CheckControllerMode ControllerKind("", prefab), Scenes(scene)("Mode"), row, "Target", prefab
                    CheckOneWay "", prefab, row, "Target", prefab, Scenes(scene)("Mode")
                    ScenePools(scene).Add prefab, CLng(PrefabTypes(prefab)("PoolSize"))
                    total = 0
                    If objectCounts.Exists(scene) Then total = objectCounts(scene)
                    For Each p In ScenePools(scene).Items
                        total = total + p
                    Next
                    RequireAt total <= MaxObjectsPerScene, row, "Target", "置いた個体と Spawn の枠（PoolSize）の合計が、1 つのシーンの上限 " & MaxObjectsPerScene & " を超えます"
                End If
            End If
        Next
    Next
End Sub

Private Sub CheckLeft(ByVal row As Object)
    Dim v As Variant
    v = row("Left")
    RequireAt VarType(v) = vbString, row, "Left", "Left に参照名を指定してください"
    If IsOneOf(v, "Self.Tag|Other.Tag|Action|Timer|Choice|Side|TileTag|Anim|" & BoolRefs & "|" & NumberRefs) Then Exit Sub
    If Left$(v, 6) = "Saved." Then
        RequireAt IsIdentifier(Mid$(v, 7)), row, "Left", "Saved. の後にスロット名を指定してください"
        Exit Sub
    End If
    If Left$(v, 4) = "Var." Then
        RequireAt Variables.Exists(Mid$(v, 5)), row, "Left", Mid$(v, 5) & " は Variables の GameVariables に宣言されていない変数です"
    ElseIf Left$(v, 10) = "Other.Var." Then
        RequireAt Variables.Exists(Mid$(v, 11)), row, "Left", Mid$(v, 11) & " は Variables の GameVariables に宣言されていない変数です"
        RequireAt Variables(Mid$(v, 11))("Scope") = "Actor", row, "Left", "Other.Var. で読めるのは Scope が Actor の変数だけです"
    ElseIf Left$(v, 6) = "Timer." Then
        RequireAt IsIdentifier(Mid$(v, 7)), row, "Left", "Timer. の後にタイマー名を指定してください"
    ElseIf Left$(v, 11) = "Self.Timer." Then
        RequireAt IsIdentifier(Mid$(v, 12)), row, "Left", "Self.Timer. の後にタイマー名を指定してください"
    ElseIf Left$(v, 5) = "Flag." Then
        RequireAt IsIdentifier(Mid$(v, 6)), row, "Left", "Flag. の後にフラグ名を指定してください"
    ElseIf Left$(v, 6) = "Count." Then
        RequireAt IsIdentifier(Mid$(v, 7)), row, "Left", "Count. の後に Tag を指定してください"
    Else
        RequireAt False, row, "Left", "Left は Self.Tag / Self.HP / Self.MaxHP / Self.X / Self.Y / Self.VX / Self.VY / Self.Invincible / Self.Grounded（Grounded 以外は Self を Other にしたものも）/ Var.<変数名> / Other.Var.<変数名> / Flag.<名前> / Count.<Tag> / Timer.<名前> / Self.Timer.<名前> / Saved.<スロット名> / Action / Timer / Choice / Side / TileTag / Anim / Random / Mouse.X / Mouse.Y / Mouse.InView のいずれかです"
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
