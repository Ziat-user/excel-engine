Option Explicit

' Rules from Scripts / Rules (docs/v2段階3計画.md). An event evaluates each of its rules in
' table order: a rule without Source once, a rule with Source once for every live actor
' with that Tag, as Self. Conditions are checked once, then every row runs in Order.
' Destroy and Spawn are reserved and take effect at the commit of the step.
Private Const MaxActionsPerStep As Long = 256
Private byEvent As Object          ' event -> Collection of RuleIDs of this scene
Private values As Object           ' variable -> value
Private flags As Object            ' flag -> True while set
Private timers As Object           ' timer -> milliseconds left
Private expiring As Object         ' timers run out this step whose OnTimer has not fired yet
Private serials As Object          ' PrefabID -> last number given to a spawned actor
Private actionCount As Long
Private actionNow As String, timerNow As String, choiceNow As String
' The side of Self that touched Other, and the Tag of the tile, for the event being fired.
Private sideNow As String, tileTagNow As String
' The actor the last Spawn of the running rule made, 0 if none or if it failed.
Private spawnedNow As Long
Private lastWarning As String
' Game-scope variables and flags as they were when this scene was entered, for Retry.
Private entryValues As Object, entryFlags As Object
' The open dialogue line, "" when none, and the chosen row of its choices.
Private lineNow As String, cursorNow As Long
' Set when the dialogue changes, so it is redrawn only then.
Public DialogueDirty As Boolean
' A LoadScene waiting for the end of the step and for the dialogue to close.
Public PendingScene As String
' "", "Win" or "GameOver": the run ends after the step that set it.
Public GameResult As String
' Set when a variable changes, so the HUD is redrawn only then.
Public HudDirty As Boolean

' Called by BeginRun after ResetWorld. how is "Play" (a fresh game), "LoadScene" (Game-scope
' variables and flags carry over) or "Retry" (back to how this scene was entered).
Public Sub ResetScripts(ByVal sceneID As String, ByVal how As String)
    Dim key As Variant, row As Object, ev As String
    Set byEvent = Dict()
    For Each key In Rules.Keys
        Set row = Rules(key)(1)
        If row("SceneID") = sceneID Then
            ev = row("Event")
            If Not byEvent.Exists(ev) Then byEvent.Add ev, New Collection
            byEvent(ev).Add CStr(key)
        End If
    Next
    If how = "Retry" And Not entryValues Is Nothing Then
        Set values = Copied(entryValues)
        Set flags = Copied(entryFlags)
    Else
        If how <> "LoadScene" Or values Is Nothing Then
            Set values = Dict()
            Set flags = Dict()
        End If
        ' Qualified: the Variables sheet's code name would hide the dictionary.
        For Each key In DataLoader.Variables.Keys
            Set row = DataLoader.Variables(key)
            If row("Scope") = "Scene" Or Not values.Exists(key) Then values(key) = InitialValue(row)
        Next
        Set entryValues = Copied(values)
        Set entryFlags = Copied(flags)
    End If
    Set timers = Dict()
    Set serials = Dict()
    GameResult = ""
    PendingScene = ""
    lineNow = ""
    cursorNow = 0
    DialogueDirty = True
    lastWarning = ""
    HudDirty = True
    actionCount = 0
End Sub

Private Function InitialValue(ByVal row As Object) As Variant
    If Not IsEmpty(row("Initial")) Then
        InitialValue = row("Initial")
        Exit Function
    End If
    Select Case row("Type")
        Case "Number": InitialValue = 0#
        Case "Bool": InitialValue = False
        Case Else: InitialValue = ""
    End Select
End Function

Private Function Copied(ByVal source As Object) As Object
    Dim key As Variant
    Set Copied = Dict()
    For Each key In source.Keys
        Copied.Add key, source(key)
    Next
End Function

' --- The parts of one step, in the order StepWorld calls them -------------------------------

Public Sub BeginScriptStep()
    actionCount = 0
End Sub

Public Sub FireStart()
    actionCount = 0
    FireAll "OnStart"
    CommitChanges
End Sub

' Every timer counts down first; those that ran out then fire OnTimer in the order they
' were first set. A timer set by OnTimer starts counting in the next step. Realtime counts
' milliseconds, Turn counts turns.
Public Sub StepTimers(ByVal amount As Double)
    Dim names As Variant, i As Long, expired As Collection, name As Variant
    If timers.Count = 0 Then Exit Sub
    Set expired = New Collection
    Set expiring = Dict()
    names = timers.Keys
    For i = 0 To UBound(names)
        timers(names(i)) = timers(names(i)) - amount
        If timers(names(i)) <= 0.000001 Then
            timers.Remove names(i)
            expired.Add names(i)
            expiring.Add names(i), True
        End If
    Next
    ' One that an earlier OnTimer of this step cancelled does not fire.
    For Each name In expired
        If expiring.Exists(name) Then
            expiring.Remove name
            timerNow = name
            FireAll "OnTimer"
        End If
    Next
    Set expiring = Nothing
    timerNow = ""
End Sub

Public Sub FireInputEvents()
    Dim action As Variant
    For Each action In BoundActions()
        If ActionDown(CStr(action)) Then
            actionNow = action
            FireAll "OnActionDown"
        End If
    Next
    For Each action In BoundActions()
        If ActionHeld(CStr(action)) Then
            actionNow = action
            FireAll "OnActionHeld"
        End If
    Next
    For Each action In BoundActions()
        If ActionUp(CStr(action)) Then
            actionNow = action
            FireAll "OnActionUp"
        End If
    Next
    actionNow = ""
End Sub

' Pairs that touch this step and did not last step, then pairs that touched and no longer
' do, then the tiles. A reserved removal leaves the pair out; so does a removal that ended
' the contact (OnDestroy covers that).
Public Sub FireContacts()
    Dim key As Variant, parts As Variant, a As Long, b As Long, ev As String
    ' Keys is a copy; a key gone meanwhile is skipped rather than read, which would add it back.
    For Each key In ContactNow.Keys
        If Not ContactNow.Exists(key) Then
        ElseIf Not ContactBefore.Exists(key) Then
            parts = Split(key, "|")
            a = CLng(parts(0))
            b = CLng(parts(1))
            If ContactNow(key) = ContactTrigger Then ev = "OnTriggerEnter" Else ev = "OnCollisionEnter"
            sideNow = ContactSide(a, b)
            If Live(a) And Live(b) Then FireFor ev, a, b
            sideNow = ContactSide(b, a)
            If Live(a) And Live(b) Then FireFor ev, b, a
        End If
    Next
    sideNow = ""
    For Each key In ContactBefore.Keys
        If Not ContactNow.Exists(key) Then
            parts = Split(key, "|")
            a = CLng(parts(0))
            b = CLng(parts(1))
            If ContactBefore(key) = ContactTrigger Then ev = "OnTriggerExit" Else ev = "OnCollisionExit"
            If Live(a) And Live(b) Then FireFor ev, a, b
            If Live(a) And Live(b) Then FireFor ev, b, a
        End If
    Next
    FireTiles TileNow, TileBefore, "OnTileEnter"
    FireTiles TileBefore, TileNow, "OnTileExit"
End Sub

' Actor and tile Tag pairs in one set and not the other.
Private Sub FireTiles(ByVal found As Object, ByVal against As Object, ByVal ev As String)
    Dim key As Variant, cut As Long, i As Long
    If found.Count = 0 Or Not byEvent.Exists(ev) Then Exit Sub
    For Each key In found.Keys
        If Not against.Exists(key) Then
            cut = InStr(key, "|")
            i = CLng(Left$(key, cut - 1))
            tileTagNow = Mid$(key, cut + 1)
            If Live(i) Then FireFor ev, i, 0
        End If
    Next
    tileTagNow = ""
End Sub

' Spawns become live and reserved removals happen, each removal after its OnDestroy.
' A reservation stands even if the actor was switched off meanwhile, so it never comes back.
' Rules run by OnDestroy may reserve more; they are done in the same commit.
Public Sub CommitChanges()
    Dim i As Long, again As Boolean
    Do
        again = False
        For i = 1 To ActorCount
            If Actors(i).Spawning Then
                Actors(i).Spawning = False
                Actors(i).Alive = ChainActive(i)
            End If
        Next
        For i = 1 To ActorCount
            If Actors(i).Pending Then
                FireFor "OnDestroy", i, 0
                Remove i
                again = True
            End If
        Next
    Loop While again
End Sub

Public Sub FireAfterUpdate()
    FireAll "OnAfterUpdate"
End Sub

Public Sub FireTurn()
    FireAll "OnTurn"
End Sub

' A GridTurn mover walked into another body: the bumped one is Self, the mover Other.
Public Sub FireInteract(ByVal bumped As Long, ByVal mover As Long)
    sideNow = SideOf(bumped, mover)
    FireFor "OnInteract", bumped, mover
    sideNow = ""
End Sub

' --- Dialogue ---------------------------------------------------------------------------------

Public Function DialogueOpen() As Boolean
    DialogueOpen = Len(lineNow) > 0
End Function

' "" closes the dialogue.
Private Sub OpenLine(ByVal lineID As String)
    lineNow = lineID
    cursorNow = 0
    If Len(lineID) > 0 Then
        If DialogueChoices.Exists(lineID) Then cursorNow = 1
    End If
    DialogueDirty = True
End Sub

' A step while a dialogue is open: only Confirm, MoveUp and MoveDown do anything. A choice
' moves on to its NextID first, then OnChoice runs and may open another line instead.
Public Sub StepDialogue()
    Dim picked As Object, count As Long
    If DialogueChoices.Exists(lineNow) Then
        count = DialogueChoices(lineNow).Count
        If ActionDown("MoveUp") And cursorNow > 1 Then
            cursorNow = cursorNow - 1
            DialogueDirty = True
        End If
        If ActionDown("MoveDown") And cursorNow < count Then
            cursorNow = cursorNow + 1
            DialogueDirty = True
        End If
        If ActionDown("Confirm") Then
            Set picked = DialogueChoices(lineNow)(cursorNow)
            OpenLine CStr(picked("NextID"))
            choiceNow = picked("ChoiceID")
            FireAll "OnChoice"
            choiceNow = ""
            CommitChanges
        End If
    ElseIf ActionDown("Confirm") Then
        OpenLine CStr(DialogueLines(lineNow)("NextID"))
    End If
End Sub

Public Function DialogueLine() As String
    DialogueLine = lineNow
End Function

Public Function DialogueCursor() As Long
    DialogueCursor = cursorNow
End Function

' --- Evaluating rules -------------------------------------------------------------------------

Private Function Live(ByVal i As Long) As Boolean
    If i < 1 Then Exit Function
    Live = Actors(i).Alive And Not Actors(i).Pending
End Function

Private Sub FireAll(ByVal ev As String)
    Dim id As Variant, source As String, i As Long
    If Not byEvent.Exists(ev) Then Exit Sub
    For Each id In byEvent(ev)
        source = CStr(Rules(id)(1)("Source"))
        If Len(source) = 0 Then
            RunRule CStr(id), 0, 0
        Else
            For i = 1 To ActorCount
                If Live(i) Then
                    If Actors(i).Tag = source Then RunRule CStr(id), i, 0
                End If
            Next
        End If
    Next
End Sub

' Rules of the event whose Source is the Tag of self. OnDestroy also runs those without
' Source, with no Self. In a contact event a pair stops as soon as either side is reserved
' for removal or switched off; in a tile event, as soon as Self is.
Private Sub FireFor(ByVal ev As String, ByVal self As Long, ByVal other As Long)
    Dim id As Variant, source As String
    If Not byEvent.Exists(ev) Then Exit Sub
    For Each id In byEvent(ev)
        If other > 0 Then
            If Not (Live(self) And Live(other)) Then Exit Sub
        ElseIf ev <> "OnDestroy" Then
            If Not Live(self) Then Exit Sub
        End If
        source = CStr(Rules(id)(1)("Source"))
        If Len(source) = 0 Then
            If ev = "OnDestroy" Then RunRule CStr(id), 0, 0
        ElseIf source = Actors(self).Tag Then
            RunRule CStr(id), self, other
        End If
    Next
End Sub

Private Sub RunRule(ByVal id As String, ByVal self As Long, ByVal other As Long)
    Dim cond As Variant, row As Variant
    If RuleConditions.Exists(id) Then
        For Each cond In RuleConditions(id)
            If Not Holds(cond, self, other) Then Exit Sub
        Next
    End If
    spawnedNow = 0
    For Each row In Rules(id)
        actionCount = actionCount + 1
        RequireAt actionCount <= MaxActionsPerStep, row, "RuleID", "1 ステップで実行した命令が " & MaxActionsPerStep & " 個を超えました。ルールが互いを呼び続けていないか確認してください"
        Perform row, self, other
    Next
End Sub

Private Function Holds(ByVal cond As Object, ByVal self As Long, ByVal other As Long) As Boolean
    Dim v As Variant, r As Variant
    v = Reference(CStr(cond("Left")), self, other)
    r = Resolved(cond("Right"))
    If VarType(v) = vbDouble Or VarType(v) = vbLong Then
        Select Case cond("Op")
            Case "EQ": Holds = (CDbl(v) = r)
            Case "NE": Holds = (CDbl(v) <> r)
            Case "LT": Holds = (CDbl(v) < r)
            Case "LE": Holds = (CDbl(v) <= r)
            Case "GT": Holds = (CDbl(v) > r)
            Case "GE": Holds = (CDbl(v) >= r)
        End Select
    ElseIf VarType(v) = vbBoolean Then
        If cond("Op") = "EQ" Then Holds = (v = r) Else Holds = (v <> r)
    Else
        If cond("Op") = "EQ" Then Holds = (CStr(v) = CStr(r)) Else Holds = (CStr(v) <> CStr(r))
    End If
End Function

Private Function Reference(ByVal ref As String, ByVal self As Long, ByVal other As Long) As Variant
    Select Case ref
        Case "Self.Tag": Reference = Actors(self).Tag
        Case "Other.Tag": Reference = Actors(other).Tag
        Case "Self.HP": Reference = Actors(self).HP
        Case "Other.HP": Reference = Actors(other).HP
        Case "Self.Grounded": Reference = Actors(self).Grounded
        Case "Self.MaxHP": Reference = Actors(self).MaxHP
        Case "Other.MaxHP": Reference = Actors(other).MaxHP
        Case "Self.X": Reference = Actors(self).X
        Case "Self.Y": Reference = Actors(self).Y
        Case "Self.VX": Reference = Actors(self).VX
        Case "Self.VY": Reference = Actors(self).VY
        Case "Other.X": Reference = Actors(other).X
        Case "Other.Y": Reference = Actors(other).Y
        Case "Other.VX": Reference = Actors(other).VX
        Case "Other.VY": Reference = Actors(other).VY
        Case "Action": Reference = actionNow
        Case "Timer": Reference = timerNow
        Case "Choice": Reference = choiceNow
        Case "Side": Reference = sideNow
        Case "TileTag": Reference = tileTagNow
        ' A fresh draw at every evaluation, 1 to 100.
        Case "Random": Reference = CDbl(1 + Int(NextRandom() * 100))
        Case Else
            If Left$(ref, 4) = "Var." Then
                Reference = values(Mid$(ref, 5))
            ElseIf Left$(ref, 5) = "Flag." Then
                Reference = flags.Exists(Mid$(ref, 6))
            ElseIf Left$(ref, 6) = "Count." Then
                Reference = CDbl(CountTag(Mid$(ref, 7)))
            End If
    End Select
End Function

Private Function CountTag(ByVal tag As String) As Long
    Dim i As Long
    For i = 1 To ActorCount
        If Live(i) Then
            If Actors(i).Tag = tag Then CountTag = CountTag + 1
        End If
    Next
End Function

' A value written as Var.<name> is the variable's value now; any other value is itself. The
' loader allows Var. only where a variable's value may stand.
Private Function Resolved(ByVal v As Variant) As Variant
    If VarType(v) = vbString Then
        If Left$(v, 4) = "Var." Then
            Resolved = values(Mid$(v, 5))
            Exit Function
        End If
    End If
    Resolved = v
End Function

' --- Actions ----------------------------------------------------------------------------------

Private Sub Perform(ByVal row As Object, ByVal self As Long, ByVal other As Long)
    Dim t As Long, v As Variant, low As Double, high As Double
    v = Resolved(row("Value"))
    Select Case row("Action")
        Case "SetVariable"
            values(row("Target")) = v
            HudDirty = True
        Case "AddVariable"
            values(row("Target")) = values(row("Target")) + v
            HudDirty = True
        Case "MulVariable"
            values(row("Target")) = values(row("Target")) * v
            HudDirty = True
        Case "DivVariable"
            RequireAt v <> 0, row, "Value", "0 で割ろうとしました（" & CStr(row("Value")) & "）"
            values(row("Target")) = values(row("Target")) / v
            HudDirty = True
        Case "ClampVariable"
            If Not IsEmpty(row("X")) Then If values(row("Target")) < row("X") Then values(row("Target")) = CDbl(row("X"))
            If Not IsEmpty(row("Y")) Then If values(row("Target")) > row("Y") Then values(row("Target")) = CDbl(row("Y"))
            HudDirty = True
        Case "RandomInt"
            low = row("X")
            high = row("Y")
            values(row("Target")) = low + Int(NextRandom() * (high - low + 1))
            HudDirty = True
        Case "SetFlag": flags(row("Target")) = True
        Case "ClearFlag": If flags.Exists(row("Target")) Then flags.Remove row("Target")
        Case "SetTimer"
            ' Turn scenes count whole turns.
            If v > 0 Then
                If sceneMode = "Turn" Then v = -Int(-v)
                timers(row("Target")) = CDbl(v)
            End If
        Case "CancelTimer"
            If timers.Exists(row("Target")) Then timers.Remove row("Target")
            If Not expiring Is Nothing Then
                If expiring.Exists(row("Target")) Then expiring.Remove row("Target")
            End If
        Case "SetVelocity", "AddVelocity"
            t = Subject(row, self, other)
            If t = 0 Then Exit Sub
            If row("Action") = "SetVelocity" Then
                If Not IsEmpty(row("X")) Then Actors(t).VX = row("X")
                If Not IsEmpty(row("Y")) Then Actors(t).VY = row("Y")
            Else
                If Not IsEmpty(row("X")) Then Actors(t).VX = Actors(t).VX + row("X")
                If Not IsEmpty(row("Y")) Then Actors(t).VY = Actors(t).VY + row("Y")
            End If
        Case "MoveTo"
            t = Subject(row, self, other)
            Actors(t).X = row("X")
            Actors(t).Y = row("Y")
        Case "Jump"
            If v > 0 Then
                Actors(self).VY = -v
                Actors(self).Grounded = False
            End If
        Case "Damage"
            t = Subject(row, self, other)
            If Actors(t).HasHealth And v > 0 Then
                Actors(t).HP = Actors(t).HP - v
                If Actors(t).HP <= 0 Then Actors(t).Pending = True
            End If
        Case "Heal"
            t = Subject(row, self, other)
            If Actors(t).HasHealth And v > 0 Then
                Actors(t).HP = Actors(t).HP + v
                If Actors(t).HP > Actors(t).MaxHP Then Actors(t).HP = Actors(t).MaxHP
            End If
        Case "Launch"
            t = Subject(row, self, other)
            If t > 0 Then Fling t, Nz(row("X")), Nz(row("Y"))
        Case "Aim"
            t = Subject(row, self, other)
            If t > 0 Then AimAt t, CStr(v), Nz(row("X")), Nz(row("Y"))
        Case "Destroy"
            If row("Target") = "Self" Or row("Target") = "Other" Then
                t = Subject(row, self, other)
            Else
                t = ActorIndex(row("Target"))
            End If
            If Live(t) Then Actors(t).Pending = True
        Case "SetActive": SetActive ActorIndex(row("Target")), CBool(v)
        Case "PlayAnim"
            t = Subject(row, self, other)
            If t > 0 Then PlayAnimation t, CStr(v)
        Case "SetSprite"
            t = Subject(row, self, other)
            If t > 0 Then ShowSprite t, CStr(v)
        Case "CameraShake": StartShake CDbl(v), Nz(row("X")), Nz(row("Y"))
        Case "Spawn": Spawn row, self
        Case "ShowText": ShowMessage CStr(v)
        Case "ShowDialogue": OpenLine CStr(v)
        Case "PlaySE": PlaySoundEffect CStr(row("Target"))
        Case "PlayBGM": PlayMusic CStr(row("Target"))
        Case "StopBGM": StopMusic
        ' The first LoadScene of a step wins, as Win and GameOver do.
        Case "LoadScene": If Len(PendingScene) = 0 Then PendingScene = row("Target")
        Case "Win", "GameOver": If Len(GameResult) = 0 Then GameResult = row("Action")
    End Select
End Sub

Private Function Subject(ByVal row As Object, ByVal self As Long, ByVal other As Long) As Long
    Select Case row("Target")
        Case "Other": Subject = other
        Case "Spawned": Subject = spawnedNow
        Case Else: Subject = self
    End Select
End Function

' Speed along an angle in degrees: 0 right, 90 down, -90 up.
Private Sub Fling(ByVal i As Long, ByVal speed As Double, ByVal degrees As Double)
    Const DegreesToRadians As Double = 1.74532925199433E-02
    Actors(i).VX = speed * Cos(degrees * DegreesToRadians)
    Actors(i).VY = speed * Sin(degrees * DegreesToRadians)
End Sub

' Toward the nearest live actor with the Tag, turned by offset degrees. None: nothing.
Private Sub AimAt(ByVal i As Long, ByVal tag As String, ByVal speed As Double, ByVal offset As Double)
    Const RadiansToDegrees As Double = 57.2957795130823
    Dim j As Long, best As Long, d As Double, bestD As Double, dx As Double, dy As Double, angle As Double
    For j = 1 To ActorCount
        If j <> i And Live(j) Then
            If Actors(j).Tag = tag Then
                d = (Actors(j).X - Actors(i).X) ^ 2 + (Actors(j).Y - Actors(i).Y) ^ 2
                If best = 0 Or d < bestD Then
                    best = j
                    bestD = d
                End If
            End If
        End If
    Next
    If best = 0 Then Exit Sub
    dx = Actors(best).X - Actors(i).X
    dy = Actors(best).Y - Actors(i).Y
    If dx = 0 And dy = 0 Then
        angle = 0
    ElseIf dx = 0 Then
        angle = IIf(dy > 0, 90, -90)
    Else
        angle = Atn(dy / dx) * RadiansToDegrees
        If dx < 0 Then angle = angle + 180
    End If
    Fling i, speed, angle + offset
End Sub

' Removed actors stay in their slot, hidden. A Spawn slot becomes free again.
Private Sub Remove(ByVal i As Long)
    Actors(i).Pending = False
    Actors(i).Alive = False
    Actors(i).Destroyed = True
    Actors(i).DestroyedAt = StepCount + 1
    RefreshChildren i
End Sub

Private Sub SetActive(ByVal i As Long, ByVal active As Boolean)
    If Actors(i).Destroyed Then Exit Sub
    Actors(i).ActiveSelf = active
    Actors(i).Alive = ChainActive(i)
    RefreshChildren i
End Sub

' Descendants follow their ancestors; each keeps its own Active value.
Private Sub RefreshChildren(ByVal parent As Long)
    Dim i As Long
    For i = 1 To ActorCount
        If Actors(i).ParentIndex = parent And Not Actors(i).Pooled Then
            Actors(i).Alive = ChainActive(i)
            RefreshChildren i
        End If
    Next
End Sub

' Fill a free slot of the prefab. Relative to Self, X follows its facing; without Self, X
' and Y are world coordinates. Value is the speed in the facing direction.
Private Sub Spawn(ByVal row As Object, ByVal self As Long)
    Dim prefab As String, i As Long, slot As Long, facing As Long, prefabFacing As Long, n As Long
    prefab = row("Target")
    For i = 1 To ActorCount
        If Actors(i).Pooled And Actors(i).Prefab = prefab Then
            If Not Actors(i).Alive And Not Actors(i).Spawning Then
                slot = i
                Exit For
            End If
        End If
    Next
    spawnedNow = slot
    If slot = 0 Then
        ' Written once, not on every step a held key asks again.
        If lastWarning <> prefab Then ShowStatus "警告：" & prefab & " の枠（PoolSize " & PrefabTypes(prefab)("PoolSize") & "）がすべて使用中です"
        lastWarning = prefab
        Exit Sub
    End If
    lastWarning = ""
    If ActorIndex.Exists(Actors(slot).ID) Then ActorIndex.Remove Actors(slot).ID
    n = serials(prefab) + 1
    serials(prefab) = n
    FillActor slot, prefab & "#" & n, prefab, Nothing
    ActorIndex.Add Actors(slot).ID, slot
    ForgetContacts slot
    With Actors(slot)
        .Pooled = True
        .Alive = False
        .Spawning = True
        prefabFacing = .Facing
        facing = .Facing
        If self > 0 Then facing = Actors(self).Facing
        .Facing = facing
        .FlipX = (facing < 0)
        If self > 0 Then
            .X = Actors(self).X + facing * Nz(row("X"))
            .Y = Actors(self).Y + Nz(row("Y"))
        Else
            .X = row("X")
            .Y = row("Y")
        End If
        ' Relative to a Self off the grid, a Turn scene still places it on a cell center.
        If sceneMode = "Turn" Then
            .X = Int(.X + 0.5)
            .Y = Int(.Y + 0.5)
        End If
        .HomeX = .X
        If Not IsEmpty(row("Value")) Then
            .VX = facing * row("Value")
            .VY = 0
        ElseIf facing <> prefabFacing Then
            ' The prefab's own velocity, mirrored when Self faces the other way.
            .VX = -.VX
        End If
    End With
End Sub

Private Function Nz(ByVal v As Variant) As Double
    If Not IsEmpty(v) Then Nz = v
End Function

' --- For the HUD and tests ----------------------------------------------------------------------

Public Function VariableValue(ByVal name As String) As Variant
    Require Not values Is Nothing, "プレイしたシーンがありません"
    Require values.Exists(name), name & " は Variables の GameVariables にありません"
    VariableValue = values(name)
End Function

Public Function FlagValue(ByVal name As String) As Boolean
    If flags Is Nothing Then Exit Function
    FlagValue = flags.Exists(name)
End Function
