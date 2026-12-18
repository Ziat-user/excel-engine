Option Explicit

' Rules from Scripts / Rules (docs/v2段階3計画.md). An event evaluates each of its rules in
' table order: a rule without Source once, a rule with Source once for every live actor
' with that Tag, as Self. Conditions are checked once, then every row runs in Order.
' Destroy and Spawn are reserved and take effect at the commit of the step.
Private Const MaxActionsPerStep As Long = 256
' Lines of one section of the debug panel.
Public Const DebugLimit As Long = 40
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
' The AnimID whose one-shot run ended, for OnAnimEnd.
Private animNow As String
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
' Asked by rules, done at the end of the step (docs/段階10計画.md): "Pause" or "Resume", a
' Retry, a LoadGame of this slot, and the scene Confirm goes on to after Win or GameOver.
Public PauseRequest As String
Public PendingRetry As Boolean
Public PendingLoad As String
Public ResultNext As String

' Called by BeginRun after ResetWorld. how is "Play" (a fresh game), "LoadScene" (Game-scope
' variables and flags carry over), "Retry" (back to how this scene was entered) or "Load"
' (as LoadScene; ApplySaved then writes the slot over it). Persistent variables are never
' put back: Play starts them from SaveData, and they keep their values after that.
Public Sub ResetScripts(ByVal sceneID As String, ByVal how As String)
    Dim key As Variant, row As Object, ev As String, before As Object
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
        Set before = values
        Set values = Copied(entryValues)
        Set flags = Copied(entryFlags)
        For Each key In DataLoader.Variables.Keys
            If DataLoader.Variables(key)("Scope") = "Persistent" And before.Exists(key) Then values(key) = before(key)
        Next
    Else
        If (how <> "LoadScene" And how <> "Load") Or values Is Nothing Then
            Set values = Dict()
            Set flags = Dict()
        End If
        ' Qualified: the Variables sheet's code name would hide the dictionary.
        For Each key In DataLoader.Variables.Keys
            Set row = DataLoader.Variables(key)
            ' Actor-scope variables live on each actor (NewLocals).
            Select Case row("Scope")
                Case "Scene": values(key) = InitialValue(row)
                Case "Game": If Not values.Exists(key) Then values(key) = InitialValue(row)
                Case "Persistent": If Not values.Exists(key) Then values(key) = KeptOrInitial(row, CStr(key))
            End Select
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
    PauseRequest = ""
    PendingRetry = False
    PendingLoad = ""
    ResultNext = ""
End Sub

' A Persistent variable starts from SaveData when its stored value has its type.
Private Function KeptOrInitial(ByVal row As Object, ByVal name As String) As Variant
    Dim v As Variant
    v = KeptValue(name)
    If IsEmpty(v) Then
        KeptOrInitial = InitialValue(row)
    ElseIf Fits(row, v) Then
        KeptOrInitial = v
        If row("Type") = "Text" Then KeptOrInitial = CStr(v)
    Else
        KeptOrInitial = InitialValue(row)
    End If
End Function

' A value read back from SaveData has the variable's type (a blank Text reads back Empty).
Private Function Fits(ByVal row As Object, ByVal v As Variant) As Boolean
    Select Case row("Type")
        Case "Number": Fits = (VarType(v) = vbDouble)
        Case "Bool": Fits = (VarType(v) = vbBoolean)
        Case Else: Fits = (VarType(v) = vbString Or IsEmpty(v))
    End Select
End Function

' A new actor's own copies of the Actor-scope variables, at their Initial values.
Public Function NewLocals() As Object
    Dim key As Variant
    Set NewLocals = Dict()
    For Each key In DataLoader.Variables.Keys
        If DataLoader.Variables(key)("Scope") = "Actor" Then NewLocals.Add key, InitialValue(DataLoader.Variables(key))
    Next
End Function

' Where a variable lives: Self's copy for an Actor-scope one, otherwise the scene's.
Private Function VarStore(ByVal name As String, ByVal self As Long) As Object
    If DataLoader.Variables(name)("Scope") = "Actor" Then Set VarStore = Actors(self).Locals Else Set VarStore = values
End Function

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
' A live actor's own timers count down too; they ring after the scene's, in actor order, with
' that actor as Self. Their keys in expiring are "index|name".
Public Sub StepTimers(ByVal amount As Double)
    Dim names As Variant, i As Long, k As Long, expired As Collection, name As Variant, parts As Variant
    Set expired = New Collection
    Set expiring = Dict()
    If timers.Count > 0 Then
        names = timers.Keys
        For k = 0 To UBound(names)
            timers(names(k)) = timers(names(k)) - amount
            If timers(names(k)) <= 0.000001 Then
                timers.Remove names(k)
                expired.Add names(k)
                expiring.Add names(k), True
            End If
        Next
    End If
    For i = 1 To ActorCount
        If Actors(i).Timers.Count > 0 And Live(i) Then
            names = Actors(i).Timers.Keys
            For k = 0 To UBound(names)
                Actors(i).Timers(names(k)) = Actors(i).Timers(names(k)) - amount
                If Actors(i).Timers(names(k)) <= 0.000001 Then
                    Actors(i).Timers.Remove names(k)
                    expired.Add i & "|" & names(k)
                    expiring.Add i & "|" & names(k), True
                End If
            Next
        End If
    Next
    ' One that an earlier OnTimer of this step cancelled does not fire.
    For Each name In expired
        If expiring.Exists(name) Then
            expiring.Remove name
            If InStr(name, "|") > 0 Then
                parts = Split(name, "|")
                timerNow = "Self." & parts(1)
                If Live(CLng(parts(0))) Then FireFor "OnTimer", CLng(parts(0)), 0
            Else
                timerNow = name
                FireAll "OnTimer"
            End If
        End If
    Next
    Set expiring = Nothing
    timerNow = ""
End Sub

' One-shot clips that ended at the start of this step, in actor order, each with that actor
' as Self. Called right after the animations advance, before any other event of the step.
Public Sub FireAnimEnds()
    Dim item As Variant, cut As Long, i As Long
    If AnimEnded Is Nothing Then Exit Sub
    If AnimEnded.Count = 0 Or Not byEvent.Exists("OnAnimEnd") Then Exit Sub
    For Each item In AnimEnded
        cut = InStr(item, "|")
        i = CLng(Left$(item, cut - 1))
        animNow = Mid$(item, cut + 1)
        ' A rule before this one may have started another clip on it.
        If Live(i) And Actors(i).AnimID = animNow And Actors(i).AnimMode = AnimHeld Then FireFor "OnAnimEnd", i, 0
    Next
    animNow = ""
End Sub

' True if a rule of the scene uses the action, so the screen prepares only what is used.
Public Function SceneUses(ByVal sceneID As String, ByVal action As String) As Boolean
    Dim key As Variant, row As Variant
    For Each key In Rules.Keys
        If Rules(key)(1)("SceneID") = sceneID Then
            For Each row In Rules(key)
                If row("Action") = action Then
                    SceneUses = True
                    Exit Function
                End If
            Next
        End If
    Next
End Function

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
    If MouseClicked() Then FireClicks
End Sub

' A click over the view: once for a rule without Source, else for every live actor of the
' Tag whose picture (its body, without a Sprite) is under the pointer.
Private Sub FireClicks()
    Dim id As Variant, source As String, i As Long
    If Not byEvent.Exists("OnClick") Then Exit Sub
    For Each id In byEvent("OnClick")
        source = CStr(Rules(id)(1)("Source"))
        If Len(source) = 0 Then
            RunRule CStr(id), 0, 0
        Else
            For i = 1 To ActorCount
                If Live(i) Then
                    If Actors(i).Tag = source Then
                        If UnderPointer(i) Then RunRule CStr(id), i, 0
                    End If
                End If
            Next
        End If
    Next
End Sub

Private Function UnderPointer(ByVal i As Long) As Boolean
    Dim cx As Double, cy As Double, w As Double, h As Double
    With Actors(i)
        If .HasSprite Then
            cx = .X + IIf(.FlipX, -.OffsetX, .OffsetX)
            cy = .Y + .OffsetY
            w = .SW * .ScaleX
            h = .SH * .ScaleY
        ElseIf .HasBody Then
            cx = .X
            cy = .Y
            w = .BW
            h = .BH
        Else
            cx = .X
            cy = .Y
            w = 1
            h = 1
        End If
    End With
    UnderPointer = Abs(PointerX() - cx) <= w / 2 And Abs(PointerY() - cy) <= h / 2
End Function

' Pause: OnPause opens the menu, in a step of its own after the world stopped.
Public Sub FirePause()
    FireAll "OnPause"
    CommitChanges
End Sub

' Resume closes whatever the pause opened.
Public Sub CloseDialogue()
    If Len(lineNow) > 0 Then OpenLine ""
End Sub

' --- Save and load (docs/段階10計画.md section 4) ----------------------------------------------

' The scene, its Game and Scene variables, flags, timers, and every placed actor.
Private Sub SaveSlot(ByVal slot As String)
    Dim rows As Collection, key As Variant, i As Long, state As Object, field As Variant, scope As String
    Set rows = New Collection
    rows.Add Array("Scene", sceneNow, Format$(Now, "yyyy/mm/dd hh:nn:ss"))
    For Each key In values.Keys
        scope = DataLoader.Variables(key)("Scope")
        If scope = "Game" Or scope = "Scene" Then rows.Add Array("Var", CStr(key), values(key))
    Next
    For Each key In flags.Keys
        rows.Add Array("Flag", CStr(key), True)
    Next
    For Each key In timers.Keys
        rows.Add Array("Timer", CStr(key), timers(key))
    Next
    For i = 1 To ActorCount
        If Not Actors(i).Pooled Then
            Set state = ActorSnapshot(i)
            For Each field In state.Keys
                rows.Add Array("Actor", Actors(i).ID & "." & field, state(field))
            Next
        End If
    Next
    WriteSlot slot, rows
End Sub

' After ResetWorld and ResetScripts "Load": the slot's values over the new scene. What the
' tables no longer have, or has another type now, starts from its Initial value.
Public Sub ApplySaved(ByVal rows As Collection)
    Dim item As Variant, saved As Object, states As Object, key As Variant, row As Object, id As String, cut As Long, i As Long
    Set saved = Dict()
    Set states = Dict()
    Set flags = Dict()
    Set timers = Dict()
    For Each item In rows
        Select Case item(0)
            Case "Var": saved(item(1)) = item(2)
            Case "Flag": flags(item(1)) = True
            Case "Timer": If VarType(item(2)) = vbDouble Then If item(2) > 0 Then timers(item(1)) = item(2)
            Case "Actor"
                cut = InStr(item(1), ".")
                If cut > 0 Then
                    id = Left$(item(1), cut - 1)
                    If Not states.Exists(id) Then states.Add id, Dict()
                    states(id)(Mid$(item(1), cut + 1)) = item(2)
                End If
        End Select
    Next
    For Each key In DataLoader.Variables.Keys
        Set row = DataLoader.Variables(key)
        If row("Scope") = "Game" Or row("Scope") = "Scene" Then
            values(key) = InitialValue(row)
            If saved.Exists(key) Then
                If Fits(row, saved(key)) Then
                    values(key) = saved(key)
                    If row("Type") = "Text" Then values(key) = CStr(saved(key))
                End If
            End If
        End If
    Next
    For Each key In states.Keys
        If ActorIndex.Exists(key) Then
            i = ActorIndex(key)
            If Not Actors(i).Pooled Then RestoreActor i, states(key)
        End If
    Next
    SettleRestored
    Set entryValues = Copied(values)
    Set entryFlags = Copied(flags)
    HudDirty = True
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
    ' Right may also read Other's own variable.
    r = cond("Right")
    If VarType(r) = vbString Then
        If Left$(r, 10) = "Other.Var." Then r = Actors(other).Locals(Mid$(r, 11)) Else r = Resolved(r, self, other)
    End If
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
        Case "Self.Invincible": Reference = (Actors(self).InvincibleLeft > 0)
        Case "Other.Invincible": Reference = (Actors(other).InvincibleLeft > 0)
        Case "TileTag": Reference = tileTagNow
        Case "Anim": Reference = animNow
        ' A fresh draw at every evaluation, 1 to 100.
        Case "Random": Reference = CDbl(1 + Int(NextRandom() * 100))
        Case "Mouse.X": Reference = CDbl(MouseCellX())
        Case "Mouse.Y": Reference = CDbl(MouseCellY())
        Case "Mouse.InView": Reference = MouseInView()
        Case Else
            If Left$(ref, 4) = "Var." Then
                Reference = VarStore(Mid$(ref, 5), self)(Mid$(ref, 5))
            ElseIf Left$(ref, 10) = "Other.Var." Then
                Reference = Actors(other).Locals(Mid$(ref, 11))
            ElseIf Left$(ref, 6) = "Timer." Then
                Reference = TimeLeft(timers, Mid$(ref, 7))
            ElseIf Left$(ref, 11) = "Self.Timer." Then
                Reference = TimeLeft(Actors(self).Timers, Mid$(ref, 12))
            ElseIf Left$(ref, 5) = "Flag." Then
                Reference = flags.Exists(Mid$(ref, 6))
            ElseIf Left$(ref, 6) = "Count." Then
                Reference = CDbl(CountTag(Mid$(ref, 7)))
            ElseIf Left$(ref, 6) = "Saved." Then
                Reference = SlotExists(Mid$(ref, 7))
            End If
    End Select
End Function

Private Function TimeLeft(ByVal store As Object, ByVal name As String) As Double
    If store.Exists(name) Then TimeLeft = store(name)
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
Private Function Resolved(ByVal v As Variant, ByVal self As Long, ByVal other As Long) As Variant
    If VarType(v) = vbString Then
        If Left$(v, 4) = "Var." Then
            Resolved = VarStore(Mid$(v, 5), self)(Mid$(v, 5))
            Exit Function
        End If
    End If
    Resolved = v
End Function

' --- Actions ----------------------------------------------------------------------------------

Private Sub Perform(ByVal row As Object, ByVal self As Long, ByVal other As Long)
    Dim t As Long, v As Variant, low As Double, high As Double, store As Object, name As String
    v = Resolved(row("Value"), self, other)
    Select Case row("Action")
        Case "SetVariable", "AddVariable", "MulVariable", "DivVariable", "ClampVariable", "RandomInt"
            name = row("Target")
            Set store = VarStore(name, self)
            Select Case row("Action")
                Case "SetVariable": store(name) = v
                Case "AddVariable": store(name) = store(name) + v
                Case "MulVariable": store(name) = store(name) * v
                Case "DivVariable"
                    RequireAt v <> 0, row, "Value", "0 で割ろうとしました（" & CStr(row("Value")) & "）"
                    store(name) = store(name) / v
                Case "ClampVariable"
                    If Not IsEmpty(row("X")) Then If store(name) < row("X") Then store(name) = CDbl(row("X"))
                    If Not IsEmpty(row("Y")) Then If store(name) > row("Y") Then store(name) = CDbl(row("Y"))
                Case "RandomInt"
                    low = row("X")
                    high = row("Y")
                    store(name) = low + Int(NextRandom() * (high - low + 1))
            End Select
            If DataLoader.Variables(name)("Scope") = "Persistent" Then KeepValue name, store(name)
            HudDirty = True
        Case "SetFlag": flags(row("Target")) = True
        Case "ClearFlag": If flags.Exists(row("Target")) Then flags.Remove row("Target")
        Case "SetTimer"
            ' Turn scenes count whole turns.
            ' Self.<name> is Self's own timer.
            If v > 0 Then
                If sceneMode = "Turn" Then v = -Int(-v)
                name = row("Target")
                If Left$(name, 5) = "Self." Then
                    Actors(self).Timers(Mid$(name, 6)) = CDbl(v)
                Else
                    timers(name) = CDbl(v)
                End If
            End If
        Case "CancelTimer"
            name = row("Target")
            If Left$(name, 5) = "Self." Then
                If Actors(self).Timers.Exists(Mid$(name, 6)) Then Actors(self).Timers.Remove Mid$(name, 6)
                name = self & "|" & Mid$(name, 6)
            ElseIf timers.Exists(name) Then
                timers.Remove name
            End If
            If Not expiring Is Nothing Then
                If expiring.Exists(name) Then expiring.Remove name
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
            Actors(t).X = Place(row, "X", self)
            Actors(t).Y = Place(row, "Y", self)
            Refollow t
        Case "Jump"
            If v > 0 Then
                Actors(self).VY = -v
                Actors(self).Grounded = False
                ' Left the ground by jumping: no coyote jump after it.
                Actors(self).NoCoyote = True
            End If
        Case "Damage"
            t = Subject(row, self, other)
            ' After a hit it survives, InvincibleMs passes before the next one counts.
            If Actors(t).HasHealth And v > 0 And Actors(t).InvincibleLeft <= 0 Then
                Actors(t).HP = Actors(t).HP - v
                If Actors(t).HP <= 0 Then
                    Actors(t).Pending = True
                Else
                    Actors(t).InvincibleLeft = Actors(t).InvincibleMs
                End If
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
        Case "PlayAnimOnce"
            t = Subject(row, self, other)
            If t > 0 Then PlayAnimationOnce t, CStr(v)
        Case "SetSprite"
            t = Subject(row, self, other)
            If t > 0 Then ShowSprite t, CStr(v)
        Case "Blink"
            t = Subject(row, self, other)
            If t > 0 Then Actors(t).BlinkLeft = v
        Case "SetAngle"
            t = Subject(row, self, other)
            If t > 0 Then Actors(t).Angle = NormalAngle(v)
        Case "SetOpacity"
            t = Subject(row, self, other)
            If t > 0 Then Actors(t).Opacity = v
        Case "SetScale"
            t = Subject(row, self, other)
            If t > 0 Then
                If Not IsEmpty(row("X")) Then Actors(t).ScaleX = row("X")
                If Not IsEmpty(row("Y")) Then Actors(t).ScaleY = row("Y")
            End If
        Case "PopText"
            t = Subject(row, self, other)
            If t > 0 Then AddPop CStr(v), Actors(t).X + Nz(row("X")), Actors(t).Y + Nz(row("Y"))
        Case "Burst"
            t = Subject(row, self, other)
            If t > 0 Then AddBurst CStr(v), Actors(t).X, Actors(t).Y, CLng(row("X")), CDbl(row("Y"))
        Case "SetCameraTarget"
            If IsOneOf(row("Target"), "Self|Other|Spawned") Then
                t = Subject(row, self, other)
            Else
                t = ActorIndex(row("Target"))
            End If
            If t > 0 Then FollowActor t
        Case "FadeOut", "FadeIn": StartFade row("Action") = "FadeOut", CDbl(v)
        Case "SetVolume": SetClipVolume CStr(row("Target")), CDbl(v)
        Case "FadeBGM": FadeMusic CDbl(v), Nz(row("X"))
        Case "CameraShake": StartShake CDbl(v), Nz(row("X")), Nz(row("Y"))
        Case "Spawn": Spawn row, self
        Case "ShowText": ShowMessage CStr(v)
        Case "ShowDialogue": OpenLine CStr(v)
        Case "PlaySE": PlaySoundEffect CStr(row("Target"))
        Case "PlayBGM": PlayMusic CStr(row("Target"))
        Case "StopBGM": StopMusic
        ' The first LoadScene of a step wins, as Win and GameOver do.
        Case "LoadScene": If Len(PendingScene) = 0 Then PendingScene = row("Target")
        Case "Win", "GameOver"
            If Len(GameResult) = 0 Then
                GameResult = row("Action")
                ResultNext = CStr(row("Target"))
            End If
        Case "Pause", "Resume": PauseRequest = row("Action")
        Case "Retry": PendingRetry = True
        Case "SaveGame": SaveSlot CStr(row("Target"))
        Case "LoadGame": If Len(PendingLoad) = 0 Then PendingLoad = row("Target")
        Case "DeleteSave": DeleteSlot CStr(row("Target"))
        Case "Lookup", "LookupFloor", "PickRow": LookUp row, self
    End Select
End Sub

' Lookup, LookupFloor and PickRow read one value of a Functions table into a variable
' (docs/段階11計画.md section 6.2). A key with no row only warns; the variable stays.
Private Sub LookUp(ByVal row As Object, ByVal self As Long)
    Dim parts As Variant, tbl As Object, data As Variant, r As Long, found As Long, keyColumn As Long, key As Variant
    Dim v As Variant, best As Double, lowest As Long, total As Double, pick As Double, weight As Long, name As String, store As Object
    parts = Split(row("Value"), ".")
    Set tbl = FunctionTables(parts(0))
    name = row("Target")
    If tbl("Rows") > 0 Then
        data = tbl("Data")
        Select Case row("Action")
            Case "PickRow"
                weight = tbl("Index")("Weight")
                pick = NextRandom() * tbl("WeightSum")
                For r = 1 To tbl("Rows")
                    If Not IsEmpty(data(r, weight)) Then
                        If data(r, weight) > 0 Then
                            total = total + data(r, weight)
                            found = r
                            If pick < total Then Exit For
                        End If
                    End If
                Next
            Case Else
                keyColumn = 1
                If Not IsEmpty(row("Y")) Then keyColumn = tbl("Index")(row("Y"))
                key = Resolved(row("X"), self, 0)
                For r = 1 To tbl("Rows")
                    v = data(r, keyColumn)
                    If row("Action") = "Lookup" Then
                        If VarType(v) = VarType(key) Then
                            If v = key Then
                                found = r
                                Exit For
                            End If
                        End If
                    ElseIf VarType(v) = vbDouble Then
                        ' The largest key at or below, the first of equals; else the smallest.
                        If v <= key And (found = 0 Or v > best) Then
                            found = r
                            best = v
                        End If
                        If lowest = 0 Then
                            lowest = r
                        ElseIf v < data(lowest, keyColumn) Then
                            lowest = r
                        End If
                    End If
                Next
                If found = 0 Then found = lowest
        End Select
    End If
    If found = 0 Then
        If row("Action") = "PickRow" Then
            ShowStatus "警告：表 " & parts(0) & " に引ける行がないので " & name & " は変わりません"
        Else
            ShowStatus "警告：表 " & parts(0) & " に鍵 " & CStr(key) & " の行がないので " & name & " は変わりません"
        End If
        Exit Sub
    End If
    v = data(found, tbl("Index")(parts(1)))
    Select Case DataLoader.Variables(name)("Type")
        Case "Number": If IsEmpty(v) Then v = 0#
        Case "Bool": If IsEmpty(v) Then v = False
        Case Else: v = CStr(v)
    End Select
    Set store = VarStore(name, self)
    store(name) = v
    If DataLoader.Variables(name)("Scope") = "Persistent" Then KeepValue name, store(name)
    HudDirty = True
End Sub

' X or Y of MoveTo and Spawn: a number, or the cell under the mouse, or a Number variable.
' A place read from the mouse or a variable is a world coordinate, a cell center in Turn.
Private Function Place(ByVal row As Object, ByVal column As String, ByVal self As Long) As Double
    Dim v As Variant
    v = row(column)
    If VarType(v) <> vbString Then
        Place = Nz(v)
        Exit Function
    End If
    Select Case v
        Case "Mouse.X": Place = MouseCellX()
        Case "Mouse.Y": Place = MouseCellY()
        Case Else: Place = VarStore(Mid$(v, 5), self)(Mid$(v, 5))
    End Select
    If sceneMode = "Turn" Then Place = Int(Place + 0.5)
End Function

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
    UntrackCamera i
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
        ' Relative to Self, unless the place comes from the mouse or a variable.
        If self > 0 And VarType(row("X")) <> vbString Then .X = Actors(self).X + facing * Nz(row("X")) Else .X = Place(row, "X", self)
        If self > 0 And VarType(row("Y")) <> vbString Then .Y = Actors(self).Y + Nz(row("Y")) Else .Y = Place(row, "Y", self)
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

' --- The debug panel (docs/段階11計画.md section 5.3) -------------------------------------------

' Each line is Array(kind, four cells): kind "head" starts a section, "body" is a line of it.
' A section shows DebugLimit lines, then how many more there are.
Public Function DebugRows() As Collection
    Dim out As Collection, key As Variant, n As Long, i As Long, k As Long, order() As Long, moved As Long, text As String
    Set out = New Collection
    out.Add Array("head", "状態", "", "", "")
    out.Add Array("body", "シーン", sceneNow, sceneMode, "")
    out.Add Array("body", "ステップ", CStr(StepCount), "", "")
    out.Add Array("body", "乱数の種", CStr(RunSeed), "", "")
    out.Add Array("body", "カメラ", Shown(CamLeft) & ", " & Shown(CamTop), "左上の端", "")
    If paused Then out.Add Array("body", "一時停止", "TRUE", "", "")
    If Len(lineNow) > 0 Then out.Add Array("body", "会話", lineNow, "", "")
    out.Add Array("head", "変数", "値", "Scope", "")
    n = 0
    If Not values Is Nothing Then
        For Each key In DataLoader.Variables.Keys
            If values.Exists(key) Then AddCapped out, n, Array("body", CStr(key), Shown(values(key)), CStr(DataLoader.Variables(key)("Scope")), "")
        Next
    End If
    AddRest out, n
    out.Add Array("head", "フラグ", "", "", "")
    n = 0
    If Not flags Is Nothing Then
        For Each key In flags.Keys
            AddCapped out, n, Array("body", CStr(key), "TRUE", "", "")
        Next
    End If
    AddRest out, n
    out.Add Array("head", "タイマー", "残り", "持ち主", "")
    n = 0
    If Not timers Is Nothing Then
        For Each key In timers.Keys
            AddCapped out, n, Array("body", CStr(key), Shown(timers(key)), "シーン", "")
        Next
    End If
    For i = 1 To ActorCount
        If Actors(i).Alive Then
            For Each key In Actors(i).Timers.Keys
                AddCapped out, n, Array("body", CStr(key), Shown(Actors(i).Timers(key)), Actors(i).ID, "")
            Next
        End If
    Next
    AddRest out, n
    out.Add Array("head", "個体", "Tag", "X, Y / VX, VY", "HP・Active・変数")
    ' SortOrder, ties in table order: an insertion sort keeps equal ones in place.
    If ActorCount > 0 Then
        ReDim order(1 To ActorCount)
        For i = 1 To ActorCount
            order(i) = i
        Next
        For i = 2 To ActorCount
            moved = order(i)
            k = i - 1
            Do While k >= 1
                If Actors(order(k)).SortOrder <= Actors(moved).SortOrder Then Exit Do
                order(k + 1) = order(k)
                k = k - 1
            Loop
            order(k + 1) = moved
        Next
    End If
    n = 0
    For k = 1 To ActorCount
        i = order(k)
        ' Placed actors, inactive ones too, and the Spawn slots in use; not the removed.
        If Not Actors(i).Destroyed And (Actors(i).Alive Or Not Actors(i).Pooled) Then
            text = ""
            If Actors(i).HasHealth Then text = "HP " & Shown(Actors(i).HP) & "  "
            text = text & IIf(Actors(i).Alive, "Active", "無効")
            For Each key In Actors(i).Locals.Keys
                text = text & "  " & key & "=" & Shown(Actors(i).Locals(key))
            Next
            AddCapped out, n, Array("body", Actors(i).ID, Actors(i).Tag, Shown(Actors(i).X) & ", " & Shown(Actors(i).Y) & " / " & Shown(Actors(i).VX) & ", " & Shown(Actors(i).VY), text)
        End If
    Next
    AddRest out, n
    Set DebugRows = out
End Function

Private Sub AddCapped(ByVal out As Collection, ByRef n As Long, ByVal line As Variant)
    n = n + 1
    If n <= DebugLimit Then out.Add line
End Sub

Private Sub AddRest(ByVal out As Collection, ByVal n As Long)
    If n > DebugLimit Then out.Add Array("body", "ほか " & (n - DebugLimit) & " 件", "", "", "")
End Sub

Private Function Shown(ByVal v As Variant) As String
    Select Case VarType(v)
        Case vbBoolean: Shown = IIf(v, "TRUE", "FALSE")
        Case vbDouble, vbSingle, vbLong, vbInteger: Shown = CStr(Round(v, 3))
        Case Else: Shown = CStr(v)
    End Select
End Function

' --- For the HUD and tests ----------------------------------------------------------------------

' For tests: an actor's own variable and the time left on its own timer.
Public Function ActorVariable(ByVal id As String, ByVal name As String) As Variant
    Require ActorIndex.Exists(id), id & " はこのシーンにいません"
    ActorVariable = Actors(ActorIndex(id)).Locals(name)
End Function

Public Function ActorTimer(ByVal id As String, ByVal name As String) As Double
    Require ActorIndex.Exists(id), id & " はこのシーンにいません"
    ActorTimer = TimeLeft(Actors(ActorIndex(id)).Timers, name)
End Function

Public Function VariableValue(ByVal name As String) As Variant
    Require Not values Is Nothing, "プレイしたシーンがありません"
    Require values.Exists(name), name & " は Variables の GameVariables にありません"
    VariableValue = values(name)
End Function

' For tests: the time left on a timer of the scene, 0 when it is not running.
Public Function SceneTimer(ByVal name As String) As Double
    If timers Is Nothing Then Exit Function
    SceneTimer = TimeLeft(timers, name)
End Function

Public Function IsPaused() As Boolean
    IsPaused = paused
End Function

Public Function FlagValue(ByVal name As String) As Boolean
    If flags Is Nothing Then Exit Function
    FlagValue = flags.Exists(name)
End Function
