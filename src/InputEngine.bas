Option Explicit

' Input of Realtime and Turn scenes. The keyboard is read once a frame, as actions named in Input / Bindings.
' Down holds from that read until the end of the next step, so a frame of several steps
' sees it once and a frame of none keeps it for the next.
Private actionKeys As Object      ' action -> Collection of virtual-key codes (this scene)
Private boundKeys As Object       ' key name -> action (this scene)
Private heldNow As Object         ' action -> True while held
Private downPending As Object     ' action -> True until the end of the next step
Private upPending As Object       ' action -> released; True until the end of the next step
Private injected As Object        ' action -> True while a test holds it
Private downCounts As Object      ' action -> times ActionDown fired this run
Private heldMs As Object          ' action -> milliseconds of steps it has been held before this one
Private latched As Object         ' action -> True: held through a dialogue, no repeat until released
' A held GridTurn move repeats after this delay, then at this interval (docs/v2段階5計画.md 5.2).
Private Const RepeatDelayMs As Long = 300
Private Const RepeatMs As Long = 150
Private stepLength As Long
Private suppressed As Collection  ' OnKey codes this workbook switched off
Private droppedCount As Long
' The mouse, in a scene that reads it (docs/段階10計画.md section 6): the pointer in world
' units, whether it is over the view, the cell it was last over, and the left button.
Private mouseOn As Boolean, ptrX As Double, ptrY As Double, pointerIn As Boolean
Private cellX As Long, cellY As Long, buttonHeld As Boolean, clickPending As Boolean
' The button as last read anywhere: a press is its change from up to down.
Private buttonDown As Boolean
' Tests place the pointer and press the button instead of the real mouse.
Private injectedMouse As Boolean, injectedX As Double, injectedY As Double, injectedButton As Boolean

' Called by BeginRun. Injected actions survive Retry and Stop; tests clear them.
Public Sub PrepareInput(ByVal sceneID As String)
    Dim key As Variant, action As String
    Set actionKeys = Dict()
    Set boundKeys = Dict()
    Set heldNow = Dict()
    Set downPending = Dict()
    Set upPending = Dict()
    Set downCounts = Dict()
    Set heldMs = Dict()
    Set latched = Dict()
    stepLength = Scenes(sceneID)("StepMs")
    If injected Is Nothing Then Set injected = Dict()
    mouseOn = MouseScenes.Exists(sceneID)
    pointerIn = False
    cellX = 0
    cellY = 0
    buttonHeld = False
    buttonDown = False
    clickPending = False
    If Not KeyBindings.Exists(sceneID) Then Exit Sub
    For Each key In KeyBindings(sceneID).Keys
        action = KeyBindings(sceneID)(key)
        boundKeys.Add key, action
        If Not actionKeys.Exists(action) Then actionKeys.Add action, New Collection
        actionKeys(action).Add KeyCode(key)
    Next
End Sub

' After a LoadScene: actions already held count as held, not as pressed now.
Public Sub CarryHeldKeys()
    Dim action As Variant, code As Variant, held As Boolean, keyboard As Boolean
    If actionKeys Is Nothing Then Exit Sub
    keyboard = KeyboardFocused()
    ReadMouse keyboard
    clickPending = False
    For Each action In actionKeys.Keys
        held = injected.Exists(action)
        For Each code In actionKeys(action)
            If KeyDown(code, keyboard) Then held = True
        Next
        If held Then heldNow(action) = True
    Next
End Sub

' Read every action once, at the start of a frame.
Public Sub PollInput()
    Dim action As Variant, code As Variant, held As Boolean, keyboard As Boolean
    If actionKeys Is Nothing Then Exit Sub
    keyboard = KeyboardFocused()
    ReadMouse keyboard
    For Each action In actionKeys.Keys
        held = False
        For Each code In actionKeys(action)
            If KeyDown(code, keyboard) Then held = True
        Next
        Track CStr(action), held Or injected.Exists(action)
    Next
End Sub

' A key is read only while the Game sheet is in front; MouseLeft only over the view, so a
' click on Retry or Stop is no action.
Private Function KeyDown(ByVal code As Long, ByVal keyboard As Boolean) As Boolean
    If code = 1 Then
        KeyDown = buttonHeld
    ElseIf keyboard Then
        KeyDown = (GetAsyncKeyState(code) < 0)
    End If
End Function

' Once a frame in a scene that reads the mouse: where the pointer is and the left button.
' A press that starts over the view is a click until the end of the next step, like
' ActionDown, and MouseLeft stays held until the button comes up, wherever the pointer goes.
' A press that starts elsewhere (a button, a cell) is nothing, also when it is dragged in.
Private Sub ReadMouse(ByVal keyboard As Boolean)
    Dim point As WinPoint, wx As Double, wy As Double, down As Boolean, over As Boolean
    If Not mouseOn Then Exit Sub
    If injectedMouse Then
        wx = injectedX
        wy = injectedY
        over = InView(wx, wy)
        down = injectedButton
    ElseIf keyboard Then
        If GetCursorPos(point) <> 0 Then over = ScreenToWorld(point.X, point.Y, wx, wy)
        down = (GetAsyncKeyState(1) < 0)
    End If
    pointerIn = over
    If over Then
        ptrX = wx
        ptrY = wy
        cellX = Int(wx + 0.5)
        cellY = Int(wy + 0.5)
    End If
    If down And Not buttonDown Then
        If over Then
            clickPending = True
            buttonHeld = True
        End If
    ElseIf Not down Then
        buttonHeld = False
    End If
    buttonDown = down
End Sub

' Play: where the pointer is for OnStart, and a button already down is no click.
Public Sub SensePointer()
    ReadMouse KeyboardFocused()
    clickPending = False
End Sub

' Stop and Error forget what was held, so nothing carries into the next run.
Public Sub ResetInputState()
    buttonHeld = False
    buttonDown = False
    clickPending = False
    If Not heldNow Is Nothing Then heldNow.RemoveAll
    If Not downPending Is Nothing Then downPending.RemoveAll
    If Not upPending Is Nothing Then upPending.RemoveAll
    If Not heldMs Is Nothing Then heldMs.RemoveAll
    If Not latched Is Nothing Then latched.RemoveAll
End Sub

' A debug step reads no keys, but keys held through a dialogue stay latched.
Public Sub QuietInput()
    buttonDown = False
    clickPending = False
    If Not heldNow Is Nothing Then heldNow.RemoveAll
    If Not downPending Is Nothing Then downPending.RemoveAll
    If Not upPending Is Nothing Then upPending.RemoveAll
End Sub

' After a debug step: a latch whose key was let go is dropped, as a release would.
Public Sub DropLooseLatches()
    Dim action As Variant
    If latched Is Nothing Then Exit Sub
    For Each action In latched.Keys
        If Not heldNow.Exists(action) Then latched.Remove action
    Next
End Sub

' A press starts its held time from 0, even after a frame of no steps hid the release.
Private Sub Track(ByVal action As String, ByVal held As Boolean)
    If held Then
        If Not heldNow.Exists(action) Then
            downPending(action) = True
            If heldMs.Exists(action) Then heldMs.Remove action
        End If
        heldNow(action) = True
    ElseIf heldNow.Exists(action) Then
        heldNow.Remove action
        upPending(action) = True
        If heldMs.Exists(action) Then heldMs.Remove action
        If latched.Exists(action) Then latched.Remove action
    End If
End Sub

' Called on every dialogue step: keys held now do not repeat after the dialogue closes
' until they are released, so a held move does not walk on or talk again by itself.
Public Sub LatchHeldKeys()
    Dim action As Variant
    For Each action In heldNow.Keys
        latched(action) = True
    Next
End Sub

' Only while this workbook's Game sheet is in front: never keys typed into another program.
Private Function KeyboardFocused() As Boolean
    Dim front As LongPtr
    On Error GoTo done
    If Not ActiveWorkbook Is ThisWorkbook Then Exit Function
    If Not ActiveSheet Is GameSheet() Then Exit Function
    front = GetForegroundWindow()
    If SameWindow(front, Application.Hwnd) Or SameWindow(front, ActiveWindow.Hwnd) Then KeyboardFocused = True
done:
End Function

' Hwnd is a signed Long even in 64-bit Excel, and a handle with bit 31 set would be sign
' extended by CLngPtr. Compare both as unsigned 32-bit values instead.
Private Function SameWindow(ByVal front As LongPtr, ByVal hwnd As Long) As Boolean
    SameWindow = (Unsigned32(CDbl(front)) = Unsigned32(CDbl(hwnd)))
End Function

Private Function Unsigned32(ByVal value As Double) As Double
    Unsigned32 = value
    If Unsigned32 < 0 Then Unsigned32 = Unsigned32 + 4294967296#
End Function

' The actions bound in this scene, in Bindings order.
Public Function BoundActions() As Variant
    If actionKeys Is Nothing Then
        BoundActions = Array()
    Else
        BoundActions = actionKeys.Keys
    End If
End Function

Public Function ActionHeld(ByVal action As String) As Boolean
    If heldNow Is Nothing Then Exit Function
    ActionHeld = heldNow.Exists(action)
End Function

Public Function ActionDown(ByVal action As String) As Boolean
    If downPending Is Nothing Then Exit Function
    ActionDown = downPending.Exists(action)
End Function

' Released since the last step, like ActionDown for a press.
Public Function ActionUp(ByVal action As String) As Boolean
    If upPending Is Nothing Then Exit Function
    ActionUp = upPending.Exists(action)
End Function

' Called at the start of each step: where OnActionDown fires from stage 3 on.
Public Sub FireActionDowns()
    Dim action As Variant
    If downPending Is Nothing Then Exit Sub
    For Each action In downPending.Keys
        downCounts(action) = downCounts(action) + 1
    Next
End Sub

' Pressed now, or held long enough to repeat in this step. Held time counts in steps, so a
' Retry with the same input repeats at the same steps.
Public Function ActionPulse(ByVal action As String) As Boolean
    Dim held As Long
    If ActionDown(action) Then
        ActionPulse = True
        Exit Function
    End If
    If Not ActionHeld(action) Then Exit Function
    If latched.Exists(action) Then Exit Function
    If heldMs.Exists(action) Then held = heldMs(action)
    ActionPulse = RepeatIndex(held) > RepeatIndex(held - stepLength)
End Function

Private Function RepeatIndex(ByVal ms As Long) As Long
    If ms < RepeatDelayMs Then RepeatIndex = -1 Else RepeatIndex = (ms - RepeatDelayMs) \ RepeatMs
End Function

' Called at the end of each step with its length.
Public Sub EndInputStep(ByVal ms As Long)
    Dim action As Variant
    clickPending = False
    If downPending Is Nothing Then Exit Sub
    downPending.RemoveAll
    upPending.RemoveAll
    For Each action In heldMs.Keys
        If Not heldNow.Exists(action) Then heldMs.Remove action
    Next
    For Each action In heldNow.Keys
        heldMs(action) = heldMs(action) + ms
    Next
End Sub

' Shift and Ctrl combinations are separate OnKey codes. Shift with a letter still types in
' the sheet and Shift or Ctrl with an arrow still moves the selection, so those are switched
' off too. Ctrl with a letter is left alone: it never edits a cell, and it keeps Ctrl+S.
Private Function WithModifiers(ByVal code As String) As Variant
    If Left$(code, 1) = "{" Then
        WithModifiers = Array(code, "+" & code, "^" & code, "+^" & code)
    Else
        WithModifiers = Array(code, "+" & code)
    End If
End Function

' --- Keeping keys away from the sheet --------------------------------------------------------
' OnKey does not stop a letter typed while the frame loop runs: DoEvents passes its
' keystroke on and the cell starts editing, which halts the loop. So before every DoEvents
' the loop drops the keystrokes waiting in Excel's queue (key down, key up, characters).
' The game reads keys with GetAsyncKeyState and never needs them. Alt combinations
' (system keys) pass, so Alt+Tab and the ribbon still work.
Public Sub DropKeystrokes()
    Dim msg As WinMessage
    Const WM_KEYDOWN As Long = &H100
    Const WM_DEADCHAR As Long = &H103
    Const PM_REMOVE As Long = 1
    Do While PeekMessage(msg, 0, WM_KEYDOWN, WM_DEADCHAR, PM_REMOVE) <> 0
        droppedCount = droppedCount + 1
    Loop
End Sub

' For tests: keystrokes dropped since the workbook opened.
Public Function DroppedKeystrokes() As Long
    DroppedKeystrokes = droppedCount
End Function

' Letters and Space would open cell editing and arrows would move the selection, so the
' scene's keys are switched off while its run has the Game sheet in front.
Public Sub UpdateKeySuppression()
    Dim wanted As Boolean
    On Error GoTo decided
    If playing Or awaiting Then
        If ActiveWorkbook Is ThisWorkbook Then wanted = ActiveSheet Is GameSheet()
    End If
decided:
    ' A failed check leaves wanted False, so the keys come back.
    On Error GoTo 0
    If wanted Then SuppressKeys Else ReleaseKeys
End Sub

Private Sub SuppressKeys()
    Dim key As Variant, codes As Variant, variants As Variant, i As Long, j As Long, failed As String
    ReleaseKeys
    If boundKeys Is Nothing Then Exit Sub
    For Each key In boundKeys.Keys
        codes = OnKeyCodes(CStr(key))
        For i = LBound(codes) To UBound(codes)
            variants = WithModifiers(CStr(codes(i)))
            For j = 0 To UBound(variants)
                On Error Resume Next
                Application.OnKey variants(j), ""
                If Err.Number = 0 Then
                    suppressed.Add variants(j)
                ElseIf j = 0 And InStr(failed & " ", " " & key & " ") = 0 Then
                    failed = failed & " " & key
                End If
                On Error GoTo 0
            Next
        Next
    Next
    RememberSuppressed
    If Len(failed) > 0 Then ShowStatus "警告：Excel への入力を止められないキーがあります:" & failed
End Sub

' A code whose release fails stays listed, so the next Stop, Pause or Close tries again.
Public Sub ReleaseKeys()
    Dim code As Variant, kept As Collection
    Set kept = New Collection
    If Not suppressed Is Nothing Then
        For Each code In suppressed
            On Error Resume Next
            Application.OnKey code
            If Err.Number <> 0 Then kept.Add code
            On Error GoTo 0
        Next
    End If
    Set suppressed = kept
    RememberSuppressed
End Sub

' The list is also kept in the user's VBA settings: a VBA reset forgets the module state but
' not the switched-off keys, and opening the workbook then gives back exactly those keys,
' leaving shortcuts other workbooks assigned alone.
Private Sub RememberSuppressed()
    On Error Resume Next
    SaveSetting "ExcelEngine", "Input", "Suppressed", JoinCodes(suppressed)
End Sub

Public Sub ReleaseRememberedKeys()
    Dim codes As Variant, i As Long
    On Error Resume Next
    codes = Split(GetSetting("ExcelEngine", "Input", "Suppressed", ""), vbTab)
    For i = 0 To UBound(codes)
        If Len(codes(i)) > 0 Then Application.OnKey codes(i)
    Next
    Set suppressed = New Collection
    SaveSetting "ExcelEngine", "Input", "Suppressed", ""
End Sub

Private Function JoinCodes(ByVal codes As Collection) As String
    Dim code As Variant
    If codes Is Nothing Then Exit Function
    For Each code In codes
        JoinCodes = JoinCodes & IIf(Len(JoinCodes) > 0, vbTab, "") & code
    Next
End Function

' --- The mouse -------------------------------------------------------------------------------

' A press of the left button over the view since the last step.
Public Function MouseClicked() As Boolean
    MouseClicked = clickPending
End Function

' The pointer in world units, for what a click hit.
Public Function PointerX() As Double
    PointerX = ptrX
End Function

Public Function PointerY() As Double
    PointerY = ptrY
End Function

' Mouse.X and Mouse.Y: the cell under the pointer, or the last one it was over (0 before any).
Public Function MouseCellX() As Long
    MouseCellX = cellX
End Function

Public Function MouseCellY() As Long
    MouseCellY = cellY
End Function

Public Function MouseInView() As Boolean
    MouseInView = pointerIn
End Function

' --- Test hooks -------------------------------------------------------------------------------
' Put the pointer at world (x, y) with the button down or up, in place of the real mouse.
Public Sub InjectMouse(ByVal x As Double, ByVal y As Double, ByVal down As Boolean)
    injectedMouse = True
    injectedX = x
    injectedY = y
    injectedButton = down
End Sub

Public Sub ClearInjectedMouse()
    injectedMouse = False
    injectedButton = False
End Sub

Public Sub InjectAction(ByVal action As String, ByVal held As Boolean)
    If injected Is Nothing Then Set injected = Dict()
    If held Then
        injected(action) = True
    ElseIf injected.Exists(action) Then
        injected.Remove action
    End If
End Sub

Public Sub ClearInjectedActions()
    Set injected = Dict()
End Sub

' For tests: the mouse as the engine read it, "cellX|cellY|inView|held".
Public Function MouseState() As String
    MouseState = cellX & "|" & cellY & "|" & pointerIn & "|" & buttonHeld
End Function

Public Function ActionDownCount(ByVal action As String) As Long
    If downCounts Is Nothing Then Exit Function
    If downCounts.Exists(action) Then ActionDownCount = downCounts(action)
End Function

Public Function InjectedCount() As Long
    If Not injected Is Nothing Then InjectedCount = injected.Count
End Function

' The base codes only, one per suppressed key code; each also has its Shift and Ctrl forms.
Public Function SuppressedKeys() As String
    Dim code As Variant
    If suppressed Is Nothing Then Exit Function
    For Each code In suppressed
        If Left$(code, 1) <> "+" And Left$(code, 1) <> "^" Or Len(code) = 1 Then
            SuppressedKeys = SuppressedKeys & IIf(Len(SuppressedKeys) > 0, "|", "") & code
        End If
    Next
End Function

Public Function SuppressedCount() As Long
    If Not suppressed Is Nothing Then SuppressedCount = suppressed.Count
End Function

Public Function RememberedKeys() As String
    RememberedKeys = Replace(GetSetting("ExcelEngine", "Input", "Suppressed", ""), vbTab, "|")
End Function
