Option Explicit

Private groups As Object, defaults As Object, inputs As Object
Public variablesNow As Object, resultRequested As Boolean, timerSteps As Long
Private executed As Long, ruleScene As String
Public scriptMessage As String

Private Function IsOneOf(ByVal word As String, ByVal choices As String) As Boolean
    IsOneOf = Len(word) > 0 And InStr(word, "|") = 0 And InStr("|" & choices & "|", "|" & word & "|") > 0
End Function

Public Sub LoadRules(ByVal sceneID As String)
    Dim row As Object, name As String, group As Object, index As Long, i As Long
    Dim used As Object, key As Variant, tag As String, first As Object

    ruleScene = sceneID
    Set inputs = Dict()
    Set used = Dict()
    For Each row In RowsOf("Input", "Bindings", "SceneID Key Action")
        Require SceneModes.Exists(row("SceneID")), row("Source") & " Settings に未登録の SceneID です"
        If row("SceneID") = sceneID Then
            name = row("Key")
            Require IsOneOf(name, "Up|Down|Left|Right") And Not inputs.Exists(name), row("Source") & " キーが不正です"
            tag = row("Action")
            Require IsOneOf(tag, "MoveLeft|MoveRight|" & IIf(arcade, "Launch|Pause", "MoveUp|MoveDown")) And Not used.Exists(tag), row("Source") & " 操作が不正です"
            inputs.Add name, tag
            used.Add tag, True
        End If
    Next
    Require inputs.Count = 4, "Input に 4 方向を設定してください"
    Set defaults = Dict()
    For Each row In RowsOf("Variables", "GameVariables", "Name Type Initial Scope")
        name = row("Name")
        Require name <> "" And Not defaults.Exists(name), row("Source") & " 変数名が不正です"
        Require row("Type") = "Number" And IsOneOf(row("Scope"), "Game|Scene"), row("Source") & " 型またはスコープが不正です"
        defaults.Add name, NumericField(row, "Initial", -100000000, 100000000)
    Next
    Require defaults.Exists("Score") And defaults.Exists("StepLimit"), "Score と StepLimit が必要です"
    Require defaults("StepLimit") >= 0 And Fix(defaults("StepLimit")) = defaults("StepLimit"), "StepLimit は 0 以上の整数です"
    Set groups = Dict()
    For Each row In RowsOf("Scripts", "Rules", "RuleID Order Event Condition Action Target Argument SceneID")
        Require SceneModes.Exists(row("SceneID")), row("Source") & " Settings に未登録の SceneID です"
        If row("SceneID") = sceneID Then
            name = row("RuleID")
            Require Len(name) > 0, row("Source") & " RuleID が必要です"
            index = NumericField(row, "Order", 1, 100)
            Require index = row("Order"), row("Source") & " 実行順は整数です"
            If Not groups.Exists(name) Then groups.Add name, Dict()
            Set group = groups(name)
            Require Not group.Exists(index), row("Source") & " " & name & " 実行順が重複しています"
            group.Add index, row
            ValidateRule row
        End If
    Next
    For Each key In groups.Keys
        Set group = groups(key)
        For i = 1 To group.Count
            Require group.Exists(i), key & " の実行順は 1 から連番です"
            Set first = group(1)
            Set row = group(i)
            Require row("Event") = first("Event") And row("Condition") = first("Condition"), row("Source") & " グループ内の条件が一致しません"
        Next
    Next
End Sub

Private Sub ValidateRule(ByVal row As Object)
    Dim target As String, at As String, condition As String, eventName As String
    target = row("Target")
    at = row("Source") & " " & row("RuleID") & " "
    condition = row("Condition")
    eventName = row("Event")
    Require IsOneOf(eventName, "OnStart|OnCollisionEnter|OnAfterUpdate|OnTimer"), at & "未登録のイベント"
    If VarType(row("Condition")) = vbBoolean Then
        Require row("Condition") = True, at & "条件は TRUE を指定してください"
    ElseIf condition = "Count(Brick)=0" Then
        Require arcade And eventName = "OnAfterUpdate", at & "個数条件が不正です"
    Else
        Require eventName = "OnCollisionEnter" And IsOneOf(condition, IIf(arcade, "Other.Tag=Brick|Other.Tag=Paddle", "Other.Tag=Pickup|Other.Tag=Exit")), at & "未登録の条件"
    End If
    Select Case row("Action")
        Case "SetVariable", "AddVariable"
            Require defaults.Exists(target), at & "未宣言の変数 " & target
            NumericField row, "Argument", -100000000, 100000000
        Case "Destroy"
            Require arcade And target = "Other" And condition = "Other.Tag=Brick", at & "削除対象が不正です"
        Case "LoadScene"
            Require arcade And target = "Result" And eventName = "OnAfterUpdate", at & "結果画面の指定が不正です"
        Case "SetVelocity"
            Require arcade And IsOneOf(target, "VX|VY"), at & "速度の対象は VX または VY です"
            NumericField row, "Argument", -60, 60
        Case "Spawn"
            Require arcade And ObjectsByID.Exists(target), at & "生成対象が不明です"
            Require ObjectsByID(target)("SceneID") = ruleScene And ObjectsByID(target)("Tag") = "Brick" And Not ObjectsByID(target)("Enabled"), at & "非アクティブな Brick を指定してください"
        Case "SetTimer"
            Require target = "Timer", at & "Timer を指定してください"
            NumericField row, "Argument", 1, 100000
            Require Fix(row("Argument")) = row("Argument"), at & "更新回数は整数です"
        Case "ShowText"
            Require target = "Message" And VarType(row("Argument")) = vbString, at & "Message と文字列を指定してください"
            Require InStr("=+-@", Left$(row("Argument"), 1)) = 0, at & "メッセージの先頭が不正です"
        Case Else
            Require False, at & "未登録の命令 " & row("Action")
    End Select
End Sub

Public Sub ResetRules()
    Dim key As Variant
    Set variablesNow = Dict()
    For Each key In defaults.Keys
        variablesNow.Add key, defaults(key)
    Next
    resultRequested = False
    scriptMessage = ""
    timerSteps = 0
    executed = 0
    Fire "OnStart"
End Sub

Public Sub BeginUpdate()
    executed = 0
    If timerSteps > 0 Then
        timerSteps = timerSteps - 1
        If timerSteps = 0 Then Fire "OnTimer"
    End If
End Sub

Public Sub Fire(ByVal eventName As String, Optional ByVal otherTag As String = "", Optional ByVal otherID As String = "")
    Dim key As Variant, group As Object, head As Object, row As Object, i As Long
    Dim matched As Boolean, target As String, arg As Variant
    For Each key In groups.Keys
        Set group = groups(key)
        Set head = group(1)
        If head("Event") = eventName Then
            matched = VarType(head("Condition")) = vbBoolean
            If CStr(head("Condition")) = "Other.Tag=" & otherTag Then matched = True
            If CStr(head("Condition")) = "Count(Brick)=0" And remaining = 0 Then matched = True
            If matched Then
                For i = 1 To group.Count
                    Set row = group(i)
                    executed = executed + 1
                    Require executed <= 256, row("Source") & " " & key & " 実行上限超過"
                    target = row("Target"): arg = row("Argument")
                    Select Case row("Action")
                        Case "SetVariable": variablesNow(target) = arg
                        Case "AddVariable": variablesNow(target) = variablesNow(target) + arg
                        Case "Destroy": SetBrick otherID, False
                        Case "Spawn": SetBrick target, True
                        Case "SetVelocity": orb(target) = arg
                        Case "ShowText": scriptMessage = arg
                        Case "SetTimer": timerSteps = arg
                        Case "LoadScene": resultRequested = True
                    End Select
                    If resultRequested Then Exit For
                Next
                If resultRequested Then Exit For
            End If
        End If
    Next
    points = variablesNow("Score")
End Sub

Public Function ButtonFor(ByVal actionName As String) As String
    Dim k As Variant
    For Each k In inputs.Keys
        If inputs(k) = actionName Then
            Select Case k
                Case "Up": ButtonFor = "↑"
                Case "Down": ButtonFor = "↓"
                Case "Left": ButtonFor = "←"
                Case "Right": ButtonFor = "→"
            End Select
            Exit Function
        End If
    Next
End Function

Public Sub HandleKey(ByVal key As String)
    Dim dx As Long, dy As Long
    On Error GoTo problem
    If Not playing Or Not bound Then Exit Sub
    Select Case inputs(key)
        Case "MoveLeft": dx = -1
        Case "MoveRight": dx = 1
        Case "MoveUp", "Launch": dy = -1
        Case "MoveDown", "Pause": dy = 1
    End Select
    If arcade Then ArenaInput dx, dy Else Walk dx, dy
    Exit Sub
problem:
    Fail Err.Description
End Sub

' H7 is the template's Hit award. An empty project has no such row, so go to the first rule cell.
Public Sub OpenRules()
    Dim tbl As ListObject
    Set tbl = ThisWorkbook.Sheets("Scripts").ListObjects("Rules")
    If Intersect(tbl.Range, tbl.Parent.Range("H7")) Is Nothing Then
        Application.Goto tbl.HeaderRowRange.Cells(1, 1).Offset(1)
    Else
        Application.Goto tbl.Parent.Range("H7")
    End If
End Sub
