Option Explicit
Option Compare Binary

' Writes the CopilotGuide sheet from the engine's own lists: the definition tables, the
' Schema rows and the events, actions and condition references the loader accepts
' (docs/v2段階6計画.md section 7). Every name in RuleEvents and RuleActions needs a line here.

Private Const GuideWidth As Long = 8
Private guideLines As Collection         ' Array(kind, cells): kind is "title", "head" or "body"

Public Sub WriteCopilotGuide()
    Dim sh As Worksheet, data() As Variant, i As Long, c As Long, area As Range
    Set guideLines = New Collection
    AddRules
    AddTables
    AddComponents
    AddEvents
    AddActions
    AddConditions
    Set sh = ThisWorkbook.Worksheets("CopilotGuide")
    sh.Range(sh.Cells(4, 2), sh.Cells(4000, 2 + GuideWidth)).Clear
    ReDim data(1 To guideLines.Count, 1 To GuideWidth)
    For i = 1 To guideLines.Count
        For c = 0 To UBound(guideLines(i)(1))
            data(i, c + 1) = CStr(guideLines(i)(1)(c))
        Next
    Next
    Set area = sh.Cells(4, 2).Resize(guideLines.Count, GuideWidth)
    ' Every cell is text, so a value such as "=" or "001" is shown as written.
    area.NumberFormat = "@"
    area.Value2 = data
    area.WrapText = False
    area.VerticalAlignment = -4160
    For i = 1 To guideLines.Count
        Select Case guideLines(i)(0)
            Case "title"
                With area.Rows(i)
                    .Font.Bold = True
                    .Font.Size = 12
                    .Interior.Color = ColorChrome
                End With
            Case "head"
                With area.Rows(i)
                    .Font.Bold = True
                    .Interior.Color = ColorRaised
                End With
            Case Else
                area.Rows(i).Interior.Color = ColorCard
        End Select
    Next
    Set guideLines = Nothing
End Sub

' For tests: the event or action names that have no line in the guide.
Public Function GuideGaps() As String
    Dim name As Variant
    For Each name In Split(RuleEvents, "|")
        If Len(EventText(CStr(name))) = 0 Then GuideGaps = GuideGaps & name & " "
    Next
    For Each name In Split(RuleActions, "|")
        If IsEmpty(ActionText(CStr(name))) Then GuideGaps = GuideGaps & name & " "
    Next
    GuideGaps = Trim$(GuideGaps)
End Function

Private Sub AddLine(ByVal kind As String, ParamArray cells() As Variant)
    Dim copied As Variant
    copied = cells
    guideLines.Add Array(kind, copied)
End Sub

Private Sub Gap()
    guideLines.Add Array("blank", Array(""))
End Sub

Private Sub AddRules()
    AddLine "title", "1. 編集の約束"
    AddLine "body", "このブックは Excel Engine 2.0 の作品の定義です。値を編集してエンジンに読み込むと、そのまま遊べます。"
    AddLine "body", "見出しの行、表の名前、列の順は変えないでください。行を足すときは表のすぐ下に書くと表が広がります。空の行は無視されます。"
    AddLine "body", "数式とエラー値は使えません。値を入力してください。数値は数値、TRUE と FALSE は論理値で入れます。"
    AddLine "body", "ID・Tag・変数名・フラグ名・タイマー名は、半角英字で始まり英数字と _ だけの 64 文字以内です。大文字と小文字を区別します。"
    AddLine "body", "座標はマス単位で、個体の中心を表します。X は右へ、Y は下へ増えます。速さはマス毎秒、時間はミリ秒です。"
    AddLine "body", "1 つのシーンに置ける個体は、Spawn の枠（Prefabs の Types の PoolSize）と合わせて 128 個までです。"
    AddLine "body", "Components の Schema とこのシート（CopilotGuide）は読み込みません。Schema はエンジンが受け付ける項目の一覧です。"
    AddLine "body", "部品の値は Schema の Default、Prefabs の Defaults、Components の Overrides の順に上書きされます。個体が持つ部品は、ひな型の Defaults か自身の Overrides に 1 行以上ある部品だけです。"
    Gap
End Sub

Private Sub AddTables()
    Dim entry As Variant, parts As Variant, tbl As ListObject, names As String, c As Long
    AddLine "title", "2. 表の一覧"
    AddLine "head", "シート", "表", "列", "説明"
    For Each entry In Split(DefinitionTables, "|")
        parts = Split(entry)
        Set tbl = ThisWorkbook.Worksheets(parts(0)).ListObjects(parts(1))
        names = ""
        For c = 1 To tbl.ListColumns.Count
            names = names & IIf(c > 1, ", ", "") & tbl.ListColumns(c).Name
        Next
        AddLine "body", parts(0), parts(1), names, TableText(CStr(entry))
    Next
    AddLine "body", "Map_<SceneID>", "Map_<SceneID>", "X01, X02, …", "任意。シーンごとのタイルマップ。シート名と表の名前を同じにし、列は X01 から WorldW 個、行は WorldH 行。セルに Assets の Tiles の TileCode を書く。空欄はタイルなし"
    Gap
End Sub

Private Function TableText(ByVal entry As String) As String
    Select Case entry
        Case "Settings SceneSettings": TableText = "シーンの登録簿。1 行が 1 シーンで、最初の行が Game タブを開いたときのシーン。Mode は Turn / Realtime、CameraMode は Fixed / Follow、CameraTarget は追う個体の ID、Gravity はマス毎秒毎秒、StepMs は 1 ステップのミリ秒（10〜50）、MaxSteps は 1 フレームで追いつくステップの上限、Seed は乱数の種、BGM は Assets の Audio の AudioID、AudioEnabled は音を鳴らすか、BGRed・BGGreen・BGBlue は背景色"
        Case "Hierarchy GameObjects": TableText = "シーンに置く個体。配置座標 X・Y を持つ唯一の表。ID は全体で一意。PrefabID はひな型（空欄可）。Tag と SortOrder が空欄ならひな型の値。ParentID の親が無効なら子も無効。Active が FALSE の個体は SetActive で有効にできる"
        Case "Prefabs Types": TableText = "ひな型の Tag・描画順（SortOrder、大きいほど手前）・Spawn 用の枠の数（PoolSize、0 なら Spawn できない）"
        Case "Prefabs Defaults": TableText = "ひな型の部品の値。1 行が 1 項目（Component, Property, Value）。座標は書けない"
        Case "Components Schema": TableText = "エンジンが受け付ける部品と項目。Type と Options は変えられない。読み込みでは使わない"
        Case "Components Overrides": TableText = "個体ごとの部品の値の上書き。行を消すとひな型か Schema の値に戻る"
        Case "Assets Sprites": TableText = "見た目。ImagePath に PNG（ブックのフォルダからの相対パスか絶対パス）。空欄か読めないときは Shape（Rect / RoundedRect / Oval / Triangle）と Red・Green・Blue（0〜255）の図形。Glyph は図形に重ねる 1 文字"
        Case "Assets Audio": TableText = "音。Kind は BGM / SE、FilePath は WAV か MP3、Volume は 0〜100、Loop は BGM だけ TRUE にできる。ファイルがなくても止まらない"
        Case "Assets Tiles": TableText = "タイルマップの記号。TileCode をマップのセルに書く。Solid が TRUE なら床や壁として当たる。SpriteID は見た目"
        Case "Animation Clips": TableText = "アニメーション。AnimID ごとに FrameIndex 1 から順に、SpriteID の絵を DurationMs ずつ見せて繰り返す"
        Case "UI Labels": TableText = "シーンの題（Home のボタン名）と目標の文"
        Case "UI HUD": TableText = "プレイ中に右に出す変数。Slot は 1 からの表示順。MaxVariable を書くとゲージで表示"
        Case "UI Dialogues": TableText = "会話の台詞。NextID が次の台詞、空なら会話が終わる。Choices に行のある台詞は選択肢を出す"
        Case "UI Choices": TableText = "台詞の選択肢。Order は並び順。選ぶと NextID の台詞へ進み、OnChoice が発火する（条件 Choice で ChoiceID を見る）"
        Case "Scripts Rules": TableText = "ルール。同じ RuleID の行が 1 つのルールで、Order（1 からの連番）の順に実行。同じ RuleID の行は SceneID・Event・Source をそろえる。Source は Self になる個体の Tag（空欄ならシーン全体のルール）"
        Case "Scripts Conditions": TableText = "ルールの条件。同じ RuleID の行がすべて成り立つときだけ実行（AND）。行がなければ常に実行。OR は RuleID を分ける"
        Case "Variables GameVariables": TableText = "変数。Type は Number / Text / Bool。Scope が Game の変数は LoadScene で持ち越し、Scene の変数はシーンに入るたびに Initial に戻る"
        Case "Input Bindings": TableText = "キー割り当て。1 行に 1 キー。操作名（Action）は MoveLeft・MoveRight・MoveUp・MoveDown・Jump・Fire・Confirm・Wait など。キーは Left・Right・Up・Down・Space・Enter・A〜Z・0〜9 など"
    End Select
End Function

Private Sub AddComponents()
    Dim row As Variant
    AddLine "title", "3. 部品と項目（Components の Schema）"
    AddLine "head", "Component", "Property", "Type", "Default", "Min", "Max", "Options", "説明"
    For Each row In RowsOf("Components", "Schema", "Component Property Type Default Min Max Options Description")
        AddLine "body", row("Component"), row("Property"), row("Type"), row("Default"), row("Min"), row("Max"), row("Options"), row("Description")
    Next
    AddLine "body", "Controller の Type", "", "", "", "", "", "", "Platformer（左右と Jump）、TopDown（8 方向）、GridTurn（Turn のシーンで 1 マスずつ）、Paddle（左右だけ）、Patrol（往復）、Chase（TargetTag を追う）、Projectile（向きへ飛ぶ）。GridTurn は Turn のシーンだけ、ほかは Realtime のシーンだけ"
    Gap
End Sub

Private Sub AddEvents()
    Dim name As Variant
    AddLine "title", "4. イベント（Rules の Event）"
    AddLine "head", "Event", "いつ", "Self と Other"
    For Each name In Split(RuleEvents, "|")
        AddLine "body", name, EventText(CStr(name)), EventSubjects(CStr(name))
    Next
    Gap
End Sub

Private Function EventText(ByVal name As String) As String
    Select Case name
        Case "OnStart": EventText = "シーンが始まったとき（Play・Retry・LoadScene）に 1 回"
        Case "OnAfterUpdate": EventText = "Realtime は毎ステップの最後、Turn は 1 ターンの最後"
        Case "OnTurn": EventText = "Turn のシーンで 1 ターン進んだとき（GridTurn が動くか Wait）"
        Case "OnActionDown": EventText = "操作のキーを押したとき。条件の Action で操作名を見る"
        Case "OnActionHeld": EventText = "操作のキーを押している間、毎ステップ。条件の Action で操作名を見る"
        Case "OnCollisionEnter": EventText = "Realtime のシーンで、Source の個体が別の個体にぶつかり始めたとき"
        Case "OnTriggerEnter": EventText = "Source の個体と別の個体が重なり始めたとき（どちらかが Trigger）"
        Case "OnInteract": EventText = "Turn のシーンで、GridTurn の個体が Source の個体にぶつかったとき"
        Case "OnChoice": EventText = "会話の選択肢を選んだとき。条件の Choice で ChoiceID を見る。Source は空欄"
        Case "OnTimer": EventText = "SetTimer のタイマーが満了したとき。条件の Timer でタイマー名を見る"
        Case "OnDestroy": EventText = "Source の個体が消える直前（Destroy、Damage で HP 0、世界の端、寿命）"
    End Select
End Function

Private Function EventSubjects(ByVal name As String) As String
    Select Case name
        Case "OnCollisionEnter", "OnTriggerEnter": EventSubjects = "Self は Source の個体、Other は相手"
        Case "OnInteract": EventSubjects = "Self はぶつかられた個体、Other は動いた個体"
        Case "OnChoice": EventSubjects = "どちらも使えない"
        Case Else: EventSubjects = "Source があれば Self はその Tag の個体（1 体ずつ評価）。Other は使えない"
    End Select
End Function

Private Sub AddActions()
    Dim name As Variant, text As Variant
    AddLine "title", "5. 命令（Rules の Action）"
    AddLine "head", "Action", "Target", "Value", "X, Y", "説明"
    For Each name In Split(RuleActions, "|")
        text = ActionText(CStr(name))
        AddLine "body", name, text(0), text(1), text(2), text(3)
    Next
    Gap
End Sub

' Array(Target, Value, X and Y, what it does).
Private Function ActionText(ByVal name As String) As Variant
    Select Case name
        Case "SetVariable": ActionText = Array("変数名", "設定する値", "", "変数に値を入れる")
        Case "AddVariable": ActionText = Array("変数名", "足す数", "", "Number の変数に足す")
        Case "SetFlag": ActionText = Array("フラグ名", "", "", "フラグを立てる。条件の Flag.<名前> で見る")
        Case "ClearFlag": ActionText = Array("フラグ名", "", "", "フラグを下ろす")
        Case "SetVelocity": ActionText = Array("Self / Other", "", "VX, VY", "速度を設定する（空欄の成分はそのまま）。Realtime だけ")
        Case "AddVelocity": ActionText = Array("Self / Other", "", "VX, VY", "速度に足す。Realtime だけ")
        Case "MoveTo": ActionText = Array("Self / Other", "", "座標", "その座標へ移す。Turn のシーンでは整数")
        Case "Jump": ActionText = Array("Self", "初速", "", "上へ跳ばせる。Realtime だけ")
        Case "Spawn": ActionText = Array("PrefabID", "向きへの速さ（空欄ならひな型の VX, VY）", "Self からの相対位置（Source がなければ絶対座標）", "ひな型から個体を出す。ID は <PrefabID>#<番号>。枠がなければ警告だけ")
        Case "Destroy": ActionText = Array("Self / Other / ObjectID", "", "", "個体を消す（OnDestroy の後）")
        Case "SetActive": ActionText = Array("ObjectID", "TRUE / FALSE", "", "個体を有効・無効にする")
        Case "Damage": ActionText = Array("Self / Other", "減らす HP", "", "Health の HP を減らし、0 以下なら消す")
        Case "PlaySE": ActionText = Array("AudioID（SE）", "", "", "効果音を鳴らす")
        Case "PlayBGM": ActionText = Array("AudioID（BGM）", "", "", "BGM を替える。同じ BGM なら続ける")
        Case "StopBGM": ActionText = Array("", "", "", "BGM を止める")
        Case "PlayAnim": ActionText = Array("Self / Other", "AnimID", "", "アニメーションを替える")
        Case "SetSprite": ActionText = Array("Self / Other", "SpriteID", "", "絵を替える")
        Case "CameraShake": ActionText = Array("", "継続ミリ秒", "揺れ幅 X, Y（マス）", "画面を揺らす")
        Case "ShowText": ActionText = Array("", "表示する文", "", "画面の右に文を出す")
        Case "ShowDialogue": ActionText = Array("", "LineID", "", "会話を開く。会話の間は世界が止まる")
        Case "SetTimer": ActionText = Array("タイマー名", "Realtime はミリ秒、Turn はターン数", "", "タイマーを始める。満了で OnTimer")
        Case "LoadScene": ActionText = Array("SceneID", "", "", "ステップの終わりに別のシーンへ移る（会話が閉じてから）")
        Case "Win": ActionText = Array("", "", "", "クリアで終わる")
        Case "GameOver": ActionText = Array("", "", "", "ゲームオーバーで終わる")
    End Select
End Function

Private Sub AddConditions()
    AddLine "title", "6. 条件（Conditions の Left・Op・Right）"
    AddLine "head", "Left", "意味"
    AddLine "body", "Self.Tag / Other.Tag", "Self・Other の Tag"
    AddLine "body", "Self.HP / Other.HP", "Self・Other の HP"
    AddLine "body", "Self.Grounded", "Self が床に立っているか（TRUE / FALSE）"
    AddLine "body", "Var.<変数名>", "変数の値"
    AddLine "body", "Flag.<名前>", "フラグが立っているか（TRUE / FALSE）"
    AddLine "body", "Count.<Tag>", "その Tag の生きている個体の数"
    AddLine "body", "Action", "OnActionDown・OnActionHeld の操作名"
    AddLine "body", "Timer", "OnTimer で満了したタイマー名"
    AddLine "body", "Choice", "OnChoice で選んだ ChoiceID"
    AddLine "head", "Op", "意味"
    AddLine "body", "EQ / NE", "等しい / 等しくない"
    AddLine "body", "LT / LE / GT / GE", "より小さい / 以下 / より大きい / 以上"
    AddLine "body", "Right", "比べる値（数値・文字列・TRUE / FALSE）。数式は書けない"
End Sub
