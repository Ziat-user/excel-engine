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
    Dim name As Variant, i As Long, listed As String
    For Each name In Split(RuleEvents, "|")
        If Len(EventText(CStr(name))) = 0 Then GuideGaps = GuideGaps & name & " "
    Next
    For Each name In Split(RuleActions, "|")
        If IsEmpty(ActionText(CStr(name))) Then GuideGaps = GuideGaps & name & " "
    Next
    ' Every Left the check accepts is named in the first column of the conditions.
    Set guideLines = New Collection
    AddConditions
    For i = 1 To guideLines.Count
        listed = listed & " / " & guideLines(i)(1)(0)
    Next
    Set guideLines = Nothing
    For Each name In Split(ConditionRefs, "|")
        If InStr(listed & " / ", " / " & name) = 0 Then GuideGaps = GuideGaps & name & " "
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
    AddLine "body", "数式とエラー値は使えません（Functions シートの表だけは数式を使えます）。値を入力してください。数値は数値、TRUE と FALSE は論理値で入れます。"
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
    AddLine "body", "Functions", "（表の名前は自由）", "1 列目が鍵、2 列目から値", "任意。レベル表やドロップ表。Excel のテーブルを 5 行目から下に置き、テーブル名を英字で始まる ID にする。1 列目の鍵（数値か文字列）は表の中で一意。列ごとに値の種類（数値・文字列・TRUE / FALSE）をそろえる。数式を使ってよく（参照は Functions シートのセルだけ）、エンジンは Play したときの計算結果を読む。表の名前に Var は使えない。集計行は付けない。ルールの Lookup・LookupFloor・PickRow で引く。PickRow で引く表には Weight の列（0 以上の重み）を置く"
    Gap
End Sub

Private Function TableText(ByVal entry As String) As String
    Select Case entry
        Case "Settings SceneSettings": TableText = "シーンの登録簿。1 行が 1 シーンで、最初の行が Game タブを開いたときのシーン。Mode は Turn / Realtime、CameraMode は Fixed / Follow、CameraTarget は追う個体の ID、Gravity はマス毎秒毎秒、StepMs は 1 ステップのミリ秒（10〜50）、MaxSteps は 1 フレームで追いつくステップの上限、Seed は乱数の種（空欄なら遊ぶたびに変わる。数値なら毎回同じ）、BGM は Assets の Audio の AudioID、AudioEnabled は音を鳴らすか、BGRed・BGGreen・BGBlue は背景色"
        Case "Hierarchy GameObjects": TableText = "シーンに置く個体。配置座標 X・Y を持つ唯一の表。ID は全体で一意。PrefabID はひな型（空欄可）。Tag と SortOrder が空欄ならひな型の値。ParentID の親が無効なら子も無効。Active が FALSE の個体は SetActive で有効にできる"
        Case "Prefabs Types": TableText = "ひな型の Tag・描画順（SortOrder、大きいほど手前）・Spawn 用の枠の数（PoolSize、0 なら Spawn できない）"
        Case "Prefabs Defaults": TableText = "ひな型の部品の値。1 行が 1 項目（Component, Property, Value）。座標は書けない"
        Case "Components Schema": TableText = "エンジンが受け付ける部品と項目。Type と Options は変えられない。読み込みでは使わない"
        Case "Components Overrides": TableText = "個体ごとの部品の値の上書き。行を消すとひな型か Schema の値に戻る"
        Case "Assets Sprites": TableText = "見た目。ImagePath に PNG（ブックのフォルダからの相対パスか絶対パス）。空欄か読めないときは Shape（Rect / RoundedRect / Oval / Triangle）と Red・Green・Blue（0〜255）の図形。Glyph は図形に重ねる 1 文字"
        Case "Assets Audio": TableText = "音。Kind は BGM / SE、FilePath は WAV か MP3、Volume は 0〜100、Loop は BGM だけ TRUE にできる。ファイルがなくても止まらない"
        Case "Assets Tiles": TableText = "タイルマップの記号。TileCode をマップのセルに書く。Solid が TRUE なら床や壁として当たる。SpriteID は見た目（画像の Sprite なら画像で描く）。空欄なら、Solid は灰色、ほかはシーンの背景色。Tag を書くと、そのタイルに触れたときに OnTileEnter・OnTileExit が起きる（条件 TileTag で見る）"
        Case "Animation Clips": TableText = "アニメーション。AnimID ごとに FrameIndex 1 から順に、SpriteID の絵を DurationMs ずつ見せて繰り返す（PlayAnimOnce なら 1 回で止まり OnAnimEnd）"
        Case "UI Labels": TableText = "シーンの題（Home のボタン名）と目標の文"
        Case "UI HUD": TableText = "プレイ中に右に出す変数。Slot は 1 からの表示順。MaxVariable を書くとゲージで表示"
        Case "UI Dialogues": TableText = "会話の台詞。NextID が次の台詞、空なら会話が終わる。Choices に行のある台詞は選択肢を出す。Text に {Var.<変数名>} と書くと、表示するときにその変数の値になる（Scope が Actor の変数は不可）"
        Case "UI Choices": TableText = "台詞の選択肢。Order は並び順。選ぶと NextID の台詞へ進み、OnChoice が発火する（条件 Choice で ChoiceID を見る）。Label にも {Var.<変数名>} を書ける"
        Case "Scripts Rules": TableText = "ルール。同じ RuleID の行が 1 つのルールで、Order（1 からの連番）の順に実行。同じ RuleID の行は SceneID・Event・Source をそろえる。Source は Self になる個体の Tag（空欄ならシーン全体のルール）"
        Case "Scripts Conditions": TableText = "ルールの条件。同じ RuleID の行がすべて成り立つときだけ実行（AND）。行がなければ常に実行。OR は RuleID を分ける"
        Case "Variables GameVariables": TableText = "変数。Type は Number / Text / Bool。Scope が Game の変数は LoadScene で持ち越し、Scene の変数はシーンに入るたびに Initial に戻る。Actor の変数は個体ごとに 1 つずつ値を持ち、Source のあるルールの Var.<名前> は Self の値を指す（HUD には出せない）。Persistent の変数は初期値に戻らず、遊び終えても SaveData に残る（ハイスコア）"
        Case "Input Bindings": TableText = "キー割り当て。1 行に 1 キー。操作名（Action）は MoveLeft・MoveRight・MoveUp・MoveDown・Jump・Fire・Confirm・Wait・Pause（一時停止と再開）など。キーは Left・Right・Up・Down・Space・Enter・Escape・A〜Z・0〜9 と、マウスの左ボタン MouseLeft（ビューの上で押したときだけ）"
    End Select
End Function

Private Sub AddComponents()
    Dim row As Variant
    AddLine "title", "3. 部品と項目（Components の Schema）"
    AddLine "head", "Component", "Property", "Type", "Default", "Min", "Max", "Options", "説明"
    For Each row In RowsOf("Components", "Schema", "Component Property Type Default Min Max Options Description")
        AddLine "body", row("Component"), row("Property"), row("Type"), row("Default"), row("Min"), row("Max"), row("Options"), row("Description")
    Next
    AddLine "body", "Controller の Type", "", "", "", "", "", "", "Platformer（左右と Jump）、TopDown（8 方向）、GridTurn（Turn のシーンで 1 マスずつ）、Paddle（左右だけ）、Patrol（往復）、Chase（TargetTag を追う）、Projectile（向きへ飛ぶ）、Wander（Turn で乱数で 1 マス歩く）、Seek（Turn で TargetTag へ Range 歩以内の最短の道で近づき、隣ならぶつかって OnInteract）。GridTurn・Wander・Seek は Turn のシーンだけ、ほかは Realtime のシーンだけ。Patrol は Kinematic でも使え、移動床になる"
    AddLine "body", "Camera", "", "", "", "", "", "", "カメラが追う個体（SceneSettings の CameraTarget か SetCameraTarget）に付ける。LeadX で向いている方を先に見せ、DeadW・DeadH の箱の中では動かない"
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
        Case "OnActionUp": EventText = "操作のキーを離したとき。条件の Action で操作名を見る"
        Case "OnCollisionEnter": EventText = "Realtime のシーンで、Source の個体が別の個体にぶつかり始めたとき。条件の Side で Self のどの面が当たったかを見る"
        Case "OnCollisionExit": EventText = "Realtime のシーンで、ぶつかっていた 2 つが離れたとき（消えて離れたときは起きない）"
        Case "OnTriggerEnter": EventText = "Source の個体と別の個体が重なり始めたとき（どちらかが Trigger）。条件の Side が使える"
        Case "OnTriggerExit": EventText = "重なっていた 2 つが離れたとき（消えて離れたときは起きない）"
        Case "OnTileEnter": EventText = "Source の個体が、Tag を持つタイルに触れ始めたとき（固いタイルは面に接したとき、ほかは重なったとき。Turn は中心のマス）。条件の TileTag で見る"
        Case "OnTileExit": EventText = "Source の個体が、その Tag のタイルに 1 枚も触れなくなったとき。条件の TileTag で見る"
        Case "OnInteract": EventText = "Turn のシーンで、GridTurn の個体が Source の個体にぶつかったとき。条件の Side が使える"
        Case "OnChoice": EventText = "会話の選択肢を選んだとき。条件の Choice で ChoiceID を見る。Source は空欄"
        Case "OnTimer": EventText = "SetTimer のタイマーが満了したとき。条件の Timer でタイマー名を見る。個体のタイマー（Self.<名前>）は、その個体を Self として起きる"
        Case "OnDestroy": EventText = "Source の個体が消える直前（Destroy、Damage で HP 0、世界の端、寿命）"
        Case "OnAnimEnd": EventText = "Source の個体の PlayAnimOnce のアニメーションが最後のコマまで終わったとき（ステップの初め、ほかのイベントより前）。条件の Anim で AnimID を見る"
        Case "OnPause": EventText = "一時停止したとき（Pause のキーか命令）。ShowDialogue でメニューを開く。Source は空欄"
        Case "OnClick": EventText = "ビューの上でマウスの左ボタンを押したとき。Source があれば、押した点が絵に入るその Tag の個体ごとに起きる。会話と一時停止の間は起きない"
    End Select
End Function

Private Function EventSubjects(ByVal name As String) As String
    Select Case name
        Case "OnCollisionEnter", "OnTriggerEnter", "OnCollisionExit", "OnTriggerExit": EventSubjects = "Self は Source の個体、Other は相手"
        Case "OnInteract": EventSubjects = "Self はぶつかられた個体、Other は動いた個体"
        Case "OnChoice", "OnPause": EventSubjects = "どちらも使えない"
        Case "OnClick": EventSubjects = "Source があれば Self は押された個体。Other は使えない"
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
        Case "MulVariable": ActionText = Array("変数名", "掛ける数", "", "Number の変数に掛ける")
        Case "DivVariable": ActionText = Array("変数名", "割る数（0 以外）", "", "Number の変数を割る。実行中に 0 で割るとエラーで止まる")
        Case "ClampVariable": ActionText = Array("変数名", "", "X が下限、Y が上限（片方でもよい）", "Number の変数を範囲に収める")
        Case "RandomInt": ActionText = Array("変数名", "", "X が最小、Y が最大（整数）", "Number の変数に、X 以上 Y 以下の整数を乱数で入れる")
        Case "SetFlag": ActionText = Array("フラグ名", "", "", "フラグを立てる。条件の Flag.<名前> で見る")
        Case "ClearFlag": ActionText = Array("フラグ名", "", "", "フラグを下ろす")
        Case "SetVelocity": ActionText = Array("Self / Other / Spawned", "", "VX, VY", "速度を設定する（空欄の成分はそのまま）。Realtime だけ")
        Case "AddVelocity": ActionText = Array("Self / Other / Spawned", "", "VX, VY", "速度に足す。Realtime だけ")
        Case "Launch": ActionText = Array("Self / Other / Spawned", "", "X が速さ、Y が角度（度。0 が右、90 が下、-90 が上）", "その向きと速さで飛ばす。Realtime だけ")
        Case "Aim": ActionText = Array("Self / Other / Spawned", "狙う Tag", "X が速さ、Y がずらす角度（度）", "その Tag の最も近い個体に向けて飛ばす。いなければ何もしない。Realtime だけ")
        Case "MoveTo": ActionText = Array("Self / Other", "", "座標（Mouse.X・Mouse.Y・Var.<変数名> も書ける）", "その座標へ移す。Turn のシーンでは整数")
        Case "Jump": ActionText = Array("Self", "初速", "", "上へ跳ばせる。Realtime だけ")
        Case "Spawn": ActionText = Array("PrefabID", "向きへの速さ（空欄ならひな型の VX, VY）", "Self からの相対位置（Source がなければ絶対座標。Mouse.X・Mouse.Y・Var.<変数名> は常に絶対座標）", "ひな型から個体を出す。ID は <PrefabID>#<番号>。枠がなければ警告だけ")
        Case "Destroy": ActionText = Array("Self / Other / ObjectID", "", "", "個体を消す（OnDestroy の後）")
        Case "SetActive": ActionText = Array("ObjectID", "TRUE / FALSE", "", "個体を有効・無効にする")
        Case "Damage": ActionText = Array("Self / Other", "減らす HP", "", "Health の HP を減らし、0 以下なら消す")
        Case "Heal": ActionText = Array("Self / Other", "増やす HP", "", "Health の HP を増やす。MaxHP（0 なら HP の初期値）で止まる")
        Case "PlaySE": ActionText = Array("AudioID（SE）", "", "", "効果音を鳴らす。同じ SE は 3 つまで重なる")
        Case "PlayBGM": ActionText = Array("AudioID（BGM）", "", "", "BGM を替える。同じ BGM なら続ける")
        Case "StopBGM": ActionText = Array("", "", "", "BGM を止める")
        Case "SetVolume": ActionText = Array("AudioID", "音量 0〜100", "", "その音を以後この音量で鳴らす（鳴っている BGM はすぐ変わる）。LoadScene では続き、Play と Retry で表の値に戻る")
        Case "FadeBGM": ActionText = Array("", "ミリ秒（1〜60000）", "X が行き先の音量 0〜100（空欄は 0）", "鳴っている BGM の音量をだんだん変える。0 なら着いたときに止まる。鳴らし直すと元の音量")
        Case "PlayAnim": ActionText = Array("Self / Other / Spawned", "AnimID", "", "アニメーションを替える（繰り返す）")
        Case "PlayAnimOnce": ActionText = Array("Self / Other / Spawned", "AnimID", "", "アニメーションを 1 コマ目から 1 回だけ見せ、最後のコマで止まる。終わると OnAnimEnd")
        Case "SetSprite": ActionText = Array("Self / Other / Spawned", "SpriteID", "", "絵を替える")
        Case "Blink": ActionText = Array("Self / Other / Spawned", "続けるミリ秒（1〜60000）", "", "絵を 100 ミリ秒ごとに消して点滅させる（当たりはそのまま）")
        Case "SetAngle": ActionText = Array("Self / Other / Spawned", "角度（度、画面の時計回り、-3600〜3600）", "", "絵を回す（当たりは回らない）")
        Case "SetOpacity": ActionText = Array("Self / Other / Spawned", "不透明度 0〜100", "", "絵を透かす。0 で見えない")
        Case "SetScale": ActionText = Array("Self / Other / Spawned", "", "X が幅、Y が高さの倍率（0.1〜10、Sprite の W・H に掛ける）", "絵の大きさを変える（当たりは変わらない）")
        Case "PopText": ActionText = Array("Self / Other / Spawned", "出す文（Var.<変数名> も書ける）", "Target の中心からのずれ（マス）", "文を出し、800 ミリ秒かけて 1.5 マス上がって消える。16 個まで")
        Case "Burst": ActionText = Array("Self / Other / Spawned", "粒の SpriteID（Shape と色で描く）", "X が粒の数（1〜32）、Y が速さ（100 まで）", "Target の中心から粒を飛び散らせる。500 ミリ秒で消える。64 個まで")
        Case "CameraShake": ActionText = Array("", "継続ミリ秒", "揺れ幅 X, Y（マス）", "画面を揺らす")
        Case "SetCameraTarget": ActionText = Array("Self / Other / Spawned / ObjectID", "", "", "カメラがその個体を追う（Fixed のシーンでも）。Retry と LoadScene で SceneSettings の CameraTarget に戻る")
        Case "FadeOut": ActionText = Array("", "ミリ秒（1〜60000）", "", "ビューをだんだん黒で覆う。覆ったまま残る")
        Case "FadeIn": ActionText = Array("", "ミリ秒（1〜60000）", "", "真っ黒からだんだん明ける。LoadScene の後の OnStart に書く")
        Case "ShowText": ActionText = Array("", "表示する文", "", "画面の右に文を出す")
        Case "ShowDialogue": ActionText = Array("", "LineID", "", "会話を開く。会話の間は世界が止まる")
        Case "SetTimer": ActionText = Array("タイマー名（Self.<名前> で Self のタイマー）", "Realtime はミリ秒、Turn はターン数", "", "タイマーを始める。満了で OnTimer")
        Case "CancelTimer": ActionText = Array("タイマー名（Self.<名前> で Self のタイマー）", "", "", "タイマーを止める。動いていなければ何もしない")
        Case "LoadScene": ActionText = Array("SceneID", "", "", "ステップの終わりに別のシーンへ移る（会話が閉じてから）")
        Case "Win": ActionText = Array("次の SceneID（空欄可）", "", "", "クリアで終わる。Confirm を割り当てたシーンでは、Confirm で Target のシーンへ進む（空欄ならやり直す）")
        Case "GameOver": ActionText = Array("次の SceneID（空欄可）", "", "", "ゲームオーバーで終わる。Confirm を割り当てたシーンでは、Confirm でやり直す（Target があればそのシーンへ）")
        Case "Pause": ActionText = Array("", "", "", "ステップの終わりに一時停止する（OnPause が起きる）")
        Case "Resume": ActionText = Array("", "", "", "ステップの終わりに再開する。一時停止の間に開いた会話は閉じる")
        Case "Retry": ActionText = Array("", "", "", "ステップの終わりに、今のシーンをやり直す（Retry のボタンと同じ）")
        Case "SaveGame": ActionText = Array("スロット名", "", "", "今のシーン、Game と Scene の変数、フラグ、タイマー、置いた個体の位置・HP などを SaveData に書く")
        Case "LoadGame": ActionText = Array("スロット名", "", "", "ステップの終わりに、セーブの状態から始める（OnStart は起きない）。なければ警告だけ")
        Case "DeleteSave": ActionText = Array("スロット名", "", "", "セーブを消す")
        Case "Lookup": ActionText = Array("変数名", "<表名>.<列名>（Functions の表）", "X が鍵（値か Var.<変数名>）、Y が鍵を探す列（空欄なら 1 列目）", "鍵の一致する行の、その列の値を変数に入れる。行がなければ警告だけ")
        Case "LookupFloor": ActionText = Array("変数名", "<表名>.<列名>（Functions の表）", "X が数値の鍵（値か Var.<変数名>）、Y が鍵を探す数値の列（空欄なら 1 列目）", "鍵が X 以下で最も大きい行（なければ最も小さい行）の値を入れる。経験値からレベルなど")
        Case "PickRow": ActionText = Array("変数名", "<表名>.<列名>（Functions の表）", "", "表の Weight の列の重みで行を 1 つ乱数で選び、その列の値を入れる。ドロップ表")
    End Select
End Function

Private Sub AddConditions()
    AddLine "title", "6. 条件（Conditions の Left・Op・Right）"
    AddLine "head", "Left", "意味"
    AddLine "body", "Self.Tag / Other.Tag", "Self・Other の Tag"
    AddLine "body", "Self.HP / Other.HP", "Self・Other の HP"
    AddLine "body", "Self.MaxHP / Other.MaxHP", "Self・Other の HP の上限"
    AddLine "body", "Self.X / Self.Y / Other.X / Other.Y", "Self・Other の位置（マス）"
    AddLine "body", "Self.VX / Self.VY / Other.VX / Other.VY", "Self・Other の速度（マス毎秒、VY は下が正）"
    AddLine "body", "Self.Grounded", "Self が床に立っているか（TRUE / FALSE）"
    AddLine "body", "Self.Invincible / Other.Invincible", "Damage の後の無敵の間か（TRUE / FALSE）"
    AddLine "body", "Var.<変数名>", "変数の値。Scope が Actor の変数は Self の値"
    AddLine "body", "Other.Var.<変数名>", "Other の Actor の変数の値（Right にも書ける）"
    AddLine "body", "Timer.<名前> / Self.Timer.<名前>", "シーンのタイマー・Self のタイマーの残り（ミリ秒、Turn はターン）。動いていなければ 0"
    AddLine "body", "Flag.<名前>", "フラグが立っているか（TRUE / FALSE）"
    AddLine "body", "Count.<Tag>", "その Tag の生きている個体の数"
    AddLine "body", "Action", "OnActionDown・OnActionHeld・OnActionUp の操作名"
    AddLine "body", "Timer", "OnTimer で満了したタイマー名"
    AddLine "body", "Choice", "OnChoice で選んだ ChoiceID"
    AddLine "body", "Side", "OnCollisionEnter・OnTriggerEnter・OnInteract で、Self のどの面が Other に触れたか（Top / Bottom / Left / Right）"
    AddLine "body", "TileTag", "OnTileEnter・OnTileExit のタイルの Tag"
    AddLine "body", "Anim", "OnAnimEnd で終わった AnimID"
    AddLine "body", "Random", "評価するたびに引く 1〜100 の整数。Random LE 30 で 30%"
    AddLine "body", "Mouse.X / Mouse.Y", "マウスのあるマスの座標（整数）。ビューの外では、最後にビューの中にいたマス"
    AddLine "body", "Mouse.InView", "マウスがビューの中にあるか（TRUE / FALSE）"
    AddLine "body", "Saved.<スロット名>", "そのスロットのセーブがあるか（TRUE / FALSE）"
    AddLine "head", "Op", "意味"
    AddLine "body", "EQ / NE", "等しい / 等しくない"
    AddLine "body", "LT / LE / GT / GE", "より小さい / 以下 / より大きい / 以上"
    AddLine "body", "Right", "比べる値（数値・文字列・TRUE / FALSE）。Var.<変数名> と書くと、その変数の値と比べる。数式は書けない"
    AddLine "head", "Var. の参照", "意味"
    AddLine "body", "Value の Var.<変数名>", "SetVariable・AddVariable・MulVariable・DivVariable・Damage・Heal・Jump・SetTimer・ShowText・PopText の Value に書くと、その時点の変数の値を使う。Var. で始まる値は常に変数の参照"
    AddLine "body", "Spawned", "Target に書くと、同じルールのそれより前の行で Spawn した個体を指す"
    Gap
    AddExamples
End Sub

' Common patterns, written with the rules above (docs/段階7計画.md section 7).
Private Sub AddExamples()
    AddLine "title", "7. 書き方の例"
    AddLine "head", "作りたいもの", "書き方"
    AddLine "body", "踏みつけ", "OnCollisionEnter（Source Player）、条件 Other.Tag EQ Enemy と Side EQ Bottom → Destroy Other、Jump Self。横から当たったときは別のルールで Side NE Bottom → Damage Self"
    AddLine "body", "回復アイテム", "OnTriggerEnter（Source Player）、条件 Other.Tag EQ Heart → Heal Self 1、Destroy Other"
    AddLine "body", "ダメージ床", "Tiles の Tag に Spike を書き、OnTileEnter（Source Player）、条件 TileTag EQ Spike → Damage Self 1"
    AddLine "body", "ランダムドロップ", "OnDestroy（Source Enemy）、条件 Random LE 30 → Spawn Coin"
    AddLine "body", "クリティカル", "同じルールで RandomInt Dmg（X 1、Y 3）の後に、Damage Other の Value に Var.Dmg"
    AddLine "body", "狙い撃ち", "Spawn Bullet の後に Aim（Target Spawned、Value Player、X 8）。Y に 15 や -15 を書いた行を足すと拡散弾"
    AddLine "body", "可変ジャンプ", "OnActionUp（Source Player）、条件 Action EQ Jump と Self.VY LT -4 → SetVelocity Self（Y -4）"
    AddLine "body", "自弾が自機に当たらない", "弾のひな型の Defaults に Body.Ignore（Player Shot）"
    AddLine "body", "敵どうしがすり抜ける", "敵の Body.Ignore に Enemy"
    AddLine "body", "武器の追従", "剣を ParentID 主人公、Body Trigger で置く。自分で動かない子（Body なし・Static・Trigger）は親に付いて動き、親の向きで左右が入れ替わる"
    AddLine "body", "多関節のボス", "胴体を親、腕や頭を子（Trigger と Health）にして、部位ごとに Damage を受ける"
    AddLine "body", "すり抜け床", "Static の Body に OneWay TRUE。MoveDown を押しながら Jump で降りる"
    AddLine "body", "移動床", "Kinematic の Body と Controller Patrol（Range で往復の幅）。上に立った個体は一緒に動く"
    AddLine "body", "撃つ間隔", "OnAfterUpdate（Source Enemy）、条件 Self.Timer.Cool EQ 0 → Spawn Bullet、SetTimer Self.Cool 1000"
    AddLine "body", "怒り状態", "Scope Actor の Text 変数 Mood。OnCollisionEnter で SetVariable Mood angry、条件 Var.Mood EQ angry のルールで速く動く"
    AddLine "body", "追ってくる敵", "Turn のシーンで Controller Seek、TargetTag Player、Range 8。OnInteract（Source Player）、条件 Other.Tag EQ Enemy → Damage Self 1"
    AddLine "body", "手触り", "Platformer の Controller.CoyoteMs 80 と BufferMs 100。被弾の無敵は Health.InvincibleMs"
    AddLine "body", "爆発して消える", "爆発のひな型（PoolSize あり）を Spawn → PlayAnimOnce（Target Spawned、Value Explode）。OnAnimEnd（Source Boom）→ Destroy Self"
    AddLine "body", "攻撃の動き", "OnActionDown（Source Player）、条件 Action EQ Fire → PlayAnimOnce Self Attack。OnAnimEnd（Source Player）、条件 Anim EQ Attack → PlayAnim Self Walk"
    AddLine "body", "被弾の点滅", "Damage の後に Blink Self 600"
    AddLine "body", "ダメージの数字", "OnTriggerEnter（Source Enemy）、条件 Other.Tag EQ Shot → Damage Self 1、PopText Self 1（Y -1）"
    AddLine "body", "飛び散る粒", "OnDestroy（Source Enemy）→ Burst Self Spark（X 12、Y 6）"
    AddLine "body", "回るコイン", "コインの Sprite.Spin 180"
    AddLine "body", "先を見せるカメラ", "主人公に Camera.LeadX 3、Camera.DeadW 4"
    AddLine "body", "追う相手の切り替え", "ボスの登場で SetCameraTarget Boss、倒したら SetCameraTarget Hero"
    AddLine "body", "暗転してから移動", "扉に触れたら FadeOut 300 と SetTimer Go 300、OnTimer（条件 Timer EQ Go）で LoadScene。移った先の OnStart で FadeIn 300"
    AddLine "body", "BGM を消してからボス曲", "FadeBGM 1000（X 0）と SetTimer Boss 1000、OnTimer で PlayBGM BossTheme"
    AddLine "body", "ポーズメニュー", "Bindings で Pause に Escape。OnPause → ShowDialogue Menu。Menu の選択肢の OnChoice で Resume・Retry・SaveGame Slot1"
    AddLine "body", "ステータス画面", "Dialogues の Text に「HP {Var.HP} / 所持金 {Var.Gold}」と書き、キーの OnActionDown で ShowDialogue"
    AddLine "body", "次のステージへ", "ゴールで Win（Target に次の SceneID）。Confirm で次へ進む"
    AddLine "body", "つづきから", "タイトルのシーンの OnStart → ShowDialogue Title。選択肢「つづきから」の OnChoice（条件 Saved.Slot1 EQ TRUE）→ LoadGame Slot1"
    AddLine "body", "セーブポイント", "OnTriggerEnter（Source SavePoint）→ SaveGame Slot1、PopText Self セーブしました"
    AddLine "body", "ハイスコア", "Variables に Best（Number、Persistent）。OnAfterUpdate（条件 Var.Score GT Var.Best）→ SetVariable Best Var.Score"
    AddLine "body", "マスをクリックして置く", "OnClick（条件 Count.Tower LT 5）→ Spawn Tower（X Mouse.X、Y Mouse.Y）"
    AddLine "body", "敵をクリックして倒す", "OnClick（Source Enemy）→ Damage Self 1"
    AddLine "body", "レベルアップ", "Functions に表 Levels（Level, NeedExp。NeedExp は数式でもよい）。OnAfterUpdate → LookupFloor Level Levels.Level（X Var.EXP、Y NeedExp）"
    AddLine "body", "レベルごとの最大 HP", "Lookup MaxHP Levels.MaxHP（X Var.Level）"
    AddLine "body", "ランダムドロップの表", "Functions に表 Drops（ItemID, Weight, Gold）。OnDestroy（Source Enemy）→ PickRow Gain Drops.Gold、AddVariable Gold Var.Gain"
End Sub
