# Excel Engine 2.0 ｜ 表の編集仕様

対象は Windows 版 Excel の ExcelEngine.xlsm と、そこから書き出した .xlsx です。ゲームはすべて表の値で組み立てます。VBA は表の文字列をコードとして実行しません。

同じ内容は、ブックの CopilotGuide シートにも、エンジンの一覧から生成されます。1.0 の表（タグ `v1.0`）とは互換がありません。

## 1. 共通の約束

- **形を変えない**：見出しの行、表の名前、列の順は変えません。行は表のすぐ下に書くと表が広がります。空の行は無視されます。
- **値だけを書く**：数式とエラー値は使えません（Functions シートの表だけは数式を使えます）。数値は数値で、TRUE と FALSE は論理値で入れます。
- **ID の書き方**：ID・Tag・変数名・フラグ名・タイマー名は、半角英字で始め、英数字と `_` だけで 64 文字以内にします。大文字と小文字を区別します。
- **座標と単位**：座標はマス単位で、個体の中心を表します。X は右へ、Y は下へ増えます。マス (c, r) の中心が (c, r) です。速さはマス毎秒、時間はミリ秒です。
- **個体の数**：1 シーンの個体は、Spawn の枠と合わせて 128 個までです。
- **検証**：Home の「全体を検証」で全表を調べます。問題があればそのセルを選び、理由を Home と Debug!B4 に出します。

## 2. 表の一覧

| シート・表 | 列 | 規則 |
|---|---|---|
| Settings・SceneSettings | SceneID, Mode, WorldW, WorldH, ViewW, ViewH, CameraMode, CameraTarget, Gravity, StepMs, MaxSteps, Seed, BGM, AudioEnabled, BGRed, BGGreen, BGBlue | 1 行が 1 シーンです。最初の行が、Game タブを開いたときのシーンです。<br>Mode は Turn / Realtime、CameraMode は Fixed / Follow。CameraTarget は追う個体の ID、BGM は Audio の AudioID です。<br>ViewW・ViewH は 64・48 まで、StepMs は 10〜50 です。<br>Seed は乱数の種です。空欄なら遊ぶたびに変わり（Retry は同じ種）、数値なら毎回同じ乱数になります。 |
| Hierarchy・GameObjects | ID, SceneID, Name, ParentID, PrefabID, Active, Tag, X, Y, SortOrder | 配置座標を持つ唯一の表です。ID は全体で一意にします。<br>Tag と SortOrder が空欄なら、ひな型の値を使います。親が無効なら子も無効です。<br>自分で動かない子（Body なし・Static・Trigger）は、開始時の位置の差を保って親に付いて動きます（第 3 節）。 |
| Prefabs・Types | PrefabID, Tag, SortOrder, PoolSize | ひな型の Tag と描画順（大きいほど手前）です。<br>PoolSize は Spawn 用の枠の数で、0 なら Spawn できません。 |
| Prefabs・Defaults | PrefabID, Component, Property, Value | ひな型の部品の値を、1 行に 1 項目ずつ書きます。座標は書けません。 |
| Components・Schema | Component, Property, Type, Default, Min, Max, Options, Description | エンジンが受け付ける項目の一覧です。<br>Type と Options は変えられません。Default・Min・Max・Description は編集できます。 |
| Components・Overrides | ObjectID, Component, Property, Value | 個体ごとの上書きです。行を消すと、ひな型か Schema の値に戻ります。 |
| Assets・Sprites | SpriteID, ImagePath, Shape, Red, Green, Blue, Glyph | ImagePath は PNG です。ブックのフォルダからの相対パスか、絶対パスで書きます。<br>空欄か読めないときは、Shape（Rect / RoundedRect / Oval / Triangle）と RGB（0〜255）の図形で表示します。<br>`Box` は Schema の既定の見た目なので残します。 |
| Assets・Audio | AudioID, Kind, FilePath, Volume, Loop | Kind は BGM / SE、Volume は 0〜100 です。Loop を TRUE にできるのは BGM だけです。<br>ファイルがなくてもプレイは止まらず、Debug に警告を出します。 |
| Assets・Tiles | TileCode, Name, Solid, SpriteID, Tag | Map シートに書く記号です。Solid が TRUE なら床や壁として当たります。<br>SpriteID が空欄のタイルは、Solid なら灰色、そうでなければシーンの背景色で表示します。<br>Tag を書いたタイルは、OnTileEnter・OnTileExit を起こします。 |
| Animation・Clips | AnimID, FrameIndex, SpriteID, DurationMs | AnimID ごとに、FrameIndex 1 から順に繰り返します。 |
| UI・Labels | SceneID, Title, Goal | Title は Home のボタン名、Goal は画面に出す目標です。 |
| UI・HUD | SceneID, Slot, Label, Variable, MaxVariable | プレイ中に右に出す変数です。MaxVariable を書くとゲージになります（最大が 5 以下の整数なら、その数だけ箱を並べます）。 |
| UI・Dialogues | LineID, Speaker, Text, NextID | 会話の台詞です。NextID が空なら会話が終わります。<br>Text に `{Var.<変数名>}` と書くと、表示するときの変数の値になります（Scope が Actor の変数は書けません）。 |
| UI・Choices | LineID, Order, ChoiceID, Label, NextID | 台詞の選択肢です。選ぶと NextID へ進み、OnChoice が発火します。<br>選択肢を付ける台詞は、Dialogues の NextID を空欄にします。Label にも `{Var.<変数名>}` を書けます。 |
| Scripts・Rules | RuleID, SceneID, Order, Event, Source, Action, Target, Value, X, Y | 第 4 節 |
| Scripts・Conditions | RuleID, Left, Op, Right | 第 4 節 |
| Variables・GameVariables | Name, Type, Initial, Scope | Type は Number / Text / Bool、Scope は Game / Scene / Actor / Persistent です（第 5 節）。 |
| Input・Bindings | SceneID, Action, Key | 1 行に 1 キーを割り当てます。<br>操作名は MoveLeft・MoveRight・MoveUp・MoveDown・Jump・Fire・Confirm・Wait・Pause などです。キーは Left・Right・Up・Down・Space・Enter・Escape・A〜Z・0〜9 などと、マウスの左ボタン `MouseLeft`（ビューの上で押したときだけ）です。 |
| Functions・（表の名前は自由） | 1 列目が鍵、2 列目から値 | 任意で、レベル表やドロップ表です。Excel のテーブルを 5 行目から下に置き、テーブル名を ID の書き方で付けます。<br>1 列目の鍵（数値か文字列）は表の中で一意にします。列ごとに値の種類（数値・文字列・TRUE / FALSE）をそろえます。<br>数式を使えます。参照できるのは Functions シートのセルだけです（書き出すと、ほかのシートへの参照は切れるため）。エンジンは Play したときの計算結果を読みます。<br>表の名前に `Var` は使えません。集計行は付けません。PickRow で引く表には Weight の列（0 以上の重み）を置きます。 |
| Map_&lt;SceneID&gt;・Map_&lt;SceneID&gt; | X01〜X&lt;WorldW&gt; | 任意で、シーンごとのタイルマップです。シート名と表の名前を同じにします。<br>行数は WorldH、列数は WorldW にそろえ、セルに TileCode を書きます。 |
| Debug・PlayLog、Profiler・Measurements | | エンジンが書きます。書き出し・読み込みの対象外です。 |
| SaveData・Saves | Slot, Kind, Name, Value | セーブと Persistent の変数です。エンジンが 1 行に 1 つの値を書きます（第 5 節）。書き出し・読み込みの対象外です。行を消すと、そのセーブや値は消えます。 |

## 3. 部品

| Component | Property |
|---|---|
| Sprite | SpriteID, W, H, FlipX, OffsetX, OffsetY（絵だけを当たりの中心からずらす。FlipX で左右が入れ替わる）, Angle（絵の角度、度、時計回り）, Spin（1 秒に回る度数）, Opacity（0〜100、0 で見えない） |
| Body | Type（Static / Dynamic / Kinematic / Trigger）, W, H, VX, VY, GravityScale, Drag, Bounce, Bounds（None / Clamp / Bounce / Destroy）, Ignore（当たらない相手の Tag を空白区切りで）, OneWay（一方通行の床） |
| Controller | Type（None / Platformer / TopDown / GridTurn / Paddle / Patrol / Chase / Projectile / Wander / Seek）, Speed, JumpSpeed, Range, TargetTag, LifetimeMs, CoyoteMs, BufferMs |
| Health | HP, MaxHP（Heal で回復できる上限。0 なら HP の初期値）, InvincibleMs（Damage の後の無敵の時間） |
| Animator | AnimID |
| Camera | LeadX（向いている側へ先を見るマス数）, DeadW, DeadH（この幅と高さの枠の中で動く間はカメラが止まる） |

- **値の決まり方**：値は Schema の Default、Prefabs の Defaults、Components の Overrides の順に上書きされます。Inspector シートで、実効値と出所を確かめ、上書きを編集できます。
- **持つ部品**：個体が持つ部品は、ひな型の Defaults か、自身の Overrides に 1 行以上ある部品だけです。
- **Body の当たり方**：
  - Dynamic はほかのすべての固い個体に止められます。
  - Kinematic は Static にだけ止められ、Dynamic を押します。
  - Trigger は何にも止められず、重なったことだけを知らせます。
- **Ignore**：どちらか一方が相手の Tag を Ignore に書いた組は、止め合わず、押さず、Trigger の重なりも数えません。接触・Exit・OnInteract のイベントも起きません。Turn では相手のマスに入れます。タイル、Aim、Chase、Count は今までどおりです。
- **一方通行の床（OneWay）**：Static か Kinematic の Body だけに付けられ、Turn のシーンでは使えません。上から下りてきた個体だけを止めます。Platformer は、一方通行の床だけに立っているときに MoveDown を押しながら Jump を押すと、下へすり抜けます。
- **移動床**：Kinematic の上に立った Dynamic の個体は、床の横と下への動きに付いていきます（上へは押し上げられます。一方通行の床は押さずに乗せて運びます）。Patrol は Kinematic にも付けられます。
- **親子**：Hierarchy の ParentID の子のうち、Body がないか Static・Trigger の個体は、親が動いた後に、開始時の差を保って付いていきます。親が開始時と逆を向くと、差の X と子の向きが反転します。ルールの MoveTo で子を動かすと、その位置で差を取り直します。付いていく子はほかの個体を押しません。
- **手触り**：Platformer の CoyoteMs は床から歩いて落ちてからまだ跳べる時間（跳んだ後と、まだ床に立っていない間は除く）、BufferMs は着地の前に押した Jump を覚えておく時間です（ミリ秒、0 で無効）。Health の InvincibleMs は、Damage を受けて生き残った後に Damage を受けない時間で、その間は絵が 100 ミリ秒ごとに点滅します。Turn のシーンでも実時間で数えます。
- **Controller の条件**：Controller には Dynamic か Kinematic の Body が必要です。Platformer は Dynamic、Wander と Seek は Kinematic に限ります。GridTurn・Wander・Seek は Turn のシーンだけ、ほかは Realtime のシーンだけで使えます。これらの個体は、X・Y を整数（マスの中心）にし、Body の W・H を 1 以下にします。Chase と Seek には TargetTag が必要です。
- **絵の効果**：Angle・Spin・Opacity と、命令の SetScale・Blink は絵だけを変え、当たりは変えません。
- **カメラ**：Camera 部品は、カメラが追う個体が持つときだけ効きます。向きは最後に左右へ動いた向き（FlipX の向き）です。
- **Turn の AI**：Wander と Seek の個体は、プレイヤーの 1 ターンの後に表の順に 1 マス動きます。Wander は、その場と空いた上下左右から乱数で選びます。Seek は、Range 歩以内で最も近い TargetTag の個体（Ignore の組は除く）への最短の道の 1 歩目へ進み、隣にいればぶつかって OnInteract（Self は相手、Other は AI）を起こします。見つからなければ Wander と同じに動きます。壁、固いタイル、Trigger 以外の個体のマスには入りません。

## 4. ルール

- **ルールのまとまり**：
  - RuleID が同じ行が 1 つのルールです。Order（1 からの連番）の順に実行します。
  - 同じ RuleID の行は、SceneID・Event・Source をそろえます。
- **Source**：Self になる個体の Tag です。空欄ならシーン全体のルールで、Self は使えません。
- **Conditions**：
  - 同じ RuleID の行がすべて成り立ったときだけ実行します（AND）。行がなければ常に実行します。OR にしたいときは RuleID を分けます。
  - 条件は発火したときに 1 回だけ評価します。
- **上限**：1 回の更新で実行する命令は 256 個までです。

### 4.1 イベント

| Event | いつ | Self と Other |
|---|---|---|
| OnStart | シーンが始まったとき（Play・Retry・LoadScene） | |
| OnAfterUpdate | Realtime は毎ステップの最後、Turn は 1 ターンの最後 | |
| OnTurn | Turn のシーンで 1 ターン進んだとき | |
| OnActionDown / OnActionHeld / OnActionUp | 操作のキーを押したとき / 押している間 / 離したとき | 条件 `Action` で操作名を見る |
| OnCollisionEnter / OnCollisionExit | Realtime で、Source の個体がぶつかり始めたとき / 離れたとき | Other は相手 |
| OnTriggerEnter / OnTriggerExit | Source の個体と別の個体が重なり始めたとき / 離れたとき（どちらかが Trigger） | Other は相手 |
| OnTileEnter / OnTileExit | Source の個体が Tag を持つタイルに触れ始めたとき / その Tag のタイルに 1 枚も触れなくなったとき | 条件 `TileTag` でタイルの Tag を見る |
| OnInteract | Turn で、GridTurn や Seek の個体が Source の個体にぶつかったとき | Self はぶつかられた個体、Other は動いた個体 |
| OnChoice | 会話の選択肢を選んだとき（Source は空欄） | 条件 `Choice` で ChoiceID を見る |
| OnTimer | SetTimer のタイマーが満了したとき | 条件 `Timer` でタイマー名を見る |
| OnDestroy | Source の個体が消える直前 | |
| OnAnimEnd | Source の個体の PlayAnimOnce のクリップが最後のコマを見せ終えたとき（Source が要る。ステップの初め、ほかのイベントより前） | 条件 `Anim` で AnimID を見る |
| OnPause | 一時停止したとき（Pause のキーか命令。Source は空欄） | |
| OnClick | ビューの上でマウスの左ボタンを押したとき。Source がなければ 1 回、あれば押した点が絵に入るその Tag の個体ごと（会話と一時停止の間は起きない） | Self は押された個体 |

- **Exit**：離れた時点で 2 つとも生きているときだけ起きます。消えたことで離れたときは OnDestroy を使います。OnCollisionEnter・OnCollisionExit は Turn のシーンでは使えません。
- **タイルに触れる**：Realtime では、固くないタイルはマスに重なったとき、固いタイルは面に接したとき（上に立つ、横や下から当たる。跳ね返ってステップの終わりに離れていても数える）です。Trigger のように固いタイルに重なれる個体は、重なっていれば触れています。Turn では、個体の中心があるマスです。同じ Tag のタイルが並んでいても、そこを歩く間に OnTileEnter は 1 回だけ起きます。
- **Turn のシーンの出入り**：ターンが進んだときに、前のターンと比べて判定します。ルールの MoveTo や Spawn で入った・出たときは、Enter も Exit も起きません。

### 4.2 命令

| Action | Target | Value | X, Y |
|---|---|---|---|
| SetVariable / AddVariable | 変数名 | 設定値 / 加算値 | |
| MulVariable / DivVariable | Number の変数名 | 掛ける数 / 割る数（実行中に 0 で割るとエラーで止まる） | |
| ClampVariable | Number の変数名 | | X が下限、Y が上限（片方だけでもよい） |
| RandomInt | Number の変数名 | | X 以上 Y 以下の整数を入れる |
| SetFlag / ClearFlag | フラグ名 | | |
| SetVelocity / AddVelocity | Self / Other / Spawned | | VX, VY（Realtime だけ） |
| Launch | Self / Other / Spawned | | X が速さ、Y が角度（度。0 が右、90 が下、-90 が上） |
| Aim | Self / Other / Spawned | 狙う Tag | X が速さ、Y がずらす角度。最も近い生きている個体へ飛ばす。いなければ何もしない |
| MoveTo | Self / Other | | 座標（Turn は整数）。`Mouse.X`・`Mouse.Y`・`Var.<Number の変数>` も書ける |
| Jump | Self | 初速 | |
| Spawn | PrefabID | 向きへの速さ（空欄ならひな型の VX, VY） | Self からの相対位置（Source がなければ絶対座標）。`Mouse.X`・`Mouse.Y`・`Var.` は常に絶対座標 |
| Destroy | Self / Other / ObjectID | | |
| SetActive | ObjectID | TRUE / FALSE | |
| Damage | Self / Other | 減らす HP（0 以下で消える） | |
| Heal | Self / Other | 増やす HP（MaxHP で止まる） | |
| PlaySE / PlayBGM / StopBGM | AudioID（StopBGM は空欄） | | |
| SetVolume | AudioID | 音量 0〜100 | |
| FadeBGM | | ミリ秒（1〜60000） | X が行き先の音量（空欄・0 なら消えたら止まる） |
| PlayAnim / PlayAnimOnce / SetSprite | Self / Other / Spawned | AnimID / AnimID / SpriteID | |
| Blink | Self / Other / Spawned | 点滅するミリ秒（1〜60000） | |
| SetAngle / SetOpacity | Self / Other / Spawned | 角度（度、-3600〜3600） / 不透明度 0〜100 | |
| SetScale | Self / Other / Spawned | | X, Y が絵の倍率（0.1〜10） |
| PopText | Self / Other / Spawned | 表示する文 | X, Y が個体からのずれ |
| Burst | Self / Other / Spawned | SpriteID（粒の色と形） | X が粒の数（1〜32）、Y が速さ（マス毎秒、100 まで） |
| CameraShake | | 継続ミリ秒 | 揺れ幅 |
| SetCameraTarget | Self / Other / Spawned / ObjectID | | |
| FadeOut / FadeIn | | ミリ秒（1〜60000） | |
| ShowText | | 表示する文 | |
| ShowDialogue | | LineID | |
| SetTimer / CancelTimer | タイマー名、または `Self.<名前>`（Self のタイマー。Source が要る） | Realtime はミリ秒、Turn はターン数 / 空欄 | |
| LoadScene | SceneID | | |
| Win / GameOver | 空欄か SceneID | | |
| Pause / Resume / Retry | | | |
| SaveGame / LoadGame / DeleteSave | スロット名 | | |
| Lookup | 変数名 | `<表名>.<列名>`（Functions の表） | X：鍵（値か `Var.<変数名>`）。Y：鍵を探す列（空欄なら 1 列目） |
| LookupFloor | 変数名 | `<表名>.<列名>` | X：数値の鍵。Y：鍵を探す数値の列（空欄なら 1 列目） |
| PickRow | 変数名 | `<表名>.<列名>` | |

- **Spawned**：同じルールの、それより前の行で Spawn した個体です。Spawn の行がないルールでは使えません。枠がなく Spawn できなかったときは、何もしません。
- **Var.<変数名>**：SetVariable・AddVariable・MulVariable・DivVariable・Damage・Heal・Jump・SetTimer・ShowText・PopText の Value と、条件の Right に書くと、その時点の変数の値を使います。数値が要る場所には Number の変数、SetVariable には Target と同じ型の変数を書きます。Damage・Heal・Jump・SetTimer は、値が 0 以下なら何もしません。
- **Launch と Aim** は物理の命令なので、Turn のシーンでは使えません。
- **一度だけのアニメ**：PlayAnimOnce はクリップを 1 回だけ流して最後のコマで止め、OnAnimEnd を起こします。途中で PlayAnim・SetSprite を使うと OnAnimEnd は起きません。同じクリップの PlayAnim は流れているループを最初に戻しませんが、PlayAnimOnce は毎回最初から流します。
- **点滅と浮かぶ文字**：Blink は無敵の点滅と同じ 100 ミリ秒ごとの点滅です。PopText の文字は 800 ミリ秒で 1.5 マス上がって消え、同時に 16 個まで（17 個目は最も古いものと入れ替わる）出せます。
- **粒**：Burst の粒は乱数の向きへ、Y の半分から Y の速さで 500 ミリ秒飛んで消えます。同時に 64 個までです。シーンの乱数を使うので、Seed を決めれば毎回同じに飛びます。
- **カメラの命令**：SetCameraTarget は CameraMode が Fixed のシーンでも、その個体を追わせます。Retry と LoadScene で表の設定に戻ります。追う個体が消えると、カメラはその場で止まります（同じ枠にまた Spawn しても追いません）。FadeOut は今の明るさから黒へ（途中からでも Value のミリ秒かけて）、FadeIn は黒から明るさへ、ビューだけを覆います。暗転、浮かぶ文字、粒、BGM のフェードは、会話の間も進みます。新しいシーンは覆いなしで始まるので、暗転から移った先では OnStart に FadeIn を書きます。
- **音量**：SetVolume の音量は LoadScene では続き、Play・Retry で Audio の表の値に戻ります。同じ SE は 3 つまで重ねて鳴り、4 つ目は最も古い音を鳴らし直します。FadeBGM の途中で PlayBGM・StopBGM・FadeBGM、またはその BGM の SetVolume があると、そちらが勝ちます。FadeBGM が変えるのは鳴っている BGM の音量だけで、鳴らし直すと表（または SetVolume）の音量に戻ります。鳴り終えた BGM には何もしません。
- **一時停止**：Pause（命令はステップの終わり）で世界のすべて（物理、ルール、タイマー、暗転や粒）が止まり、OnPause が起きます。BGM は鳴り続けます。OnPause の ShowDialogue で開いた会話は動き、OnChoice から Resume・Retry・SaveGame などを使えます。Resume と Pause のキーで再開し、開いていた会話は閉じます。世界の会話が開いている間は、Pause のキーは効きません。
- **クリアとゲームオーバーの後**：シーンに Confirm のキーがあれば、メッセージに 2 行目（`Enter：次へ` など）を出し、Confirm で Target のシーンへ移ります（Game の変数とフラグは持ち越し）。Target が空欄ならそのシーンをやり直します。終わったときに押していた Confirm は、一度離すまで効きません。
- **セーブ**：SaveGame はシーン、Scope が Game と Scene の変数、フラグ、シーンのタイマー、表に置いた個体（消えたか、Active、位置、速度、向き、HP、Actor の変数）を SaveData に書きます。Spawn した個体、個体のタイマー、アニメーションの途中、カメラ、音は保存しません。LoadGame はステップの終わりにそのシーンを組み立て、保存した値を書き戻します。OnStart は起きません。ロードの後の Retry は、同じセーブからやり直します。スロットがなければ警告だけです。条件 `Saved.<スロット名>` でセーブがあるかを見られます。エンジンはブックを保存しないので、遊び終えたら Excel でブックを保存してください。
- **表を引く**：Lookup は鍵の列が X と同じ行の、Value の列の値を Target の変数に入れます。LookupFloor は鍵が X 以下で最も大きい行（同じ鍵が並ぶなら上の行、X より小さい鍵がなければ最も小さい行）を選びます（経験値からレベル）。PickRow は Weight の列の重みで行を 1 つ乱数で選びます（ドロップ表。シーンの乱数を使います）。行が見つからないときは変数を変えず、Home に警告を出します。値の空欄は 0・空文字・FALSE になります。Target の変数の型は Value の列の値の種類と同じにします。
- **個体のタイマー**：`Self.<名前>` のタイマーは個体ごとに数え、満了すると、その個体を Self として OnTimer を起こします（条件は `Timer EQ Self.<名前>`）。個体が消えると、そのタイマーも消えます。

### 4.3 条件

- **Left**：
  - 個体：`Self.Tag` `Self.HP` `Self.MaxHP` `Self.X` `Self.Y` `Self.VX` `Self.VY` `Self.Invincible` `Self.Grounded`（Grounded 以外は `Other.` も）
  - 状態：`Var.<変数名>` `Other.Var.<変数名>`（Other の Actor の変数）`Flag.<名前>` `Count.<Tag>`（生きている個体の数）
  - タイマーの残り：`Timer.<名前>` `Self.Timer.<名前>`（ミリ秒、Turn はターン。動いていなければ 0）
  - イベント：`Action` `Timer` `Choice` `TileTag` `Anim`（OnAnimEnd だけ）、`Side`（Self のどの面が Other に触れたか：Top / Bottom / Left / Right。OnCollisionEnter・OnTriggerEnter・OnInteract）
  - 乱数：`Random`（評価するたびに 1〜100 の整数。`Random LE 30` は 30%）
  - マウス：`Mouse.X` `Mouse.Y`（マウスのあるマスの整数の座標。ビューの外では最後にいたマス）`Mouse.InView`（TRUE / FALSE）
  - セーブ：`Saved.<スロット名>`（TRUE / FALSE）
- **Op**：`EQ` `NE` `LT` `LE` `GT` `GE`
- **Right**：比べる値です。`Var.<変数名>` で、Left と同じ型の変数と比べられます。接触のイベントでは `Other.Var.<変数名>` も書けます。

## 5. シーン、変数、会話

- **Turn のシーン**：GridTurn の個体が 1 マス動くか、Wait を押したときだけ 1 ターン進みます。キーを押し続けると、300 ミリ秒の後に 150 ミリ秒おきに繰り返します。
- **会話**：会話の間は世界が止まり、Confirm・MoveUp・MoveDown だけを読みます。
- **LoadScene**：ステップの終わりに、会話が閉じてから移ります。
- **変数とフラグの持ち越し**：
  - Home からの Play はいつも新しいゲームです。
  - LoadScene では、Scope が Game の変数とフラグを持ち越し、Scene の変数を Initial に戻します。
  - Scope が Actor の変数は、個体ごとに 1 つずつ値を持ち、シーンの開始と Spawn で Initial になります。Source のあるルールの `Var.<名前>` は Self の値です。Source のないルールと HUD では使えません。
  - Scope が Persistent の変数は、Play・Retry・LoadScene で戻らず、遊び終えたときと SaveGame で SaveData に書かれ、次の Play で読まれます（ハイスコア）。セーブには入りません。値は変数名で見分け、読み込みで定義を入れ替えても残るので、作品ごとに違う名前（`BreakoutBest` など）を付けます。
  - Retry は、そのシーンに入ったときの状態に戻します。Persistent の変数は戻しません。
- **マウス**：OnClick・`MouseLeft`・`Mouse.` を使うシーンでは、プレイ中に Game シートを保護して、セルを選べないようにします。右ボタンは使えません。

## 6. 書き出しと読み込み

- **書き出し**：Home の「書き出し」は、第 2 節の定義の表、Map シート、CopilotGuide を、マクロとボタンのない .xlsx に保存します。
- **読み込み**：Home の「読み込み」とテンプレートのボタンは、.xlsx の定義でこのブックの定義をすべて置き換えます。
  1. まず全体の検証と同じ規則で調べます。問題があれば何も書き換えません。
  2. 書き込む前に、今の定義を `%TEMP%\ExcelEngine\backup-<日時>.xlsx` に保存します。
  3. 書き込みに失敗したら元に戻します。
- **一部を読み込む**：Home の「一部を読み込む」で .xlsx を選ぶと、シーンごと（そのシーンの SceneSettings・Labels・HUD・Bindings・Rules と Conditions・GameObjects と Overrides・Map シート）と表ごと（Prefabs・Sprites・Audio・Tiles・Clips・Dialogues・Variables・Functions）に、新規・削除・同じ・変更あり を並べます。取り込む行を TRUE にして「選んだ分を取り込む」を押すと、その分の行だけを入れ替えます。
  - 入れ替えた結果を全体として検証し、問題があれば元に戻します（バックアップも作ります）。
  - 一覧を作った後に .xlsx か今の定義が変わったら、一覧を作り直してください。
- **Functions**：書き出しと読み込みで、表と数式をそのまま運びます。
- **読み込まないもの**：Components の Schema と CopilotGuide は読み込みません。
