# Excel Engine 2.0（作り直し中）

Excel の表だけで 2D ゲームを組めるエンジンとして、VBA を 0 から書き直しています。2.0 はタグ `v2.0` で完成しました。2.0 の計画は [v2 実装計画](docs/v2実装計画.md)、その後の拡張は [拡張計画](docs/拡張計画.md) にまとめています。図書館の迷路とブロック崩しを遊べる 1.0 は、タグ `v1.0` から取り出せます。

## 現在の状態（段階 11）

[ExcelEngine.xlsm](ExcelEngine.xlsm) を Windows デスクトップ版 Excel で開くと Home が表示されます。Home には次のものがあります。

- 空の 2D シーン **Main** の起動ボタン
- 「全体を検証」
- 書き出しと読み込み、「一部を読み込む」
- 「＋ 新しいシーン」
- 4 本のテンプレートのボタン

テンプレートのボタンを押すと、遊べる作品が読み込まれます。

- **全体を検証** — すべての定義表を読み込み、型、ID の重複、参照先を確認します。問題があれば、そのセルを選択して Home と Debug に理由を表示します。
- **起動ボタン** — Settings の SceneSettings の 1 行につき 1 つ作られます。押すと Game にビューポートが表示され、Hierarchy の個体が Sprite の図形で描かれます。Realtime のシーンでは固定幅の更新が進み、Body を持つ個体が動きます。Turn のシーンでは、1 マス動くか待つたびに 1 ターンが進みます。Retry と Stop は Game の右上にあります。
- **物理** — Static・Dynamic・Kinematic・Trigger の 4 種の Body。重力、Drag、反発、世界の端での Clamp・Bounce・Destroy、接地判定があります。薄い壁を速い物体がすり抜けないよう、移動をシーンで最も薄い物体の幅ずつに分けて当たりを調べます。
- **Debug の PlayLog と Profiler** — Stop、Retry、タブの切り替えで終わったプレイを 1 行ずつ記録し、Profiler には直近のプレイの物理と描画の時間を書きます。

- **入力と Controller** — Input の Bindings のキーで操作します。Controller は Platformer、TopDown、Paddle、Patrol、Chase、Projectile、GridTurn の 7 種です（GridTurn は Turn のシーンで、それ以外は Realtime のシーンで使います）。プレイ中は Bindings のキーを Excel に渡さないので、英字や矢印を押してもセルは編集されません。Stop、タブやブックの切り替え、ブックを閉じるときに元に戻します。

- **ルール** — Scripts の Rules と Conditions に書いたルールを、イベント（OnStart、OnAfterUpdate、OnActionDown、OnActionHeld、OnCollisionEnter、OnTriggerEnter、OnTimer、OnDestroy）ごとに実行します。Turn のシーンでは OnTurn と、個体にぶつかったときの OnInteract も使えます。Source に Tag を書いたルールは、その Tag の個体ごとに Self として評価します。変数・フラグ・タイマー、Spawn（Prefabs の Types の PoolSize の数だけ枠を用意）・Destroy・SetActive・Damage、ShowText、Win・GameOver が使えます。表だけでブロック崩しを組めます。
- **HUD** — UI の HUD に書いた変数を、Game の右側に数値かゲージで表示します。
- **画像とアニメーション** — Assets の Sprites の ImagePath に PNG を書くと、画像で表示します。画像はブックに取り込まれるので、元のファイルがなくても表示できます。Animator と Animation の Clips でコマ送りし、ルールの PlayAnim・SetSprite で絵を替えます。
- **カメラとタイルマップ** — CameraMode が Follow のシーンは、CameraTarget の個体を追ってスクロールします。CameraShake で画面を揺らせます。`Map_<SceneID>` シートに TileCode を並べると、背景のタイルになり、Solid のタイルは床や壁として当たります。

- **音声** — Assets の Audio に WAV や MP3 を登録し、SceneSettings の BGM と、ルールの PlaySE・PlayBGM・StopBGM で鳴らします。違う SE は重なって鳴ります。ファイルがなくてもプレイは止まらず、Debug に警告を出します。
- **会話** — UI の Dialogues と Choices に台詞と選択肢を書き、ルールの ShowDialogue で開きます。Confirm で進み、MoveUp・MoveDown で選択肢を選びます。選ぶと OnChoice が発火し、条件の `Choice` で選んだ ChoiceID を参照できます。会話の間は世界が止まります。
- **シーンの移動** — ルールの LoadScene で別のシーンへ移ります。Variables の Scope が Game の変数とフラグは持ち越し、Scene の変数は初期値に戻します。Home から Play すると、どのシーンでも新しいゲームとして始まります。

- **書き出しと読み込み** — 「書き出し」は、定義の表と Map シートと CopilotGuide を、マクロもボタンもない .xlsx に保存します。Copilot などで値を編集した .xlsx を「読み込み」で戻せます。
  - 読み込みでは、まず全体の検証と同じ規則で .xlsx を調べます。1 か所でも問題があれば何も書き換えません。
  - 書き込む前に、今の定義を一時フォルダ（`%TEMP%\ExcelEngine`）にバックアップします。書き込みに失敗したら元に戻します。
- **テンプレート** — Breakout（ブロック崩し）、Platformer（横スクロール）、TopDownShooter（見下ろしシューティング）、DungeonRPG（会話とシーン移動のあるターン制）の 4 本です。`templates/` の .xlsx を読み込みと同じ方法で取り込むので、今の定義はすべて置き換わります。画像と音は `assets/` を相対パスで使います。
- **Inspector** — ObjectID を書いて「表示」を押すと、部品の全項目の実効値と出所（Schema・Prefab・上書き）が並びます。上書きの列を書き換えて「上書きを反映」を押すと Components の Overrides に書き戻します。空にすると継承値に戻ります。
- **CopilotGuide** — Copilot 向けの説明です。表と列、部品と項目、イベント・命令・条件の一覧を、エンジンの一覧から生成します。

段階 7（[計画](docs/段階7計画.md)）で、ルールに書けることを増やしました。2.0 で作った .xlsx はそのまま読み込めます。

- **変数の計算と乱数** — `Var.<変数名>` で変数の値を命令の Value や条件の Right に使えます。MulVariable・DivVariable・ClampVariable・RandomInt と、評価するたびに 1〜100 を引く条件 `Random` があります。Seed を空欄にすると遊ぶたびに乱数が変わります。
- **体力** — Health.MaxHP と Heal。
- **イベント** — 離したときの OnActionUp、離れたときの OnCollisionExit・OnTriggerExit、Tag を付けたタイルに触れたときの OnTileEnter・OnTileExit。条件の `Side` で、どの面で触れたかを見られます（踏みつけ）。
- **弾の向き** — Spawn した個体を `Spawned` で指し、Launch（角度）や Aim（最も近い Tag の個体へ）で飛ばせます。
- Platformer のテンプレートに、踏みつけと可変ジャンプが入りました。

段階 8（[計画](docs/段階8計画.md)）で、アクションと AI の表現を増やしました。

- **当たりの選別** — Body.Ignore に書いた Tag の相手とは当たりません（自分の弾、敵どうしのすり抜け）。
- **親子** — 自分で動かない子（Body なし・Static・Trigger）は親に付いて動き、親の向きで左右が入れ替わります（武器、多関節のボス）。
- **床** — 一方通行の床（Body.OneWay。MoveDown と Jump で降りる）と、乗ると一緒に動く移動床（Kinematic と Patrol）。Sprite.OffsetX・OffsetY で絵だけをずらせます。
- **手触り** — Platformer のコヨーテタイム（CoyoteMs）と先行入力（BufferMs）、被弾後の無敵（Health.InvincibleMs、点滅）。
- **個体ごとの状態** — Variables の Scope Actor の変数と、`Self.<名前>` のタイマー（撃つ間隔など）。`Other.Var.` で相手の値を読めます。
- **Turn の AI** — Wander（ランダムに歩く）と Seek（最短の道で追い、隣ならぶつかる）。
- **物理の高速化** — 2 マスの格子で近くの個体だけを調べるので、128 個の Dynamic でも 1 ステップの物理が約 3 ミリ秒です。

段階 9（[計画](docs/段階9計画.md)）で、描画・演出・音声を増やしました。

- **一度だけのアニメ** — PlayAnimOnce で 1 回だけ流し、終わると OnAnimEnd が起きます（条件 `Anim`）。爆発を出して、終わったら消せます。
- **絵の効果** — Sprite.Angle・Spin・Opacity と、命令の SetAngle・SetOpacity・SetScale・Blink。当たりは変わりません。
- **浮かぶ文字と粒** — PopText（ダメージの数字や得点）と Burst（Sprite の色と形の粒が飛び散る）。
- **タイルの画像** — Tiles の SpriteID が画像なら、タイルを画像で描きます。
- **カメラ** — Camera 部品の LeadX（向いている側を先に見せる）と DeadW・DeadH（小さく動く間は止まる）、SetCameraTarget、FadeOut・FadeIn の暗転。
- **音声** — 同じ SE を 3 つまで重ねて鳴らし、SetVolume と FadeBGM で音量を変えます。
- テンプレートに、爆発と粒と得点の文字（TopDownShooter）、先を見るカメラと回るコインと被弾の点滅（Platformer）、洞くつに入るときの暗転（DungeonRPG）が入りました。

段階 10（[計画](docs/段階10計画.md)）で、ゲームとしての流れを整えました。

- **一時停止とメニュー** — Bindings の `Pause` のキー（または命令 Pause）で世界が止まり、OnPause でメニューの会話を開けます。選択肢から Resume・Retry・SaveGame などを使えます。会話の Text と選択肢の Label に `{Var.<変数名>}` を書くと、その値を表示します（ステータス画面）。
- **クリアの後** — Confirm のキーがあるシーンでは、クリアやゲームオーバーの後に Confirm で、Win・GameOver の Target のシーンへ進むか、やり直します。
- **セーブとロード** — SaveGame・LoadGame・DeleteSave と条件 `Saved.<スロット名>`。シーン、変数、フラグ、タイマー、置いた個体の状態を SaveData シートに書きます。ブックを保存すれば、次に開いたときも続きから遊べます。
- **ハイスコア** — Variables の Scope `Persistent` の変数は、遊び終えても SaveData に残ります。
- **マウス** — 左ボタンの OnClick（Source で押された個体を Self に）、条件 `Mouse.X`・`Mouse.Y`・`Mouse.InView`、キー `MouseLeft`。MoveTo と Spawn の X・Y に `Mouse.X`・`Mouse.Y`・`Var.<変数名>` を書けます。
- テンプレートに、一時停止のメニューとハイスコア（Platformer・TopDownShooter）、ハイスコア（Breakout）、セーブとロードとステータスのメニュー（DungeonRPG）が入りました。

段階 11（[計画](docs/段階11計画.md)）で、作るための道具を足しました。

- **Scene シート** — SceneID を選んで「表示」を押すと、マップの TileCode をセルに、個体を図形で並べます。セルに TileCode を書き、図形をドラッグして「反映」を押すと、Map シートと Hierarchy に書き戻します。PrefabID を選んでセルを選び「ここに置く」で個体を足し、「消す」で消せます（ほかの行から指されている個体は消しません）。「Inspector で開く」と Inspector の「Scene で見る」で行き来できます。
- **新しいシーン** — Home の「＋ 新しいシーン」で、SceneSettings と Labels に行を足し、Scene シートで開きます。
- **調べる** — プレイ中に Game の「⏸ 調べる」を押すと世界が止まり、右に状態・変数・フラグ・タイマー・個体の一覧を出します。「1 ステップ」で 1 ステップ（Turn は 1 ターン）だけ進めます。
- **一部を読み込む** — .xlsx を選ぶと、シーンと表ごとに今のブックとの違い（新規・削除・同じ・変更あり）を Home に並べます。取り込む行を TRUE にして「選んだ分を取り込む」を押すと、その分だけ入れ替えます。結果は全体として検証し、問題があれば元に戻します。
- **Functions シート** — 5 行目から下に Excel のテーブルを置くと、ルールの Lookup・LookupFloor・PickRow で引けます。このシートだけは数式を使えるので、レベル表やドロップ表を Excel の計算で作れます。
- DungeonRPG のテンプレートに、経験値からレベルを引く表が入りました。

2.1 で、見た目を方眼に作り直しました（#2）。

- **Home** — ロゴと主人公をセルの塗りで描き、テンプレートを絵とジャンルで選べるようにしました。
- **Game** — ゲーム画面を選択範囲の枠で囲み、上にメッセージ、右に HUD と操作のキーを出します。
- **空のタイル** — SpriteID が空欄で Solid でないタイルは、灰色ではなくシーンの背景色で表示します。

1 シーンに置ける個体は、Spawn の枠と合わせて 128 個までです。表の書き方は [表の仕様](docs/TABLES.md) にまとめています。1.0 の表とは互換がありません。

ブックは `assets/` と `templates/` と同じフォルダに置いて使います。配るときはフォルダごと渡してください。

## 再生成と検証

日本語 Windows（コードページ 932）、Windows PowerShell 5.1、Excel デスクトップ版、ビルド時の NuGet 接続を使います。ビルドは既存ファイルを上書きしません。

```powershell
powershell.exe -NoProfile -File .\scripts\build.ps1 -Output LocalGame.xlsm -Test
powershell.exe -NoProfile -File .\scripts\verify.ps1
```

1 行目は [EPPlus 4.5.3.3](https://www.nuget.org/packages/EPPlus/4.5.3.3) のハッシュを照合し、src の UTF-8 ソースと `scripts/tables.ps1` の表を組み込んで、別の Excel でテストします。2 行目は既存の ExcelEngine.xlsm を読み取り専用で開き、保存せずにテストします。どちらも、テスト中に Excel がクラッシュしていないかを Windows のイベントログで確認します。

サンプルの素材とテンプレートは次の 2 本で作り直せます。

- `scripts/gen-assets.ps1`：`assets/` の PNG と WAV を描きます。
- `scripts/make-templates.ps1`：`scripts/templates/*.ps1` の行から `templates/*.xlsx` を作ります。新しくビルドしたブックに行を流し込み、検証を通してから、エンジンの書き出しで保存します。

描画性能は `powershell.exe -NoProfile -File .\scripts\measure.ps1` で測れます。Excel を表示して箱 1・32・64・128 個を動かし、1 フレームの時間と実際のループの FPS を表にします。`-Animate` を付けると、箱ごとにアニメーションを再生します。

[汎用エンジン設計](docs/v1/汎用エンジン設計.md) ・ [1.0 の設計](docs/v1/DESIGN.md) ・ [RPG 拡張案](docs/v1/拡張.md)
