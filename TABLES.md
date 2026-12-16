# Excel Engine 1.0 ｜ 表の編集仕様

対象は Windows 版 Excel の ExcelEngine.xlsm です。見出しとテーブル名、列の順序を保ち、値だけを編集してください。ID と命令は半角英数字で、大文字と小文字を区別します。数値は数値型、TRUE と FALSE は論理値で入力します。数式を使うのは Functions の計算欄や参照・集計欄です。VBA は命令文字列をコードとして評価しません。

## 地形・配置・見た目

| シート・表 | 入力と制約 |
|---|---|
| Scene・Map_Library | Turn シーンの地形は、どのシートでも Map_<SceneID> という名前のテーブルに置きます。B4:Q20 固定、見出し X01〜X16。B5 が (1,1)、右下が (16,16)。床 F、壁 W、開始 S、取得物 K、出口 G。S・K・G は各 1 個、行の並べ替えは禁止。取得前は G を通れません。 |
| Hierarchy・GameObjects | ID は全体で一意、SceneID は Settings の SceneSettings に登録した ID。ParentID は同じシーン内で循環禁止。Active が FALSE の親の子も無効です。座標は絶対座標です。PrefabID は空欄可。 |
| Prefabs・Defaults | PrefabID、Component、Property の組は一意。同じ種類の個体に共通の値です。 |
| Components・Schema / Overrides | 型定義は維持します。ObjectID、Component、Property の組は一意。Transform.X / Y は 1〜16 の整数。CellRenderer.Glyph は空白、数字、F、W、式の開始文字を除く 1 文字。ShapeRenderer.Sprite は Assets の識別子です。 |
| Assets・Sprites | Tag を素材 ID として使用。Red、Green、Blue は 0〜255。標準の Ball、Paddle、Brick に加え Bonus を収録しています。 |
| Tilemap・Backdrop | 左は Scene の参照表示。右の Background と Grid の RGB で Realtime シーンの背景・罫線色を指定します。 |
| Animation・Frames | 上から順に Ball の表示色を切り替えます。DurationMs は 10〜10000、全体で 600000 ミリ秒まで。 |
| UI・Labels | SceneID ごとに Title、Goal、ScoreLabel、CounterLabel を 1 行で設定します。 |

設定の優先順位は **Schema → 地図の基準座標 → Defaults → Overrides** です。Turn シーンは Player・Pickup・Exit を各 1 個と任意の Barrier、Realtime シーンは Ball・Paddle を各 1 個と 1 個以上の Brick が必要です。壁や有効な個体との重なりを避けます。ブロックの衝突サイズには表示記号の代わりに Physics を使います。

## 入力・物理・計算

| シート・表 | 入力と制約 |
|---|---|
| Input・Bindings | Left、Right、Up、Down に各 1 操作を割り当てます。左右は MoveLeft / MoveRight、Turn シーンの上下は MoveUp / MoveDown、Realtime シーンの残り 2 操作は Launch / Pause です。 |
| Settings・SceneSettings | シーンの登録簿です。SceneID は一意、Mode は Turn か Realtime。ほかの表の SceneID はここに登録したものに限ります。最初の行が開始シーンで、Game タブを開くと始まります。Turn は Renderer が Cell で、地図 Map_<SceneID> が必要です。Realtime は StepMs が 10〜50、MaxSteps が 1〜12 の整数です。Renderer は Hybrid / Shape / Cell / Off。Sound と Effects は論理値です。各行が Home の起動ボタンになり、登録されていない SceneID は「未対応のシーン」と表示します。 |
| Physics・Bodies | Tag ごとの矩形の幅と高さは 0.2〜16 マス。Ball の VX、VY は毎秒 −60〜60 マス、初期 VY は負数。Gravity は −30〜30、パドル反射の Bounce は 0.2〜1。壁は完全反射、パドルでは初速の高さ方向の速さを下限とします。Paddle は入力で水平移動し Brick は静止します。 |
| Functions | H6〜H8 は DISTANCE、CLAMP、LERP の例。C12:D12 はエンジンが残数と初期数を書き込み、H12 の 0〜1 の値をゲージに反映します。座標への式の入力は受け付けません。 |

Realtime シーンの時計は Excel の予約処理で起動し、経過時間を固定幅に分割します。遅延分の処理は MaxSteps で打ち切ります。衝突判定は 1 回の移動をさらに 0.1 マス以下に分けます。フレーム数は PC や Excel の負荷で変わります。極端な速度・重力や配置ではクリアできない場合があります。

## Scripts・Rules と Variables・GameVariables

SceneID と RuleID で処理をまとめ、各グループを最初に登場した順に評価します。Event と Condition はグループ内で統一し、Order は 1 からの連番です。成立時はグループの条件を再判定せずに実行します。1 更新の上限は 256 命令です。

- **OnStart** は開始と Retry のとき、**OnAfterUpdate** は更新後、**OnTimer** はタイマー満了時に発火します。共通条件は論理値 TRUE。Realtime シーンの OnAfterUpdate では Count(Brick)=0 を使えます。
- **OnCollisionEnter** では Library の Other.Tag=Pickup / Other.Tag=Exit、Realtime シーンの Other.Tag=Brick / Other.Tag=Paddle を指定できます。標準の Hit は 1 回加点して接触相手を削除します。
- 変数は Number 型です。Score（Game）は結果画面まで保持され、StepLimit（Scene）は Turn シーンの歩数制限です。新規プレイと Retry は初期値に戻ります。Init で指定した値は初期値より優先します。

| Action | Target | Argument |
|---|---|---|
| SetVariable / AddVariable | 宣言済みの変数名 | 設定値 / 加算値 |
| Destroy | Other | 空欄。接触した Brick を無効化 |
| Spawn | 同じシーンの無効な Brick の ID | 空欄。あらかじめ定義した個体を有効化。動く個体と重なる間は保留 |
| SetVelocity | VX または VY | Ball の速度 |
| SetTimer | Timer | 1〜100000 更新。シーンのタイマーは 1 個で再設定可 |
| ShowText | Message | 表示するテキスト |
| LoadScene | Result | 空欄。Realtime シーンの OnAfterUpdate から結果表示に移行 |

例として Brick01 を FALSE にし、Breakout に OnStart / TRUE / SetTimer / Timer / 2 と OnTimer / TRUE / Spawn / Brick01 / 空欄 を別々の RuleID で追加すると 2 更新後に 20 個目が出現します。

## Turn シーンを追加する

VBA を変えずに、地図のシートと同じ SceneID の行を追加します。追加後に Home の「全体を検証」で確認します。

1. **Scene** シートをコピーし、コピーしたシートのテーブル名を Map_<SceneID> に変えます（SceneID は英数字と _）。B5:Q20 に F・W・S・K・G で地形を描きます。シートの Play はその地図のシーンを始めます。
2. **Settings・SceneSettings** に SceneID と Mode = Turn、Renderer = Cell の行を追加します。
3. **UI・Labels** に Title、Goal、ScoreLabel、CounterLabel を追加します。
4. **Hierarchy・GameObjects** に Tag が Player、Pickup、Exit の個体を各 1 個追加します。PrefabID に Hero・Collectible・Gateway を使えます。Name は画面の案内文に使います（例：「鍵を取得！」）。
5. **Input・Bindings** に MoveLeft、MoveRight、MoveUp、MoveDown を割り当てた 4 行を追加します。
6. 得点が必要なら **Scripts・Rules** に OnCollisionEnter の Other.Tag=Pickup / Other.Tag=Exit などのルールを追加します。

## Realtime シーンを追加する

VBA を変えずに、同じ SceneID の行を次の表に足します。追加後に Home の「全体を検証」で確認します。

1. **Settings・SceneSettings** に SceneID と Mode = Realtime の行を追加します。Home に起動ボタンとデモボタンが現れます。
2. **UI・Labels** に Title、Goal、ScoreLabel、CounterLabel を追加します。Title がボタン名になります。
3. **Hierarchy・GameObjects** に Tag が Ball と Paddle の個体を各 1 個、Brick を 1 個以上追加します。PrefabID に Orb・Bat・Brick を使うと既存の見た目と初期位置を流用できます。Brick の座標は Components・Overrides の Transform.X / Y で指定します。
4. **Input・Bindings** に Left、Right、Up、Down の 4 行を追加します。
5. 得点や勝敗が必要なら **Scripts・Rules** に同じ SceneID のルールを追加します。ルールがなくても起動できます。

Physics・Assets・Animation・Tilemap の設定は Tag ごとに全 Realtime シーンで共有します。

## 診断

Home の「全体を検証」で設定を確認し、Debug の B4 と該当表を参照します。プレイ履歴は Turn シーンが PlayLog、Realtime シーンが ArcadeLog に残り、どちらもシーン列があります。マップ版は Turn シーンごとに数え、実効地形と役割の位置が変わると増えます。Profiler の Measurements は Realtime シーンの直近 1 回分で、SceneID 列に対象を示します。Frames は描画回数、Steps は固定幅の更新回数、各 Ms 列は累計時間、MaxDrawMs は最大描画時間です。
