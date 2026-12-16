# Excel Engine 2.0（作り直し中）

Excel の表だけで 2D ゲームを組めるエンジンとして、VBA を 0 から書き直しています。計画と進み具合は [v2 実装計画](docs/v2実装計画.md) にまとめています。図書館の迷路とブロック崩しを遊べる 1.0 は、タグ `v1.0` から取り出せます。

## 現在の状態（段階 5）

[ExcelEngine.xlsm](ExcelEngine.xlsm) を Windows デスクトップ版 Excel で開くと Home が表示されます。Home には空の 2D シーン **Main** の起動ボタンと「全体を検証」があります。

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

1 シーンに置ける個体は、Spawn の枠と合わせて 128 個までです。表の列は計画の第 3 節のとおりで、1.0 の [表の仕様](docs/TABLES.md) とは互換がありません。

## 再生成と検証

日本語 Windows（コードページ 932）、Windows PowerShell 5.1、Excel デスクトップ版、ビルド時の NuGet 接続を使います。ビルドは既存ファイルを上書きしません。

```powershell
powershell.exe -NoProfile -File .\scripts\build.ps1 -Output LocalGame.xlsm -Test
powershell.exe -NoProfile -File .\scripts\verify.ps1
```

1 行目は [EPPlus 4.5.3.3](https://www.nuget.org/packages/EPPlus/4.5.3.3) のハッシュを照合し、src の UTF-8 ソースと `scripts/tables.ps1` の表を組み込んで、別の Excel でテストします。2 行目は既存の ExcelEngine.xlsm を読み取り専用で開き、保存せずにテストします。どちらも、テスト中に Excel がクラッシュしていないかを Windows のイベントログで確認します。

描画性能は `powershell.exe -NoProfile -File .\scripts\measure.ps1` で測れます。Excel を表示して箱 1・32・64・128 個を動かし、1 フレームの時間と実際のループの FPS を表にします。`-Animate` を付けると、箱ごとにアニメーションを再生します。

[汎用エンジン設計](docs/汎用エンジン設計.md) ・ [1.0 の設計](docs/DESIGN.md) ・ [RPG 拡張案](docs/拡張.md)
