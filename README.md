# Excel Engine 1.0

[ExcelEngine.xlsm](ExcelEngine.xlsm) を Windows デスクトップ版 Excel で開くと、Home からターン制の迷路とリアルタイムのブロック崩しを遊べます。VBA と名前付き LAMBDA に対応した Excel が必要です。編集する場合は先にブックのコピーを作ってください。

初めて開くと **Start** シートだけが表示され、作り始め方を選びます。

| Start のボタン | 内容 |
|---|---|
| テンプレートで始める | 図書館（Turn）とブロック崩し（Realtime）を収録した状態で Home を開きます。以下の説明はこちらが前提です。 |
| 空のシーンで始める | サンプルの個体・ルール・操作・ログを削除し、床だけのマップを持つ Turn シーン **Main** を 1 つ作って Scene を開きます。マップには必須の S・K・G だけを置き、Hierarchy には Player・Pickup・Exit の 3 個体、Input には 4 方向を登録します。Prefabs・Physics・Assets などの共通定義は残します。 |

選んだ後は Start が非表示になり、ほかのタブが現れます。保存するまでは、閉じて開き直せば選び直せます。

Home の上段は Scene・Scripts・Inspector・全体を検証、下段は起動ボタンです。起動ボタンは Settings の SceneSettings の 1 行につき 1 つ作られ、UI の Labels の Title が表示名になります。Mode が Realtime のシーンにはデモのボタンが付きます。表を編集すると自動で並び直します。

| Home のボタン | 遊び方 |
|---|---|
| 閉館後の図書館 | 矢印キーで学生証 K を拾い、出口 G へ。初期配置では右は本棚、**↓ → → ↑** で最短 4 歩です。 |
| ブロック崩し | **↑** で発射・再開、**← →** でパドルを移動、**↓** で一時停止します。ボールを落とすと終了です。 |
| ブロック崩し / デモ | パドルを自動で動かして同じ物理処理を早送りします。初期設定は 20 個 × 100 点で 2,000 点。 |
| 全体を検証 | 2 シーンの定義を確認します。結果は Home と Debug に表示します。 |

**Retry** は開始時点の定義で再試行し、**Stop** は起動元に戻ります。Game タブを直接開くと、Settings の SceneSettings の最初の行（初期設定では図書館）が始まります。別ブックへの切り替え中は時計とキー割り当てを止め、Game から別のシートへ移ると終了します。プレイ中はセルの編集を避けてください。ボールが動いている間にブックを閉じると、先にプレイを停止します。その場合はもう一度閉じてください。動作が重い場合は Settings の Renderer を Cell にして再試行できます。

## 表を変更して実演する

1. Home の「ブロック崩し / デモ」で 2,000 点を確認し、Stop で戻ります。
2. Scripts の **H7** を 100 から 150 に変更します。行を並べ替えた場合は RuleID が Hit、Action が AddVariable の行を探します。
3. 再度デモを実行すると 3,000 点になります。Debug の L〜Q 列で履歴を比較します。
4. 図書館は引き続き 4 歩で脱出できます。Variables の D7 を 3 にして試すと、出口の直前で歩数上限になります。0 に戻すと無制限です。

Copilot への依頼例

> Scripts シートの Rules テーブルで、SceneID が Breakout、RuleID が Hit、Action が AddVariable、Target が Score の 1 行だけ Argument を 150 に変更してください。条件に一致する行が 1 行でない場合は編集せず知らせてください。

> Scene の Map_Library の B5:Q20 だけを値で編集してください。B5 に S、Q20 に K、D5 に G を置き、ほかは床 F と本棚 W で図書館の迷路を作ってください。上下左右で G を通らずに S から K まで行けて、その後 G に戻れる通路を残してください。見出し、書式、行列数は変えないでください。

Copilot から直接編集できない場合は、対象の表を別の .xlsx にコピーし、変更した値だけを戻せます。学内アカウントでの編集権限と発表用 PC での性能は現地確認が必要です。

## 個体とルールを編集する

- **Hierarchy** で個体を管理します。地図の S、K、G が、その Turn シーンの Player、Pickup、Exit の基準座標です。
- **Inspector** は実効値と出所を表示します。G 列に新しい値を入力し、入力したセルを選び直して「選択行を適用」を押します。G 列が空の状態で適用すると、その行の個別設定を削除します。変更は Components の Overrides に反映されます。
- **Prefabs** は同じ種類の全個体に反映されます。例として、Brick01 の ShapeRenderer.Sprite を Bonus にすると、そのブロックだけ色が変わります。Assets で Brick の RGB を変更すると、残りの 19 個が変わります。
- **Debug** は図書館の歩数・基準歩数・壁への衝突と、ブロック崩しの結果・得点・残数を記録します。履歴を残すにはブックを保存します。**Profiler** は直近のブロック崩しの入力・物理・描画にかかった時間を表示します。自動デモは描画を間引くため、性能測定には手動プレイを使います。

[表の仕様と制約](docs/TABLES.md) に項目、型、対応する命令をまとめています。1.0 は 16×16 の固定カメラで 2 つのシーンを収録しています。シーンは VBA を変えずに追加できます（[Turn](docs/TABLES.md#turn-シーンを追加する) ・ [Realtime](docs/TABLES.md#realtime-シーンを追加する)）。未登録の命令・物理モデルの追加には VBA の変更が必要です。

## 再生成と検証

日本語 Windows（コードページ 932）、Windows PowerShell 5.1、Excel デスクトップ版、ビルド時の NuGet 接続を使います。ビルドは既存ファイルを上書きしません。

```powershell
powershell.exe -NoProfile -File .\scripts\build.ps1 -Output LocalGame.xlsm -Test
powershell.exe -NoProfile -File .\scripts\verify.ps1
```

1 行目は [EPPlus 4.5.3.3](https://www.nuget.org/packages/EPPlus/4.5.3.3) のハッシュを照合し、src の UTF-8 ソースを組み込み、別の Excel でテストします。VBA プロジェクトへのプログラムによるアクセス許可は不要です。2 行目は既存の ExcelEngine.xlsm を読み取り専用で開き、内容を保存せずにテストします。テンプレートを選んだ場合と、開き直して空のシーンを選んだ場合の 2 回を検証します。信頼できる自作ブックを対象にしてください。

[初版](docs/DESIGN.md) ・ [汎用エンジン設計](docs/汎用エンジン設計.md) ・ [将来の RPG 拡張案](docs/拡張.md)
