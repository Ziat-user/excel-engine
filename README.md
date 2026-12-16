# Excel Engine v0.2 ｜ 閉館後の図書館

Windows デスクトップ版 Excel で [ExcelEngine.xlsm](ExcelEngine.xlsm) を開きます。VBA の実行が必要です。編集内容や履歴を残す場合は、先に作業用コピーを作ってください。

1. **Home** または **Scene** で **Play** を押すか、**Game** タブに移動します。
2. 矢印キーで **@** を動かし、学生証 **K** を拾って出口 **G** に入ります。初期配置では右は本棚、**↓ → → ↑** で最短 4 歩です。
3. **Retry** で最初から遊べます。**Stop** で開始元に戻ります（Game タブ直行時は Scene）。別のブックに移ると一時停止し、Game から別のタブに移ると終了します。
4. **Debug** で結果を確認します。壁への衝突は W に向かった回数です。超過歩数はクリア時だけ表示します。履歴とマップ版を次回も利用する場合はブックを保存します。

## マップを変える

Scene の B5:Q20 を選択リストか値の貼り付けで編集します。F は床、W は本棚です。S（出発点）、K、G を各 1 個置きます。行の並べ替えやフィルターは使いません。Play で最初の問題箇所に移動し、Debug に修正のヒントが出ます。

Copilot への依頼例

> Scene の MapTiles の B5:Q20 だけを値で編集してください。B5 に S、Q20 に K、D5 に G を置き、他は床 F と本棚 W で図書館の迷路を作ってください。上下左右で G を通らずに S から K まで行けて、その後 G に戻れる通路を残してください。見出し、書式、行列数は変えないでください。

直接編集できない環境では、Scene の表を別の .xlsx にコピーし、編集後にデータ部分だけを値で戻せます。

## 表から個体を組み立てる

現在のシーンは Library です。Scene の地形と S・K・G を読み込み、Hierarchy の Player・Pickup・Exit の初期配置に使います。Scene 自体は変更しません。追加の障害物には Barrier を使います。

| タブ | 役割 |
|---|---|
| Hierarchy | GameObjects の ID と Tag で個体と役割を指定します。ParentID で親を指定すると、親の無効化が子にも適用されます。座標は絶対座標です。 |
| Prefabs | Defaults に同じ PrefabID の個体が共有する値を設定します。 |
| Components | Schema は対応項目の一覧です。Overrides で個体ごとに Transform.X・Y（1〜16）や CellRenderer.Glyph（表示記号 1 文字）を上書きします。 |
| Inspector | 開くたびに検証し、実効値とその出所を表示します。編集は元の表で行います。 |

優先順位は弱い順に **Schema → Scene → Prefab → Override** です。数式は使わず値を入力します。Play 時に設定を読み込み、Retry では同じ設定を再利用します。Debug のマップ版は実際の地形と役割配置に連動し、記号だけの変更では増えません。

### 共通設定と個別設定を試す

1. Hierarchy の G9:G10 を TRUE にして、棚 ShelfA と ShelfB を有効にします。
2. Prefabs の E9 を Z に変更して Play します。Game の F8 は Z、H8 は個別設定の % になります。どちらも通行できません。
3. Stop で戻り、Components の Overrides 表で ShelfB / CellRenderer / Glyph の行を削除します。Inspector で両方とも Z を継承したことを確認できます。

[汎用エンジン設計](汎用エンジン設計.md) の v0.1〜0.2 に対応します。リアルタイム更新、ブロック崩し、Scripts は今後の実装範囲です。

## 再生成とテスト

日本語 Windows（コードページ 932）、Windows PowerShell 5.1、Excel デスクトップ版と NuGet への接続を使います。リポジトリのルートで次を実行します。

```powershell
powershell.exe -NoProfile -File .\build.ps1 -Output LocalGame.xlsm -Test
```

既存ファイルは上書きしません。ビルド時に [EPPlus 4.5.3.3](https://www.nuget.org/packages/EPPlus/4.5.3.3) をダウンロードしてハッシュを照合し、src の UTF-8 ソースを組み込みます。Excel の VBA プロジェクトへのアクセス許可は不要です。-Test は生成物を開き直し、マクロとシートイベントを実行して変更を保存せず閉じます。

初版の仕様は [DESIGN.md](DESIGN.md)、RPG 制作の具体例は [拡張.md](拡張.md)、複数ジャンルに対応する最終構想は [汎用エンジン設計.md](汎用エンジン設計.md) にあります。
