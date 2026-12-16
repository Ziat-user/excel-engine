# Excel Engine 2.0（作り直し中）

Excel の表だけで 2D ゲームを組めるエンジンとして、VBA を 0 から書き直しています。計画と進み具合は [v2 実装計画](docs/v2実装計画.md) にまとめています。図書館の迷路とブロック崩しを遊べる 1.0 は、タグ `v1.0` から取り出せます。

## 現在の状態（段階 0）

[ExcelEngine.xlsm](ExcelEngine.xlsm) を Windows デスクトップ版 Excel で開くと Home が表示されます。Home には空の 2D シーン **Main** の起動ボタンと「全体を検証」があります。

- **全体を検証** — すべての定義表を読み込み、型、ID の重複、参照先を確認します。問題があれば、そのセルを選択して Home と Debug に理由を表示します。
- **起動ボタン** — Settings の SceneSettings の 1 行につき 1 つ作られます。押すと Game に背景だけのビューポートが表示され、Realtime のシーンでは固定幅の更新が進みます。Retry と Stop は Game の右上にあります。
- **Debug の PlayLog** — Stop、Retry、タブの切り替えで終わったプレイを 1 行ずつ記録します。

オブジェクトの表示、物理、入力、ルールの実行はまだありません。表の列は計画の第 3 節のとおりで、1.0 の [表の仕様](docs/TABLES.md) とは互換がありません。

## 再生成と検証

日本語 Windows（コードページ 932）、Windows PowerShell 5.1、Excel デスクトップ版、ビルド時の NuGet 接続を使います。ビルドは既存ファイルを上書きしません。

```powershell
powershell.exe -NoProfile -File .\scripts\build.ps1 -Output LocalGame.xlsm -Test
powershell.exe -NoProfile -File .\scripts\verify.ps1
```

1 行目は [EPPlus 4.5.3.3](https://www.nuget.org/packages/EPPlus/4.5.3.3) のハッシュを照合し、src の UTF-8 ソースと `scripts/tables.ps1` の表を組み込んで、別の Excel でテストします。2 行目は既存の ExcelEngine.xlsm を読み取り専用で開き、保存せずにテストします。どちらも、テスト中に Excel がクラッシュしていないかを Windows のイベントログで確認します。

[汎用エンジン設計](docs/汎用エンジン設計.md) ・ [1.0 の設計](docs/DESIGN.md) ・ [RPG 拡張案](docs/拡張.md)
