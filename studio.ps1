function Add-StudioTable($tabName,$tableName,$caption,$rows) {
    $page = $wb.Sheets.Item($tabName)
    Set-Label $page 'B3:H3' $caption
    Add-DefinitionTable $page $tableName 5 $rows
}
Add-StudioTable Physics Bodies '衝突する矩形の幅・高さはマス単位、初速度はマス毎秒です。' @(
    'Tag|Width|Height|VX|VY|Gravity|Bounce'
    'Ball|0.56|0.56|4.2|-7.5|0|1'
    'Paddle|4|0.5|0|0|0|0'
    'Brick|2.8|0.8|0|0|0|0'
)
Add-StudioTable Settings SceneSettings '更新方式と描画の設定。StepMs は 10〜50、MaxSteps は 1〜12。' @(
    'SceneID|Mode|StepMs|MaxSteps|Renderer|Sound|Effects'
    'Library|Turn|20|5|Cell|FALSE|FALSE'
    'Breakout|Realtime|20|5|Hybrid|FALSE|TRUE'
)
Add-StudioTable Assets Sprites 'RGB は赤・緑・青の順に 0〜255 で指定します。' @(
    'Tag|Red|Green|Blue'
    'Ball|255|215|94'
    'Paddle|95|233|200'
    'Brick|75|155|241'
)
Add-StudioTable Profiler Measurements '直近の実行を計測。時間は累計ミリ秒です。' @(
    'SceneID|Frames|Steps|InputMs|PhysicsMs|DrawMs|MaxDrawMs'
    'Breakout|0|0|0|0|0|0'
)
$wb.Sheets.Item('Profiler').Range('E6:H6').NumberFormat = '0.00'
$debug.Range('L:P').ColumnWidth = 16
$debug.Range('L:L').ColumnWidth = 24
Set-Label $debug 'L2:P2' 'BREAKOUT    /    プレイ履歴' $navy $white 14
$debug.Range('L6:P6').Value2 = @('開始日時','結果','得点','残り','更新回数')
$history = $debug.ListObjects.Add(1,$debug.Range('L6:P6'),$null,1)
$history.Name = 'ArcadeLog'
$history.TableStyle = 'TableStyleMedium4'
$homeTab.Activate()
