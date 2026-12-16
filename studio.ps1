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
Add-StudioTable Scripts Rules 'RuleID ごとに条件を一度判定し、Order 順に実行します。Hit の加点は H7 で変更できます。' @(
    'RuleID|Order|Event|Condition|Action|Target|Argument|SceneID'
    'Init|1|OnStart|TRUE|SetVariable|Score|0|Breakout'
    'Hit|1|OnCollisionEnter|Other.Tag=Brick|AddVariable|Score|100|Breakout'
    'Hit|2|OnCollisionEnter|Other.Tag=Brick|Destroy|Other||Breakout'
    'Win|1|OnAfterUpdate|Count(Brick)=0|LoadScene|Result||Breakout'
    'GetCard|1|OnCollisionEnter|Other.Tag=Pickup|AddVariable|Score|50|Library'
    'Escape|1|OnCollisionEnter|Other.Tag=Exit|AddVariable|Score|200|Library'
)
$rulesTab = $wb.Sheets.Item('Scripts')
$rulesTab.Range('B:I').ColumnWidth = 20
$rulesTab.Range('D:E').ColumnWidth = 25
Set-Label $rulesTab 'B14:I15' 'Copilot 依頼例    /    Rules の RuleID が Hit、Action が AddVariable の行だけ、Argument を 100 から 150 に変更してください。'
Set-Label $rulesTab 'B17:I18' 'SetVariable・AddVariable は数値変数、Destroy は Other、Spawn は非表示の Brick、SetVelocity は VX または VY を対象にします。'
Set-Label $rulesTab 'B19:I20' 'ShowText は Message に文字列を表示。SetTimer は Timer に更新回数を設定し、満了時に OnTimer を発火します。'
Add-StudioTable Variables GameVariables 'Number の初期値を指定。StepLimit は図書館の歩数上限です。0 で無制限。' @(
    'Name|Type|Initial|Scope'
    'Score|Number|0|Game'
    'StepLimit|Number|0|Scene'
)
Add-StudioTable Input Bindings '同一シーン内で Key と Action を 1 対 1 で指定します。' @(
    'SceneID|Key|Action'
    'Library|Left|MoveLeft'
    'Library|Right|MoveRight'
    'Library|Up|MoveUp'
    'Library|Down|MoveDown'
    'Breakout|Left|MoveLeft'
    'Breakout|Right|MoveRight'
    'Breakout|Up|Launch'
    'Breakout|Down|Pause'
)
Add-Action $homeTab 'B21:C22' '自動デモ    /    20 個' 'DemoArcade' $teal
Add-Action $homeTab 'D21:E22' 'Scripts    /    得点設定' 'OpenRules' $navy
Add-Action $homeTab 'F21:H22' 'Inspector    /    設定を確認' 'InspectObjects' $navy
$homeTab.Activate()
