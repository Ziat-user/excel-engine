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
    'Bonus|237|100|115'
)
Add-StudioTable Profiler Measurements '直近の実行を計測。時間は累計ミリ秒です。' @(
    'SceneID|Frames|Steps|InputMs|PhysicsMs|DrawMs|MaxDrawMs'
    'Breakout|0|0|0|0|0|0'
)
$wb.Sheets.Item('Profiler').Range('E6:H6').NumberFormat = '0.00'
$debug.Range('L:Q').ColumnWidth = 16
$debug.Range('L:L').ColumnWidth = 24
Set-Title $debug 'L2:Q2' 'REALTIME    /    プレイ履歴' 14
$debug.Range('L6:Q6').Value2 = @('開始日時','シーン','結果','得点','残り','更新回数')
$history = $debug.ListObjects.Add(1,$debug.Range('L6:Q6'),$null,1)
$history.Name = 'ArcadeLog'
$history.TableStyle = 'EngineDark'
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
Add-StudioTable Variables GameVariables 'Number の初期値を指定。StepLimit は Turn シーンの歩数上限です。0 で無制限。' @(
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
# Named formulas stay inside Excel. Only the documented gauge output is read at runtime.
$fn = $wb.Sheets.Item('Functions')
$null = $wb.Names.Add('CLAMP','=LAMBDA(val,low,high,MIN(high,MAX(low,val)))')
$null = $wb.Names.Add('DISTANCE','=LAMBDA(ax,ay,bx,by,SQRT((ax-bx)^2+(ay-by)^2))')
$null = $wb.Names.Add('LERP','=LAMBDA(startVal,endVal,amount,startVal+(endVal-startVal)*amount)')
Set-Label $fn 'B3:H3' '青い入力欄の値で試算します。H12 はブロック崩しの残量ゲージに使います。'
$fn.Range('B5:H5').Value2 = @('関数','入力 1','入力 2','入力 3','入力 4','単位','結果')
Set-HeaderRow $fn.Range('B5:H5')
$fn.Range('B6:G6').Value2 = @('DISTANCE',0,0,3,4,'マス')
$fn.Range('B7:G7').Value2 = @('CLAMP',12,0,10,'','範囲内')
$fn.Range('B8:G8').Value2 = @('LERP',2,10,0.25,'','補間値')
$fn.Range('C6:F8').Interior.Color = $field
$fn.Range('H6:H8').Font.Color = $accent
$fn.Range('H6:H8').Font.Bold = $true
$fn.Range('H6').Formula2 = '=DISTANCE(C6,D6,E6,F6)'
$fn.Range('H7').Formula2 = '=CLAMP(C7,D7,E7)'
$fn.Range('H8').Formula2 = '=LERP(C8,D8,E8)'
Set-Section $fn 'B10:H10' '実行時の入力と出力    /    ブロック数の変更時にだけ計算'
$fn.Range('B11:H11').Value2 = @('項目','残り','初期数','','','','残量')
Set-HeaderRow $fn.Range('B11:H11')
$fn.Range('B12:D12').Value2 = @('Brick',20,20)
$fn.Range('H12').Formula2 = '=CLAMP(IFERROR(C12/D12,0),0,1)'
$fn.Range('H12').NumberFormat = '0%'
Add-StudioTable Animation Frames 'Ball の色をフレーム順に切り替えます。DurationMs はミリ秒です。' @(
    'Tag|DurationMs|Red|Green|Blue'
    'Ball|240|255|215|94'
    'Ball|160|255|250|213'
)
Add-StudioTable UI Labels 'シーンごとのタイトルと目標、結果表示用の見出しです。' @(
    'SceneID|Title|Goal|ScoreLabel|CounterLabel'
    'Library|閉館後の図書館|学生証を拾って出口へ|歩数|最短'
    'Breakout|ブロック崩し|全ブロックを消そう|得点|残り'
)
$wb.Sheets.Item('UI').Range('C:D').ColumnWidth = 32
$tile = $wb.Sheets.Item('Tilemap')
Set-Label $tile 'B3:H3' 'Library    /    Scene を参照しています。地形の編集は Scene、色の変更は下の表で行います。'
$tile.Range('B5:Q20').ColumnWidth = 6
$tile.Range('B5:Q20').FormulaR1C1 = '=Scene!RC'
$tile.Range('B5:Q20').HorizontalAlignment = -4108
$tile.Range('B5:Q20').Borders.Color = $base
$tile.Range('B5:Q20').Font.Bold = $true
foreach ($key in $palette.Keys) {
    $rule = $tile.Range('B5:Q20').FormatConditions.Add(1,3,('="' + $key + '"'))
    $rule.Interior.Color = $palette[$key]
    $rule.Font.Color = $glyphInk[$key]
}
$tile.Range('B3:H3').UnMerge()
Set-Label $tile 'B3:Q3' '左は Scene の地形を参照しています。右の表で Realtime シーンの背景色を設定します。'
$tile.Range('B2:H2').UnMerge()
Set-Title $tile 'B2:Q2' 'EXCEL ENGINE    /    Tilemap' 14
$tile.Range('S:V').ColumnWidth = 14
$tile.Range('S5:V5').Value2 = @('Layer','Red','Green','Blue')
$tile.Range('S6:V6').Value2 = @('Background',22,24,28)
$tile.Range('S7:V7').Value2 = @('Grid',36,39,45)
$back = $tile.ListObjects.Add(1,$tile.Range('S5:V7'),$null,1)
$back.Name = 'Backdrop'
$back.TableStyle = 'EngineDark'
Add-Action $tile 'S9:V10' 'Scene    /    地形を編集' 'OpenScene' $raised
Set-Label $game 'B22:Q22' 'SCORE' $chrome $accent 11
$game.Range('B22:Q22').HorizontalAlignment = -4131
$game.Range('B22:Q22').IndentLevel = 1
Set-Label $game 'S21:V22' 'プレイ中の情報' $chrome $muted 11
$game.Range('S21:V22').Font.Name = 'Consolas'
$wb.Sheets.Item('Settings').Range('F7').Validation.Add(3,1,1,'Hybrid,Shape,Cell,Off')
$wb.Sheets.Item('Settings').Range('G7:H7').Validation.Add(3,1,1,'TRUE,FALSE')
Set-Label $wb.Sheets.Item('Settings') 'B10:H11' 'Hybrid はセル背景と図形、Shape は図形背景、Cell は文字で表示します。Off でも得点と残数は表示します。'
Set-Label $wb.Sheets.Item('Settings') 'B13:H14' 'Sound はブロックを消したときの通知音、Effects はボールの色アニメーションです。'
Set-Title $homeTab 'B2:H2' 'EXCEL ENGINE    /    1.0' 14
# Home holds editor shortcuts, the validation status in D7 and scene launchers from row 10.
Add-Action $homeTab 'B4:C5' 'Scene' 'OpenScene' $raised
Add-Action $homeTab 'D4:E5' 'Scripts' 'OpenRules' $raised
Add-Action $homeTab 'F4:H5' 'Inspector' 'InspectObjects' $raised
Add-Action $homeTab 'B7:C8' '✓  全体を検証' 'CheckProject' $press
Set-Label $homeTab 'D7:H8' ''
$homeTab.Range('D7:H8').HorizontalAlignment = -4131
$homeTab.Range('D7:H8').IndentLevel = 1
Add-StatusColors $homeTab.Range('D7:H8')
# Small panel captions above the tool, project and scene rows.
foreach ($caption in @(@('B3','TOOLS'),@('B6','PROJECT'),@('B9','SCENES'))) {
    $cell = $homeTab.Range($caption[0])
    $cell.Value2 = $caption[1]
    $cell.Font.Color = $muted
    $cell.Font.Bold = $true
    $cell.Font.Size = 8
    $cell.HorizontalAlignment = -4131
    $cell.VerticalAlignment = -4107
}
# Launchers are generated by VBA from Settings / SceneSettings and UI / Labels.
$excel.Run("'$($wb.Name)'!RefreshHome")
Set-Section $wb.Sheets.Item('Profiler') 'B9:H9' '直近の実行    /    1 フレームあたり'
$wb.Sheets.Item('Profiler').Range('B10:D10').Value2 = @('平均描画 ms','平均物理 ms','更新 / 描画')
Set-HeaderRow $wb.Sheets.Item('Profiler').Range('B10:D10')
$wb.Sheets.Item('Profiler').Range('B11:D11').Font.Color = $accent
$wb.Sheets.Item('Profiler').Range('B11:D11').Font.Name = 'Consolas'
$wb.Sheets.Item('Profiler').Range('B11').Formula = '=IFERROR(G6/C6,0)'
$wb.Sheets.Item('Profiler').Range('C11').Formula = '=IFERROR(F6/D6,0)'
$wb.Sheets.Item('Profiler').Range('D11').Formula = '=IFERROR(D6/C6,0)'
$wb.Sheets.Item('Profiler').Range('B11:D11').NumberFormat = '0.000'
# Play surfaces hide the row and column headings; editor sheets keep them for cell addresses.
foreach ($surface in 'Home','Game') {
    $wb.Sheets.Item($surface).Activate()
    $excel.ActiveWindow.DisplayHeadings = $false
}
$homeTab.Activate()
