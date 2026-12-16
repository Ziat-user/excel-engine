param($excel,$wb)
$ErrorActionPreference = 'Stop'
$scene = $wb.Sheets.Item('Scene')
$game = $wb.Sheets.Item('Game')
$debug = $wb.Sheets.Item('Debug')
$log = $debug.ListObjects.Item('PlayLog')
function Assert-Equal($actual,$expected,$case) {
    if ("$actual" -cne "$expected") { throw "$case expected [$expected] got [$actual]" }
}
function Invoke-Moves([string[]]$actions) {
    foreach ($action in $actions) { Write-Verbose $action; $excel.Run("'$($wb.Name)'!$action") }
}
function Invoke-Scene($macro,$sceneID) { $null = $excel.Run("'$($wb.Name)'!$macro", $sceneID) }
function Assert-Rejected($address) {
    $game.Activate()
    Assert-Equal $wb.ActiveSheet.Name 'Scene' "invalid map $address"
    Assert-Equal $excel.ActiveCell.Address(0,0) $address 'selected cell'
    if ($debug.Range('B4').Text -notlike "Scene!$address *") { throw $debug.Range('B4').Text }
}
# A new workbook opens on the project chooser with the editor tabs hidden.
Assert-Equal $wb.ActiveSheet.Name 'Start' 'startup'
Assert-Equal $wb.Sheets.Item('Home').Visible 2 'editor very hidden before choice'
Invoke-Moves StartFromTemplate
Assert-Equal $wb.ActiveSheet.Name 'Home' 'template opens Home'
Assert-Equal $wb.Sheets.Item('Start').Visible 2 'chooser hidden after choice'
Assert-Equal $wb.Sheets.Item('Debug').Visible -1 'editor shown after choice'
Invoke-Moves OpenRules
Assert-Equal $excel.ActiveCell.Address(0,0) 'H7' 'template Hit award'
$wb.Sheets.Item('Home').Activate()
$homeTab = $wb.Sheets.Item('Home')
function Get-Launchers {
    $found = @()
    for ($i = 1; $i -le $homeTab.Shapes.Count; $i++) {
        $shape = $homeTab.Shapes.Item($i)
        if ($shape.Name -like 'Launch_*' -or $shape.Name -like 'Demo_*') {
            $found += "$($shape.Name)=$($shape.TextFrame.Characters().Text)@$($shape.TopLeftCell.Address(0,0))"
        }
    }
    $found -join ','
}
# Checked before any macro runs, so this covers the launchers generated at build time.
Assert-Equal (Get-Launchers) 'Launch_Library=閉館後の図書館@B10,Launch_Breakout=ブロック崩し@D10,Demo_Breakout=ブロック崩し    /    デモ@F10' 'home launchers'
Invoke-Moves CheckProject
if ($debug.Range('B4').Text -notlike '*検証 OK*20 個*') { throw $debug.Range('B4').Text }
Assert-Equal $homeTab.Range('D7').Text $debug.Range('B4').Text 'home status'
# A new SceneSettings row gets a launcher at once; the runtime reports it as unsupported.
$sceneTable = $wb.Sheets.Item('Settings').ListObjects.Item('SceneSettings')
$extra = $sceneTable.ListRows.Add()
$extra.Range.Value2 = @('Pinball','Turn',20,5,'Cell',$false,$false)
if ((Get-Launchers) -notlike '*,Launch_Pinball=Pinball@B13') { throw (Get-Launchers) }
Invoke-Scene PlayScene Pinball
Assert-Equal $wb.ActiveSheet.Name 'Scene' 'turn scene without a map'
if ($debug.Range('B4').Text -notlike 'Scene!B4 *Map_Pinball*') { throw $debug.Range('B4').Text }
$extra.Delete()
$homeTab.Activate()
Assert-Equal (Get-Launchers) 'Launch_Library=閉館後の図書館@B10,Launch_Breakout=ブロック崩し@D10,Demo_Breakout=ブロック崩し    /    デモ@F10' 'launcher removed'
$preview = $wb.Sheets.Item('Inspector')
$preview.Activate()
$preview.Range('G8').Value2 = 'V'
$null = $preview.Range('G8').Select()
Invoke-Moves ApplySetting
Assert-Equal $preview.Range('E8').Value2 'V' 'apply override'
Invoke-Moves ApplySetting
Assert-Equal $preview.Range('E8').Value2 '@' 'clear override'
$preview.Range('G32').Value2 = 'Bonus'
$null = $preview.Range('G32').Select()
Invoke-Moves ApplySetting
Assert-Equal $preview.Range('E32').Value2 'Bonus' 'individual brick sprite'
Invoke-Moves ApplySetting
$scene.Activate()
Assert-Equal $log.ListRows.Count 0 'initial log'
Assert-Equal $scene.Range('V7').Value2 1 'start count'
Assert-Equal $scene.Range('B5').Validation.Type 3 'list'
Assert-Equal $scene.Range('C5').DisplayFormat.Interior.Color 0x766258 'wall style'
Invoke-Moves Play,GoRight,GoLeft
Assert-Equal $game.Range('S10').Value2 0 'wall and boundary'
Assert-Equal $game.Range('U10').Value2 4 'shortest'
Invoke-Moves GoDown,GoRight,GoRight,GoUp,GoDown
Assert-Equal $game.Range('D5').Value2 '@' 'clear freezes movement'
Assert-Equal $debug.Range('H7').Value2 0 'optimal'
Assert-Equal $debug.Range('G7').Value2 1 'wall hits'
Assert-Equal $debug.Range('D7').Value2 'Clear' 'clear'
Invoke-Moves StopGame
Assert-Equal $log.ListRows.Count 1 'single clear'
$scene.Range('B6').Value2 = 'F'
$scene.Range('B7').Value2 = 'K'
$game.Activate()
Invoke-Moves GoDown,GoRight,GoRight,GoUp
Assert-Equal $game.Range('S10').Value2 3 'locked exit'
Assert-Equal $game.Range('S14').Text '学生証が必要です' 'card required'
Invoke-Moves Retry,GoDown,GoDown,Retry
Assert-Equal $game.Range('B7').Value2 'K' 'retry'
Assert-Equal $game.Range('S10').Value2 0 'step reset'
Assert-Equal $debug.Range('C8').Value2 2 'changed version'
Assert-Equal $debug.Range('D8').Value2 'Retry' 'retry result'
Assert-Equal $debug.Range('H8').Text '' 'interrupted'
$other = $excel.Workbooks.Add()
Invoke-Moves GoDown
Assert-Equal $game.Range('S10').Value2 0 'paused'
$other.Close($false)
$wb.Activate()
Invoke-Moves GoDown
Assert-Equal $game.Range('S10').Value2 1 'resumed'
$debug.Activate()
Assert-Equal $debug.Range('D10').Value2 'Stop' 'tab switch'
$scene.Activate()
Assert-Equal $scene.Range('B7').Value2 'K' 'scene preserved'
Invoke-Moves Play,StopGame
Assert-Equal $debug.Range('C11').Value2 2 'stable version'
foreach ($bad in 'S','T','f','') {
    $scene.Range('H9').Value2 = $bad
    Assert-Rejected H9
}
$scene.Range('H9').Formula = '="F"'
Assert-Rejected H9
$scene.Range('H9').Formula = '=1/0'
Assert-Rejected H9
$scene.Range('H9').Value2 = 'F'
$scene.Range('B6').Value2 = 'G'
$scene.Range('D5').Value2 = 'F'
Assert-Rejected B7
$scene.Range('B6').Value2 = 'F'
$scene.Range('Q20').Value2 = 'G'
$scene.Range('Q19').Value2 = 'W'
$scene.Range('P20').Value2 = 'W'
Assert-Rejected Q20
$scene.Range('P20').Value2 = 'F'
$scene.Range('B4').Value2 = 'Wrong'
Assert-Rejected B4
$scene.Range('B4').Value2 = 'X01'
$scene.ListObjects.Item('Map_Library').Name = 'Wrong'
Assert-Rejected B4
Assert-Equal $log.ListRows.Count 5 'no failed runs'
$scene.ListObjects.Item("Wrong").Name = "Map_Library"
$scene.Range("B5:Q20").Value2 = "F"
$scene.Range("B5").Value2 = "S"
$scene.Range("C5").Value2 = "W"
$scene.Range("D5").Value2 = "G"
$scene.Range("B6").Value2 = "K"
$wb.Sheets.Item("Home").Activate()
$homeTab = $wb.Sheets.Item('Home')
$hier = $wb.Sheets.Item('Hierarchy')
$pref = $wb.Sheets.Item('Prefabs')
$comp = $wb.Sheets.Item('Components')
$inspect = $wb.Sheets.Item('Inspector')

$homeTab.Activate()
Invoke-Moves Play,StopGame
Assert-Equal $wb.ActiveSheet.Name 'Home' 'return to launch sheet'
$hier.Range('G9:G10').Value2 = 'TRUE'
Invoke-Moves InspectObjects
Assert-Equal $wb.ActiveSheet.Name 'Inspector' 'inspection'
Assert-Equal $inspect.Range('F6').Text 'Scene' 'anchor source'
Assert-Equal $inspect.Range('F16').Text 'Prefab / Shelf' 'inherited Y'
Assert-Equal $inspect.Range('F20').Text 'Override' 'individual glyph'
$pref.Range('E9').Value2 = 'Z'
$pref.Range('E6').Value2 = 'P'
$scene.Activate()
Invoke-Moves Play
Assert-Equal $game.Range('B5').Value2 'P' 'custom player'
Assert-Equal $game.Range('F8').Value2 'Z' 'shared appearance'
Assert-Equal $game.Range('H8').Value2 '%' 'override precedence'
$pref.Range('E9').Value2 = 'X'
Invoke-Moves GoDown,Retry
Assert-Equal $game.Range('F8').Value2 'Z' 'snapshot on retry'
Invoke-Moves StopGame
$comp.ListObjects.Item('Overrides').ListRows.Item(3).Delete()
Invoke-Moves Play
Assert-Equal $game.Range('H8').Value2 'X' 'inherit after deletion'
Invoke-Moves StopGame
function Assert-InvalidDefinition($expected) {
    Invoke-Moves Play
    Assert-Equal $wb.ActiveSheet.Name 'Scene' 'reject invalid definition'
    if ($debug.Range('B4').Text -notlike "*$expected*") { throw $debug.Range('B4').Text }
}
$hier.Range('E9').Value2 = 'ShelfB'
$hier.Range('E10').Value2 = 'ShelfA'
Assert-InvalidDefinition '循環'
$hier.Range('E9:E10').ClearContents()
$hier.Range('F9').Value2 = 'Missing'
Assert-InvalidDefinition 'Prefab'
$hier.Range('F9').Value2 = 'Shelf'
$comp.Range('E14').Value2 = '17'
Assert-InvalidDefinition '座標'
$comp.Range('E14').Value2 = '7'
Assert-InvalidDefinition '重なっ'
$comp.Range('E14').Formula = '=5'
Assert-InvalidDefinition '数式'
$comp.Range('E14').Value2 = '5'
$comp.Range('B15').Value2 = 'ShelfA'
Assert-InvalidDefinition '重複'
$comp.Range('B15').Value2 = 'ShelfB'
$hier.Range('E10').Value2 = 'ShelfA'
$hier.Range('G9').Value2 = 'FALSE'
Invoke-Moves Play
Assert-Equal $game.Range('H8').Value2 'F' 'inactive ancestor'
Invoke-Moves StopGame
$hier.Range('F6').ClearContents()
$inspect.Activate()
Assert-Equal $inspect.Range('F8').Text 'Schema' 'glyph default source'
Assert-Equal $inspect.Range('E8').Text '?' 'glyph default'
$pref.Range('E9').Value2 = ' F '
Assert-InvalidDefinition '表示記号'
$pref.Range('E9').Value2 = 'Z'
$hier.Range('G9').Value2 = 'TRUE'
$comp.Range('E14').Value2 = '1'
$pref.Range('E10').Value2 = '2'
Assert-InvalidDefinition '重なっ'
$pref.Range('E10').Value2 = '3'
Invoke-Moves Play,GoDown,GoDown
Assert-Equal $game.Range('S10').Value2 1 'barrier blocks movement'
Assert-Equal $game.Range('B6').Value2 '?' 'default glyph during motion'
Invoke-Moves StopGame
$homeTab.Activate()
Assert-Equal $wb.Sheets.Count 20 'complete editor'
$fn = $wb.Sheets.Item('Functions')
Assert-Equal $fn.Range('H6').Value2 5 'DISTANCE'
Assert-Equal $fn.Range('H7').Value2 10 'CLAMP'
Assert-Equal $fn.Range('H8').Value2 4 'LERP'
$velocity = $wb.Sheets.Item('Physics').Range('F6')
$originalSpeed = $velocity.Value2
$velocity.Value2 = '-2'
$lateral = $wb.Sheets.Item('Physics').Range('E6')
$oldVX = $lateral.Value2
$lateral.Value2 = '22'
Invoke-Scene PlayScene Breakout
Assert-Equal $wb.ActiveSheet.Name 'Game' 'arcade launch'
Assert-Equal $game.Range('U10').Value2 20 'brick count'
$ball = $game.Shapes.Item('Actor_1')
$bat = $game.Shapes.Item('Actor_2')
$initial = $ball.Left
$paddle = $bat.Left
Invoke-Moves GoRight
if ($bat.Left -le $paddle) { throw 'Paddle input ignored' }
Invoke-Moves PreviewClock
Start-Sleep -Milliseconds 2200
if ($ball.Left -le $initial) { throw 'Clock did not advance' }
Assert-Equal $game.Range('S14').Text '一時停止    /    ↑ で再開' 'automatic pause'
if ($ball.Left -gt $initial + 150) { throw 'Ball did not bounce off right wall' }
$paused = $ball.Left
Start-Sleep -Milliseconds 150
Assert-Equal $ball.Left $paused 'paused position'
Invoke-Moves Retry
Assert-Equal $ball.Left $initial 'retry restores positions'
$other = $excel.Workbooks.Add()
$paused = $ball.Left
Invoke-Moves GoRight
Assert-Equal $ball.Left $paused 'inactive workbook freezes clock'
$other.Close($false)
$wb.Activate()
Invoke-Moves PreviewClock
Start-Sleep -Milliseconds 2200
$velocity.Value2 = [string]$originalSpeed
$lateral.Value2 = [string]$oldVX
if ([Math]::Abs($ball.Left - $paused) -lt 1) { throw 'Clock did not resume' }
Invoke-Moves StopGame

$stopped = $ball.Left
Start-Sleep -Milliseconds 160
Assert-Equal $ball.Left $stopped 'stop cancels clock'
Assert-Equal $wb.ActiveSheet.Name 'Home' 'arcade origin'
if ($wb.Sheets.Item('Profiler').Range('G6').Value2 -le 0) { throw 'Missing renderer metrics' }
$rules = $wb.Sheets.Item('Scripts')
$settings = $wb.Sheets.Item('Settings')
$profile = $wb.Sheets.Item('Profiler')
$arcadeLog = $debug.ListObjects.Item('ArcadeLog')
Invoke-Scene DemoScene Breakout
Assert-Equal $game.Range('S7').Value2 'RESULT' 'result screen'
Assert-Equal $game.Range('S10').Value2 2000 '20 unique collisions'
Assert-Equal $game.Range('U10').Value2 0 'all bricks removed'
Assert-Equal $fn.Range('H12').Value2 0 'formula gauge at completion'
$ticks = $profile.Range('D6').Value2
$logged = $arcadeLog.ListRows.Count
Invoke-Moves StopGame
Assert-Equal $arcadeLog.ListRows.Count $logged 'no duplicate record'
foreach ($renderMode in 'Cell','Shape','Off') {
    $settings.Range('F7').Value2 = $renderMode
    Invoke-Scene DemoScene Breakout
    Assert-Equal $game.Range('S10').Value2 2000 "$renderMode score"
    Assert-Equal $profile.Range('D6').Value2 $ticks "$renderMode deterministic"
    Invoke-Moves StopGame
}
$rules.Range('H7').Value2 = '150'
$settings.Range('F7').Value2 = 'Off'
$settings.Range('H7').Value2 = 'FALSE'
Invoke-Scene DemoScene Breakout
Assert-Equal $game.Range('S10').Value2 3000 'table-driven award'
Assert-Equal $profile.Range('D6').Value2 $ticks 'presentation-independent result'
Invoke-Moves StopGame
$hier.Range('G13').Value2 = 'FALSE'
$timer = $rules.ListObjects.Item('Rules').ListRows.Add()
$timer.Range.Value2 = @('Wait',1,'OnStart','TRUE','SetTimer','Timer',2,'Breakout')
$spawn = $rules.ListObjects.Item('Rules').ListRows.Add()
$spawn.Range.Value2 = @('Create',1,'OnTimer','TRUE','Spawn','Brick01','','Breakout')
Invoke-Scene PlayScene Breakout
Assert-Equal $game.Range('U10').Value2 19 'inactive brick'
Invoke-Moves StopGame
Invoke-Scene DemoScene Breakout
Assert-Equal $game.Range('S10').Value2 3000 'timed spawn and collision'
Invoke-Moves StopGame
$spawn.Delete()
$timer.Delete()
$hier.Range('G13').Value2 = 'TRUE'
$rules.Range('F7').Value2 = 'Unknown'
Invoke-Scene PlayScene Breakout
if ($debug.Range('B4').Text -notlike '*Scripts!B7*') { throw 'Invalid action not localized' }
$rules.Range('F7').Value2 = 'AddVariable'
$rules.Range('C8').Value2 = '1'
Invoke-Scene PlayScene Breakout
if ($debug.Range('B4').Text -notlike '*重複*') { throw 'Duplicate script order' }
$rules.Range('C8').Value2 = '2'
$hier.Range('G9').Value2 = 'FALSE'
$bindings = $wb.Sheets.Item('Input')
$bindings.Range('D6').Value2 = 'MoveRight'
$bindings.Range('D7').Value2 = 'MoveLeft'
Invoke-Moves Play,GoDown,GoLeft,GoLeft,GoUp
Assert-Equal $game.Range('S10').Value2 4 'library unaffected by arcade changes'
Assert-Equal $game.Range('B22').Value2 'SCORE    /    250' 'library events'
Invoke-Moves StopGame
$wb.Sheets.Item('Variables').Range('D7').Value2 = '2'
Invoke-Moves Play,GoDown,GoLeft,GoLeft
Assert-Equal $game.Range('S10').Value2 2 'library turn limit'
Invoke-Moves StopGame
# A second Realtime scene built only from table rows runs on the same VBA.
function Add-Row($tab,$table,$values) {
    $row = $wb.Sheets.Item($tab).ListObjects.Item($table).ListRows.Add()
    $row.Range.Value2 = [object[]]$values
    $row
}
$added = @(
    Add-Row Settings SceneSettings @('Mini','Realtime',20,5,'Hybrid',$false,$false)
    Add-Row UI Labels @('Mini','ミニ','1 個だけ消そう','得点','残り')
    Add-Row Hierarchy GameObjects @('MiniBall','Mini','ボール','','Orb',$true,'Ball')
    Add-Row Hierarchy GameObjects @('MiniBat','Mini','パドル','','Bat',$true,'Paddle')
    Add-Row Hierarchy GameObjects @('MiniBrick','Mini','ブロック','','Brick',$true,'Brick')
    Add-Row Components Overrides @('MiniBrick','Transform','X',8)
    Add-Row Components Overrides @('MiniBrick','Transform','Y',3)
    Add-Row Input Bindings @('Mini','Left','MoveLeft')
    Add-Row Input Bindings @('Mini','Right','MoveRight')
    Add-Row Input Bindings @('Mini','Up','Launch')
    Add-Row Input Bindings @('Mini','Down','Pause')
)
if ((Get-Launchers) -notlike '*,Launch_Mini=ミニ@B13,Demo_Mini=ミニ    /    デモ@D13') { throw (Get-Launchers) }
$homeTab.Activate()
Invoke-Scene PlayScene Mini
Assert-Equal $wb.ActiveSheet.Name 'Game' 'second realtime scene'
Assert-Equal $game.Range('U10').Value2 1 'scene objects only'
Assert-Equal $game.Range('S7').Value2 '01    /    MINI' 'scene caption'
Assert-Equal $game.Range('S21').Value2 'MINI' 'scene label'
$logged = $arcadeLog.ListRows.Count
Invoke-Moves StopGame
Assert-Equal $profile.Range('B6').Value2 'Mini' 'profiled scene'
Assert-Equal $arcadeLog.ListRows.Item($logged + 1).Range.Cells.Item(1,2).Value2 'Mini' 'logged scene'
Invoke-Moves CheckProject
if ($debug.Range('B4').Text -notlike '*検証 OK*Breakout 20 個*Mini 1 個*') { throw $debug.Range('B4').Text }
# Shape names ignore case, so a SceneID differing only in case is rejected.
$twin = Add-Row Settings SceneSettings @('mini','Realtime',20,5,'Hybrid',$false,$false)
Invoke-Moves CheckProject
if ($debug.Range('B4').Text -notlike '*大文字・小文字*') { throw "Case twin accepted: $($debug.Range('B4').Text)" }
$twin.Delete()
# Mode decides the runtime: Library as Realtime lacks Ball and Paddle bodies and is rejected.
$libraryMode = $wb.Sheets.Item('Settings').Range('C6')
$libraryMode.Value2 = 'Realtime'
Invoke-Moves Play
Assert-Equal $wb.ActiveSheet.Name 'Scene' 'library mode rejected'
if ($debug.Range('B4').Text -notlike 'エラー *Player*') { throw $debug.Range('B4').Text }
$libraryMode.Value2 = 'Turn'
$homeTab.Activate()
# Remove the scene but leave its Labels row behind: validation must flag the orphan.
$label = $added[1]
[array]::Reverse($added)
foreach ($row in $added) { if ($row.Parent.Name -ne 'Labels') { $row.Delete() } }
Invoke-Moves CheckProject
if ($debug.Range('B4').Text -notlike '*UI!B*未登録の SceneID*') { throw "Orphan label accepted: $($debug.Range('B4').Text)" }
$label.Delete()
Invoke-Scene PlayScene Mini
Assert-Equal $homeTab.Range('D7').Text '未対応のシーン    /    Mini' 'removed scene'
# A second Turn scene: copy the Scene sheet, rename its table to Map_<SceneID>, add rows.
$wb.Sheets.Item('Variables').Range('D7').Value2 = '0'
$scene.Copy([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
$annex = $wb.Sheets.Item($wb.Sheets.Count)
# Table names ignore case; PlayMap still resolves the registered SceneID Annex.
$annex.ListObjects.Item(1).Name = 'Map_annex'
$annex.Range('B5:Q20').Value2 = 'F'
$annex.Range('B5').Value2 = 'S'
$annex.Range('D5').Value2 = 'K'
$annex.Range('F5').Value2 = 'G'
$annexRows = @(
    Add-Row Settings SceneSettings @('Annex','Turn',20,5,'Cell',$false,$false)
    Add-Row UI Labels @('Annex','別館','鍵を拾って扉へ','歩数','最短')
    Add-Row Hierarchy GameObjects @('AnnexHero','Annex','探索者','','Hero',$true,'Player')
    Add-Row Hierarchy GameObjects @('AnnexKey','Annex','鍵','','Collectible',$true,'Pickup')
    Add-Row Hierarchy GameObjects @('AnnexDoor','Annex','扉','','Gateway',$true,'Exit')
    Add-Row Input Bindings @('Annex','Left','MoveLeft')
    Add-Row Input Bindings @('Annex','Right','MoveRight')
    Add-Row Input Bindings @('Annex','Up','MoveUp')
    Add-Row Input Bindings @('Annex','Down','MoveDown')
)
$annex.Activate()
$annex.ListObjects.Item(1).Name = 'AnnexMap'
Invoke-Moves PlayMap
Assert-Equal $wb.ActiveSheet.Name $annex.Name 'map sheet without Map_ table'
if ($debug.Range('B4').Text -notlike "$($annex.Name)!B4 *Map_*") { throw $debug.Range('B4').Text }
$annex.ListObjects.Item(1).Name = 'Map_annex'
Invoke-Moves PlayMap
Assert-Equal $wb.ActiveSheet.Name 'Game' 'turn scene from its map sheet'
Assert-Equal $game.Range('B2').Value2 '別館' 'turn scene title'
Assert-Equal $game.Range('U10').Value2 4 'turn scene shortest'
Assert-Equal $game.Range('S6').Value2 '鍵' 'pickup name'
Invoke-Moves GoRight,GoRight
Assert-Equal $game.Range('S14').Text '鍵を取得！ 扉 G へ' 'pickup message'
Invoke-Moves GoRight,GoRight
$last = $log.ListRows.Item($log.ListRows.Count).Range
Assert-Equal $last.Cells.Item(1,3).Value2 'Clear' 'turn scene clear'
Assert-Equal $last.Cells.Item(1,8).Value2 'Annex' 'turn log scene'
Invoke-Moves StopGame
Assert-Equal $wb.ActiveSheet.Name $annex.Name 'return to map sheet'
Invoke-Moves CheckProject
if ($debug.Range('B4').Text -notlike '*検証 OK*Library 最短*Annex 最短 4 歩*') { throw $debug.Range('B4').Text }
[array]::Reverse($annexRows)
foreach ($row in $annexRows) { $row.Delete() }
$annex.Delete()
Write-Output 'Excel integration tests passed'
