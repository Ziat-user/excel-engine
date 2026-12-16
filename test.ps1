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
    foreach ($action in $actions) { $excel.Run("'$($wb.Name)'!$action") }
}
function Assert-Rejected($address) {
    $game.Activate()
    Assert-Equal $wb.ActiveSheet.Name 'Scene' "invalid map $address"
    Assert-Equal $excel.ActiveCell.Address(0,0) $address 'selected cell'
    if ($debug.Range('B4').Text -notlike "Scene!$address *") { throw $debug.Range('B4').Text }
}
Assert-Equal $log.ListRows.Count 0 'initial log'
Assert-Equal $scene.Range('V7').Value2 1 'start count'
Assert-Equal $scene.Range('B5').Validation.Type 3 'list'
Assert-Equal $scene.Range('C5').DisplayFormat.Interior.Color 0x422919 'wall style'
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
$scene.ListObjects.Item('MapTiles').Name = 'Wrong'
Assert-Rejected B4
Assert-Equal $log.ListRows.Count 5 'no failed runs'
Write-Output 'Excel integration tests passed'
