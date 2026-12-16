param($excel,$wb)
# Run on a freshly opened workbook: choose the empty scene and play it to the end.
$ErrorActionPreference = 'Stop'
function Assert-Equal($actual,$expected,$case) {
    if ("$actual" -cne "$expected") { throw "$case expected [$expected] got [$actual]" }
}
function Invoke-Moves([string[]]$actions) {
    foreach ($action in $actions) { $excel.Run("'$($wb.Name)'!$action") }
}
Assert-Equal $wb.ActiveSheet.Name 'Start' 'startup'
Invoke-Moves StartEmpty
Assert-Equal $wb.Sheets.Item('Start').Range('B18').Text '' 'no setup error'
Assert-Equal $wb.ActiveSheet.Name 'Scene' 'empty scene opens the map'
Assert-Equal $wb.Sheets.Item('Start').Visible 2 'chooser hidden'
# The choice is made once: the template button no longer restores the samples.
Invoke-Moves StartFromTemplate
Assert-Equal $wb.ActiveSheet.Name 'Scene' 'second choice ignored'
$scene = $wb.Sheets.Item('Scene')
$game = $wb.Sheets.Item('Game')
$debug = $wb.Sheets.Item('Debug')
$homeTab = $wb.Sheets.Item('Home')
Assert-Equal $scene.ListObjects.Item(1).Name 'Map_Main' 'map renamed'
Assert-Equal $scene.Range('B2').Text '新しいシーン' 'scene title'
Assert-Equal $scene.Range('V5').Value2 253 'floor count'
$launchers = @()
for ($i = 1; $i -le $homeTab.Shapes.Count; $i++) {
    $shape = $homeTab.Shapes.Item($i)
    if ($shape.Name -like 'Launch_*' -or $shape.Name -like 'Demo_*') { $launchers += "$($shape.Name)=$($shape.TextFrame.Characters().Text)" }
}
Assert-Equal ($launchers -join ',') 'Launch_Main=新しいシーン' 'single launcher'
# Tables shrink in place, so the captions under them keep their rows.
if ($wb.Sheets.Item('Settings').Range('B10').Text -notlike 'Hybrid*') { throw 'Settings caption moved' }
if ($wb.Sheets.Item('Scripts').Range('B17').Text -notlike 'SetVariable*') { throw 'Scripts caption moved' }
Assert-Equal $wb.Sheets.Item('Hierarchy').ListObjects.Item('GameObjects').ListRows.Count 3 'three objects'
Assert-Equal $wb.Sheets.Item('Scripts').Range('B6').Text '' 'no rules'
Assert-Equal $wb.Sheets.Item('Components').Range('B14').Text '' 'no overrides'
Invoke-Moves CheckProject
Assert-Equal $debug.Range('B4').Text '検証 OK    /    Main 最短 30 歩' 'empty project validates'
$scene.Activate()
Invoke-Moves PlayMap
Assert-Equal $wb.ActiveSheet.Name 'Game' 'empty scene plays'
Assert-Equal $game.Range('B2').Text '新しいシーン' 'game title'
Assert-Equal $game.Range('U10').Value2 30 'shortest'
Invoke-Moves (@('GoRight') * 7 + @('GoDown') * 7)
Assert-Equal $game.Range('S7').Text '取得済み' 'pickup'
Invoke-Moves (@('GoRight') * 8 + @('GoDown') * 8)
$log = $debug.ListObjects.Item('PlayLog')
Assert-Equal $log.ListRows.Count 1 'one record'
$last = $log.ListRows.Item(1).Range
Assert-Equal $last.Cells.Item(1,3).Value2 'Clear' 'clear'
Assert-Equal $last.Cells.Item(1,4).Value2 30 'steps'
Assert-Equal $last.Cells.Item(1,8).Value2 'Main' 'logged scene'
Invoke-Moves StopGame
Assert-Equal $wb.ActiveSheet.Name 'Scene' 'return to map'
# After the choice the chooser cannot come back and hide the editor.
Invoke-Moves ShowStart
Assert-Equal $wb.Sheets.Item('Home').Visible -1 'ShowStart after choice'
Invoke-Moves StartEmpty
Assert-Equal $wb.Sheets.Item('Hierarchy').ListObjects.Item('GameObjects').ListRows.Count 3 'second empty choice ignored'
Invoke-Moves OpenRules
Assert-Equal $wb.ActiveSheet.Name 'Scripts' 'rules tab'
Assert-Equal $excel.ActiveCell.Address(0,0) 'B6' 'first rule cell without the template row'
# The first override goes into the emptied Overrides table, directly under its header.
$inspect = $wb.Sheets.Item('Inspector')
$inspect.Activate()
$inspect.Range('G8').Value2 = 'P'
$null = $inspect.Range('G8').Select()
Invoke-Moves ApplySetting
Assert-Equal $inspect.Range('E8').Value2 'P' 'first override'
Assert-Equal $wb.Sheets.Item('Components').ListObjects.Item('Overrides').ListRows.Count 1 'override row'
Assert-Equal $wb.Sheets.Item('Components').Range('B14').Text 'Player' 'override under header'
# A saved project reopens on the editor, not on the chooser.
$scene.Activate()
$copyDir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
$null = New-Item -ItemType Directory $copyDir
try {
    $copy = Join-Path $copyDir 'Saved.xlsm'
    $wb.SaveCopyAs($copy)
    $saved = $excel.Workbooks.Open($copy)
    Assert-Equal $saved.ActiveSheet.Name 'Scene' 'saved project reopens on the editor'
    Assert-Equal $saved.Sheets.Item('Start').Visible 2 'chooser stays hidden'
    Assert-Equal $saved.Sheets.Item('Scene').ListObjects.Item(1).Name 'Map_Main' 'saved map'
} finally {
    if ($saved) { $saved.Close($false) }
    Remove-Item -LiteralPath $copyDir -Recurse -Force
}
Write-Output 'Empty project tests passed'
