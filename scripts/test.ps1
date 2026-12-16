param($excel,$wb)
# Stage 0: a new workbook opens on Home with the empty Realtime scene Main, validates,
# plays and stops cleanly, and rejects broken tables at the offending cell.
$ErrorActionPreference = 'Stop'
$book = "'$($wb.Name)'!"
$homeTab = $wb.Sheets.Item('Home')
$game = $wb.Sheets.Item('Game')
$debug = $wb.Sheets.Item('Debug')
$log = $debug.ListObjects.Item('PlayLog')
function Assert-Equal($actual,$expected,$case) {
    if ("$actual" -cne "$expected") { throw "$case expected [$expected] got [$actual]" }
}
function Invoke-Macro([string]$name) { $excel.Run("$book$name") }
function Invoke-With([string]$name,$argument) { $excel.Run("$book$name",$argument) }
# The frame loop runs inside VBA; no COM call may arrive while it runs. The tests set a
# budget so every run stops by itself, and wait until it has.
function Start-Budget([int]$ms) { $null = Invoke-With SetClockBudget $ms }
function Wait-Clock([int]$ms) {
    # OnTime rounds to whole seconds, so the first frame can start up to a second late.
    Start-Sleep -Milliseconds ($ms + 2000)
    Assert-Equal (Invoke-Macro ClockActive) 'False' 'clock stopped by its budget'
}
function Get-Launchers {
    $found = @()
    for ($i = 1; $i -le $homeTab.Shapes.Count; $i++) {
        $shape = $homeTab.Shapes.Item($i)
        if ($shape.Name -like 'Launch_*') { $found += "$($shape.Name)=$($shape.TextFrame2.TextRange.Text)" }
    }
    $found -join ','
}
function Get-LastLog {
    if ($log.ListRows.Count -eq 0) { return '' }
    $row = $log.ListRows.Item($log.ListRows.Count).Range
    "$($row.Cells.Item(1,2).Text)|$($row.Cells.Item(1,3).Text)"
}
function Assert-Valid($summary,$case) {
    $null = Invoke-Macro CheckProject
    Assert-Equal $debug.Range('B4').Text "検証 OK    /    $summary" $case
}
function Assert-Rejected($sheet,$address,$case) {
    $null = Invoke-Macro CheckProject
    Assert-Equal $wb.ActiveSheet.Name $sheet "$case sheet"
    Assert-Equal $excel.ActiveCell.Address(0,0) $address "$case cell"
    if ($debug.Range('B4').Text -notlike "$sheet!$address *") { throw "$case message: $($debug.Range('B4').Text)" }
    Assert-Equal $homeTab.Range('D4').Text $debug.Range('B4').Text "$case home status"
}

# --- Startup ---------------------------------------------------------------------------
Assert-Equal $wb.ActiveSheet.Name 'Home' 'opens on Home'
$names = @(); foreach ($sheet in $wb.Worksheets) { $names += $sheet.Name }
Assert-Equal ($names -join ',') 'Home,Scene,Game,Hierarchy,Inspector,Components,Prefabs,Assets,Animation,UI,Scripts,Variables,Functions,Input,Settings,Debug,Profiler,CopilotGuide' 'tabs'
Assert-Equal (Get-Launchers) 'Launch_Main=新しいシーン' 'one launcher for the empty scene'
Assert-Valid 'シーン 1 ・オブジェクト 0 ・ルール 0' 'empty project validates'
Assert-Equal $homeTab.Range('D4').Text $debug.Range('B4').Text 'home status'

# --- Play, pause, resume, stop ---------------------------------------------------------
Start-Budget 700
$null = Invoke-With PlayScene 'Main'
Wait-Clock 700
Assert-Equal $wb.ActiveSheet.Name 'Game' 'play opens Game'
Assert-Equal $game.Range('B2').Text '新しいシーン' 'game title'
Assert-Equal (Invoke-Macro MessageText) 'プレイ中' 'panel message'
$background = 22 + 256*24 + 65536*28
Assert-Equal $game.Cells.Item(4,2).Interior.Color $background 'viewport top left'
Assert-Equal $game.Cells.Item(15,21).Interior.Color $background 'viewport bottom right (20 x 12)'
if ($game.Cells.Item(16,2).Interior.Color -eq $background) { throw 'viewport taller than ViewH' }
if ($game.Cells.Item(4,22).Interior.Color -eq $background) { throw 'viewport wider than ViewW' }
$cell = $game.Cells.Item(4,2)
if ([Math]::Abs($cell.Width - $cell.Height) -gt 1.5) { throw "cells are not square: $($cell.Width) x $($cell.Height)" }
$steps = [int](Invoke-Macro CurrentSteps)
# 700 ms at 20 ms per step; allow for a slow machine.
if ($steps -lt 10) { throw "clock advanced only $steps steps" }
Start-Sleep -Milliseconds 300
Assert-Equal (Invoke-Macro CurrentSteps) $steps 'budget stops the loop'

# Another active workbook keeps the clock from starting; returning to this one resumes it.
$other = $excel.Workbooks.Add()
Start-Budget 500
$null = Invoke-Macro ResumeGame
Start-Sleep -Milliseconds 600
Assert-Equal (Invoke-Macro CurrentSteps) $steps 'no steps while another workbook is active'
Assert-Equal (Invoke-Macro ClockActive) 'False' 'clock not scheduled while inactive'
# Hidden Excel raises Activate and Deactivate unpredictably while a workbook closes, so the
# budget covers any run those events start, and the resume itself is called explicitly.
$other.Close($false)
$wb.Activate()
Wait-Clock 500
$steps = [int](Invoke-Macro CurrentSteps)
Start-Budget 500
$null = Invoke-Macro ResumeGame
Wait-Clock 500
$resumed = [int](Invoke-Macro CurrentSteps)
if ($resumed -lt $steps + 10) { throw "clock did not resume: $steps -> $resumed on $($excel.ActiveWorkbook.Name)/$($wb.ActiveSheet.Name), log $(Get-LastLog), status $($debug.Range('B4').Text), $(Invoke-Macro ClockState)" }

Start-Budget 300
$null = Invoke-Macro Retry
Wait-Clock 300
Assert-Equal (Get-LastLog) 'Main|Retry' 'retry is logged'
$steps = [int](Invoke-Macro CurrentSteps)
if ($steps -lt 3 -or $steps -gt 40) { throw "retry restarts the step count: $steps" }

$null = Invoke-Macro StopGame
Assert-Equal $wb.ActiveSheet.Name 'Home' 'stop returns to Home'
Assert-Equal (Invoke-Macro ClockActive) 'False' 'no OnTime left after stop'
Assert-Equal (Get-LastLog) 'Main|Stop' 'stop is logged'
Assert-Equal $log.ListRows.Item($log.ListRows.Count).Range.Cells.Item(1,4).Value2 $steps 'logged steps'
Assert-Equal $log.ListRows.Count 2 'retry and stop rows only'

# Stop right after Play withdraws the scheduled first frame.
Start-Budget 1500
$null = Invoke-With PlayThenStop 'Main'
Start-Sleep -Milliseconds 2500
Assert-Equal (Invoke-Macro CurrentSteps) 0 'no steps after an immediate stop'
Assert-Equal (Invoke-Macro ClockActive) 'False' 'immediate stop leaves no clock'
Assert-Equal $wb.ActiveSheet.Name 'Home' 'immediate stop returns to Home'
Assert-Equal $log.ListRows.Count 3 'immediate stop row'

# Text that looks like a formula stays text on the Game sheet.
$labels = $wb.Sheets.Item('UI').ListObjects.Item('Labels')
$titleCell = $labels.DataBodyRange.Cells.Item(1,2)
$titleCell.Value2 = "'=1+1"
Start-Budget 200
$null = Invoke-With PlayScene 'Main'
Wait-Clock 200
Assert-Equal $game.Range('B2').Text '=1+1' 'title written as text'
Assert-Equal $game.Range('B2').HasFormula 'False' 'no formula from table text'
$null = Invoke-Macro StopGame
$titleCell.Value2 = '新しいシーン'

# Opening the Game tab directly plays the first scene, and Stop returns to the tab it came from.
$wb.Sheets.Item('Settings').Activate()
Start-Budget 200
$game.Activate()
Wait-Clock 200
Assert-Equal $wb.ActiveSheet.Name 'Game' 'game tab plays'
$null = Invoke-Macro StopGame
Assert-Equal $wb.ActiveSheet.Name 'Settings' 'stop returns to the tab Game was opened from'
Assert-Equal $log.ListRows.Count 5 'direct play row'
# Leaving the Game tab stops the run.
Start-Budget 200
$game.Activate()
Wait-Clock 200
$debug.Activate()
Assert-Equal (Get-LastLog) 'Main|Stop' 'leaving the tab stops'
Assert-Equal $log.ListRows.Count 6 'tab switch row'

# --- A Turn scene has no clock -----------------------------------------------------------
$sceneTable = $wb.Sheets.Item('Settings').ListObjects.Item('SceneSettings')
$turn = $sceneTable.ListRows.Add()
$turn.Range.Value2 = @('Maze','Turn',16,16,16,16,'Fixed','',0,20,5,7,'',$false,0,0,0)
Assert-Equal (Get-Launchers) 'Launch_Main=新しいシーン,Launch_Maze=Maze' 'new scene gets a launcher'
Assert-Valid 'シーン 2 ・オブジェクト 0 ・ルール 0' 'two scenes'
$homeTab.Activate()
$null = Invoke-With PlayScene 'Maze'
Assert-Equal $wb.ActiveSheet.Name 'Game' 'turn scene plays'
Assert-Equal $game.Range('B2').Text 'Maze' 'title falls back to SceneID'
Start-Sleep -Milliseconds 300
Assert-Equal (Invoke-Macro CurrentSteps) 0 'turn scene does not tick'
Assert-Equal (Invoke-Macro ClockActive) 'False' 'turn scene has no clock'
$null = Invoke-Macro StopGame
$turn.Delete()
Assert-Equal (Get-Launchers) 'Launch_Main=新しいシーン' 'launcher removed with its row'

# --- Validation points at the offending cell ------------------------------------------------
$settings = $wb.Sheets.Item('Settings')
# PowerShell caches the COM setter's argument type per call site, so one site cannot
# assign both strings and numbers to Value2. InvokeMember binds each call afresh.
function Set-Value($range,$value) {
    $null = $range.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $range, @(,$value))
}
function Test-Cell($sheet,$address,$value,$case) {
    $target = $wb.Sheets.Item($sheet).Range($address)
    $before = $target.Value2
    Set-Value $target $value
    Assert-Rejected $sheet $address $case
    Set-Value $target $before
}
Test-Cell Settings C6 'Fast' 'unknown mode'
Test-Cell Settings F6 30 'view wider than world'
Test-Cell Settings M6 0 'zero seed'
Test-Cell Settings C5 'Mode2' 'renamed header'
Test-Cell Assets B7 'Box' 'duplicate sprite'
Test-Cell Assets B7 'box' 'sprite IDs that differ only in case'
Test-Cell Input D6 'F13' 'unknown key'
# A digit typed into Key is stored as a number and still names the key.
$digit = $wb.Sheets.Item('Input').ListObjects.Item('Bindings').ListRows.Add()
$digit.Range.Value2 = @('Main','Fire',1)
Assert-Valid 'シーン 1 ・オブジェクト 0 ・ルール 0' 'digit key'
$digit.Delete()
Test-Cell Components D6 'Text' 'schema type is fixed'
$settings.Range('J6').Formula = '=10+10'
Assert-Rejected Settings J6 'formula in a value column'
$settings.Range('J6').Value2 = 20
Assert-Valid 'シーン 1 ・オブジェクト 0 ・ルール 0' 'restored'

$objects = $wb.Sheets.Item('Hierarchy').ListObjects.Item('GameObjects')
$hero = $objects.DataBodyRange.Rows.Item(1)
$hero.Value2 = @('Hero','Nowhere','勇者','','',$true,'Player',3,4,'')
Assert-Rejected Hierarchy C6 'unknown scene'
$hero.Cells.Item(1,2).Value2 = 'Main'
Assert-Valid 'シーン 1 ・オブジェクト 1 ・ルール 0' 'one object'
Test-Cell Hierarchy I6 25 'outside the world'
Test-Cell Hierarchy E6 'Hero' 'parent cycle'
Test-Cell Hierarchy F6 'Ghost' 'unknown prefab'
$overrides = $wb.Sheets.Item('Components').ListObjects.Item('Overrides')
$overrides.DataBodyRange.Rows.Item(1).Value2 = @('Hero','Body','Type','Dynamic')
Assert-Valid 'シーン 1 ・オブジェクト 1 ・ルール 0' 'override'
Test-Cell Components M6 'X' 'coordinates only in Hierarchy'
Test-Cell Components N6 'Floating' 'enum value'
$overrides.DataBodyRange.Rows.Item(1).ClearContents()
$hero.ClearContents()

$scripts = $wb.Sheets.Item('Scripts')
$scripts.ListObjects.Item('Rules').DataBodyRange.Rows.Item(1).Value2 = @('Hello','Main',1,'OnStart','','ShowText','','こんにちは','','')
$scripts.ListObjects.Item('Conditions').DataBodyRange.Rows.Item(1).Value2 = @('Hello','Flag.Ready','EQ',$true)
Assert-Valid 'シーン 1 ・オブジェクト 0 ・ルール 1' 'one rule'
Test-Cell Scripts O6 'EQUALS' 'unknown operator'
Test-Cell Scripts N6 'Var.Missing' 'undeclared variable'
Test-Cell Scripts D6 2 'order starts at 1'
$scripts.ListObjects.Item('Conditions').DataBodyRange.Rows.Item(1).ClearContents()
$scripts.ListObjects.Item('Rules').DataBodyRange.Rows.Item(1).ClearContents()
Assert-Valid 'シーン 1 ・オブジェクト 0 ・ルール 0' 'tables emptied again'

# Choices run 1, 2, 3 ... within a line.
$ui = $wb.Sheets.Item('UI')
$ui.ListObjects.Item('Dialogues').DataBodyRange.Rows.Item(1).Value2 = @('Hi','司書','こんにちは','')
$choice = $ui.ListObjects.Item('Choices').DataBodyRange.Rows.Item(1)
$choice.Value2 = @('Hi',2,'Yes','はい','')
Assert-Rejected UI R6 'choice order starts at 1'
$choice.Cells.Item(1,2).Value2 = 1
Assert-Valid 'シーン 1 ・オブジェクト 0 ・ルール 0' 'one choice'
$choice.ClearContents()
$ui.ListObjects.Item('Dialogues').DataBodyRange.Rows.Item(1).ClearContents()

# A failed Play reports instead of opening Game.
$settings.Range('C6').Value2 = 'Fast'
$homeTab.Activate()
$null = Invoke-With PlayScene 'Main'
Assert-Equal $wb.ActiveSheet.Name 'Settings' 'invalid play opens the cell'
Assert-Equal $log.ListRows.Count 7 'nothing logged for a failed play (the Maze run made the seventh row)'
$settings.Range('C6').Value2 = 'Realtime'

# --- A copy saved during play reopens on Home ------------------------------------------------
Start-Budget 200
$game.Activate()
Wait-Clock 200
$copyDir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
$null = New-Item -ItemType Directory $copyDir
$saved = $null
try {
    $copy = Join-Path $copyDir 'Saved.xlsm'
    $wb.SaveCopyAs($copy)
    $saved = $excel.Workbooks.Open($copy)
    Assert-Equal $saved.ActiveSheet.Name 'Home' 'saved copy reopens on Home'
} finally {
    # Returning to this workbook resumes the paused run, so give it a budget first.
    Start-Budget 200
    if ($saved) { $saved.Close($false) }
    Remove-Item -LiteralPath $copyDir -Recurse -Force
}
$wb.Activate()
Wait-Clock 200
$homeTab.Activate()
Write-Output 'Stage 0 tests passed'
