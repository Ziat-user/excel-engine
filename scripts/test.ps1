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
function Invoke-With2([string]$name,$first,$second) { $excel.Run("$book$name",$first,$second) }
function Get-Actor([string]$id,[string]$field) { Invoke-With2 ActorValue $id $field }
# Replace a table's rows. Rows are arrays; '' leaves a cell blank.
function Set-TableRows($table,$rows) {
    $width = $table.ListColumns.Count
    $matrix = [object[,]]::new($rows.Count,$width)
    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt $width; $c++) {
            $value = $rows[$r][$c]
            if ("$value" -ne '') { $matrix[$r,$c] = $value }
        }
    }
    Clear-TableRows $table
    $null = $table.Resize($table.HeaderRowRange.Resize($rows.Count + 1, $width))
    $body = $table.DataBodyRange
    $null = $body.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $body, (, $matrix))
}
# Back to one blank row, as in a new workbook.
function Clear-TableRows($table) {
    $table.DataBodyRange.ClearContents()
    $null = $table.Resize($table.HeaderRowRange.Resize(2, $table.ListColumns.Count))
}
function Assert-Near($actual,$expected,$case) {
    if ([Math]::Abs([double]$actual - [double]$expected) -gt 0.000001) { throw "$case expected [$expected] got [$actual]" }
}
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
Test-Cell Settings M6 2147483647 'seed past the generator range'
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
Test-Cell Components F11 0.01 'body size keeps a floor'
Test-Cell Components G17 1.5 'bounce above 1'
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

# --- Stage 1: bodies, collisions and shapes --------------------------------------------------
# The manual clock keeps the frame loop off; StepScene advances the world instead.
$null = Invoke-With SetManualClock $true
$objectTable = $wb.Sheets.Item('Hierarchy').ListObjects.Item('GameObjects')
$overrideTable = $wb.Sheets.Item('Components').ListObjects.Item('Overrides')
Set-TableRows $objectTable @(
    ,@('Floor','Main','床','','',$true,'Ground',10.5,12,0)
    ,@('Box','Main','箱','','',$true,'Crate',5,2,1)
    ,@('Wall','Main','薄い壁','','',$true,'Wall',8,6,0)
    ,@('Shot','Main','弾','','',$true,'Shot',2,6,2)
    ,@('Ball','Main','球','','',$true,'Ball',15,9.5,0)
    ,@('Pusher','Main','押す床','','',$true,'Mover',14,11,0)
    ,@('Crate','Main','押される箱','','',$true,'Crate',12,11,0)
)
Set-TableRows $overrideTable @(
    @('Floor','Body','Type','Static'), @('Floor','Body','W',20), @('Floor','Sprite','SpriteID','Wall'), @('Floor','Sprite','W',20)
    @('Box','Body','Type','Dynamic'), @('Box','Sprite','SpriteID','Box')
    @('Wall','Body','Type','Static'), @('Wall','Body','W',0.1), @('Wall','Body','H',3)
    @('Wall','Sprite','SpriteID','Wall'), @('Wall','Sprite','W',0.1), @('Wall','Sprite','H',3)
    @('Shot','Body','Type','Kinematic'), @('Shot','Body','VX',100), @('Shot','Body','W',0.2), @('Shot','Body','H',0.2)
    @('Shot','Sprite','W',0.2), @('Shot','Sprite','H',0.2)
    @('Ball','Body','Type','Kinematic'), @('Ball','Body','VX',-40), @('Ball','Body','Bounds','Bounce'), @('Ball','Sprite','SpriteID','Box')
    @('Pusher','Body','Type','Kinematic'), @('Pusher','Body','VX',-2)
    ,@('Crate','Body','Type','Dynamic')
)
Assert-Valid 'シーン 1 ・オブジェクト 7 ・ルール 0' 'physics scene'
$homeTab.Activate()
$null = Invoke-With PlayScene 'Main'
Assert-Equal $wb.ActiveSheet.Name 'Game' 'physics scene plays'
Assert-Equal (Invoke-Macro ClockActive) 'False' 'manual clock'
Assert-Near (Get-Actor Box Y) 2 'box starts where Hierarchy puts it'
$null = Invoke-With StepScene 30
# 30 steps of 20 ms move the ball 24 units: 14 left to the edge at x 1, then 10 back.
Assert-Near (Get-Actor Ball X) 11 'ball turned at the world edge without losing distance'
Assert-Near (Get-Actor Ball VX) 40 'ball bounced back'
$null = Invoke-With StepScene 70
Assert-Near (Get-Actor Box Y) 11 'box rests on the floor (floor top 11.5, box half 0.5)'
Assert-Near (Get-Actor Box VY) 0 'box stopped'
Assert-Equal (Get-Actor Box Grounded) 'True' 'box grounded'
Assert-Near (Get-Actor Shot X) 7.85 'fast shot stops at the thin wall (2 units per step against 0.1)'
Assert-Near (Get-Actor Shot VX) 0 'shot stopped'
# The pusher moves 4 units left and pushes the crate from the first contact on.
Assert-Near (Get-Actor Pusher X) 10 'kinematic pusher'
Assert-Near (Get-Actor Crate X) 9 'crate pushed ahead of the pusher'
Assert-Equal (Get-Actor Crate Grounded) 'True' 'pushed crate stays on the floor'
Assert-Equal (Get-Actor Ball Grounded) 'False' 'ball in the air is not grounded'
# The box covers world cell (5, 11): the viewport cell 4 columns right of and 10 rows below its corner.
$boxCell = $game.Cells.Item(4 + 10, 2 + 4)
$boxShape = $game.Shapes.Item('Actor_Box')
Assert-Equal $boxShape.Visible -1 'box shape shown'
if ([Math]::Abs($boxShape.Top - $boxCell.Top) -gt 0.5) { throw "box shape top $($boxShape.Top), cell top $($boxCell.Top)" }
if ([Math]::Abs($boxShape.Left - $boxCell.Left) -gt 0.5) { throw "box shape left $($boxShape.Left), cell left $($boxCell.Left)" }
Assert-Equal $game.Shapes.Item('Actor_Floor').Visible -1 'floor shape shown'
# The same definitions and Seed replay the same steps.
$null = Invoke-Macro Retry
$firstRandom = Invoke-Macro RandomSample
$null = Invoke-With StepScene 37
$replay = "$(Get-Actor Box Y)|$(Get-Actor Ball X)|$(Get-Actor Shot X)"
# Seed 1: the Park-Miller state goes 16807, 282475249, ...
if ([Math]::Abs([double]$firstRandom - 16806 / 2147483646) -gt 1e-15) { throw "first random $firstRandom" }
$null = Invoke-Macro Retry
Assert-Equal (Invoke-Macro RandomSample) $firstRandom 'seeded random repeats after Retry'
if ((Invoke-Macro RandomSample) -eq $firstRandom) { throw 'random sequence does not advance' }
$null = Invoke-With StepScene 37
Assert-Equal "$(Get-Actor Box Y)|$(Get-Actor Ball X)|$(Get-Actor Shot X)" $replay 'retry replays the same positions'
$null = Invoke-Macro StopGame
$measured = $wb.Sheets.Item('Profiler').ListObjects.Item('Measurements').DataBodyRange
Assert-Equal "$($measured.Cells.Item(1,1).Text)|$($measured.Cells.Item(1,2).Value2)|$($measured.Cells.Item(1,4).Value2)" 'Main|7|37' 'profiler row for the last run'
if ([int]$measured.Cells.Item(1,3).Value2 -lt 1) { throw 'profiler counted no frames' }
Assert-Equal $wb.Sheets.Item('Profiler').ListObjects.Item('Measurements').ListRows.Count 1 'profiler keeps the newest run only'
$physicsMs = $measured.Cells.Item(1,5).Value2
$drawMs = $measured.Cells.Item(1,6).Value2
$maxDrawMs = $measured.Cells.Item(1,7).Value2
if (-not ($physicsMs -is [double] -and $drawMs -is [double] -and $maxDrawMs -is [double])) { throw 'profiler times are not numbers' }
if ($physicsMs -le 0 -or $drawMs -lt 0 -or $maxDrawMs -lt $drawMs) { throw "profiler times $physicsMs / $drawMs / $maxDrawMs" }
# A stopped run does not step.
$null = Invoke-With StepScene 5
Assert-Equal (Invoke-Macro CurrentSteps) 37 'a stopped run does not step'
Assert-Equal $wb.ActiveSheet.Name 'Home' 'stepping a stopped run reports instead'
Clear-TableRows $overrideTable
# One scene holds at most 128 objects; the 129th row is reported.
$many = @()
for ($i = 1; $i -le 129; $i++) { $many += ,@("Thing$i",'Main','','','',$true,'',1,1,0) }
Set-TableRows $objectTable $many
Assert-Rejected Hierarchy B134 'object limit per scene'
Clear-TableRows $objectTable
$null = Invoke-With SetManualClock $false
Assert-Valid 'シーン 1 ・オブジェクト 0 ・ルール 0' 'physics rows removed'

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
Write-Output 'Stage 1 tests passed'
