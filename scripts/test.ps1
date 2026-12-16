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
# A failed Run names the macro and the test line, since Excel itself may be gone by then.
function Invoke-Run([string]$name, [object[]]$arguments) {
    try {
        switch ($arguments.Count) {
            0 { return $excel.Run("$book$name") }
            1 { return $excel.Run("$book$name", $arguments[0]) }
            default { return $excel.Run("$book$name", $arguments[0], $arguments[1]) }
        }
    } catch {
        $caller = (Get-PSCallStack | Select-Object -Skip 2 -First 1).ScriptLineNumber
        throw "$name($($arguments -join ', ')) failed at test.ps1 line ${caller}: $($_.Exception.Message)"
    }
}
function Invoke-Macro([string]$name) { Invoke-Run $name @() }
function Invoke-With([string]$name,$argument) { Invoke-Run $name @(,$argument) }
function Invoke-With2([string]$name,$first,$second) { Invoke-Run $name @($first,$second) }
function Get-Actor([string]$id,[string]$field) { Invoke-With2 ActorValue $id $field }
# Replace a table's rows. Rows are arrays; '' leaves a cell blank.
function Set-TableRows($table,$rows) {
    $width = $table.ListColumns.Count
    $matrix = [object[,]]::new($rows.Count,$width)
    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt $width; $c++) {
            # Cmdlet output such as a Join-Path string arrives wrapped, which COM cannot pass.
            $value = $rows[$r][$c]
            if ($null -ne $value) { $value = $value.psobject.BaseObject }
            if ("$value" -ne '') { $matrix[$r,$c] = $value }
        }
    }
    Clear-TableRows $table
    $null = $table.Resize($table.HeaderRowRange.Resize($rows.Count + 1, $width))
    # The cells under the header, not DataBodyRange: with the selection inside an emptied
    # table Excel counts its only row as the insert row, and writing turns it into data.
    $body = $table.HeaderRowRange.Offset(1,0).Resize($rows.Count, $width)
    $null = $body.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $body, (, $matrix))
}
# Back to one blank row, as in a new workbook.
function Clear-TableRows($table) {
    # A table emptied by Excel has no body, only its insert row.
    if ($table.DataBodyRange) { $table.DataBodyRange.ClearContents() }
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
        # The caption is a play mark and the title, then the SceneID on its own line.
        if ($shape.Name -like 'Launch_*') { $found += "$($shape.Name)=$($shape.TextFrame2.TextRange.Text -replace '\r|\n|\v', '/')" }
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
Assert-Equal (Get-Launchers) 'Launch_Main=▶ 新しいシーン/Main' 'one launcher for the empty scene'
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
Assert-Equal (Get-Launchers) 'Launch_Main=▶ 新しいシーン/Main,Launch_Maze=▶ Maze/Maze' 'new scene gets a launcher'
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
Assert-Equal (Get-Launchers) 'Launch_Main=▶ 新しいシーン/Main' 'launcher removed with its row'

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

# --- Stage 2: input and controllers -------------------------------------------------------
$null = Invoke-With SetManualClock $true
$null = Invoke-Macro ClearInjectedActions
function Set-Held([string[]]$actions) {
    $null = Invoke-Macro ClearInjectedActions
    foreach ($a in $actions) { $null = Invoke-With2 InjectAction $a $true }
}
function Get-DownCount([string]$action) { Invoke-With ActionDownCount $action }
Set-TableRows $objectTable @(
    ,@('Floor','Main','床','','',$true,'Ground',10.5,12,0)
    ,@('Hero','Main','主人公','','',$true,'Player',3,11,0)
    ,@('Walker','Main','見下ろし','','',$true,'Player',10,3,0)
    ,@('Bat','Main','パドル','','',$true,'Paddle',17,6,0)
    ,@('Guard','Main','巡回','','',$true,'Enemy',10,8,0)
    ,@('Post','Main','杭','','',$true,'Wall',13.5,8,0)
    ,@('Hunter','Main','追跡','','',$true,'Enemy',16,3,0)
    ,@('Idler','Main','範囲外','','',$true,'Enemy',16,1,0)
    ,@('Bait','Main','標的','','',$true,'Bait',16,7,0)
    ,@('Arrow','Main','矢','','',$true,'Shot',10,10,0)
)
Set-TableRows $overrideTable @(
    @('Floor','Body','Type','Static'), @('Floor','Body','W',20)
    @('Hero','Body','Type','Dynamic'), @('Hero','Controller','Type','Platformer'), @('Hero','Controller','Speed',5), @('Hero','Controller','JumpSpeed',10)
    @('Walker','Body','Type','Dynamic'), @('Walker','Controller','Type','TopDown'), @('Walker','Controller','Speed',4)
    @('Bat','Body','Type','Kinematic'), @('Bat','Body','Bounds','Clamp'), @('Bat','Controller','Type','Paddle'), @('Bat','Controller','Speed',10)
    @('Guard','Body','Type','Dynamic'), @('Guard','Body','GravityScale',0), @('Guard','Controller','Type','Patrol'), @('Guard','Controller','Speed',2), @('Guard','Controller','Range',5)
    ,@('Post','Body','Type','Static')
    @('Hunter','Body','Type','Kinematic'), @('Hunter','Controller','Type','Chase'), @('Hunter','Controller','Speed',3), @('Hunter','Controller','Range',6), @('Hunter','Controller','TargetTag','Bait')
    @('Idler','Body','Type','Kinematic'), @('Idler','Controller','Type','Chase'), @('Idler','Controller','Speed',3), @('Idler','Controller','Range',2), @('Idler','Controller','TargetTag','Bait')
    ,@('Bait','Sprite','SpriteID','Box')
    @('Arrow','Body','Type','Kinematic'), @('Arrow','Sprite','FlipX',$true), @('Arrow','Controller','Type','Projectile'), @('Arrow','Controller','Speed',10), @('Arrow','Controller','LifetimeMs',200)
)
Assert-Valid 'シーン 1 ・オブジェクト 10 ・ルール 0' 'controller scene'
$homeTab.Activate()
$null = Invoke-With PlayScene 'Main'
Assert-Equal $wb.ActiveSheet.Name 'Game' 'controller scene plays'
# The scene's keys are kept away from the sheet while it plays (Enter has two codes).
Assert-Equal (Invoke-Macro SuppressedKeys) '{LEFT}|a|{RIGHT}|d|{UP}|w|{DOWN}|s| |z|~|{ENTER}' 'bound keys suppressed'
# Arrows also with Shift, Ctrl and both; the other 7 codes with Shift: 5 x 4 + 7 x 2.
Assert-Equal (Invoke-Macro SuppressedCount) 34 'shift and ctrl forms suppressed'
# Kept outside VBA too, so opening the workbook after a VBA reset can give them back.
Assert-Equal ((Invoke-Macro RememberedKeys).Split('|').Count) 34 'suppressed keys remembered'

# Projectile: starts still, faces left (FlipX), flies at Speed and vanishes after 200 ms.
# Chase: Hunter heads straight down to Bait 4 units away; Idler's Range 2 does not reach it.
$null = Invoke-With StepScene 5
Assert-Near (Get-Actor Arrow X) 9 'projectile flies the way it faces'
Assert-Equal (Get-Actor Arrow Alive) 'True' 'projectile alive before its lifetime'
Assert-Near (Get-Actor Hunter Y) 3.3 'chaser moves toward its target'
Assert-Near (Get-Actor Hunter X) 16 'chaser goes straight at its target'
Assert-Near (Get-Actor Idler Y) 1 'target out of range'
$null = Invoke-With StepScene 5
Assert-Equal (Get-Actor Arrow Alive) 'False' 'projectile gone after its lifetime'
Assert-Near (Get-Actor Arrow X) 8 'projectile moves through its last step'

# Platformer, TopDown and Paddle all follow MoveRight.
Set-Held @('MoveRight')
$null = Invoke-With StepScene 25
Assert-Near (Get-Actor Hero X) 5.5 'platformer walks right'
Assert-Equal (Get-Actor Hero FlipX) 'False' 'platformer faces right'
Assert-Near (Get-Actor Hero Y) 11 'platformer stays on the floor'
Assert-Near (Get-Actor Walker X) 12 'top-down walks right'
Assert-Near (Get-Actor Walker Y) 3 'top-down ignores gravity'
Assert-Near (Get-Actor Bat X) 20 'paddle stops at the world edge'
Assert-Near (Get-Actor Bat VY) 0 'paddle moves only across'
Set-Held @('MoveLeft')
$null = Invoke-With StepScene 10
Assert-Near (Get-Actor Hero X) 4.5 'platformer walks left'
Assert-Equal (Get-Actor Hero FlipX) 'True' 'platformer faces left'

# One frame of three steps sees one Down; the jump starts at -10 and gravity adds 0.4 a step.
Set-Held @('Jump')
$null = Invoke-With StepScene 3
Assert-Equal (Get-DownCount Jump) 1 'one ActionDown in a frame of three steps'
Assert-Near (Get-Actor Hero VY) -8.8 'jumped once'
Assert-Equal (Get-Actor Hero Grounded) 'False' 'in the air'
$null = Invoke-With StepScene 3
Assert-Equal (Get-DownCount Jump) 1 'holding Jump does not fire again'
Set-Held @()
$null = Invoke-With StepScene 1
Set-Held @('Jump')
$null = Invoke-With StepScene 1
Assert-Equal (Get-DownCount Jump) 2 'pressing again fires again'
# Without a second jump VY keeps rising by 0.4 a step: -8.8, then 3 + 1 + 1 more steps.
Assert-Near (Get-Actor Hero VY) -6.8 'no second jump in the air'
Set-Held @()
$null = Invoke-With StepScene 100
Assert-Equal (Get-Actor Hero Grounded) 'True' 'landed'
Assert-Near (Get-Actor Hero Y) 11 'back on the floor'

# TopDown moves in eight directions at one speed.
$root = 4 / [Math]::Sqrt(2)
foreach ($case in @(
    @(@('MoveRight'), 4, 0), @(@('MoveLeft'), -4, 0), @(@('MoveDown'), 0, 4), @(@('MoveUp'), 0, -4),
    @(@('MoveRight','MoveDown'), $root, $root), @(@('MoveRight','MoveUp'), $root, -$root),
    @(@('MoveLeft','MoveDown'), -$root, $root), @(@('MoveLeft','MoveUp'), -$root, -$root),
    @(@('MoveLeft','MoveRight'), 0, 0))) {
    Set-Held $case[0]
    $null = Invoke-With StepScene 1
    $name = $case[0] -join '+'
    Assert-Near (Get-Actor Walker VX) $case[1] "top-down VX for $name"
    Assert-Near (Get-Actor Walker VY) $case[2] "top-down VY for $name"
}

# Injected actions outlast Retry until cleared.
Set-Held @('MoveUp')
$null = Invoke-Macro Retry
Assert-Equal (Invoke-Macro InjectedCount) 1 'injection survives Retry'
$null = Invoke-Macro ClearInjectedActions
Assert-Equal (Invoke-Macro InjectedCount) 0 'injection cleared'
# A body placed on the floor can jump on the very first step.
Set-Held @('Jump')
$null = Invoke-Macro Retry
$null = Invoke-With StepScene 1
Assert-Near (Get-Actor Hero VY) -9.6 'jump on the first step of a run'
# Only bound actions count.
Set-Held @('Teleport')
$null = Invoke-With StepScene 1
Assert-Equal (Get-DownCount Teleport) 0 'unbound action ignored'
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-Macro Retry

# Patrol turns back at the post (its face at 13, so the guard stops at 12.5) and at 10 - 5.
# A blocked step leaves VX at 0 for a step, so a turn is a sign change between moving steps.
$turns = @()
$heading = 0
for ($n = 0; $n -lt 320 -and $turns.Count -lt 2; $n++) {
    $null = Invoke-With StepScene 1
    $sign = [Math]::Sign([double](Get-Actor Guard VX))
    if ($sign -ne 0) {
        if ($heading -ne 0 -and $sign -ne $heading) { $turns += [double](Get-Actor Guard X) }
        $heading = $sign
    }
}
Assert-Equal $turns.Count 2 'patrol turned twice'
if ($turns[0] -lt 12.4 -or $turns[0] -gt 12.5) { throw "patrol turned at $($turns[0]), not at the post" }
if ($turns[1] -lt 4.95 -or $turns[1] -gt 5.05) { throw "patrol turned at $($turns[1]), not at its range" }

# Leaving the Game tab, another workbook and Stop all give the keys back.
$other = $excel.Workbooks.Add()
Assert-Equal (Invoke-Macro SuppressedKeys) '' 'keys back while another workbook is active'
$other.Close($false)
$wb.Activate()
$null = Invoke-Macro ResumeGame
if ((Invoke-Macro SuppressedKeys) -eq '') { throw 'keys not suppressed again on return' }
$null = Invoke-Macro StopGame
Assert-Equal (Invoke-Macro SuppressedKeys) '' 'keys back after Stop'
Assert-Equal (Invoke-Macro RememberedKeys) '' 'nothing left to give back after Stop'
$null = Invoke-With PlayScene 'Main'
$debug.Activate()
Assert-Equal (Invoke-Macro SuppressedKeys) '' 'keys back after leaving the Game tab'
# An error ends the run and gives the keys back too.
$null = Invoke-With PlayScene 'Main'
$null = Invoke-With StepScene 0
Assert-Equal (Invoke-Macro SuppressedKeys) '' 'keys back after an error'
Assert-Equal (Get-LastLog) 'Main|Error' 'error logged'

# A letter typed while the frame loop runs never reaches the sheet: key down, character and
# key up are posted to the grid window as a keyboard would, and the loop drops all three.
# Had the cell started editing, the macro calls below would be rejected.
Add-Type -Namespace EngineTest -Name Win -MemberDefinition @'
[DllImport("user32.dll")] public static extern bool PostMessage(System.IntPtr hwnd, uint msg, System.IntPtr w, System.IntPtr l);
public delegate bool EnumProc(System.IntPtr h, System.IntPtr p);
[DllImport("user32.dll")] public static extern bool EnumChildWindows(System.IntPtr parent, EnumProc f, System.IntPtr p);
[DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(System.IntPtr h, System.Text.StringBuilder s, int n);
public static System.IntPtr Find(System.IntPtr top, string cls) {
    System.IntPtr found = System.IntPtr.Zero;
    EnumChildWindows(top, (h, p) => { var sb = new System.Text.StringBuilder(64); GetClassName(h, sb, 64); if (sb.ToString() == cls) { found = h; return false; } return true; }, System.IntPtr.Zero);
    return found;
}
'@
$grid = [EngineTest.Win]::Find([IntPtr]$excel.ActiveWindow.Hwnd, 'EXCEL7')
if ($grid -eq [IntPtr]::Zero) { throw 'grid window not found' }
$null = Invoke-With SetManualClock $false
$droppedBefore = [int](Invoke-Macro DroppedKeystrokes)
Start-Budget 2500
$null = Invoke-With PlayScene 'Main'
# OnTime starts the loop up to a second late; post well inside its 2.5 s.
Start-Sleep -Milliseconds 1500
$null = [EngineTest.Win]::PostMessage($grid, 0x100, [IntPtr]0x41, [IntPtr]0x001E0001)
$null = [EngineTest.Win]::PostMessage($grid, 0x102, [IntPtr]0x61, [IntPtr]0x001E0001)
$null = [EngineTest.Win]::PostMessage($grid, 0x101, [IntPtr]0x41, [IntPtr]([long]3223191553))
Start-Sleep -Milliseconds 4000
Assert-Equal ([int](Invoke-Macro DroppedKeystrokes) - $droppedBefore) 3 'keystrokes dropped while the loop runs'
Assert-Equal $wb.ActiveSheet.Name 'Game' 'no cell editing started'
$null = Invoke-Macro StopGame
$null = Invoke-With SetManualClock $true

# A Controller needs a moving body; Platformer needs Dynamic; Chase needs a target.
foreach ($case in @(
    @(@(@('Rock','Body','Type','Static'), @('Rock','Controller','Type','Paddle')), 'controller on a static body'),
    @(@(@('Rock','Body','Type','Kinematic'), @('Rock','Controller','Type','Platformer')), 'platformer on a kinematic body'),
    @(@(@('Rock','Body','Type','Kinematic'), @('Rock','Controller','Type','Chase')), 'chase without a target'),
    @(@(,@('Rock','Controller','Type','TopDown')), 'controller without a body'))) {
    Set-TableRows $objectTable @(,@('Rock','Main','','','',$true,'',5,5,0))
    Set-TableRows $overrideTable $case[0]
    Assert-Rejected Hierarchy B6 $case[1]
}
Clear-TableRows $overrideTable
Clear-TableRows $objectTable
$null = Invoke-With SetManualClock $false
Assert-Valid 'シーン 1 ・オブジェクト 0 ・ルール 0' 'controller rows removed'

# --- Stage 3: rules, variables, Spawn and Destroy, HUD -----------------------------------------
$null = Invoke-With SetManualClock $true
$null = Invoke-Macro ClearInjectedActions
$rulesTable = $scripts.ListObjects.Item('Rules')
$condTable = $scripts.ListObjects.Item('Conditions')
$varTable = $wb.Sheets.Item('Variables').ListObjects.Item('GameVariables')
$typesTable = $wb.Sheets.Item('Prefabs').ListObjects.Item('Types')
$defaultsTable = $wb.Sheets.Item('Prefabs').ListObjects.Item('Defaults')
$hudTable = $ui.ListObjects.Item('HUD')
function Clear-Stage3 {
    foreach ($t in @($rulesTable,$condTable,$varTable,$typesTable,$defaultsTable,$hudTable,$objectTable,$overrideTable)) { Clear-TableRows $t }
}
function Get-Var([string]$name) { Invoke-With VariableValue $name }
function Get-Message { $game.Cells.Item(5, 23).Text }

# Breakout from tables alone: 20 bricks, one ball under each column and a second ball in the
# first column, so two balls hit the same brick in the same step.
$bricks = @()
for ($c = 0; $c -lt 10; $c++) {
    $bricks += ,@("Top$c",'Main','','','Brick',$true,'',(1.5 + 2 * $c),2,0)
    $bricks += ,@("Low$c",'Main','','','Brick',$true,'',(1.5 + 2 * $c),3,0)
}
for ($c = 0; $c -lt 10; $c++) { $bricks += ,@("Ball$c",'Main','','','Ball',$true,'',(1.5 + 2 * $c),10,1) }
$bricks += ,@('BallTwin','Main','','','Ball',$true,'',1.5,10,1)
Set-TableRows $objectTable $bricks
Set-TableRows $typesTable @(@('Brick','Brick',0,0), @('Ball','Ball',1,0))
Set-TableRows $defaultsTable @(
    @('Brick','Body','Type','Static'), @('Brick','Body','W',1.8), @('Brick','Body','H',0.8)
    @('Brick','Sprite','SpriteID','Wall'), @('Brick','Sprite','W',1.8), @('Brick','Sprite','H',0.8)
    @('Ball','Body','Type','Kinematic'), @('Ball','Body','W',0.5), @('Ball','Body','H',0.5), @('Ball','Body','VY',-10)
    @('Ball','Body','Bounce',1), @('Ball','Body','Bounds','Bounce'), @('Ball','Sprite','SpriteID','Box'), @('Ball','Sprite','W',0.5), @('Ball','Sprite','H',0.5)
)
Set-TableRows $varTable @(,@('Score','Number',0,'Game'))
Set-TableRows $hudTable @(,@('Main',1,'スコア','Score',''))
Set-TableRows $rulesTable @(
    ,@('Hit','Main',1,'OnCollisionEnter','Brick','AddVariable','Score',10,'','')
    ,@('Hit','Main',2,'OnCollisionEnter','Brick','Destroy','Self','','','')
    ,@('Clear','Main',1,'OnAfterUpdate','','Win','','','','')
)
Set-TableRows $condTable @(@('Hit','Other.Tag','EQ','Ball'), @('Clear','Count.Brick','EQ',0))
Assert-Valid 'シーン 1 ・オブジェクト 31 ・ルール 2' 'breakout validates'
$null = Invoke-With PlayScene 'Main'
Assert-Equal (Invoke-With HudShownText 1) '0' 'HUD shows the initial score'
$null = Invoke-With StepScene 300
Assert-Equal (Get-LastLog) 'Main|Win' 'breakout ends in Win'
Assert-Equal (Get-Var Score) 200 'each brick scores once'
Assert-Equal (Invoke-With HudShownText 1) '200' 'HUD shows the final score'
Assert-Equal (Get-Message) 'クリア！' 'win message'
Assert-Equal $wb.ActiveSheet.Name 'Game' 'Win stays on Game'
$lastBrick = 0
foreach ($row in $bricks) {
    if ($row[4] -eq 'Brick') {
        $at = [int](Get-Actor $row[0] DestroyedAt)
        if ($at -lt 1) { throw "$($row[0]) was not destroyed" }
        if ($at -gt $lastBrick) { $lastBrick = $at }
    }
}
$loggedSteps = $log.ListRows.Item($log.ListRows.Count).Range.Cells.Item(1,4).Value2
Assert-Equal $loggedSteps $lastBrick 'Win in the step the last brick went'
Assert-Equal (Invoke-Macro CurrentSteps) $lastBrick 'no step after Win'
# Retry starts over from the initial values.
$null = Invoke-Macro Retry
Assert-Equal (Get-Var Score) 0 'Retry resets variables'
Assert-Equal (Invoke-With HasActor 'Low0') 'True' 'Retry brings the bricks back'
$null = Invoke-Macro StopGame
Clear-Stage3

# A spawned bullet finds the enemy by Tag. Two slots: the third shot waits for a free one.
Set-TableRows $objectTable @(
    ,@('Gunner','Main','','','',$true,'Player',3,6,0)
    ,@('Foe','Main','','','',$true,'Enemy',12,6,0)
)
Set-TableRows $overrideTable @(
    ,@('Gunner','Body','Type','Kinematic')
    @('Foe','Body','Type','Static'), @('Foe','Health','HP',2)
)
Set-TableRows $typesTable @(,@('Bullet','Bullet',2,2))
Set-TableRows $defaultsTable @(
    @('Bullet','Body','Type','Trigger'), @('Bullet','Body','W',0.4), @('Bullet','Body','H',0.4), @('Bullet','Body','Bounds','Destroy')
    @('Bullet','Controller','Type','Projectile'), @('Bullet','Sprite','SpriteID','Box'), @('Bullet','Sprite','W',0.4), @('Bullet','Sprite','H',0.4)
)
Set-TableRows $varTable @(,@('Kills','Number','','Game'))
Set-TableRows $rulesTable @(
    ,@('Shoot','Main',1,'OnActionDown','Player','Spawn','Bullet',20,1,'')
    ,@('Hit','Main',1,'OnTriggerEnter','Bullet','Damage','Other',1,'','')
    ,@('Hit','Main',2,'OnTriggerEnter','Bullet','Destroy','Self','','','')
    ,@('Down','Main',1,'OnDestroy','Enemy','AddVariable','Kills',1,'','')
)
Set-TableRows $condTable @(@('Shoot','Action','EQ','Fire'), @('Hit','Other.Tag','EQ','Enemy'))
Assert-Valid 'シーン 1 ・オブジェクト 2 ・ルール 3' 'shooter validates'
$null = Invoke-With PlayScene 'Main'
function Step-Fire { Set-Held @('Fire'); $null = Invoke-With StepScene 1; $null = Invoke-Macro ClearInjectedActions; $null = Invoke-With StepScene 1 }
Step-Fire
Assert-Equal (Invoke-With HasActor 'Bullet#1') 'True' 'Spawn makes Bullet#1'
Assert-Near (Get-Actor 'Bullet#1' VX) 20 'bullet flies at Value'
Assert-Near (Get-Actor 'Bullet#1' X) 4.4 'bullet starts 1 right of the gunner, then flies a step'
$null = Invoke-With StepScene 30
Assert-Equal (Invoke-With HasActor 'Bullet#1') 'False' 'bullet gone after the hit'
Assert-Equal (Get-Actor Foe HP) 1 'hit takes 1 HP'
Assert-Equal (Get-Var Kills) 0 'enemy still there'
# Two shots in flight fill both slots; the third is refused with a warning and play goes on.
Step-Fire
Step-Fire
$stepsBefore = [int](Invoke-Macro CurrentSteps)
Step-Fire
Assert-Equal (Invoke-With HasActor 'Bullet#4') 'False' 'no third slot'
Assert-Equal $debug.Range('B4').Text '警告：Bullet の枠（PoolSize 2）がすべて使用中です' 'pool warning'
Assert-Equal ([int](Invoke-Macro CurrentSteps)) ($stepsBefore + 2) 'play continues after the warning'
$null = Invoke-With StepScene 30
Assert-Equal (Invoke-With HasActor 'Foe') 'False' 'second hit destroys the enemy'
Assert-Equal (Get-Var Kills) 1 'OnDestroy counts the kill'
# The bullet that missed leaves the world and frees its slot too; both slots are reused
# under the next numbers.
$null = Invoke-With StepScene 40
Assert-Equal (Invoke-With HasActor 'Bullet#3') 'False' 'bullet removed outside the world'
Step-Fire
Step-Fire
Assert-Equal "$(Invoke-With HasActor 'Bullet#4')|$(Invoke-With HasActor 'Bullet#5')" 'True|True' 'both freed slots reused'
Assert-Equal (Invoke-With HasActor 'Bullet#2') 'False' 'old id gone'
$null = Invoke-Macro StopGame
Clear-Stage3

# A slot freed and filled again in the same commit forgets the contacts of its last life:
# the second spark lands where the first touched the enemy and hits it again.
Set-TableRows $objectTable @(
    ,@('Foe','Main','','','',$true,'Enemy',12,6,0)
    ,@('Pawn','Main','','','',$true,'Pawn',12,6,0)
)
Set-TableRows $overrideTable @(@('Foe','Body','Type','Static'), @('Foe','Health','HP',2))
Set-TableRows $typesTable @(,@('Spark','Spark',0,1))
Set-TableRows $defaultsTable @(@('Spark','Body','Type','Trigger'), @('Spark','Body','W',0.4), @('Spark','Body','H',0.4))
Set-TableRows $rulesTable @(
    ,@('Boot','Main',1,'OnStart','','Spawn','Spark','',12,6)
    ,@('Zap','Main',1,'OnTriggerEnter','Spark','Damage','Other',1,'','')
    ,@('Zap','Main',2,'OnTriggerEnter','Spark','Destroy','Self','','','')
    ,@('Relay','Main',1,'OnDestroy','Spark','Destroy','Pawn','','','')
    ,@('Refill','Main',1,'OnDestroy','Pawn','Spawn','Spark','',0,0)
)
Set-TableRows $condTable @(,@('Zap','Other.Tag','EQ','Enemy'))
$null = Invoke-With PlayScene 'Main'
$null = Invoke-With StepScene 1
Assert-Equal "$(Get-Actor Foe HP)|$(Invoke-With HasActor 'Spark#2')" '1|True' 'first spark hits and the slot is filled again'
$null = Invoke-With StepScene 1
Assert-Equal (Invoke-With HasActor 'Foe') 'False' 'the refilled slot hits again'
$null = Invoke-Macro StopGame
Clear-Stage3

# Timers, flags, SetActive, the HUD gauge and GameOver.
Set-TableRows $objectTable @(
    ,@('Lamp','Main','','','',$false,'',5,5,0)
    ,@('Wick','Main','','Lamp','',$true,'',6,5,0)
)
Set-TableRows $overrideTable @(,@('Lamp','Sprite','SpriteID','Box'))
Set-TableRows $varTable @(@('Lives','Number',3,'Game'), @('LivesMax','Number',3,'Game'))
Set-TableRows $hudTable @(,@('Main',1,'ライフ','Lives','LivesMax'))
Set-TableRows $rulesTable @(
    ,@('Boot','Main',1,'OnStart','','SetTimer','T1',100,'','')
    ,@('Tick','Main',1,'OnTimer','','SetFlag','Ready','','','')
    ,@('Tick','Main',2,'OnTimer','','SetActive','Lamp',$true,'','')
    ,@('Tick','Main',3,'OnTimer','','AddVariable','Lives',-1,'','')
    ,@('Tick','Main',4,'OnTimer','','SetTimer','T2',100,'','')
    ,@('Tock','Main',1,'OnTimer','','Destroy','Lamp','','','')
    ,@('Tock','Main',2,'OnTimer','','SetActive','Lamp',$false,'','')
    ,@('Tock','Main',3,'OnTimer','','SetActive','Lamp',$true,'','')
    ,@('Tock','Main',4,'OnTimer','','GameOver','','','','')
)
Set-TableRows $condTable @(@('Tick','Timer','EQ','T1'), @('Tock','Timer','EQ','T2'))
Assert-Valid 'シーン 1 ・オブジェクト 2 ・ルール 3' 'timer rules validate'
$null = Invoke-With PlayScene 'Main'
Assert-Equal (Invoke-With HudShownText 1) "$([string][char]0x25A0 * 10) 3 / 3" 'full gauge'
$null = Invoke-With StepScene 4
Assert-Equal (Invoke-With FlagValue 'Ready') 'False' 'timer not yet run out'
Assert-Equal (Invoke-With HasActor 'Lamp') 'False' 'inactive object hidden'
$null = Invoke-With StepScene 1
Assert-Equal (Invoke-With FlagValue 'Ready') 'True' 'timer sets the flag after 100 ms'
Assert-Equal (Invoke-With HasActor 'Lamp') 'True' 'SetActive shows the object'
Assert-Equal (Invoke-With HasActor 'Wick') 'True' 'and its child'
Assert-Equal $game.Shapes.Item('Actor_Lamp').Visible -1 'its shape is shown'
Assert-Equal (Invoke-With HudShownText 1) "$([string][char]0x25A0 * 7)$([string][char]0x25A1 * 3) 2 / 3" 'gauge follows the variable'
$null = Invoke-With StepScene 5
Assert-Equal (Get-LastLog) 'Main|GameOver' 'GameOver logged'
Assert-Equal (Get-Actor Lamp DestroyedAt) 10 'switching it off and on does not cancel the Destroy'
Assert-Equal "$(Invoke-With HasActor 'Lamp')|$(Invoke-With HasActor 'Wick')" 'False|False' 'a destroyed parent hides its child'
Assert-Equal (Get-Message) 'ゲームオーバー' 'game over message'
$null = Invoke-Macro Retry
Assert-Equal (Get-Var Lives) 3 'Retry resets the variable'
Assert-Equal (Invoke-With FlagValue 'Ready') 'False' 'Retry clears flags'
$null = Invoke-Macro StopGame
Clear-Stage3

# A runaway rule stops at 256 actions in one step and opens the row that went over.
$crowd = @()
for ($i = 1; $i -le 100; $i++) { $crowd += ,@("M$i",'Main','','','',$true,'Many',1,1,0) }
Set-TableRows $objectTable $crowd
Set-TableRows $varTable @(,@('Count','Number',0,'Game'))
Set-TableRows $rulesTable @(
    ,@('Loop','Main',1,'OnAfterUpdate','Many','AddVariable','Count',1,'','')
    ,@('Loop','Main',2,'OnAfterUpdate','Many','AddVariable','Count',1,'','')
    ,@('Loop','Main',3,'OnAfterUpdate','Many','AddVariable','Count',1,'','')
)
$null = Invoke-With PlayScene 'Main'
$null = Invoke-With StepScene 1
Assert-Equal (Get-LastLog) 'Main|Error' 'runaway rule ends the run'
Assert-Equal $wb.ActiveSheet.Name 'Scripts' 'runaway rule opens Scripts'
Assert-Equal $excel.ActiveCell.Address(0,0) 'B7' 'at the row that went over'
Assert-Equal (Get-Var Count) 256 'exactly 256 actions ran'
Clear-Stage3

# Rule arguments are checked at load.
$rejections = @(
    @{ rules = @(,@('R','Main',1,'OnStart','','Spawn','Ghost','',1,1)); cell = 'H6'; case = 'spawn of an unknown prefab' }
    @{ types = @(,@('Rock','Rock',0,0)); rules = @(,@('R','Main',1,'OnStart','','Spawn','Rock','',1,1)); cell = 'H6'; case = 'spawn with PoolSize 0' }
    @{ rules = @(,@('R','Main',1,'OnStart','','Destroy','Self','','','')); cell = 'H6'; case = 'Self without Source' }
    @{ rules = @(,@('R','Main',1,'OnStart','Player','Damage','Other',1,'','')); cell = 'H6'; case = 'Other outside contact events' }
    @{ rules = @(,@('R','Main',1,'OnStart','','AddVariable','Nope',1,'','')); cell = 'H6'; case = 'undeclared variable' }
    @{ vars = @(,@('Name','Text','a','Game')); rules = @(,@('R','Main',1,'OnStart','','AddVariable','Name',1,'','')); cell = 'H6'; case = 'AddVariable on text' }
    @{ rules = @(,@('R','Main',1,'OnActionDown','Player','Damage','Self','lots','','')); cell = 'I6'; case = 'damage that is not a number' }
    @{ rules = @(,@('R','Main',1,'OnActionDown','Player','Damage',1,1,'','')); cell = 'H6'; case = 'number as the subject' }
    @{ rules = @(,@('R','Main',1,'OnCollisionEnter','','Win','','','','')); cell = 'F6'; case = 'contact rule without Source' }
    @{ rules = @(,@('R','Main',1,'OnStart','','PlaySE','Beep','','','')); cell = 'G6'; case = 'action of a later stage' }
    @{ rules = @(,@('R','Main',1,'OnTurn','','Win','','','','')); cell = 'E6'; case = 'event of a later stage' }
    @{ rules = @(,@('R','Main',1,'OnStart','Player','Win','','','','')); conds = @(,@('R','Self.Tag','LT','A')); cell = 'O6'; case = 'LT on text' }
)
foreach ($r in $rejections) {
    Clear-Stage3
    if ($r.types) { Set-TableRows $typesTable $r.types }
    if ($r.vars) { Set-TableRows $varTable $r.vars }
    Set-TableRows $rulesTable $r.rules
    if ($r.conds) { Set-TableRows $condTable $r.conds }
    Assert-Rejected Scripts $r.cell $r.case
}
# Placed objects and Spawn slots together stay within 128.
Clear-Stage3
$many = @()
for ($i = 1; $i -le 120; $i++) { $many += ,@("Thing$i",'Main','','','',$true,'',1,1,0) }
Set-TableRows $objectTable $many
Set-TableRows $typesTable @(,@('Shot','Shot',0,10))
Set-TableRows $rulesTable @(,@('R','Main',1,'OnStart','','Spawn','Shot','',1,1))
Assert-Rejected Scripts H6 'objects and slots over the limit'
# A prefab's Controller is checked as an object's is.
Clear-Stage3
Set-TableRows $typesTable @(,@('Hopper','Hopper',0,1))
Set-TableRows $defaultsTable @(,@('Hopper','Controller','Type','Platformer'))
Assert-Rejected Prefabs B6 'prefab controller without a body'
Clear-Stage3
$null = Invoke-With SetManualClock $false
Assert-Valid 'シーン 1 ・オブジェクト 0 ・ルール 0' 'stage 3 rows removed'

# --- Stage 4: images, animation, camera and tiles ----------------------------------------------
$null = Invoke-With SetManualClock $true
$null = Invoke-Macro ClearInjectedActions
$spriteTable = $wb.Sheets.Item('Assets').ListObjects.Item('Sprites')
$tileTable = $wb.Sheets.Item('Assets').ListObjects.Item('Tiles')
$clipTable = $wb.Sheets.Item('Animation').ListObjects.Item('Clips')
$defaultSprites = @(@('Box','','Rect',200,200,210,''), @('Wall','','Rect',88,98,118,''))
function Get-Shape([string]$name) { $game.Shapes.Item($name) }
function Rgb([int]$r,[int]$g,[int]$b) { $r + 256 * $g + 65536 * $b }
Add-Type -AssemblyName System.Drawing
function Write-Png([string]$path,[int]$size) {
    $bmp = New-Object System.Drawing.Bitmap $size, $size
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.Clear([System.Drawing.Color]::FromArgb(255, 220, 60, 60))
    $g.Dispose()
    $bmp.Save($path, [System.Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
}
$imageDir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
$null = New-Item -ItemType Directory $imageDir
$png = Join-Path $imageDir 'hero.png'
# A relative ImagePath is read from the workbook's folder.
$besideName = "_test_$([guid]::NewGuid().ToString('N')).png"
$beside = Join-Path $wb.Path $besideName
$broken = Join-Path $imageDir 'broken.png'
try {
    Write-Png $beside 8
    Set-Content -LiteralPath $broken -Value 'not a picture' -Encoding ASCII
    # A PNG becomes a hidden master filled with the picture; the actor shows a copy. A missing
    # file with no saved master falls back to the sprite's shape with a warning.
    Write-Png $png 8
    Set-TableRows $spriteTable ($defaultSprites + @(@('HeroPic',$png,'Rect',255,0,0,'A'), @('Ghost','C:\no\such\ghost.png','Oval',10,200,10,''), @('Bad',$broken,'Rect',0,0,255,''), @('Near',$besideName,'Rect',0,0,0,'')))
    Set-TableRows $objectTable @(
        ,@('Pic','Main','','','',$true,'Player',3,3,0)
        ,@('Miss','Main','','','',$true,'',5,3,0)
        ,@('Junk','Main','','','',$true,'',7,3,0)
        ,@('Rel','Main','','','',$true,'',9,3,0)
    )
    Set-TableRows $overrideTable @(@('Pic','Sprite','SpriteID','HeroPic'), @('Miss','Sprite','SpriteID','Ghost'), @('Junk','Sprite','SpriteID','Bad'), @('Rel','Sprite','SpriteID','Near'))
    Set-TableRows $rulesTable @(
        ,@('ToBox','Main',1,'OnActionDown','Player','SetSprite','Self','Box','','')
        ,@('ToPic','Main',1,'OnActionDown','Player','SetSprite','Self','HeroPic','','')
    )
    Set-TableRows $condTable @(@('ToBox','Action','EQ','Fire'), @('ToPic','Action','EQ','Jump'))
    Assert-Valid 'シーン 1 ・オブジェクト 4 ・ルール 2' 'image sprites validate without reading files'
    $null = Invoke-With PlayScene 'Main'
    Assert-Equal $wb.ActiveSheet.Name 'Game' 'missing image does not stop play'
    $master = Get-Shape 'Master_HeroPic'
    Assert-Equal "$($master.Visible)|$($master.Fill.Type)" '0|6' 'hidden master filled with the picture'
    Assert-Equal "$((Get-Shape 'Actor_Pic').Visible)|$((Get-Shape 'Actor_Pic').Fill.Type)" '-1|6' 'actor shows the picture'
    Assert-Equal "$((Get-Shape 'Actor_Miss').Fill.Type)|$((Get-Shape 'Actor_Miss').Fill.ForeColor.RGB)|$((Get-Shape 'Actor_Miss').AutoShapeType)" "1|$(Rgb 10 200 10)|9" 'missing image drawn as its shape'
    Assert-Equal "$((Get-Shape 'Actor_Junk').Fill.Type)|$((Get-Shape 'Actor_Junk').Fill.ForeColor.RGB)" "1|$(Rgb 0 0 255)" 'unreadable image drawn as its shape'
    Assert-Equal (Get-Shape 'Actor_Rel').Fill.Type 6 'relative ImagePath read beside the book'
    Assert-Equal $debug.Range('B4').Text '警告：画像を読み込めないので図形で表示します（Ghost, Bad）' 'missing image warning'
    # Switching to a shape and back copies the picture and keeps the glyph's size.
    $pic = Get-Shape 'Actor_Pic'
    $size = $pic.TextFrame2.TextRange.Font.Size
    Set-Held @('Fire')
    $null = Invoke-With StepScene 1
    $null = Invoke-Macro ClearInjectedActions
    Assert-Equal "$($pic.Fill.Type)|$($pic.Fill.ForeColor.RGB)|$($pic.TextFrame2.TextRange.Text)" "1|$(Rgb 200 200 210)|" 'picture switched to a shape'
    Set-Held @('Jump')
    $null = Invoke-With StepScene 1
    $null = Invoke-Macro ClearInjectedActions
    Assert-Equal "$($pic.Fill.Type)|$($pic.TextFrame2.TextRange.Text)|$($pic.TextFrame2.TextRange.Font.Size)" "6|A|$size" 'shape switched back to the picture'
    # A changed file is taken in again; an unchanged one is kept.
    $masterId = $master.ID
    $null = Invoke-Macro Retry
    Assert-Equal (Get-Shape 'Master_HeroPic').ID $masterId 'unchanged image kept'
    Write-Png $png 16
    $null = Invoke-Macro StopGame
    $null = Invoke-With PlayScene 'Main'
    if ((Get-Shape 'Master_HeroPic').ID -eq $masterId) { throw 'changed image not taken in again' }
    $masterId = (Get-Shape 'Master_HeroPic').ID
    $null = Invoke-Macro StopGame
    # A file broken after it was taken in leaves the saved picture; a new Glyph still shows.
    Set-Content -LiteralPath $png -Value 'broken now' -Encoding ASCII
    $spriteTable.DataBodyRange.Cells.Item(3, 7).Value2 = 'B'
    $null = Invoke-With PlayScene 'Main'
    Assert-Equal "$((Get-Shape 'Master_HeroPic').ID)|$((Get-Shape 'Actor_Pic').Fill.Type)|$((Get-Shape 'Actor_Pic').TextFrame2.TextRange.Text)" "$masterId|6|B" 'saved picture kept when the file breaks'
    $null = Invoke-Macro StopGame
    Write-Png $png 16
    # The saved book carries the picture: the copy holds it under xl/media and names the master
    # in its drawing. The copy is read as a zip rather than opened in this Excel.
    $copyDir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
    $null = New-Item -ItemType Directory $copyDir
    try {
        $copyPath = [string](Join-Path $copyDir 'Pictures.xlsm')
        $wb.SaveCopyAs($copyPath)
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $zip = [System.IO.Compression.ZipFile]::OpenRead($copyPath)
        try {
            $media = @($zip.Entries | Where-Object { $_.FullName -like 'xl/media/*' }).Count
            $named = $false
            foreach ($entry in @($zip.Entries | Where-Object { $_.FullName -like 'xl/drawings/drawing*.xml' })) {
                $reader = New-Object System.IO.StreamReader($entry.Open())
                if ($reader.ReadToEnd() -match 'name="Master_HeroPic"[^>]*descr="image\|') { $named = $true }
                $reader.Dispose()
            }
        } finally {
            $zip.Dispose()
        }
        Assert-Equal "$($media -gt 0)|$named" 'True|True' 'picture saved in the book'
    } finally {
        Remove-Item -LiteralPath $copyDir -Recurse -Force
    }
    # Without the file, the saved picture is still drawn.
    Remove-Item -LiteralPath $png
    $null = Invoke-With PlayScene 'Main'
    Assert-Equal "$((Get-Shape 'Master_HeroPic').ID)|$((Get-Shape 'Actor_Pic').Fill.Type)" "$masterId|6" 'picture kept without the file'
    $null = Invoke-Macro StopGame
    $null = Invoke-With SetManualClock $true
} finally {
    Remove-Item -LiteralPath $imageDir -Recurse -Force
    if (Test-Path -LiteralPath $beside) { Remove-Item -LiteralPath $beside }
}
Clear-Stage3

# Animation: two frames of 100 ms switch every 5 steps; PlayAnim and SetSprite change them.
Set-TableRows $spriteTable ($defaultSprites + @(,@('Red','','Oval',255,0,0,'!')))
Set-TableRows $clipTable @(@('Blink',1,'Box',100), @('Blink',2,'Wall',100), @('Flash',1,'Red',40), @('Flash',2,'Box',20))
Set-TableRows $objectTable @(,@('Lamp','Main','','','',$true,'Lamp',3,5,0))
Set-TableRows $overrideTable @(@('Lamp','Sprite','SpriteID','Box'), @('Lamp','Animator','AnimID','Blink'))
Set-TableRows $rulesTable @(
    ,@('Flash','Main',1,'OnActionDown','Lamp','PlayAnim','Self','Flash','','')
    ,@('Freeze','Main',1,'OnActionDown','Lamp','SetSprite','Self','Wall','','')
)
Set-TableRows $condTable @(@('Flash','Action','EQ','Fire'), @('Freeze','Action','EQ','Jump'))
Assert-Valid 'シーン 1 ・オブジェクト 1 ・ルール 2' 'animation validates'
$null = Invoke-With PlayScene 'Main'
$frames = @()
$colors = @()
for ($n = 0; $n -lt 12; $n++) { $null = Invoke-With StepScene 1; $frames += Get-Actor Lamp SpriteID; $colors += (Get-Shape 'Actor_Lamp').Fill.ForeColor.RGB }
Assert-Equal ($frames -join ',') 'Box,Box,Box,Box,Wall,Wall,Wall,Wall,Wall,Box,Box,Box' 'frames switch every 100 ms'
Assert-Equal "$($colors[3])|$($colors[4])|$($colors[9])" "$(Rgb 200 200 210)|$(Rgb 88 98 118)|$(Rgb 200 200 210)" 'shape follows the frames'
Assert-Equal (Get-Shape 'Actor_Lamp').Fill.ForeColor.RGB (Rgb 200 200 210) 'shape shows the current frame'
$null = Invoke-Macro Retry
$again = @()
for ($n = 0; $n -lt 12; $n++) { $null = Invoke-With StepScene 1; $again += Get-Actor Lamp SpriteID }
Assert-Equal ($again -join ',') ($frames -join ',') 'Retry replays the animation'
Set-Held @('Fire')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
$lamp = Get-Shape 'Actor_Lamp'
Assert-Equal "$(Get-Actor Lamp AnimID)|$(Get-Actor Lamp SpriteID)|$($lamp.Fill.ForeColor.RGB)|$($lamp.AutoShapeType)|$($lamp.TextFrame2.TextRange.Text)" "Flash|Red|$(Rgb 255 0 0)|9|!" 'PlayAnim switches picture, shape and glyph'
# Its first frame of 40 ms lasts two steps, counted from the step it started in.
$null = Invoke-With StepScene 1
$second = Get-Actor Lamp SpriteID
$null = Invoke-With StepScene 1
Assert-Equal "$second|$(Get-Actor Lamp SpriteID)" 'Red|Box' 'a clip started by an action shows its first frame in full'
Set-Held @('Jump')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 10
Assert-Equal "$(Get-Actor Lamp AnimID)|$(Get-Actor Lamp SpriteID)|$((Get-Shape 'Actor_Lamp').Fill.ForeColor.RGB)|$((Get-Shape 'Actor_Lamp').AutoShapeType)" "|Wall|$(Rgb 88 98 118)|1" 'SetSprite stops the animation'
$null = Invoke-Macro StopGame
Clear-Stage3
Clear-TableRows $clipTable

# A Follow camera catches up with its target and stops at the edge of the world.
$settings.Range('D6').Value2 = 40
$settings.Range('H6').Value2 = 'Follow'
$settings.Range('I6').Value2 = 'Hero'
Set-TableRows $objectTable @(
    ,@('Hero','Main','','','',$true,'Player',5,6,0)
    ,@('Far','Main','','','',$true,'',35,6,0)
)
Set-TableRows $overrideTable @(@('Hero','Body','Type','Kinematic'), @('Hero','Sprite','SpriteID','Box'), @('Far','Sprite','SpriteID','Wall'))
Set-TableRows $rulesTable @(
    ,@('Go','Main',1,'OnActionDown','Player','MoveTo','Self','',38,6)
    ,@('Quake','Main',1,'OnActionDown','Player','CameraShake','',200,1,'')
    ,@('Opening','Main',1,'OnStart','','CameraShake','',40,1,'')
)
Set-TableRows $condTable @(@('Go','Action','EQ','Fire'), @('Quake','Action','EQ','Jump'))
Assert-Valid 'シーン 1 ・オブジェクト 2 ・ルール 3' 'camera scene validates'
$null = Invoke-With PlayScene 'Main'
Assert-Equal (Invoke-With CameraValue 'Left') 0.5 'camera starts at the left edge'
Assert-Equal (Get-Shape 'Actor_Far').Visible 0 'actor outside the view hidden'
# A shake of 40 ms started by OnStart is drawn in the first two steps.
$null = Invoke-With StepScene 2
if ([double](Invoke-With CameraValue 'DrawLeft') -eq 0.5) { throw 'OnStart shake lost' }
$null = Invoke-With StepScene 1
Assert-Equal (Invoke-With CameraValue 'DrawLeft') 0.5 'OnStart shake ends'
Set-Held @('Fire')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 2
$moving = [double](Invoke-With CameraValue 'Left')
if ($moving -le 0.5 -or $moving -ge 20.5) { throw "camera at $moving is not on its way" }
$null = Invoke-With StepScene 60
Assert-Equal (Invoke-With CameraValue 'Left') 20.5 'camera caught up and stopped at the world edge'
Assert-Equal (Get-Shape 'Actor_Far').Visible -1 'actor inside the view shown'
$unit = $game.Cells.Item(4, 3).Left - $game.Cells.Item(4, 2).Left
# Excel keeps shape positions to about a tenth of a point.
$offset = (Get-Shape 'Actor_Hero').Left - $game.Cells.Item(4, 2).Left
if ([Math]::Abs($offset - 17 * $unit) -gt 0.5) { throw "actor drawn at $offset, not $(17 * $unit)" }
# A shake of 200 ms is drawn in the ten steps after the one it started in.
Set-Held @('Jump')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 10
if ([double](Invoke-With CameraValue 'DrawLeft') -eq 20.5) { throw 'camera does not shake for the whole 200 ms' }
$null = Invoke-With StepScene 1
Assert-Equal (Invoke-With CameraValue 'DrawLeft') 20.5 'shake ends'
$null = Invoke-Macro StopGame
Clear-Stage3

# Tiles: a Map_Main sheet gives a floor and a wall the bodies stop on, drawn in the view cells.
$mapSheet = $wb.Worksheets.Add([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
$mapSheet.Name = 'Map_Main'
for ($c = 1; $c -le 40; $c++) { $mapSheet.Cells.Item(1, $c).Value2 = 'X{0:00}' -f $c }
$mapRange = $mapSheet.Range($mapSheet.Cells.Item(1,1), $mapSheet.Cells.Item(13,40))
$mapTable = $mapSheet.ListObjects.Add(1, $mapRange, $null, 1)
$mapTable.Name = 'Map_Main'
for ($c = 1; $c -le 40; $c++) { $mapSheet.Cells.Item(13, $c).Value2 = '#' }
foreach ($r in 10,11,12) { $mapSheet.Cells.Item($r, 10).Value2 = '#' }
$mapSheet.Cells.Item(12, 15).Value2 = '.'
Set-TableRows $tileTable @(@('#','壁',$true,'Wall',''), @('.','飾り',$false,'Box',''))
Set-TableRows $objectTable @(,@('Hero','Main','','','',$true,'Player',5,5,0))
Set-TableRows $overrideTable @(@('Hero','Body','Type','Dynamic'), @('Hero','Body','VX',5), @('Hero','Sprite','SpriteID','Box'))
Set-TableRows $rulesTable @(,@('Go','Main',1,'OnActionDown','Player','MoveTo','Self','',35,11))
Set-TableRows $condTable @(,@('Go','Action','EQ','Fire'))
Assert-Valid 'シーン 1 ・オブジェクト 1 ・ルール 1' 'tile map validates'
$null = Invoke-With PlayScene 'Main'
$null = Invoke-With StepScene 100
Assert-Equal "$(Get-Actor Hero X)|$(Get-Actor Hero Y)|$(Get-Actor Hero Grounded)" '9|11|True' 'stopped by the wall tile on the floor tiles'
Assert-Equal "$(Invoke-With2 ViewTile 12 1)|$(Invoke-With2 ViewTile 11 10)|$(Invoke-With2 ViewTile 11 15)|$(Invoke-With2 ViewTile 1 1)" '1|1|2|' 'tile numbers in the view'
Assert-Equal $game.Cells.Item(4, 2).FormatConditions.Count 2 'one format per tile kind'
Assert-Equal "$($game.Cells.Item(15, 2).DisplayFormat.Interior.Color)|$($game.Cells.Item(14, 16).DisplayFormat.Interior.Color)" "$(Rgb 88 98 118)|$(Rgb 200 200 210)" 'tiles painted in their sprite colors'
if ($game.Cells.Item(4, 2).DisplayFormat.Interior.Color -eq (Rgb 88 98 118)) { throw 'empty cell painted as a wall' }
Set-Held @('Fire')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 3
$edge = [double](Invoke-With CameraValue 'DrawLeft')
if ($edge - [Math]::Floor($edge) -ne 0.5) { throw "view edge $edge is not on a cell boundary" }
$null = Invoke-With StepScene 60
Assert-Equal "$(Invoke-With CameraValue 'DrawLeft')|$(Invoke-With2 ViewTile 12 1)|$(Invoke-With2 ViewTile 11 10)" '20.5|1|' 'tiles scroll with the camera'
$null = Invoke-Macro StopGame
# A Kinematic body pushes a Dynamic one up to the wall tile, not into it.
Set-TableRows $objectTable @(
    ,@('Hero','Main','','','',$true,'',7,11,0)
    ,@('Pusher','Main','','','',$true,'',5,11,0)
)
Set-TableRows $overrideTable @(@('Hero','Body','Type','Dynamic'), @('Pusher','Body','Type','Kinematic'), @('Pusher','Body','VX',4))
Clear-TableRows $rulesTable
Clear-TableRows $condTable
$null = Invoke-With PlayScene 'Main'
$null = Invoke-With StepScene 60
Assert-Equal (Get-Actor Hero X) 9 'pushed body stops at the wall tile'
$null = Invoke-Macro StopGame
# The map must match the world and use known codes.
$mapSheet.Cells.Item(12, 3).Value2 = 'Z'
Assert-Rejected Map_Main C12 'unknown tile code'
$mapSheet.Cells.Item(12, 3).ClearContents()
$settings.Range('D6').Value2 = 39
Assert-Rejected Map_Main A1 'map wider than the world'
$settings.Range('D6').Value2 = 20
$excel.DisplayAlerts = $false
$mapSheet.Delete()
$settings.Range('H6').Value2 = 'Fixed'
$settings.Range('I6').ClearContents()
Clear-Stage3
Clear-TableRows $tileTable

# The new actions are checked at load.
Set-TableRows $clipTable @(,@('Blink',1,'Box',100))
foreach ($r in @(
    @{ rules = @(,@('R','Main',1,'OnStart','Player','PlayAnim','Self','Nope','','')); cell = 'I6'; case = 'PlayAnim of an unknown clip' }
    @{ rules = @(,@('R','Main',1,'OnStart','Player','SetSprite','Self','Nope','','')); cell = 'I6'; case = 'SetSprite of an unknown sprite' }
    @{ rules = @(,@('R','Main',1,'OnStart','','CameraShake','',100,'','')); cell = 'J6'; case = 'CameraShake without a size' }
)) {
    Clear-Stage3
    Set-TableRows $rulesTable $r.rules
    Assert-Rejected Scripts $r.cell $r.case
}
Clear-Stage3
Set-TableRows $objectTable @(,@('Rock','Main','','','',$true,'',5,5,0))
Set-TableRows $overrideTable @(,@('Rock','Animator','AnimID','Blink'))
Assert-Rejected Hierarchy B6 'Animator without a Sprite'
Clear-Stage3
Clear-TableRows $clipTable
Set-TableRows $spriteTable $defaultSprites
$null = Invoke-With SetManualClock $false
Assert-Valid 'シーン 1 ・オブジェクト 0 ・ルール 0' 'stage 4 rows removed'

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
Write-Output 'Stage 4 tests passed'
