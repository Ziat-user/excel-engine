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
            2 { return $excel.Run("$book$name", $arguments[0], $arguments[1]) }
            3 { return $excel.Run("$book$name", $arguments[0], $arguments[1], $arguments[2]) }
            4 { return $excel.Run("$book$name", $arguments[0], $arguments[1], $arguments[2], $arguments[3]) }
            default { return $excel.Run("$book$name", $arguments[0], $arguments[1], $arguments[2], $arguments[3], $arguments[4], $arguments[5]) }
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
    Assert-Equal $homeTab.Range('BE3').Text $debug.Range('B4').Text "$case home status"
}

# --- Startup ---------------------------------------------------------------------------
Assert-Equal $wb.ActiveSheet.Name 'Home' 'opens on Home'
$names = @(); foreach ($sheet in $wb.Worksheets) { $names += $sheet.Name }
Assert-Equal ($names -join ',') 'Home,Scene,Game,Hierarchy,Inspector,Components,Prefabs,Assets,Animation,UI,Scripts,Variables,Functions,Input,Settings,Debug,Profiler,SaveData,CopilotGuide' 'tabs'
Assert-Equal (Get-Launchers) 'Launch_Main=▶ 新しいシーン/Main' 'one launcher for the empty scene'
Assert-Valid 'シーン 1 ・オブジェクト 0 ・ルール 0' 'empty project validates'
Assert-Equal $homeTab.Range('BE3').Text $debug.Range('B4').Text 'home status'

# --- Play, pause, resume, stop ---------------------------------------------------------
Start-Budget 700
$null = Invoke-With PlayScene 'Main'
Wait-Clock 700
Assert-Equal $wb.ActiveSheet.Name 'Game' 'play opens Game'
Assert-Equal $game.Range('B1').Text '新しいシーン' 'game title'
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
Assert-Equal $game.Range('B1').Text '=1+1' 'title written as text'
Assert-Equal $game.Range('B1').HasFormula 'False' 'no formula from table text'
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

# --- A Turn scene runs the same frame loop; its world moves only on a turn (stage 5) --------
$sceneTable = $wb.Sheets.Item('Settings').ListObjects.Item('SceneSettings')
$turn = $sceneTable.ListRows.Add()
$turn.Range.Value2 = @('Maze','Turn',16,16,16,16,'Fixed','',0,20,5,7,'',$false,0,0,0)
Assert-Equal (Get-Launchers) 'Launch_Main=▶ 新しいシーン/Main,Launch_Maze=▶ Maze/Maze' 'new scene gets a launcher'
Assert-Valid 'シーン 2 ・オブジェクト 0 ・ルール 0' 'two scenes'
$homeTab.Activate()
Start-Budget 500
$null = Invoke-With PlayScene 'Maze'
Wait-Clock 500
Assert-Equal $wb.ActiveSheet.Name 'Game' 'turn scene plays'
Assert-Equal $game.Range('B1').Text 'Maze' 'title falls back to SceneID'
if ([int](Invoke-Macro CurrentSteps) -lt 5) { throw 'turn scene frame loop did not run' }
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
# Body.W and Body.Bounce, below the six Sprite rows of stage 8 and the three of stage 9.
Test-Cell Components F16 0.01 'body size keeps a floor'
Test-Cell Components G22 1.5 'bounce above 1'
Test-Cell Components G14 150 'opacity above 100'
Test-Cell Components F39 -1 'a camera box below 0'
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
function Get-Message { Invoke-Macro MessageText }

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
Assert-Equal (Get-Message) "クリア！`nEnter：やり直す" 'win message, and Confirm plays again'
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
Assert-Equal (Invoke-With HudShownText 1) "$([string][char]0x25A0 * 3) 3 / 3" 'full gauge'
$null = Invoke-With StepScene 4
Assert-Equal (Invoke-With FlagValue 'Ready') 'False' 'timer not yet run out'
Assert-Equal (Invoke-With HasActor 'Lamp') 'False' 'inactive object hidden'
$null = Invoke-With StepScene 1
Assert-Equal (Invoke-With FlagValue 'Ready') 'True' 'timer sets the flag after 100 ms'
Assert-Equal (Invoke-With HasActor 'Lamp') 'True' 'SetActive shows the object'
Assert-Equal (Invoke-With HasActor 'Wick') 'True' 'and its child'
Assert-Equal $game.Shapes.Item('Actor_Lamp').Visible -1 'its shape is shown'
Assert-Equal (Invoke-With HudShownText 1) "$([string][char]0x25A0 * 2)$([string][char]0x25A1) 2 / 3" 'gauge follows the variable'
$null = Invoke-With StepScene 5
Assert-Equal (Get-LastLog) 'Main|GameOver' 'GameOver logged'
Assert-Equal (Get-Actor Lamp DestroyedAt) 10 'switching it off and on does not cancel the Destroy'
Assert-Equal "$(Invoke-With HasActor 'Lamp')|$(Invoke-With HasActor 'Wick')" 'False|False' 'a destroyed parent hides its child'
Assert-Equal (Get-Message) "ゲームオーバー`nEnter：やり直す" 'game over message'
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
    @{ rules = @(,@('R','Main',1,'OnStart','','PlaySE','Beep','','','')); cell = 'H6'; case = 'PlaySE of an unknown sound' }
    @{ rules = @(,@('R','Main',1,'OnTurn','','Win','','','','')); cell = 'E6'; case = 'OnTurn in a Realtime scene' }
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

# --- Stage 5: audio, dialogue, Turn mode and scene changes --------------------------------------
$null = Invoke-With SetManualClock $true
$null = Invoke-Macro ClearInjectedActions
$bindTable = $wb.Sheets.Item('Input').ListObjects.Item('Bindings')
$audioTable = $wb.Sheets.Item('Assets').ListObjects.Item('Audio')
$lineTable = $ui.ListObjects.Item('Dialogues')
$choiceTable = $ui.ListObjects.Item('Choices')
$defaultBindings = @(
    @('Main','MoveLeft','Left'), @('Main','MoveLeft','A'), @('Main','MoveRight','Right'), @('Main','MoveRight','D')
    @('Main','MoveUp','Up'), @('Main','MoveUp','W'), @('Main','MoveDown','Down'), @('Main','MoveDown','S')
    @('Main','Jump','Space'), @('Main','Fire','Z'), @('Main','Confirm','Enter')
)
$townBindings = @(
    @('Town','MoveLeft','Left'), @('Town','MoveRight','Right'), @('Town','MoveUp','Up'), @('Town','MoveDown','Down')
    @('Town','Confirm','Enter'), @('Town','Wait','Space')
)
$otherBindings = @(@('Field','Confirm','Enter'), @('Field','Fire','Z'), @('Band','Fire','Z'), @('Band','Confirm','Enter'))
function Press([string]$action) {
    Set-Held @($action)
    $null = Invoke-With StepScene 1
    $null = Invoke-Macro ClearInjectedActions
    $null = Invoke-With StepScene 1
}
function Get-Pos([string]$id) { "$(Get-Actor $id X)|$(Get-Actor $id Y)" }
function Get-Dialogue { Invoke-Macro DialogueShown }
function Get-Scene { Invoke-Macro CurrentScene }
function Get-Flag([string]$name) { Invoke-With FlagValue $name }
# A mono 16-bit PCM tone. The tables set Volume 0, so nothing is heard during the tests.
function Write-Wav([string]$path,[int]$ms) {
    $rate = 22050
    $n = [int]($rate * $ms / 1000)
    $w = New-Object IO.BinaryWriter ([IO.File]::Create($path))
    $w.Write([Text.Encoding]::ASCII.GetBytes('RIFF')); $w.Write([int](36 + $n * 2)); $w.Write([Text.Encoding]::ASCII.GetBytes('WAVEfmt '))
    $w.Write([int]16); $w.Write([int16]1); $w.Write([int16]1); $w.Write([int]$rate); $w.Write([int]($rate * 2)); $w.Write([int16]2); $w.Write([int16]16)
    $w.Write([Text.Encoding]::ASCII.GetBytes('data')); $w.Write([int]($n * 2))
    for ($i = 0; $i -lt $n; $i++) { $w.Write([int16]([Math]::Sin($i * 2 * [Math]::PI * 440 / $rate) * 2000)) }
    $w.Close()
}

# Three scenes in one workbook: a Turn town with a map, a Realtime field and a Realtime
# scene with sound.
$townRow = $sceneTable.ListRows.Add()
$townRow.Range.Value2 = @('Town','Turn',10,6,10,6,'Fixed','',0,20,5,3,'',$false,22,24,28)
$fieldRow = $sceneTable.ListRows.Add()
# The field steps every 25 ms, the others every 20 ms.
$fieldRow.Range.Value2 = @('Field','Realtime',10,6,10,6,'Fixed','',0,25,5,4,'',$false,22,24,28)
$bandRow = $sceneTable.ListRows.Add()
$bandRow.Range.Value2 = @('Band','Realtime',10,6,10,6,'Fixed','',0,20,5,5,'Song',$true,22,24,28)
$hopRow = $sceneTable.ListRows.Add()
$hopRow.Range.Value2 = @('Hop','Realtime',10,6,10,6,'Fixed','',0,20,5,6,'',$false,22,24,28)
$townMap = $wb.Worksheets.Add([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
$townMap.Name = 'Map_Town'
for ($c = 1; $c -le 10; $c++) { $townMap.Cells.Item(1, $c).Value2 = 'X{0:00}' -f $c }
$townTable = $townMap.ListObjects.Add(1, $townMap.Range($townMap.Cells.Item(1,1), $townMap.Cells.Item(7,10)), $null, 1)
$townTable.Name = 'Map_Town'
# Walls all round: rows 1 and 6, columns 1 and 10.
for ($c = 1; $c -le 10; $c++) { $townMap.Cells.Item(2, $c).Value2 = '#'; $townMap.Cells.Item(7, $c).Value2 = '#' }
for ($r = 2; $r -le 7; $r++) { $townMap.Cells.Item($r, 1).Value2 = '#'; $townMap.Cells.Item($r, 10).Value2 = '#' }
Set-TableRows $tileTable @(,@('#','壁',$true,'Wall',''))
$soundDir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
$null = New-Item -ItemType Directory $soundDir
Write-Wav (Join-Path $soundDir 'song.wav') 5000
Write-Wav (Join-Path $soundDir 'short.wav') 300
Write-Wav (Join-Path $soundDir 'hit.wav') 5000
Write-Wav (Join-Path $soundDir 'ping.wav') 5000
$audioRows = @(
    ,@('Song','BGM',(Join-Path $soundDir 'song.wav'),0,$true)
    ,@('Short','BGM',(Join-Path $soundDir 'short.wav'),0,$true)
    ,@('Hit','SE',(Join-Path $soundDir 'hit.wav'),0,$false)
    ,@('Ping','SE',(Join-Path $soundDir 'ping.wav'),0,$false)
)
Set-TableRows $audioTable $audioRows
Set-TableRows $lineTable @(
    @('Hello','Guide','こんにちは','Ask'), @('Ask','Guide','扉を開けますか？',''), @('Sorry','Guide','残念',''), @('Thanks','Guide','ありがとう','')
    ,@('Farewell','Guide','またね','')
)
# Both choices go on to Sorry; the OnChoice of Yes opens Thanks instead.
Set-TableRows $choiceTable @(@('Ask',1,'Yes','はい','Sorry'), @('Ask',2,'No','いいえ','Sorry'))
Set-TableRows $bindTable ($defaultBindings + $townBindings + $otherBindings)
function Set-Stage5World {
    Set-TableRows $objectTable @(
        ,@('Hero','Town','','','',$true,'Player',2,2,1)
        ,@('Npc','Town','','','',$true,'NPC',6,4,0)
        ,@('Door','Town','','','',$true,'Door',5,5,0)
        ,@('Pad','Town','','','',$true,'Pad',2,3,0)
        ,@('Mover','Field','','','',$true,'',2,2,0)
    )
    Set-TableRows $overrideTable @(
        @('Hero','Body','Type','Kinematic'), @('Hero','Controller','Type','GridTurn'), @('Hero','Sprite','SpriteID','Box')
        @('Npc','Body','Type','Static'), @('Npc','Sprite','SpriteID','Wall')
        @('Door','Body','Type','Trigger'), @('Pad','Body','Type','Trigger')
        @('Mover','Body','Type','Kinematic'), @('Mover','Body','VX',2), @('Mover','Sprite','SpriteID','Box')
    )
    Set-TableRows $varTable @(
        @('Turns','Number',0,'Scene'), @('Rang','Number',0,'Scene'), @('Gold','Number',0,'Game'), @('Mood','Text','calm','Game')
        ,@('Bounced','Number',0,'Scene')
    )
    # Six HUD slots on a 6-row view: the dialogue box must start below them.
    Set-TableRows $hudTable @(1..6 | ForEach-Object { ,@('Town',$_,"G$_",'Gold','') })
    Set-TableRows $rulesTable @(
        ,@('Start','Town',1,'OnStart','','SetTimer','Ring',3,'','')
        ,@('Count','Town',1,'OnTurn','','AddVariable','Turns',1,'','')
        ,@('Ring','Town',1,'OnTimer','','SetVariable','Rang',1,'','')
        ,@('Talk','Town',1,'OnInteract','NPC','ShowDialogue','','Hello','','')
        ,@('Pick','Town',1,'OnChoice','','SetFlag','DoorOpen','','','')
        ,@('Pick','Town',2,'OnChoice','','AddVariable','Gold',5,'','')
        ,@('Pick','Town',3,'OnChoice','','SetVariable','Mood','happy','','')
        ,@('Pick','Town',4,'OnChoice','','ShowDialogue','','Thanks','','')
        ,@('Leave','Town',1,'OnTriggerEnter','Door','LoadScene','Field','','','')
        ,@('Back','Town',1,'OnTriggerEnter','Pad','MoveTo','Other','',2,2)
        ,@('Back','Town',2,'OnTriggerEnter','Pad','AddVariable','Bounced',1,'','')
        ,@('Tip','Field',1,'OnStart','','AddVariable','Gold',1,'','')
        ,@('Drop','Field',1,'OnActionDown','','ClearFlag','DoorOpen','','','')
        ,@('Bye','Field',1,'OnActionDown','','ShowDialogue','','Farewell','','')
        ,@('Bye','Field',2,'OnActionDown','','LoadScene','Town','','','')
        ,@('Boot','Band',1,'OnStart','','PlaySE','Hit','','','')
        ,@('Boot','Band',2,'OnStart','','PlaySE','Ping','','','')
        ,@('End','Band',1,'OnActionDown','','Win','','','','')
        ,@('Again','Band',1,'OnActionDown','','LoadScene','Band','','','')
        ,@('HopGo','Hop',1,'OnStart','','SetTimer','Go',100,'','')
        ,@('HopOn','Hop',1,'OnTimer','','LoadScene','Field','','','')
    )
    Set-TableRows $condTable @(
        @('Ring','Timer','EQ','Ring'), @('Pick','Choice','EQ','Yes'), @('Leave','Flag.DoorOpen','EQ',$true)
        @('Bye','Action','EQ','Confirm'), @('End','Action','EQ','Fire'), @('Again','Action','EQ','Confirm'), @('Drop','Action','EQ','Fire')
    )
}
Set-Stage5World
Assert-Valid 'シーン 5 ・オブジェクト 5 ・ルール 15' 'stage 5 project validates'

# Turn: one cell a press; held, the move repeats after 300 ms, then every 150 ms.
$null = Invoke-With PlayScene 'Town'
Assert-Equal "$(Get-Scene)|$(Get-Var Turns)|$(Get-Dialogue)" 'Town|0|' 'town starts'
Set-Held @('MoveRight')
$null = Invoke-With StepScene 1
Assert-Equal "$(Get-Pos Hero)|$(Get-Var Turns)" '3|2|1' 'one cell on the press'
$null = Invoke-With StepScene 14
Assert-Equal (Get-Pos Hero) '3|2' 'no repeat before 300 ms'
$null = Invoke-With StepScene 1
Assert-Equal "$(Get-Pos Hero)|$(Get-Var Turns)|$(Get-Var Rang)" '4|2|2|0' 'first repeat at 300 ms'
$null = Invoke-With StepScene 7
Assert-Equal (Get-Pos Hero) '4|2' 'no repeat within 150 ms'
$null = Invoke-With StepScene 1
Assert-Equal "$(Get-Pos Hero)|$(Get-Var Turns)|$(Get-Var Rang)" '5|2|3|1' 'second repeat; the 3-turn timer rang on the third turn'
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 1
Press MoveUp
Assert-Equal "$(Get-Pos Hero)|$(Get-Var Turns)" '5|2|3' 'a wall tile blocks and takes no turn'
Press Wait
Assert-Equal "$(Get-Pos Hero)|$(Get-Var Turns)" '5|2|4' 'Wait takes a turn'
Press MoveDown
Press MoveDown
Press MoveDown
Assert-Equal "$(Get-Pos Hero)|$(Get-Var Turns)|$(Get-Scene)" '5|5|7|Town' 'on the door without the flag'
Press MoveUp
# Walking into the NPC talks to it.
Press MoveRight
Assert-Equal "$(Get-Pos Hero)|$(Get-Var Turns)" '5|4|8' 'bumping takes no turn'
Assert-Equal (Get-Dialogue) 'Guide|こんにちは  ▼' 'dialogue opens'
Press MoveLeft
Assert-Equal "$(Get-Pos Hero)|$(Get-Dialogue)" '5|4|Guide|こんにちは  ▼' 'the world waits for the dialogue'
Press Confirm
Assert-Equal (Get-Dialogue) 'Guide|扉を開けますか？|▶ はい|    いいえ' 'next line with choices'
Press MoveDown
Assert-Equal (Get-Dialogue) 'Guide|扉を開けますか？|    はい|▶ いいえ' 'cursor down'
Press MoveDown
Assert-Equal (Get-Dialogue) 'Guide|扉を開けますか？|    はい|▶ いいえ' 'cursor stops at the end'
Press MoveUp
Assert-Equal (Get-Dialogue) 'Guide|扉を開けますか？|▶ はい|    いいえ' 'cursor up'
Press MoveDown
Press Confirm
Assert-Equal "$(Get-Dialogue)|$(Get-Flag DoorOpen)|$(Get-Var Gold)" 'Guide|残念  ▼|False|0' 'No goes on to its NextID without the flag'
# A move held through the dialogue does not repeat once it closes, until it is released.
Set-Held @('MoveLeft')
$null = Invoke-With StepScene 20
Set-Held @('MoveLeft','Confirm')
$null = Invoke-With StepScene 1
Assert-Equal (Get-Dialogue) '' 'dialogue closed'
$null = Invoke-With StepScene 20
Assert-Equal (Get-Pos Hero) '5|4' 'a move held through the dialogue does not repeat'
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 1
Assert-Equal "$(Invoke-With HudShownText 1)|$(Invoke-With HudShownText 6)" '0|0' 'the dialogue box leaves the HUD alone'
Press MoveRight
Press Confirm
Press Confirm
Assert-Equal "$(Get-Dialogue)|$(Get-Flag DoorOpen)|$(Get-Var Gold)|$(Get-Var Mood)" 'Guide|ありがとう  ▼|True|5|happy' 'OnChoice of Yes replaces the NextID line'
Press Confirm
# Stepping onto the door again moves to the Realtime field.
Press MoveDown
Assert-Equal (Get-Scene) 'Field' 'door leads to the field'
Assert-Equal (Get-LastLog) 'Town|LoadScene' 'town run logged'
Assert-Equal "$(Get-Var Gold)|$(Get-Var Mood)|$(Get-Var Turns)|$(Get-Flag DoorOpen)" '6|happy|0|True' 'Game scope and flags carry over, Scene scope restarts'
Assert-Equal $game.Range('B1').Text 'Field' 'field drawn'
Press Fire
Assert-Equal (Get-Flag DoorOpen) 'False' 'flag cleared in the field'
$null = Invoke-Macro Retry
Assert-Equal "$(Get-LastLog)|$(Get-Var Gold)|$(Get-Flag DoorOpen)" 'Field|Retry|6|True' 'Retry returns to how the field was entered'
$null = Invoke-With StepScene 5
if ([double](Get-Actor Mover X) -le 2) { throw 'mover did not move' }
# A dialogue in a Realtime scene stops the world; the LoadScene of the same rule waits for it.
Press Confirm
Assert-Equal "$(Get-Dialogue)|$(Get-Scene)" 'Guide|またね  ▼|Field' 'farewell open, scene change waits'
$frozen = Get-Actor Mover X
$null = Invoke-With StepScene 10
Assert-Equal (Get-Actor Mover X) $frozen 'the field waits for the dialogue'
Press Confirm
Assert-Equal "$(Get-Scene)|$(Get-Pos Hero)|$(Get-Var Gold)|$(Get-Var Turns)|$(Get-Flag DoorOpen)" 'Town|2|2|6|0|True' 'back in town after the dialogue'
$null = Invoke-Macro StopGame
# Play from Home starts a fresh game, whichever scene it starts.
$null = Invoke-With PlayScene 'Field'
Assert-Equal "$(Get-Var Gold)|$(Get-Var Mood)|$(Get-Flag DoorOpen)" '1|calm|False' 'fresh field'
$null = Invoke-Macro StopGame
$null = Invoke-With PlayScene 'Town'
Assert-Equal "$(Get-Var Gold)|$(Get-Var Turns)|$(Get-Flag DoorOpen)|$(Get-Pos Hero)|$(Get-Dialogue)" '0|0|False|2|2|' 'fresh town'
# The pad sends the hero back with MoveTo; stepping on it again is a new enter.
Press MoveDown
Assert-Equal "$(Get-Pos Hero)|$(Get-Var Bounced)" '2|2|1' 'the pad sends the hero back'
Press MoveDown
Assert-Equal "$(Get-Pos Hero)|$(Get-Var Bounced)" '2|2|2' 'stepping on the pad again fires again'
$null = Invoke-Macro StopGame
# Under the real clock, a LoadScene inside the frame loop goes on in the next scene at its
# own step length.
$null = Invoke-With SetManualClock $false
Start-Budget 1500
$null = Invoke-With PlayScene 'Hop'
Wait-Clock 2500
Assert-Equal "$(Get-Scene)|$(Get-LastLog)" 'Field|Hop|LoadScene' 'timer moved on to the field'
$fieldSteps = [int](Invoke-Macro CurrentSteps)
if ($fieldSteps -lt 20) { throw "the field ran only $fieldSteps steps after the LoadScene" }
$null = Invoke-Macro StopGame
$null = Invoke-With SetManualClock $true

# Audio: the scene's BGM loops under ee_bgm, each SE has its own aliases (three voices, stage 9).
$null = Invoke-With PlayScene 'Band'
$seAliases = 'ee_bgm|ee_se_Hit|ee_se2_Hit|ee_se3_Hit|ee_se_Ping|ee_se2_Ping|ee_se3_Ping'
Assert-Equal (Invoke-Macro OpenAudioAliases) $seAliases 'aliases opened'
Assert-Equal (Invoke-Macro RememberedAudio) $seAliases 'aliases remembered'
Assert-Equal "$(Invoke-With AudioState ee_bgm)|$(Invoke-With AudioState ee_se_Hit)|$(Invoke-With AudioState ee_se_Ping)" 'playing|playing|playing' 'BGM and two SE at once'
Start-Sleep -Milliseconds 1000
$before = [int](Invoke-With2 AudioStatus ee_bgm position)
# A LoadScene into a scene with the same BGM keeps it playing. Confirm stays held across the
# change, so it does not count as pressed again in the new scene.
$loads = $log.ListRows.Count
Set-Held @('Confirm')
# The change ends the call: the new scene has not stepped yet.
$null = Invoke-With StepScene 5
Assert-Equal (Invoke-Macro CurrentSteps) 0 'StepScene stops at the scene change'
$null = Invoke-With StepScene 5
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 1
Assert-Equal "$(Get-LastLog)|$($log.ListRows.Count - $loads)" 'Band|LoadScene|1' 'one reload for one held press'
$after = [int](Invoke-With2 AudioStatus ee_bgm position)
if ($after -lt $before -or $before -lt 500) { throw "BGM restarted on LoadScene: $before -> $after ms" }
$null = Invoke-Macro PauseGame
Assert-Equal (Invoke-With AudioState ee_bgm) 'paused' 'BGM paused with the game'
$null = Invoke-Macro ResumeGame
Assert-Equal (Invoke-With AudioState ee_bgm) 'playing' 'BGM resumes'
$null = Invoke-Macro Retry
$again = [int](Invoke-With2 AudioStatus ee_bgm position)
if ($again -ge $after) { throw "Retry kept the BGM at $again ms" }
# Win ends the run in this step, so no second step follows.
Set-Held @('Fire')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
Assert-Equal (Get-LastLog) 'Band|Win' 'band wins'
Assert-Equal "$(Invoke-With AudioState ee_bgm)|$(Invoke-With AudioState ee_se_Hit)" '|playing' 'Win stops the BGM only'
$null = Invoke-Macro StopGame
Assert-Equal "$(Invoke-Macro OpenAudioAliases)|$(Invoke-Macro RememberedAudio)|$(Invoke-With AudioState ee_se_Hit)|$(Invoke-With AudioState ee_se_Ping)" '|||' 'Stop closes every alias'
# A missing file is skipped with a warning; the run goes on.
$audioTable.DataBodyRange.Cells.Item(4, 3).Value2 = (Join-Path $soundDir 'nope.wav')
$null = Invoke-With PlayScene 'Band'
if ($debug.Range('B4').Text -notlike '警告：音声を開けないので鳴らしません（Ping, *') { throw "missing SE warning: $($debug.Range('B4').Text)" }
Assert-Equal "$(Invoke-With AudioState ee_se_Ping)|$(Invoke-With AudioState ee_se_Hit)" '|playing' 'missing SE is silent'
$null = Invoke-With StepScene 3
$null = Invoke-Macro StopGame
Assert-Equal (Get-LastLog) 'Band|Stop' 'missing SE does not stop the run'
Set-TableRows $audioTable $audioRows
$audioTable.DataBodyRange.Cells.Item(1, 3).Value2 = (Join-Path $soundDir 'nope.wav')
$null = Invoke-With PlayScene 'Band'
if ($debug.Range('B4').Text -notlike '警告：音声を開けないので鳴らしません（Song, *') { throw "missing BGM warning: $($debug.Range('B4').Text)" }
$null = Invoke-With StepScene 3
$null = Invoke-Macro StopGame
Assert-Equal (Get-LastLog) 'Band|Stop' 'missing BGM does not stop the run'
Set-TableRows $audioTable $audioRows
# A 300 ms BGM with Loop is still playing after it would have ended.
$bandRow.Range.Cells.Item(1, 13).Value2 = 'Short'
$null = Invoke-With PlayScene 'Band'
Start-Sleep -Milliseconds 900
Assert-Equal (Invoke-With AudioState ee_bgm) 'playing' 'BGM loops'
$null = Invoke-Macro StopGame
# Without Loop it ends; entering the same scene again plays it from the top.
$audioTable.DataBodyRange.Cells.Item(2, 5).Value2 = $false
$null = Invoke-With PlayScene 'Band'
Start-Sleep -Milliseconds 900
Assert-Equal (Invoke-With AudioState ee_bgm) 'stopped' 'BGM without Loop ends'
Press Confirm
Assert-Equal "$(Get-LastLog)|$(Invoke-With AudioState ee_bgm)" 'Band|LoadScene|playing' 'the ended BGM plays again'
$null = Invoke-Macro StopGame
$audioTable.DataBodyRange.Cells.Item(2, 5).Value2 = $true
$bandRow.Range.Cells.Item(1, 14).Value2 = $false
$null = Invoke-With PlayScene 'Band'
Assert-Equal "$(Invoke-Macro OpenAudioAliases)|$(Invoke-With AudioState ee_bgm)" '|' 'AudioEnabled FALSE opens nothing'
$null = Invoke-Macro StopGame

# Turn, dialogue, scene change and audio rules are checked at load.
$audioLoop = @(,@('Hit','SE',(Join-Path $soundDir 'hit.wav'),0,$true))
$gridObject = @(@('Hero','Body','Type','Kinematic'), @('Hero','Controller','Type','GridTurn'))
foreach ($r in @(
    @{ rules = @(,@('R','Main',1,'OnInteract','NPC','Win','','','','')); sheet = 'Scripts'; cell = 'E6'; case = 'OnInteract in a Realtime scene' }
    @{ rules = @(,@('R','Town',1,'OnCollisionEnter','NPC','Win','','','','')); sheet = 'Scripts'; cell = 'E6'; case = 'OnCollisionEnter in a Turn scene' }
    @{ rules = @(,@('R','Town',1,'OnStart','Player','SetVelocity','Self','',1,'')); sheet = 'Scripts'; cell = 'G6'; case = 'SetVelocity in a Turn scene' }
    @{ rules = @(,@('R','Town',1,'OnStart','','ShowDialogue','','Farewell','','')); binds = ($defaultBindings + @(,@('Town','Wait','Space'))); sheet = 'Scripts'; cell = 'I6'; case = 'dialogue without Confirm' }
    @{ rules = @(,@('R','Field',1,'OnStart','','ShowDialogue','','Hello','','')); sheet = 'Scripts'; cell = 'I6'; case = 'choices without MoveUp and MoveDown' }
    @{ rules = @(,@('R','Town',1,'OnStart','','ShowDialogue','','Nope','','')); sheet = 'Scripts'; cell = 'I6'; case = 'unknown LineID' }
    @{ rules = @(,@('R','Main',1,'OnStart','','LoadScene','Nowhere','','','')); sheet = 'Scripts'; cell = 'H6'; case = 'LoadScene of an unknown scene' }
    @{ rules = @(,@('R','Main',1,'OnStart','','PlaySE','Song','','','')); sheet = 'Scripts'; cell = 'H6'; case = 'PlaySE of a BGM' }
    @{ rules = @(,@('R','Town',1,'OnChoice','NPC','Win','','','','')); sheet = 'Scripts'; cell = 'F6'; case = 'OnChoice with a Source' }
    @{ rules = @(,@('R','Town',1,'OnStart','','ShowDialogue','NPC','Farewell','','')); sheet = 'Scripts'; cell = 'H6'; case = 'ShowDialogue with a Target' }
    @{ rules = @(,@('R','Town',1,'OnStart','Player','MoveTo','Self','',2.5,3)); sheet = 'Scripts'; cell = 'J6'; case = 'MoveTo off the cell center in a Turn scene' }
    @{ rules = @(,@('R','Town',1,'OnStart','','SetTimer','T',1.5,'','')); sheet = 'Scripts'; cell = 'I6'; case = 'part of a turn in SetTimer' }
    @{ rules = @(,@('R','Town',1,'OnStart','','Spawn','Nope','',2,3.5)); sheet = 'Scripts'; cell = 'K6'; case = 'Spawn off the cell center in a Turn scene' }
    @{ rules = @(,@('R','Main',1,'OnStart','','StopBGM','Song','','','')); sheet = 'Scripts'; cell = 'H6'; case = 'StopBGM with a Target' }
    @{ rules = @(,@('R','Main',1,'OnStart','','Win','','','','')); conds = @(,@('R','Choice','EQ','Yes')); sheet = 'Scripts'; cell = 'N6'; case = 'Choice outside OnChoice' }
    @{ audio = $audioLoop; sheet = 'Assets'; cell = 'N6'; case = 'SE with Loop' }
    @{ objects = @(,@('Hero','Main','','','',$true,'',3,3,0)); overrides = $gridObject; sheet = 'Hierarchy'; cell = 'B6'; case = 'GridTurn in a Realtime scene' }
    @{ objects = @(,@('Hero','Town','','','',$true,'',3,3,0)); overrides = @(@('Hero','Body','Type','Dynamic'), @('Hero','Controller','Type','Platformer')); sheet = 'Hierarchy'; cell = 'B6'; case = 'Platformer in a Turn scene' }
    @{ objects = @(,@('Hero','Town','','','',$true,'',2.5,3,0)); overrides = $gridObject; sheet = 'Hierarchy'; cell = 'I6'; case = 'GridTurn off the cell center' }
    @{ objects = @(,@('Hero','Town','','','',$true,'',3,3,0)); overrides = ($gridObject + @(,@('Hero','Body','W',2))); sheet = 'Hierarchy'; cell = 'B6'; case = 'GridTurn wider than a cell' }
)) {
    Clear-Stage3
    Set-TableRows $bindTable ($defaultBindings + $townBindings + $otherBindings)
    Set-TableRows $audioTable $audioRows
    if ($r.binds) { Set-TableRows $bindTable $r.binds }
    if ($r.audio) { Set-TableRows $audioTable $r.audio }
    if ($r.rules) { Set-TableRows $rulesTable $r.rules }
    if ($r.conds) { Set-TableRows $condTable $r.conds }
    if ($r.objects) { Set-TableRows $objectTable $r.objects }
    if ($r.overrides) { Set-TableRows $overrideTable $r.overrides }
    Assert-Rejected $r.sheet $r.cell $r.case
}

# Leave the workbook as stage 4 left it.
Clear-Stage3
foreach ($t in @($audioTable,$lineTable,$choiceTable,$tileTable)) { Clear-TableRows $t }
Set-TableRows $bindTable $defaultBindings
$hopRow.Delete()
$bandRow.Delete()
$fieldRow.Delete()
$townRow.Delete()
$townMap.Delete()
Remove-Item -LiteralPath $soundDir -Recurse -Force
$null = Invoke-With SetManualClock $false
Assert-Valid 'シーン 1 ・オブジェクト 0 ・ルール 0' 'stage 5 rows removed'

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

# --- Stage 6: export and import, templates, Inspector and CopilotGuide --------------------------
# Templates and their sources sit next to the scripts folder of this checkout.
if (-not $scriptDir) { $scriptDir = $PSScriptRoot }
$templateDir = Join-Path (Split-Path $scriptDir) 'templates'
$ioDir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
$null = New-Item -ItemType Directory $ioDir
function Get-Status { $homeTab.Range('BE3').Text }
function Import-Book([string]$path) { $null = Invoke-With ImportProject $path; Get-Status }
function Assert-Imported([string]$path,$case) {
    $status = Import-Book $path
    if ($status -notlike '検証 OK    /    読み込みました（バックアップ：*') { throw "${case}: $status" }
}

# CopilotGuide: every table, every Schema property, every event and action, each described.
Assert-Equal (Invoke-Macro GuideGaps) '' 'every event and action has a line in the guide'
$guide = $wb.Sheets.Item('CopilotGuide').UsedRange.Value2
$guideCells = @{}
$guidePairs = @{}
for ($r = 1; $r -le $guide.GetLength(0); $r++) {
    # UsedRange may start at column A or B, so any two neighbouring cells count.
    for ($c = 1; $c -le $guide.GetLength(1); $c++) {
        if ($guide[$r,$c]) { $guideCells["$($guide[$r,$c])"] = $true }
        if ($c -lt $guide.GetLength(1)) { $guidePairs["$($guide[$r,$c])|$($guide[$r,($c + 1)])"] = $true }
    }
}
# A list is either written out or, when too long for that, a range of the Scripts sheet.
function Get-Choices($column) {
    $formula = $rulesTable.ListColumns.Item($column).DataBodyRange.Validation.Formula1
    if ($formula.StartsWith('=')) { return @($scripts.Range($formula.Substring(1)).Value2 | ForEach-Object { "$_" }) }
    @($formula -split ',')
}
$listed = @(Get-Choices Event) + @(Get-Choices Action)
Assert-Equal "$($listed.Count)" '72' 'every event and action has a drop-down entry'
$listed += 'SceneSettings','GameObjects','Types','Defaults','Schema','Overrides','Sprites','Audio','Tiles','Clips','Labels','HUD','Dialogues','Choices','Rules','Conditions','GameVariables','Bindings'
foreach ($name in $listed) { if (-not $guideCells.ContainsKey($name)) { throw "CopilotGuide does not list $name" } }
foreach ($row in $wb.Sheets.Item('Components').ListObjects.Item('Schema').DataBodyRange.Rows) {
    $pair = "$($row.Cells.Item(1,1).Value2)|$($row.Cells.Item(1,2).Value2)"
    if (-not $guidePairs.ContainsKey($pair)) { throw "CopilotGuide does not list $pair" }
}

# Templates: each imports, validates and plays to Win.
$null = Invoke-With SetManualClock $true
Assert-Imported (Join-Path $templateDir 'Breakout.xlsx') 'Breakout imports'
Assert-Equal (Get-Launchers) 'Launch_Breakout=▶ ブロック崩し/Breakout' 'Home shows the template scene'
$null = Invoke-With PlayScene 'Breakout'
$steps = Invoke-Run StepPilot @(20000, 'Paddle', 'Ball', '', '', 0)
Assert-Equal "$(Get-LastLog)|$(Get-Var Score)|$(Get-Var Lives)" 'Breakout|Win|300|3' "Breakout cleared in $steps steps"
Assert-Imported (Join-Path $templateDir 'Platformer.xlsx') 'Platformer imports'
$null = Invoke-With PlayScene 'Stage1'
# The sky has no sprite: it shows the scene's background, and only the ground and blocks are shapes.
$tileShapes = @($game.Shapes | Where-Object { $_.Name -like 'MapTile_*' }).Count
Assert-Equal "$tileShapes|$($game.Cells.Item(4,2).Interior.Color)" "48|$(Rgb 120 180 230)" 'Platformer draws no shapes for the sky'
$arrows = "$([char]0x2190) $([char]0x2192) $([char]0x2191) $([char]0x2193)"
Assert-Equal (Invoke-With ControlsText 'Stage1') "$arrows,移動|Space,ジャンプ|Enter,決定|Esc,一時停止" 'the keys beside the view'
Set-Held @('MoveRight')
$null = Invoke-With StepScene 70
$floorTile = Get-Shape 'MapTile_12_15'
$oldLeft = $floorTile.Left
$oldCamera = [double](Invoke-With CameraValue Left)
$null = Invoke-With StepScene 1
$dx = [double](Invoke-With CameraValue Left) - $oldCamera
$unit = ($game.Cells.Item(4,26).Left - $game.Cells.Item(4,2).Left) / 24
if ($dx -le 0 -or $dx -ge 1 -or [Math]::Abs($oldLeft - $floorTile.Left - $dx * $unit) -gt 0.1) {
    throw "Platformer floor did not follow the fractional camera step $dx"
}
$edgeTile = Get-Shape 'MapTile_1_15'
$crop = $edgeTile.PictureFormat.Crop
if (!$edgeTile.Visible -or $edgeTile.Width -ge $unit -or [Math]::Abs($crop.PictureWidth - $unit) -gt 0.1 -or $crop.PictureOffsetX -ge 0) {
    throw 'Platformer edge should crop the floor picture at its original scale'
}
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-Macro StopGame
$null = Invoke-With PlayScene 'Stage1'
$steps = Invoke-Run StepRunner @(3000, 'Hero', 'Enemy')
Assert-Equal "$(Get-LastLog)|$(Get-Var Life)" 'Stage1|Win|3' "Platformer cleared in $steps steps"
if ([int](Get-Var Coins) -lt 3) { throw "Platformer picked up only $(Get-Var Coins) coins" }
# The runner may jump every slime; dropped onto the first one, the hero stomps it.
$heroRow = $objectTable.DataBodyRange.Rows.Item(1)
Assert-Equal $heroRow.Cells.Item(1,1).Text 'Hero' 'the hero is the first object'
$heroRow.Cells.Item(1,8).Value2 = 25
$heroRow.Cells.Item(1,9).Value2 = 12.5
$null = Invoke-With PlayScene 'Stage1'
$null = Invoke-With StepScene 30
Assert-Equal "$(Get-Actor Slime1 Alive)|$(Get-Var Life)" 'False|3' 'the hero stomps a slime from above'
$null = Invoke-Macro StopGame
Assert-Imported (Join-Path $templateDir 'TopDownShooter.xlsx') 'TopDownShooter imports'
$null = Invoke-With PlayScene 'Shooter'
# The records of Breakout and Platformer, played above, belong to those games.
Assert-Equal (Invoke-With HudShownText 3) '0' 'TopDownShooter starts without another template''s record'
$steps = Invoke-Run StepPilot @(12000, 'Ship', 'Enemy', '', 'Fire', 6)
Assert-Equal "$(Get-LastLog)|$(Get-Var Score)" 'Shooter|Win|1000' "TopDownShooter cleared in $steps steps"
$records = @{}
foreach ($row in $wb.Sheets.Item('SaveData').ListObjects.Item('Saves').DataBodyRange.Rows) {
    if ($row.Cells.Item(1,2).Text -eq 'Persistent') { $records[$row.Cells.Item(1,3).Text] = $row.Cells.Item(1,4).Value2 }
}
Assert-Equal "$($records['BreakoutBest'])|$($records['ShooterBest'])" '300|1000' 'each template keeps its own record'
if ($records['PlatformerBest'] -lt 3 -or $records['PlatformerBest'] -ge 300) { throw "Platformer's record is $($records['PlatformerBest'])" }
Assert-Imported (Join-Path $templateDir 'DungeonRPG.xlsx') 'DungeonRPG imports'
$null = Invoke-With PlayScene 'Town'
# The door is locked until the elder hands over the key.
foreach ($a in 'MoveRight','MoveRight','MoveRight','MoveRight','MoveRight','MoveRight','MoveRight','MoveRight','MoveRight') { Press $a }
Assert-Equal "$(Get-Pos Hero)|$(Get-Dialogue)" '12|5||扉には鍵がかかっている。  ▼' 'the door is locked'
Press Confirm
foreach ($a in 'MoveLeft','MoveLeft','MoveLeft','MoveLeft','MoveLeft','MoveLeft','MoveUp','MoveUp') { Press $a }
Assert-Equal (Get-Dialogue) '長老|よく来たな。洞くつの奥に宝箱があるそうじゃ。  ▼' 'the elder talks'
Press Confirm
Assert-Equal (Get-Dialogue) '長老|扉の鍵を持っていくかね？|▶ はい|    いいえ' 'the elder offers the key'
Press Confirm
Assert-Equal "$(Get-Dialogue)|$(Get-Flag HasKey)" '長老|気をつけてな。扉は右の壁にある。  ▼|True' 'key taken'
Press Confirm
foreach ($a in 'MoveDown','MoveRight','MoveRight','MoveRight','MoveRight','MoveRight','MoveRight') { Press $a }
Assert-Equal "$(Get-Scene)|$(Get-Dialogue)" 'Cave||洞くつに入った。スライムに体当たりすると倒せる。  ▼' 'into the cave'
# The cave fades in from black (stage 9), under its dialogue too.
$level = [double](Invoke-Macro CurrentFade)
if ($level -le 0 -or $level -gt 1) { throw "the cave should be dark or fading in: $level" }
$null = Invoke-With StepScene 30
Assert-Equal (Invoke-Macro CurrentFade) '0' 'the cave lit while the dialogue is open'
Press Confirm
# Walk the shortest way to the chest; a slime in the way is beaten by walking into it.
$cave = @((& (Join-Path $scriptDir 'templates/DungeonRPG.ps1')).Maps.Cave)
$from = @{}
$queue = New-Object Collections.Queue
$queue.Enqueue('2,2')
$from['2,2'] = ''
while ($queue.Count) {
    $at = $queue.Dequeue()
    if ($at -eq '13,9') { break }
    $x, $y = $at -split ',' | ForEach-Object { [int]$_ }
    foreach ($step in @(@(1,0,'MoveRight'), @(-1,0,'MoveLeft'), @(0,1,'MoveDown'), @(0,-1,'MoveUp'))) {
        $next = "$($x + $step[0]),$($y + $step[1])"
        if ($cave[$y + $step[1] - 1][$x + $step[0] - 1] -ne '#' -and -not $from.ContainsKey($next)) {
            $from[$next] = "$at|$($step[2])"
            $queue.Enqueue($next)
        }
    }
}
$moves = @()
for ($at = '13,9'; $from[$at]; $at = ($from[$at] -split '\|')[0]) { $moves = @(($from[$at] -split '\|')[1]) + $moves }
foreach ($a in $moves) {
    $before = Get-Pos CaveHero
    Press $a
    if ((Get-LastLog) -eq 'Cave|Win') { break }
    if ((Get-Pos CaveHero) -eq $before) { Press $a }
}
Assert-Equal "$(Get-LastLog)|$(Get-Var EXP)|$(Get-Var Level)" 'Cave|Win|10|3' 'DungeonRPG cleared, beating both slimes; Level from the Functions sheet'

# Inspector on the dungeon: effective values and where they come from.
$inspector = $wb.Sheets.Item('Inspector')
function Get-InspectorRow([string]$component,[string]$property) {
    for ($r = 8; $inspector.Cells.Item($r, 2).Text; $r++) {
        if ($inspector.Cells.Item($r, 2).Text -eq $component -and $inspector.Cells.Item($r, 3).Text -eq $property) { return $r }
    }
    throw "Inspector has no row $component.$property"
}
function Get-Inspected([string]$component,[string]$property) {
    $r = Get-InspectorRow $component $property
    "$($inspector.Cells.Item($r, 4).Text)|$($inspector.Cells.Item($r, 5).Text)|$($inspector.Cells.Item($r, 6).Text)"
}
$null = Invoke-With ShowInspector 'Elder'
Assert-Equal "$(Get-Inspected Body Type)/$(Get-Inspected Body W)/$(Get-Inspected Health HP)" 'Kinematic|Prefab Elder|/1|Schema|/|部品なし|' 'Inspector shows values and sources'
$inspector.Cells.Item((Get-InspectorRow Body W), 6).Value2 = 0.8
$null = Invoke-Macro ApplyInspector
Assert-Equal (Get-Inspected Body W) '0.8|上書き|0.8' 'override applied'
if ((Get-Status) -notlike '検証 OK*') { throw "override left the project invalid: $(Get-Status)" }
Assert-Equal (Invoke-With2 EffectiveValue 'Elder' 'Body.W') '0.8' 'override reaches the loaded definitions'
$inspector.Cells.Item((Get-InspectorRow Body W), 6).Value2 = $null
$null = Invoke-Macro ApplyInspector
Assert-Equal (Get-Inspected Body W) '1|Schema|' 'removing the override returns to the Schema value'
Assert-Equal "$($overrideTable.ListRows.Count)|$($overrideTable.DataBodyRange.Cells.Item(1,1).Text)" '1|' 'Overrides row removed'
$inspector.Cells.Item((Get-InspectorRow Body W), 6).Value2 = -5
$null = Invoke-Macro ApplyInspector
if ((Get-Status) -notlike 'Components!*') { throw "a bad override was not rejected: $(Get-Status)" }
$inspector.Activate()
$inspector.Cells.Item((Get-InspectorRow Body W), 6).Value2 = $null
$null = Invoke-Macro ApplyInspector
Assert-Equal (Get-Inspected Body W) '1|Schema|' 'bad override removed again'
# An override with no value stays when other rows are applied.
$null = Invoke-With ShowInspector 'Hero'
$inspector.Cells.Item((Get-InspectorRow Controller TargetTag), 6).Value2 = '（空欄）'
$null = Invoke-Macro ApplyInspector
$null = Invoke-Macro ApplyInspector
Assert-Equal "$(Get-Inspected Controller TargetTag)|$($overrideTable.ListRows.Count)|$($overrideTable.DataBodyRange.Cells.Item(1,1).Text)|$($overrideTable.DataBodyRange.Cells.Item(1,4).Text)" '|上書き|（空欄）|1|Hero|' 'an empty override is kept'
# The table belongs to the object shown: another ID in C4 is refused until it is shown.
$inspector.Range('C4').Value2 = 'Elder'
$inspector.Cells.Item((Get-InspectorRow Controller TargetTag), 6).Value2 = $null
$null = Invoke-Macro ApplyInspector
if ((Get-Status) -notlike '*Elder は表示中の個体と違います*') { throw "an unshown object was edited: $(Get-Status)" }
Assert-Equal "$($overrideTable.ListRows.Count)|$($overrideTable.DataBodyRange.Cells.Item(1,1).Text)" '1|Hero' 'the refused edit changes nothing'
# With two objects overridden, removing one leaves the other.
$null = Invoke-With ShowInspector 'Elder'
$inspector.Cells.Item((Get-InspectorRow Body W), 6).Value2 = 0.9
$null = Invoke-Macro ApplyInspector
Assert-Equal "$($overrideTable.ListRows.Count)|$(Get-Inspected Body W)" '2|0.9|上書き|0.9' 'a second object overridden'
$null = Invoke-With ShowInspector 'Hero'
$inspector.Cells.Item((Get-InspectorRow Controller TargetTag), 6).Value2 = $null
$null = Invoke-Macro ApplyInspector
Assert-Equal "$($overrideTable.ListRows.Count)|$($overrideTable.DataBodyRange.Cells.Item(1,1).Text)|$($overrideTable.DataBodyRange.Cells.Item(1,3).Text)" '1|Elder|W' 'the other override stays'
$null = Invoke-With ShowInspector 'Elder'
$inspector.Cells.Item((Get-InspectorRow Body W), 6).Value2 = $null
$null = Invoke-Macro ApplyInspector
Assert-Equal "$($overrideTable.ListRows.Count)|$($overrideTable.DataBodyRange.Cells.Item(1,1).Text)|$(Get-Inspected Body W)" '1||1|Schema|' 'every override removed'

# Export: no macros, no shapes, the definition sheets, the maps and CopilotGuide.
$exportPath = Join-Path $ioDir 'project.xlsx'
$null = Invoke-With ExportProject $exportPath
if ((Get-Status) -notlike '書き出しました：*') { throw "export failed: $(Get-Status)" }
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::OpenRead($exportPath)
$parts = @($zip.Entries | ForEach-Object { $_.FullName })
$zip.Dispose()
if ($parts -contains 'xl/vbaProject.bin') { throw 'the export carries a VBA project' }
# The export is read and edited in an Excel of its own: references to a workbook opened and
# closed from here kept the engine's Excel from shutting down cleanly.
$editor = New-Object -ComObject Excel.Application
$editor.DisplayAlerts = $false
$exported = $editor.Workbooks.Open($exportPath)
try {
    $names = @($exported.Worksheets | ForEach-Object { $_.Name } | Sort-Object) -join ','
    Assert-Equal $names 'Animation,Assets,Components,CopilotGuide,Functions,Hierarchy,Input,Map_Cave,Map_Town,Prefabs,Scripts,Settings,UI,Variables' 'exported sheets'
    $shapes = @()
    foreach ($sheet in $exported.Worksheets) { foreach ($shape in $sheet.Shapes) { $shapes += "$($sheet.Name)!$($shape.Name)" } }
    Assert-Equal "$($shapes -join ',')|$($exported.HasVBProject)" '|False' 'no shapes and no macros'
    # Edited outside: a title, a new slime, text that looks like a number or a formula.
    $exported.Sheets.Item('UI').ListObjects.Item('Labels').DataBodyRange.Cells.Item(1, 2).Value2 = 'まち'
    $lines = $exported.Sheets.Item('UI').ListObjects.Item('Dialogues').DataBodyRange
    foreach ($edit in @(@(1,'001'), @(5,'=x'))) {
        $lines.Cells.Item($edit[0], 3).NumberFormat = '@'
        # Cast: an array element can reach COM wrapped, and arrive as an empty value.
        $lines.Cells.Item([int]$edit[0], 3).Value2 = [string]$edit[1]
    }
    $added = $exported.Sheets.Item('Hierarchy').ListObjects.Item('GameObjects').ListRows.Add().Range
    $added.Value2 = @('Slime3','Cave','','','Slime',$true,'',6,6,4)
    $exported.Save()
} finally { $exported.Close($false); $exported = $null }
$hashBefore = Invoke-Macro DefinitionHash
Assert-Imported $exportPath 'edited export imports'
Assert-Equal "$($inspector.Range('B6').Text)|$($inspector.Range('B7').Text)" '|' 'an import clears the Inspector'
$backup = [regex]::Match((Get-Status), 'バックアップ：(.+?\.xlsx)').Groups[1].Value
if (-not (Test-Path -LiteralPath $backup)) { throw "no backup at $backup" }
Assert-Equal "$($ui.ListObjects.Item('Labels').DataBodyRange.Cells.Item(1,2).Text)|$($objectTable.ListRows.Count)" 'まち|8' 'edits arrive'
$lineCells = $ui.ListObjects.Item('Dialogues').DataBodyRange
Assert-Equal "$($lineCells.Cells.Item(1,3).Value2)|$($lineCells.Cells.Item(5,3).Value2)|$($lineCells.Cells.Item(5,3).HasFormula)" '001|=x|False' 'text stays text'
Assert-Equal (Invoke-Macro ProjectSummary) 'シーン 2 ・オブジェクト 8 ・ルール 20' 'the edited project is loaded'
# The backup restores the project as it was.
Assert-Imported $backup 'backup imports'
Assert-Equal (Invoke-Macro DefinitionHash) $hashBefore 'the backup holds the project as it was'

# Broken workbooks are refused and change nothing.
$hashBefore = Invoke-Macro DefinitionHash
function Write-Broken([string]$name,[scriptblock]$break) {
    $copy = $editor.Workbooks.Open($exportPath)
    try { & $break $copy; $copy.SaveAs((Join-Path $ioDir $name), 51) } finally { $copy.Close($false); $copy = $null }
    Join-Path $ioDir $name
}
$broken = @(
    @{ path = (Write-Broken 'no-table.xlsx' { param($b) $b.Sheets.Item('Scripts').ListObjects.Item('Rules').Unlist() }); expect = 'エラー 読み込むブックの Scripts シートに Rules テーブルがありません'; case = 'missing table' }
    @{ path = (Write-Broken 'header.xlsx' { param($b) $b.Sheets.Item('Hierarchy').ListObjects.Item('GameObjects').HeaderRowRange.Cells.Item(1,7).Value2 = 'Tags' }); expect = 'エラー 読み込むブックの Hierarchy!H5 列名を Tag に戻してください'; case = 'renamed header' }
    @{ path = (Write-Broken 'formula.xlsx' { param($b) $cell = $b.Sheets.Item('UI').ListObjects.Item('Labels').DataBodyRange.Cells.Item(1,2); $null = $cell.ClearFormats(); $cell.Formula = '="a"&"b"' }); expect = 'エラー 読み込むブックの UI!C6 数式は使えません。値を入力してください'; case = 'formula' }
    @{ path = (Write-Broken 'reference.xlsx' { param($b) $b.Sheets.Item('Hierarchy').ListObjects.Item('GameObjects').DataBodyRange.Cells.Item(1,2).Value2 = 'Nowhere' }); expect = 'エラー 読み込むブックの Hierarchy!C6 *'; case = 'unknown scene' }
)
$editor.Quit()
$null = [Runtime.InteropServices.Marshal]::FinalReleaseComObject($editor)
$editor = $null
[GC]::Collect()
[GC]::WaitForPendingFinalizers()
$notBook = Join-Path $ioDir 'text.xlsx'
Set-Content -LiteralPath $notBook -Value 'not a workbook'
$broken += @{ path = $notBook; expect = 'エラー Excel のブックとして開けません*'; case = 'not a workbook' }
$broken += @{ path = (Join-Path $ioDir 'missing.xlsx'); expect = 'エラー ファイルがありません*'; case = 'missing file' }
$broken += @{ path = (Join-Path $ioDir 'macro.xlsm'); expect = 'エラー 読み込めるのは .xlsx のファイルだけです*'; case = 'not xlsx' }
foreach ($b in $broken) {
    $status = Import-Book $b.path
    if ($status -notlike $b.expect) { throw "$($b.case): $status" }
    Assert-Equal "$($excel.Workbooks.Count)|$($excel.ActiveWorkbook.Name)" "1|$($wb.Name)" "$($b.case) closes the source"
    Assert-Equal (Invoke-Macro DefinitionHash) $hashBefore "$($b.case) leaves the definitions"
}
# A Map_ sheet that is not the engine's is not replaced.
$stray = $wb.Worksheets.Add()
$stray.Name = 'Map_Stage1'
$stray.Range('A1').Value2 = 'notes'
$status = Import-Book (Join-Path $templateDir 'Platformer.xlsx')
if ($status -notlike 'エラー このブックの Map_Stage1 シートには同じ名前の表がない*') { throw "stray map sheet: $status" }
Assert-Equal "$($wb.Worksheets.Item('Map_Stage1').Range('A1').Text)|$(Invoke-Macro DefinitionHash)" "notes|$hashBefore" 'the stray sheet and the definitions stay'
$excel.DisplayAlerts = $false
$wb.Worksheets.Item('Map_Stage1').Delete()
# Nor is a map whose table name is already taken on another sheet.
$stray = $wb.Worksheets.Add()
$stray.Name = 'Notes'
$null = $stray.ListObjects.Add(1, $stray.Range('B2:C3'), $null, 1)
$stray.ListObjects.Item(1).Name = 'Map_Stage1'
$status = Import-Book (Join-Path $templateDir 'Platformer.xlsx')
if ($status -notlike 'エラー このブックの Notes シートに Map_Stage1 という表がある*') { throw "taken table name: $status" }
Assert-Equal (Invoke-Macro DefinitionHash) $hashBefore 'the taken table name changes nothing'
# Each macro run turns the alerts back on.
$excel.DisplayAlerts = $false
$wb.Worksheets.Item('Notes').Delete()
# An error value in the Inspector is refused before anything is written.
$null = Invoke-With ShowInspector 'Hero'
$inspector.Cells.Item((Get-InspectorRow Body W), 6).Formula = '=NA()'
$null = Invoke-Macro ApplyInspector
if ((Get-Status) -notlike '*エラー値は使えません*') { throw "an error value in the Inspector: $(Get-Status)" }
Assert-Equal (Invoke-Macro DefinitionHash) $hashBefore 'the error value changes nothing'
$null = Invoke-With ShowInspector 'Hero'
# A map keeps its empty rows through a failed write: the map must still have WorldH rows.
$wb.Sheets.Item('Map_Town').ListObjects.Item('Map_Town').DataBodyRange.Rows.Item(3).ClearContents()
$null = Invoke-Macro CheckProject
if ((Get-Status) -notlike '検証 OK*') { throw "a map with an empty row: $(Get-Status)" }
$hashBefore = Invoke-Macro DefinitionHash
# A failure while writing puts everything back, maps included: once among the tables, once
# after the old maps are gone and a new one is made (17 tables, then the map).
foreach ($fault in 5, 18) {
    $null = Invoke-With SetImportFault $fault
    $status = Import-Book (Join-Path $templateDir 'Platformer.xlsx')
    $null = Invoke-With SetImportFault 0
    if ($status -notlike 'エラー 読み込みに失敗したので元に戻しました：テスト用の書き込みの失敗') { throw "fault $fault while writing: $status" }
    Assert-Equal (Invoke-Macro DefinitionHash) $hashBefore "a failed write is rolled back (fault $fault)"
    if (@($wb.Worksheets | Where-Object { $_.Name -eq 'Map_Stage1' }).Count) { throw "fault ${fault}: the new map stays" }
}
$null = Invoke-Macro CheckProject
if ((Get-Status) -notlike '検証 OK*') { throw "after the rollback: $(Get-Status)" }
Assert-Equal (Get-Launchers) 'Launch_Town=▶ ダンジョン RPG/Town,Launch_Cave=▶ 洞くつ/Cave' 'Home shows the restored scenes'
Remove-Item -LiteralPath $ioDir -Recurse -Force
# --- Stage 7: variables, random numbers, health, exit and tile events, aimed spawns ---------------
# docs/段階7計画.md. Two scenes of their own: Lab (Realtime, gravity 30, a floor of tiles with
# two spikes and a water cell) and Grid (Turn, walls round, one water cell).
$null = Invoke-With SetManualClock $true
$null = Invoke-Macro ClearInjectedActions
foreach ($t in @($ui.ListObjects.Item('Labels'), $hudTable, $lineTable, $choiceTable, $clipTable, $audioTable, $typesTable, $defaultsTable)) { Clear-TableRows $t }
Set-TableRows $sceneTable @(
    ,@('Lab','Realtime',20,12,20,12,'Fixed','',30,20,5,7,'',$false,22,24,28)
    ,@('Grid','Turn',8,6,8,6,'Fixed','',0,20,5,'','',$false,22,24,28)
)
Set-TableRows $spriteTable @(@('Box','','Rect',200,200,210,''), @('Wall','','Rect',88,98,118,''))
Set-TableRows $tileTable @(
    ,@('#','床',$true,'Wall','')
    ,@('x','とげ',$true,'Wall','Spike')
    ,@('~','水',$false,'Box','Water')
)
Set-TableRows $bindTable @(
    @('Lab','MoveLeft','Left'), @('Lab','MoveRight','Right'), @('Lab','Jump','Space'), @('Lab','Fire','Z')
    @('Grid','MoveLeft','Left'), @('Grid','MoveRight','Right'), @('Grid','MoveUp','Up'), @('Grid','MoveDown','Down'), @('Grid','Wait','Space')
)
function New-Map([string]$scene,[int]$w,[int]$h) {
    $name = "Map_$scene"
    $excel.DisplayAlerts = $false
    foreach ($old in @($wb.Worksheets | Where-Object { $_.Name -eq $name })) { $old.Delete() }
    $sheet = $wb.Worksheets.Add([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
    $sheet.Name = $name
    for ($c = 1; $c -le $w; $c++) { $sheet.Cells.Item(1, $c).Value2 = 'X{0:00}' -f $c }
    $table = $sheet.ListObjects.Add(1, $sheet.Range($sheet.Cells.Item(1,1), $sheet.Cells.Item($h + 1, $w)), $null, 1)
    $table.Name = $name
    $sheet
}
# The tile of cell (c, r) is in sheet row r + 1.
$labMap = New-Map Lab 20 12
for ($c = 1; $c -le 20; $c++) { $labMap.Cells.Item(13, $c).Value2 = '#' }
$labMap.Cells.Item(13, 14).Value2 = 'x'
$labMap.Cells.Item(13, 15).Value2 = 'x'
$labMap.Cells.Item(12, 4).Value2 = '~'
$labMap.Cells.Item(12, 1).Value2 = '~'
$gridMap = New-Map Grid 8 6
for ($c = 1; $c -le 8; $c++) { $gridMap.Cells.Item(2, $c).Value2 = '#'; $gridMap.Cells.Item(7, $c).Value2 = '#' }
for ($r = 2; $r -le 7; $r++) { $gridMap.Cells.Item($r, 1).Value2 = '#'; $gridMap.Cells.Item($r, 8).Value2 = '#' }
$gridMap.Cells.Item(3, 3).Value2 = '~'
function Set-Rows($table,$rows) { if ($rows -and $rows.Count) { Set-TableRows $table $rows } else { Clear-TableRows $table } }
function Set-Lab($objects,$overrides,$vars,$rules,$conds) {
    Set-Rows $objectTable $objects
    Set-Rows $overrideTable $overrides
    Set-Rows $varTable $vars
    Set-Rows $rulesTable $rules
    Set-Rows $condTable $conds
}
function Get-RuleCell([int]$r,[int]$c) { $rulesTable.DataBodyRange.Cells.Item($r, $c) }

# Var. on the right and in Value, Mul, Div, Clamp, and random numbers.
$calcVars = @(
    @('A','Number',10,'Scene'), @('B','Number',3,'Scene'), @('C','Number',0,'Scene'), @('D','Number',0,'Scene'), @('Zero','Number',0,'Scene')
    @('T','Text','','Scene'), @('Name','Text','hi','Scene'), @('R1','Number',0,'Scene'), @('Sum','Number',0,'Scene')
    @('Lucky','Number',0,'Scene'), @('Lo','Number',99,'Scene'), @('Hi','Number',0,'Scene'), @('E','Number',-3,'Scene')
)
$calcRules = @(
    @('Calc','Lab',1,'OnStart','','SetVariable','C','Var.A','',''), @('Calc','Lab',2,'OnStart','','MulVariable','C','Var.B','','')
    @('Calc','Lab',3,'OnStart','','DivVariable','C',4,'',''), @('Calc','Lab',4,'OnStart','','AddVariable','C','Var.B','','')
    @('Calc','Lab',5,'OnStart','','SetVariable','D','Var.C','',''), @('Calc','Lab',6,'OnStart','','ClampVariable','C','',0,8)
    @('Calc','Lab',7,'OnStart','','SetVariable','T','Var.Name','',''), @('Big','Lab',1,'OnStart','','SetFlag','Bigger','','','')
    @('Same','Lab',1,'OnStart','','SetFlag','Same','','',''), @('Roll','Lab',1,'OnAfterUpdate','','RandomInt','R1','',1,6)
    @('Roll','Lab',2,'OnAfterUpdate','','AddVariable','Sum','Var.R1','',''), @('Luck','Lab',1,'OnAfterUpdate','','AddVariable','Lucky',1,'','')
    @('Div','Lab',1,'OnActionDown','','DivVariable','C','Var.Zero','',''), @('Lo','Lab',1,'OnAfterUpdate','','SetVariable','Lo','Var.R1','','')
    @('Hi','Lab',1,'OnAfterUpdate','','SetVariable','Hi','Var.R1','',''), @('Low','Lab',1,'OnStart','','ClampVariable','E','',0,'')
)
$calcConds = @(
    @('Big','Var.A','GT','Var.B'), @('Same','Var.T','EQ','Var.Name'), @('Luck','Random','LE',30), @('Div','Action','EQ','Fire')
    @('Lo','Var.R1','LT','Var.Lo'), @('Hi','Var.R1','GT','Var.Hi')
)
Set-Lab @() @() $calcVars $calcRules $calcConds
Assert-Valid 'シーン 2 ・オブジェクト 0 ・ルール 9' 'stage 7 calculations validate'
$null = Invoke-With PlayScene 'Lab'
Assert-Equal "$(Get-Var D)|$(Get-Var C)|$(Get-Var E)|$(Get-Var T)|$(Get-Flag Bigger)|$(Get-Flag Same)" '10.5|8|0|hi|True|True' '10 x 3 / 4 + 3, clamped to 8 and -3 to 0; Var. on both sides'
# The dice of each step, to compare the order and not only the total.
function Get-Rolls([int]$n) { (1..$n | ForEach-Object { $null = Invoke-With StepScene 1; Get-Var R1 }) -join '' }
$rolls = Get-Rolls 20
$null = Invoke-With StepScene 980
$sum = [double](Get-Var Sum)
$lucky = [double](Get-Var Lucky)
Assert-Equal "$(Get-Var Lo)|$(Get-Var Hi)" '1|6' 'RandomInt stays within 1 to 6 and reaches both'
if ($sum -lt 3300 -or $sum -gt 3700) { throw "1000 dice summed to $sum" }
if ($lucky -lt 240 -or $lucky -gt 360) { throw "Random LE 30 held $lucky times in 1000" }
if ($rolls -notmatch '^[1-6]{20}$') { throw "dice $rolls" }
$null = Invoke-Macro Retry
Assert-Equal (Get-Rolls 20) $rolls 'the same seed rolls the same dice in the same order'
$null = Invoke-With StepScene 980
Assert-Equal "$(Get-Var Sum)|$(Get-Var Lucky)" "$sum|$lucky" 'and the same Random draws'
# Dividing by a variable that is 0 stops the run at the row.
Set-Held @('Fire')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
Assert-Equal (Get-LastLog) 'Lab|Error' 'division by zero ends the run'
Assert-Equal "$($wb.ActiveSheet.Name)|$($excel.ActiveCell.Address(0,0))" "Scripts|$((Get-RuleCell 13 8).Address(0,0))" 'at the Value of the row'
if ($debug.Range('B4').Text -notlike '*0 で割ろうとしました*') { throw "division message: $($debug.Range('B4').Text)" }
# A blank Seed takes one from the clock; Retry keeps it, the next Play does not.
$sceneTable.DataBodyRange.Cells.Item(1, 12).ClearContents()
$null = Invoke-With PlayScene 'Lab'
$seed = Invoke-Macro CurrentSeed
$rolls = Get-Rolls 20
$null = Invoke-Macro Retry
Assert-Equal (Invoke-Macro CurrentSeed) $seed 'Retry keeps the seed'
Assert-Equal (Get-Rolls 20) $rolls 'Retry replays the dice'
$null = Invoke-Macro StopGame
$null = Invoke-With PlayScene 'Lab'
if ((Invoke-Macro CurrentSeed) -eq $seed) { throw "a new Play kept the seed $seed" }
$null = Invoke-Macro StopGame
$sceneTable.DataBodyRange.Cells.Item(1, 12).Value2 = 7

# Var. and the new actions are checked where they are written.
function Assert-RuleRejected([int]$r,[int]$c,$value,$case) {
    $cell = Get-RuleCell $r $c
    # Through Formula: the COM binder cannot pass every value a parameter carries.
    $before = $cell.Formula
    $cell.Formula = "$value"
    Assert-Rejected Scripts $cell.Address(0,0) $case
    $cell.Formula = $before
}
Assert-RuleRejected 1 8 'Var.Nope' 'an undeclared variable'
Assert-RuleRejected 7 8 'Var.A' 'a Number variable into a Text one'
Assert-RuleRejected 8 8 'Var.A' 'Var. in the Value of SetFlag'
Assert-RuleRejected 10 10 0 'RandomInt with Y below X'
Assert-RuleRejected 3 8 0 'division by a written 0'
$right = $condTable.DataBodyRange.Cells.Item(1, 4)
$right.Value2 = 'Var.T'
Assert-Rejected Scripts $right.Address(0,0) 'a Text variable on the right of a Number'
$right.Value2 = 'Var.B'
$left = $condTable.DataBodyRange.Cells.Item(4, 2)
$left.Value2 = 'Side'
Assert-Rejected Scripts $left.Address(0,0) 'Side outside a contact event'
$left.Value2 = 'TileTag'
Assert-Rejected Scripts $left.Address(0,0) 'TileTag outside a tile event'
$left.Value2 = 'Action'
$row = $rulesTable.DataBodyRange.Rows.Item(8)
$row.Value2 = @('Big','Lab',1,'OnTileEnter','','SetFlag','Bigger','','','')
Assert-Rejected Scripts (Get-RuleCell 8 5).Address(0,0) 'a tile event without Source'
$row.Value2 = @('Big','Grid',1,'OnActionDown','Hero','Launch','Self','',5,0)
Assert-Rejected Scripts (Get-RuleCell 8 6).Address(0,0) 'Launch in a Turn scene'
$row.Value2 = @('Big','Lab',1,'OnStart','','CancelTimer','Tick',100,'','')
Assert-Rejected Scripts (Get-RuleCell 8 8).Address(0,0) 'a Value for CancelTimer'
# Spawned needs a Spawn earlier in the same rule; Launch needs its angle.
$row = $rulesTable.DataBodyRange.Rows.Item(8)
$row.Value2 = @('Big','Lab',1,'OnStart','','Launch','Spawned','',5,0)
Assert-Rejected Scripts (Get-RuleCell 8 7).Address(0,0) 'Spawned without a Spawn'
$row.Value2 = @('Big','Lab',1,'OnStart','','Launch','Spawned','',5,'')
Assert-Rejected Scripts (Get-RuleCell 8 10).Address(0,0) 'Launch without an angle'
$row.Value2 = @('Big','Lab',1,'OnStart','','SetFlag','Spawned','','','')
Assert-Valid 'シーン 2 ・オブジェクト 0 ・ルール 9' 'a flag may be named Spawned'
Set-Lab @() @() $calcVars $calcRules $calcConds
Assert-Valid 'シーン 2 ・オブジェクト 0 ・ルール 9' 'calculations restored'

# Heal up to MaxHP, Damage by a variable, OnActionUp, CancelTimer.
$healObjects = @(@('Hero','Lab','','','',$true,'Player',3,11,0), @('Slime','Lab','','','',$true,'Enemy',8,11,0))
$healOverrides = @(
    @('Hero','Body','Type','Dynamic'), @('Hero','Health','HP',5), @('Hero','Health','MaxHP',4)
    @('Slime','Body','Type','Static'), @('Slime','Health','HP',3)
)
$healVars = @(@('Two','Number',2,'Scene'), @('Neg','Number',-1,'Scene'), @('Ups','Number',0,'Scene'), @('Rang','Number',0,'Scene'), @('Rang2','Number',0,'Scene'), @('Full','Number',0,'Scene'), @('Rang3','Number',0,'Scene'))
$healRules = @(
    @('Heal','Lab',1,'OnActionDown','Player','Heal','Self',2,'',''), @('Hurt','Lab',1,'OnActionDown','Player','Damage','Self','Var.Two','','')
    @('Nop','Lab',1,'OnActionDown','Player','Heal','Self','Var.Neg','',''), @('Nop','Lab',2,'OnActionDown','Player','Damage','Self','Var.Neg','','')
    ,@('Full','Lab',1,'OnActionDown','Player','SetVariable','Full',1,'','')
    @('Two','Lab',1,'OnStart','','SetTimer','Tock2',100,'',''), @('Two','Lab',2,'OnStart','','SetTimer','Tick2',100,'','')
    @('Cut','Lab',1,'OnTimer','','CancelTimer','Tick2','','',''), @('Rang3','Lab',1,'OnTimer','','AddVariable','Rang3',1,'','')
    @('Up','Lab',1,'OnActionUp','','AddVariable','Ups',1,'',''), @('Tick','Lab',1,'OnStart','','SetTimer','Tick',100,'','')
    @('Tick','Lab',2,'OnStart','','SetTimer','Tock',100,'',''), @('Stop','Lab',1,'OnActionDown','','CancelTimer','Tick','','','')
    @('Rang','Lab',1,'OnTimer','','AddVariable','Rang',1,'',''), @('Rang2','Lab',1,'OnTimer','','AddVariable','Rang2',1,'','')
)
$healConds = @(
    @('Heal','Action','EQ','Fire'), @('Hurt','Action','EQ','Jump'), @('Nop','Action','EQ','MoveLeft'), @('Full','Action','EQ','MoveRight')
    @('Full','Self.MaxHP','EQ',8), @('Up','Action','EQ','Fire'), @('Stop','Action','EQ','Jump'), @('Rang','Timer','EQ','Tick'), @('Rang2','Timer','EQ','Tock')
    @('Cut','Timer','EQ','Tock2'), @('Rang3','Timer','EQ','Tick2')
)
Set-Lab $healObjects $healOverrides $healVars $healRules $healConds
Assert-Rejected Hierarchy $objectTable.DataBodyRange.Cells.Item(1, 1).Address(0,0) 'MaxHP below HP'
$overrideTable.DataBodyRange.Cells.Item(3, 4).Value2 = 8
Assert-Valid 'シーン 2 ・オブジェクト 2 ・ルール 12' 'health rules validate'
$null = Invoke-With PlayScene 'Lab'
Press Jump
Assert-Equal "$(Get-Actor Hero HP)|$(Get-Actor Hero MaxHP)|$(Get-Actor Slime MaxHP)" '3|8|3' 'Damage by Var.Two; MaxHP 0 is the starting HP'
Set-Held @('Fire')
$null = Invoke-With StepScene 3
Assert-Equal "$(Get-Actor Hero HP)|$(Get-Var Ups)" '5|0' 'healed once while held, not yet released'
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 1
Assert-Equal (Get-Var Ups) 1 'OnActionUp on the release'
$null = Invoke-With StepScene 2
Assert-Equal (Get-Var Ups) 1 'and only once'
Press Fire
Press Fire
Assert-Equal "$(Get-Actor Hero HP)|$(Get-Var Ups)" '8|3' 'Heal stops at MaxHP'
Press MoveLeft
Press MoveRight
Assert-Equal "$(Get-Actor Hero HP)|$(Get-Var Full)" '8|1' 'a negative heal or damage does nothing; Self.MaxHP'
Assert-Equal "$(Get-Var Rang)|$(Get-Var Rang2)|$(Get-Var Rang3)" '0|1|0' 'cancelled timers never ring, even one run out in the same step'
$null = Invoke-Macro StopGame

# Side and the Exit events: a body landing on a block, one running into a post, one jumping
# into a lid through a trigger zone, and a rock removed from inside another zone.
$sideObjects = @(
    @('Hero','Lab','','','',$true,'Player',10,7,0), @('Pad','Lab','','','',$true,'Block',10,11,0)
    @('Runner','Lab','','','',$true,'Player',3,11,0), @('Post','Lab','','','',$true,'Block',6,11,0)
    @('Jumper','Lab','','','',$true,'Player',17,11,0), @('Lid','Lab','','','',$true,'Block',17,7,0)
    @('Zone','Lab','','','',$true,'Zone',17,9.5,0), @('Zone2','Lab','','','',$true,'Zone',12,11,0)
    ,@('Rock','Lab','','','',$true,'Rock',12,11,0)
)
$sideOverrides = @(
    @('Hero','Body','Type','Dynamic'), @('Pad','Body','Type','Static'), @('Runner','Body','Type','Dynamic'), @('Runner','Body','VX',5)
    @('Post','Body','Type','Static'), @('Jumper','Body','Type','Dynamic'), @('Jumper','Body','VY',-15), @('Lid','Body','Type','Static')
    @('Zone','Body','Type','Trigger'), @('Zone2','Body','Type','Trigger'), @('Rock','Body','Type','Static')
)
$sideVars = @('Bottom','Right','TopHits','BTop','BLeft','Exits','ZIn','ZOut','ZB') | ForEach-Object { ,@($_,'Number',0,'Scene') }
$sideRules = @(
    @('Bot','Lab',1,'OnCollisionEnter','Player','AddVariable','Bottom',1,'',''), @('Rgt','Lab',1,'OnCollisionEnter','Player','AddVariable','Right',1,'','')
    @('Top','Lab',1,'OnCollisionEnter','Player','AddVariable','TopHits',1,'',''), @('BT','Lab',1,'OnCollisionEnter','Block','AddVariable','BTop',1,'','')
    @('BL','Lab',1,'OnCollisionEnter','Block','AddVariable','BLeft',1,'',''), @('Gone','Lab',1,'OnCollisionExit','Player','AddVariable','Exits',1,'','')
    @('ZIn','Lab',1,'OnTriggerEnter','Zone','AddVariable','ZIn',1,'',''), @('ZOut','Lab',1,'OnTriggerExit','Zone','AddVariable','ZOut',1,'','')
    @('ZB','Lab',1,'OnTriggerEnter','Zone','AddVariable','ZB',1,'',''), @('Rm','Lab',1,'OnActionDown','','Destroy','Rock','','','')
    ,@('Rm','Lab',2,'OnActionDown','','Destroy','Pad','','','')
)
$sideConds = @(
    @('Bot','Other.Tag','EQ','Block'), @('Bot','Side','EQ','Bottom'), @('Rgt','Other.Tag','EQ','Block'), @('Rgt','Side','EQ','Right')
    @('Top','Other.Tag','EQ','Block'), @('Top','Side','EQ','Top'), @('BT','Side','EQ','Top'), @('BL','Side','EQ','Left')
    @('Gone','Other.Tag','EQ','Block'), @('ZB','Side','EQ','Bottom'), @('Rm','Action','EQ','Fire')
)
Set-Lab $sideObjects $sideOverrides $sideVars $sideRules $sideConds
Assert-Valid 'シーン 2 ・オブジェクト 9 ・ルール 10' 'contact rules validate'
$null = Invoke-With PlayScene 'Lab'
$null = Invoke-With StepScene 100
Assert-Equal "$(Get-Var Bottom)|$(Get-Var Right)|$(Get-Var TopHits)|$(Get-Var BTop)|$(Get-Var BLeft)" '1|1|1|1|1' 'Side of each landing, run and jump'
Assert-Equal "$(Get-Var Exits)|$(Get-Var ZIn)|$(Get-Var ZOut)|$(Get-Var ZB)" '1|3|2|1' 'exits once apart; the zone entered from below once'
Press Fire
$null = Invoke-With StepScene 3
Assert-Equal "$(Get-Actor Rock Alive)|$(Get-Var ZOut)|$(Get-Actor Pad Alive)|$(Get-Var Exits)" 'False|2|False|1' 'a removal fires no trigger or collision exit'
$null = Invoke-Macro StopGame

# Tiles with a Tag: entered once along two spikes and left; water by overlap; Turn by the
# cell under the center. Bumping into the sage gives its Left side. A ball that hits a spike
# and is away again before the step ends has touched it. A pooled orb that vanishes in a
# pond and comes back in the same slot enters again and never leaves.
$tileObjects = @(
    @('Walker','Lab','','','',$true,'Walker',12,11,0), @('Swimmer','Lab','','','',$true,'Swim',4,11,0)
    @('Bouncer','Lab','','','',$true,'Ball',15,9.1,0), @('Pond','Lab','','','',$true,'Pond',1,11,0)
    @('GHero','Grid','','','',$true,'Hero',2,2,0), @('Sage','Grid','','','',$true,'NPC',5,2,0)
)
$tileOverrides = @(
    @('Walker','Body','Type','Dynamic'), @('Walker','Body','VX',2), @('Swimmer','Body','Type','Static')
    @('Bouncer','Body','Type','Kinematic'), @('Bouncer','Body','VY',40), @('Bouncer','Body','Bounce',1), @('Pond','Body','Type','Trigger')
    @('GHero','Body','Type','Kinematic'), @('GHero','Controller','Type','GridTurn'), @('Sage','Body','Type','Static')
)
Set-TableRows $typesTable @(,@('Orb','Orb',0,1))
Set-TableRows $defaultsTable @(
    @('Orb','Body','Type','Kinematic'), @('Orb','Controller','Type','Projectile'), @('Orb','Controller','Speed',0), @('Orb','Controller','LifetimeMs',100)
)
$tileVars = @('SpikeIn','SpikeOut','WaterIn','WaterOut','GIn','GOut','Bump','BIn','BOut','OIn','OOut','TIn','TOut') | ForEach-Object { ,@($_,'Number',0,'Scene') }
$tileRules = @(
    @('SIn','Lab',1,'OnTileEnter','Walker','AddVariable','SpikeIn',1,'',''), @('SOut','Lab',1,'OnTileExit','Walker','AddVariable','SpikeOut',1,'','')
    @('WIn','Lab',1,'OnTileEnter','Swim','AddVariable','WaterIn',1,'',''), @('WOut','Lab',1,'OnTileExit','Swim','AddVariable','WaterOut',1,'','')
    @('Move','Lab',1,'OnActionDown','Swim','MoveTo','Self','',6,11), @('GIn','Grid',1,'OnTileEnter','Hero','AddVariable','GIn',1,'','')
    @('GOut','Grid',1,'OnTileExit','Hero','AddVariable','GOut',1,'',''), @('Bump','Grid',1,'OnInteract','NPC','AddVariable','Bump',1,'','')
    @('BIn','Lab',1,'OnTileEnter','Ball','AddVariable','BIn',1,'',''), @('BOut','Lab',1,'OnTileExit','Ball','AddVariable','BOut',1,'','')
    @('Orb','Lab',1,'OnActionDown','','Spawn','Orb','',1,11), @('OIn','Lab',1,'OnTriggerEnter','Pond','AddVariable','OIn',1,'','')
    @('OOut','Lab',1,'OnTriggerExit','Pond','AddVariable','OOut',1,'',''), @('TIn','Lab',1,'OnTileEnter','Orb','AddVariable','TIn',1,'','')
    ,@('TOut','Lab',1,'OnTileExit','Orb','AddVariable','TOut',1,'','')
)
$tileConds = @(
    @('SIn','TileTag','EQ','Spike'), @('SOut','TileTag','EQ','Spike'), @('WIn','TileTag','EQ','Water'), @('WOut','TileTag','EQ','Water')
    @('Move','Action','EQ','Fire'), @('GIn','TileTag','EQ','Water'), @('GOut','TileTag','EQ','Water'), @('Bump','Side','EQ','Left')
    @('BIn','TileTag','EQ','Spike'), @('BOut','TileTag','EQ','Spike'), @('Orb','Action','EQ','Jump'), @('TIn','TileTag','EQ','Water')
    ,@('TOut','TileTag','EQ','Water')
)
Set-Lab $tileObjects $tileOverrides $tileVars $tileRules $tileConds
Assert-Valid 'シーン 2 ・オブジェクト 6 ・ルール 15' 'tile rules validate'
$null = Invoke-With PlayScene 'Lab'
# 0.8 a step in two strides: the third step hits the spike in its first and leaves in its second.
$null = Invoke-With StepScene 3
Assert-Equal "$(Get-Actor Bouncer VY)|$(Get-Var BIn)|$(Get-Var BOut)" '-40|1|0' 'a bounce off a spike within one step'
$null = Invoke-With StepScene 1
Assert-Equal "$(Get-Var BIn)|$(Get-Var BOut)" '1|1' 'and away from it'
$null = Invoke-With StepScene 46
Assert-Equal "$(Get-Var SpikeIn)|$(Get-Var SpikeOut)|$(Get-Var WaterIn)|$(Get-Var WaterOut)" '1|0|1|0' 'on the spikes, in the water'
$null = Invoke-With StepScene 75
Assert-Equal "$(Get-Var SpikeIn)|$(Get-Var SpikeOut)" '1|1' 'two spikes in a row enter once and leave once'
Press Fire
Assert-Equal "$(Get-Var WaterIn)|$(Get-Var WaterOut)" '1|1' 'moved out of the water'
Press Jump
$null = Invoke-With StepScene 10
Assert-Equal "$(Get-Actor 'Orb#1' Alive)|$(Get-Var OIn)|$(Get-Var OOut)|$(Get-Var TIn)|$(Get-Var TOut)" 'False|1|0|1|0' 'the orb vanished in the pond'
Press Jump
$null = Invoke-With StepScene 2
Assert-Equal "$(Get-Actor 'Orb#2' Alive)|$(Get-Var OIn)|$(Get-Var OOut)|$(Get-Var TIn)|$(Get-Var TOut)" 'True|2|0|2|0' 'the next orb in the same slot enters afresh'
$null = Invoke-Macro StopGame
$null = Invoke-With PlayScene 'Grid'
Press MoveRight
Assert-Equal "$(Get-Pos GHero)|$(Get-Var GIn)|$(Get-Var GOut)" '3|2|1|0' 'Turn: onto the water cell'
Press MoveRight
Assert-Equal "$(Get-Pos GHero)|$(Get-Var GIn)|$(Get-Var GOut)" '4|2|1|1' 'Turn: off it'
Press MoveRight
Assert-Equal "$(Get-Pos GHero)|$(Get-Var Bump)" '4|2|1' 'the sage is bumped on its Left side'
$null = Invoke-Macro StopGame

# Launch and Aim on the actor just spawned.
Set-TableRows $typesTable @(,@('Bullet','Shot',0,6))
Set-TableRows $defaultsTable @(@('Bullet','Body','Type','Kinematic'), @('Bullet','Body','W',0.2), @('Bullet','Body','H',0.2))
$aimObjects = @(
    @('Gun','Lab','','','',$true,'Gun',5,5,0), @('Mark','Lab','','','',$true,'Mark',9,8,0), @('Mark2','Lab','','','',$true,'Mark',15,5,0)
    @('GunL','Lab','','','',$true,'Gun2',12,8,0), @('GunU','Lab','','','',$true,'Gun2',9,11,0)
)
$aimRules = @(
    @('Shoot','Lab',1,'OnActionDown','Gun','Spawn','Bullet','','',''), @('Shoot','Lab',2,'OnActionDown','Gun','Aim','Spawned','Mark',10,'')
    @('Shoot','Lab',3,'OnActionDown','Gun','Spawn','Bullet','','',''), @('Shoot','Lab',4,'OnActionDown','Gun','Aim','Spawned','Mark',10,90)
    @('Shoot','Lab',5,'OnActionDown','Gun','Spawn','Bullet','','',''), @('Shoot','Lab',6,'OnActionDown','Gun','Launch','Spawned','',5,180)
    @('Shoot','Lab',7,'OnActionDown','Gun','Spawn','Bullet','','',''), @('Shoot','Lab',8,'OnActionDown','Gun','Aim','Spawned','Ghost',10,'')
    @('Shoot2','Lab',1,'OnActionDown','Gun2','Spawn','Bullet','','',''), @('Shoot2','Lab',2,'OnActionDown','Gun2','Aim','Spawned','Mark',10,'')
)
Set-Lab $aimObjects @() @() $aimRules @(@('Shoot','Action','EQ','Fire'), @('Shoot2','Action','EQ','Fire'))
Assert-Valid 'シーン 2 ・オブジェクト 5 ・ルール 2' 'aimed spawns validate'
$null = Invoke-With PlayScene 'Lab'
Press Fire
# Right and down, turned 90 degrees, launched at 180, no target; then left and straight up.
$aimed = @(@('Bullet#1',8,6), @('Bullet#2',-6,8), @('Bullet#3',-5,0), @('Bullet#4',0,0), @('Bullet#5',-10,0), @('Bullet#6',0,-10))
foreach ($check in $aimed) {
    Assert-Near (Get-Actor $check[0] VX) $check[1] "$($check[0]) VX"
    Assert-Near (Get-Actor $check[0] VY) $check[2] "$($check[0]) VY"
}
# With every slot taken the Spawn fails, and the Aim after it has nothing to turn.
Press Fire
foreach ($check in $aimed) { Assert-Near (Get-Actor $check[0] VX) $check[1] "$($check[0]) VX unchanged" }
$null = Invoke-Macro StopGame
Assert-Equal (Get-LastLog) 'Lab|Stop' 'a failed Spawn leaves Spawned empty, with no error'

# The patterns of the plan's section 7, from tables alone.
Set-TableRows $typesTable @(@('Coin','Coin',0,1), @('Gem','Gem',0,1))
Clear-TableRows $defaultsTable
$gameObjects = @(
    @('P','Lab','','','',$true,'Player',8,6,0), @('Foe','Lab','','','',$true,'Enemy',8,11,0)
    @('Runner','Lab','','','',$true,'Player',16,11,0), @('Foe2','Lab','','','',$true,'Enemy',18,11,0)
    @('Healer','Lab','','','',$true,'Player',2,11,0), @('Heart','Lab','','','',$true,'Heart',2,11,0)
    @('Spiker','Lab','','','',$true,'Player',14,11,0), @('Jp','Lab','','','',$true,'Jumper',6,11,0)
    ,@('Dummy','Lab','','','',$true,'Dummy',11,3,0)
)
$gameOverrides = @(
    @('P','Body','Type','Dynamic'), @('Foe','Body','Type','Dynamic'), @('Runner','Body','Type','Dynamic'), @('Runner','Body','VX',3)
    @('Foe2','Body','Type','Static'), @('Healer','Body','Type','Dynamic'), @('Healer','Health','HP',1), @('Healer','Health','MaxHP',3)
    @('Heart','Body','Type','Trigger'), @('Spiker','Body','Type','Dynamic'), @('Spiker','Health','HP',3)
    @('Jp','Body','Type','Dynamic'), @('Jp','Controller','Type','Platformer'), @('Jp','Controller','JumpSpeed',15)
    ,@('Dummy','Health','HP',10)
)
$gameRules = @(
    @('Stomp','Lab',1,'OnCollisionEnter','Enemy','Destroy','Self','','',''), @('Stomp','Lab',2,'OnCollisionEnter','Enemy','SetVelocity','Other','','',-10)
    @('Hurt','Lab',1,'OnCollisionEnter','Enemy','AddVariable','Life',-1,'',''), @('Eat','Lab',1,'OnTriggerEnter','Player','Heal','Self',5,'','')
    @('Eat','Lab',2,'OnTriggerEnter','Player','Destroy','Other','','',''), @('Burn','Lab',1,'OnTileEnter','Player','Damage','Self',1,'','')
    @('Drop','Lab',1,'OnDestroy','Enemy','Spawn','Coin','','',''), @('Rare','Lab',1,'OnDestroy','Enemy','Spawn','Gem','','','')
    @('Seen','Lab',1,'OnAfterUpdate','','SetFlag','GemSeen','','',''), @('Short','Lab',1,'OnActionUp','Jumper','SetVelocity','Self','','',-4)
    @('Crit','Lab',1,'OnActionDown','Dummy','RandomInt','Dmg','',1,3), @('Crit','Lab',2,'OnActionDown','Dummy','Damage','Self','Var.Dmg','','')
)
$gameConds = @(
    @('Stomp','Other.Tag','EQ','Player'), @('Stomp','Side','EQ','Top'), @('Hurt','Other.Tag','EQ','Player'), @('Hurt','Side','NE','Top')
    @('Eat','Other.Tag','EQ','Heart'), @('Burn','TileTag','EQ','Spike'), @('Drop','Random','LE',100), @('Rare','Random','LT',1)
    @('Seen','Count.Gem','GT',0), @('Short','Action','EQ','Jump'), @('Short','Self.VY','LT',-4), @('Crit','Action','EQ','Fire')
)
Set-Lab $gameObjects $gameOverrides @(@('Life','Number',3,'Scene'), @('Dmg','Number',0,'Scene')) $gameRules $gameConds
Assert-Valid 'シーン 2 ・オブジェクト 9 ・ルール 9' 'the patterns validate'
$null = Invoke-With PlayScene 'Lab'
$null = Invoke-With StepScene 60
Assert-Equal "$(Get-Actor Foe Alive)|$(Get-Actor Foe2 Alive)|$(Get-Var Life)" 'False|True|2' 'stomped from above; hurt from the side'
Assert-Equal "$(Get-Actor 'Coin#1' Alive)|$(Get-Flag GemSeen)" 'True|False' 'a sure drop and a never drop'
Assert-Equal "$(Get-Actor Healer HP)|$(Get-Actor Heart Alive)|$(Get-Actor Spiker HP)" '3|False|2' 'healed to MaxHP by the heart; hurt once by the spike'
# Variable jump: released at once, the jump is cut to 4 before gravity.
Set-Held @('Jump')
$null = Invoke-With StepScene 1
Assert-Near (Get-Actor Jp VY) -14.4 'the jump starts at 15'
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 1
Assert-Near (Get-Actor Jp VY) -3.4 'released, it is cut to 4'
# Critical: a random damage of 1 to 3, rolled and dealt in one rule.
Press Fire
$dmg = Get-Var Dmg
if ("$dmg" -notmatch '^[1-3]$') { throw "critical rolled $dmg" }
Assert-Equal (Get-Actor Dummy HP) (10 - [int]$dmg) 'the rolled damage is dealt'
$null = Invoke-Macro StopGame
$null = Invoke-With SetManualClock $false
$homeTab.Activate()
Write-Output 'Stage 7 tests passed'

# --- Stage 8: collision filters, parent following, one-way and moving floors, AI ----------------
# docs/段階8計画.md. The Lab and Grid scenes of stage 7; Grid gets a wall in column 5.
$null = Invoke-With SetManualClock $true
$null = Invoke-Macro ClearInjectedActions
Set-TableRows $bindTable @(
    @('Lab','MoveLeft','Left'), @('Lab','MoveRight','Right'), @('Lab','MoveDown','Down'), @('Lab','Jump','Space'), @('Lab','Fire','Z')
    @('Grid','MoveLeft','Left'), @('Grid','MoveRight','Right'), @('Grid','MoveUp','Up'), @('Grid','MoveDown','Down'), @('Grid','Wait','Space')
)
foreach ($r in 3..5) { $gridMap.Cells.Item($r, 5).Value2 = '#' }
# A fixed seed, so a new Play wanders as the last one did.
$sceneTable.DataBodyRange.Cells.Item(2, 12).Value2 = 7
Clear-TableRows $typesTable
Clear-TableRows $defaultsTable
function Get-Shape([string]$name) { $game.Shapes.Item($name) }
function Assert-Close($actual,$expected,$case) {
    if ([Math]::Abs([double]$actual - [double]$expected) -gt 0.01) { throw "$case expected [$expected] got [$actual]" }
}
function Get-Own([string]$id,[string]$name) { Invoke-With2 ActorVariable $id $name }
function Body([string]$id,[string]$type) { ,@($id,'Body','Type',$type) }
function Get-Walk([int]$n) { (1..$n | ForEach-Object { Press Wait; Get-Pos Hunter }) -join ' ' }
# A row kept in a variable is written cell by cell as text, which Excel reads back to numbers
# and TRUE / FALSE: the COM binder keeps the type of the first value a call site passed.
function Set-Row($range,$values) { for ($c = 0; $c -lt $values.Count; $c++) { $range.Cells.Item(1, $c + 1).Formula = "$($values[$c])" } }

# Body.Ignore: a shot passes what it ignores, and what ignores it; an ignored Trigger reports
# nothing. Only the shot into the wall stops and fires an event.
$ignoreObjects = @(
    @('Shot','Lab','','','',$true,'Shot',3,3,0), @('Me','Lab','','','',$true,'Player',6,3,0)
    @('Shot2','Lab','','','',$true,'Shot',3,5,0), @('Ghost','Lab','','','',$true,'Ghost',6,5,0)
    @('Shot3','Lab','','','',$true,'Shot',3,7,0), @('Zone','Lab','','','',$true,'Zone',6,7,0)
    @('Shot4','Lab','','','',$true,'Shot',3,9,0), @('Wall4','Lab','','','',$true,'Block',6,9,0)
)
$ignoreOverrides = @(
    (Body Shot Kinematic), @('Shot','Body','VX',10), @('Shot','Body','Ignore','Player'), (Body Me Static)
    (Body Shot2 Kinematic), @('Shot2','Body','VX',10), (Body Ghost Static), @('Ghost','Body','Ignore','Foo  Shot')
    (Body Shot3 Kinematic), @('Shot3','Body','VX',10), @('Shot3','Body','Ignore','Zone'), (Body Zone Trigger)
    (Body Shot4 Kinematic), @('Shot4','Body','VX',10), (Body Wall4 Static)
)
$ignoreRules = @(
    @('Hit','Lab',1,'OnCollisionEnter','Shot','AddVariable','Hits',1,'',''), @('Zap','Lab',1,'OnTriggerEnter','Zone','AddVariable','Zaps',1,'','')
    ,@('Zap2','Lab',1,'OnTriggerEnter','Shot','AddVariable','Zaps',1,'','')
)
Set-Lab $ignoreObjects $ignoreOverrides @(@('Hits','Number',0,'Scene'), @('Zaps','Number',0,'Scene')) $ignoreRules @()
Assert-Valid 'シーン 2 ・オブジェクト 8 ・ルール 3' 'Ignore validates'
$null = Invoke-With PlayScene 'Lab'
$null = Invoke-With StepScene 30
Assert-Equal "$([Math]::Round((Get-Actor Shot X), 3))|$([Math]::Round((Get-Actor Shot2 X), 3))|$([Math]::Round((Get-Actor Shot3 X), 3))|$([Math]::Round((Get-Actor Shot4 X), 3))" '9|9|9|5' 'ignored pairs pass, both ways; the wall stops'
Assert-Equal "$(Get-Var Hits)|$(Get-Var Zaps)" '1|0' 'and only the wall reports'
$null = Invoke-Macro StopGame
$cell = $overrideTable.DataBodyRange.Cells.Item(3, 4)
$cell.Value2 = 'Player 1up'
Assert-Rejected Components $cell.Address(0,0) 'an Ignore Tag that is no identifier'
$cell.Value2 = 'Player'

# Parent following: a sword and the gem on it follow the hero, mirrored when it turns; a Dynamic
# child does not follow; MoveTo on the sword changes its offset.
$familyObjects = @(
    @('Hero','Lab','','','',$true,'Player',5,11,0), @('Sword','Lab','','Hero','',$true,'Blade',6,11,0)
    @('Gem','Lab','','Sword','',$true,'Gem',6.5,10,0), @('Pet','Lab','','Hero','',$true,'Pet',3,11,0)
)
$familyOverrides = @(
    (Body Hero Dynamic), @('Hero','Controller','Type','Platformer'), (Body Sword Trigger), (Body Pet Dynamic)
)
$familyRules = @(,@('Move','Lab',1,'OnActionDown','Blade','MoveTo','Self','',9,9))
Set-Lab $familyObjects $familyOverrides @() $familyRules @(,@('Move','Action','EQ','Fire'))
Assert-Valid 'シーン 2 ・オブジェクト 4 ・ルール 1' 'a family validates'
$null = Invoke-With PlayScene 'Lab'
Set-Held @('MoveRight')
$null = Invoke-With StepScene 10
Assert-Close (Get-Actor Hero X) 6 'the hero walked'
Assert-Close (Get-Actor Sword X) 7 'the sword followed'
Assert-Close (Get-Actor Gem X) 7.5 'the gem followed the sword'
Assert-Equal "$(Get-Actor Sword Y)|$(Get-Actor Gem Y)|$(Get-Actor Pet X)" '11|10|3' 'at their heights; the Dynamic pet stayed'
Set-Held @('MoveLeft')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
Assert-Close (Get-Actor Sword X) 4.9 'turned: the sword on the other side'
Assert-Close (Get-Actor Gem X) 4.4 'and the gem mirrored with it'
Assert-Equal "$(Get-Actor Sword Facing)|$(Get-Actor Sword FlipX)|$(Get-Actor Gem Facing)" '-1|True|-1' 'facing the way the hero faces'
Press Fire
Assert-Equal "$([Math]::Round((Get-Actor Sword X), 3))|$(Get-Actor Sword Y)|$([Math]::Round((Get-Actor Gem X), 3))|$(Get-Actor Gem Y)" '9|9|8.5|8' 'MoveTo puts the sword; the gem follows'
Set-Held @('MoveRight')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
Assert-Close (Get-Actor Sword X) 2.9 'the new offset mirrors when the hero turns back'
Assert-Close (Get-Actor Gem X) 3.4 'the gem too'
$null = Invoke-Macro StopGame

# One-way floors: jump up through, land on top, drop down with MoveDown and Jump. A moving floor
# carries its rider across and down; one that meets a post turns back with the rider on it.
$floorObjects = @(
    @('Plat','Lab','','','',$true,'Ledge',8,8,0), @('Jumper','Lab','','','',$true,'Player',8,11,0)
    @('Lift','Lab','','','',$true,'Lift',3,9,0), @('Rider','Lab','','','',$true,'Rider',3,8.25,0)
    @('Lift2','Lab','','','',$true,'Lift',13,5,0), @('Rider2','Lab','','','',$true,'Rider',13,4.25,0)
    ,@('Post','Lab','','','',$true,'Block',17,5,0)
    @('Elev','Lab','','','',$true,'Lift',17,2,0), @('Rider3','Lab','','','',$true,'Rider',17,1.25,0)
    @('Up','Lab','','','',$true,'Lift',19,10,0), @('Faller','Lab','','','',$true,'Rider',19,8.6,0)
)
$floorOverrides = @(
    (Body Plat Static), @('Plat','Body','OneWay',$true), @('Plat','Body','W',4), @('Plat','Body','H',0.5)
    (Body Jumper Dynamic), @('Jumper','Controller','Type','Platformer'), @('Jumper','Controller','JumpSpeed',17)
    (Body Lift Kinematic), @('Lift','Body','W',3), @('Lift','Body','H',0.5), @('Lift','Controller','Type','Patrol'), @('Lift','Controller','Speed',2)
    ,(Body Rider Dynamic)
    (Body Lift2 Kinematic), @('Lift2','Body','W',2), @('Lift2','Body','H',0.5), @('Lift2','Controller','Type','Patrol'), @('Lift2','Controller','Speed',4), @('Lift2','Controller','Range',0)
    (Body Rider2 Dynamic), (Body Post Static)
    (Body Elev Kinematic), @('Elev','Body','W',2), @('Elev','Body','H',0.5), @('Elev','Body','VY',3), (Body Rider3 Dynamic)
    (Body Up Kinematic), @('Up','Body','OneWay',$true), @('Up','Body','W',2), @('Up','Body','H',0.5), @('Up','Body','VY',-2), (Body Faller Dynamic)
)
$floorRules = @(,@('Land','Lab',1,'OnCollisionEnter','Ledge','AddVariable','Lands',1,'',''))
Set-Lab $floorObjects $floorOverrides @(,@('Lands','Number',0,'Scene')) $floorRules @()
Assert-Valid 'シーン 2 ・オブジェクト 11 ・ルール 1' 'floors validate'
$null = Invoke-With PlayScene 'Lab'
$null = Invoke-With StepScene 5
Assert-Close (Get-Actor Elev Y) 2.3 'the elevator went down'
Assert-Close (Get-Actor Rider3 Y) 1.55 'its rider with it, not falling behind'
Assert-Equal (Get-Actor Rider3 Grounded) 'True' 'and standing'
Set-Held @('Jump')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 60
Assert-Close (Get-Actor Jumper Y) 7.25 'jumped up through the floor and landed on it'
Assert-Equal "$(Get-Actor Jumper Grounded)|$(Get-Var Lands)" 'True|1' 'standing; one landing, no hit from below'
Assert-Close (Get-Actor Lift X) 5.64 'the lift moved'
Assert-Close (Get-Actor Rider X) (Get-Actor Lift X) 'its rider with it'
Assert-Close (Get-Actor Rider Y) 8.25 'on top'
Assert-Close (Get-Actor Lift2 X) 12.78 'the other lift turned at the post'
Assert-Equal "$(Get-Actor Lift2 Facing)|$([Math]::Round((Get-Actor Rider2 X) - (Get-Actor Lift2 X), 3))" '-1|0' 'with its rider still on it'
# The rising floor passed the faller's feet in the step they met, before the faller moved.
Assert-Close (Get-Actor Faller Y) ((Get-Actor Up Y) - 0.75) 'a body falling onto a rising one-way floor lands and rides up'
Assert-Equal (Get-Actor Faller Grounded) 'True' 'standing on it'
Set-Held @('MoveDown','Jump')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
Assert-Equal "$(Get-Actor Jumper Dropping)|$(Get-Actor Jumper Grounded)" 'True|False' 'MoveDown and Jump drop'
$null = Invoke-With StepScene 40
Assert-Equal "$(Get-Actor Jumper Y)|$(Get-Actor Jumper Dropping)|$(Get-Actor Jumper Grounded)|$(Get-Var Lands)" '11|False|True|1' 'down through to the ground'
$null = Invoke-Macro StopGame
$overrideTable.DataBodyRange.Cells.Item(1, 4).Value2 = 'Dynamic'
Assert-Rejected Hierarchy $objectTable.DataBodyRange.Cells.Item(1, 1).Address(0,0) 'a Dynamic one-way floor'
$overrideTable.DataBodyRange.Cells.Item(1, 4).Value2 = 'Static'
$objectTable.DataBodyRange.Rows.Item(1).Value2 = @('Plat','Grid','','','',$true,'Ledge',4,3,0)
Assert-Rejected Hierarchy $objectTable.DataBodyRange.Cells.Item(1, 1).Address(0,0) 'a one-way floor in a Turn scene'
Set-Row $objectTable.DataBodyRange.Rows.Item(1) $floorObjects[0]

# Sprite offsets move the picture, mirrored with FlipX; invincibility after a hit blinks it.
$picObjects = @(
    @('Pa','Lab','','','',$true,'Pic',3,3,0), @('Pb','Lab','','','',$true,'Pic',3,3,0), @('Pc','Lab','','','',$true,'Pic',3,3,0)
    ,@('Tank','Lab','','','',$true,'Player',8,3,0)
)
$picOverrides = @(
    @('Pa','Sprite','SpriteID','Box'), @('Pb','Sprite','OffsetX',1), @('Pb','Sprite','OffsetY',0.5)
    @('Pc','Sprite','OffsetX',1), @('Pc','Sprite','FlipX',$true)
    @('Tank','Sprite','SpriteID','Box'), @('Tank','Health','HP',5), @('Tank','Health','InvincibleMs',1000)
)
$picRules = @(
    @('Hurt','Lab',1,'OnActionDown','Player','Damage','Self',1,'',''), @('On','Lab',1,'OnAfterUpdate','Player','SetVariable','Inv',1,'','')
    ,@('Off','Lab',1,'OnAfterUpdate','Player','SetVariable','Inv',0,'','')
)
$picConds = @(@('Hurt','Action','EQ','Fire'), @('On','Self.Invincible','EQ',$true), @('Off','Self.Invincible','EQ',$false))
Set-Lab $picObjects $picOverrides @(,@('Inv','Number',-1,'Scene')) $picRules $picConds
Assert-Valid 'シーン 2 ・オブジェクト 4 ・ルール 3' 'offsets and invincibility validate'
$null = Invoke-With PlayScene 'Lab'
$null = Invoke-With StepScene 1
$pa = Get-Shape 'Actor_Pa'
Assert-Close ((Get-Shape 'Actor_Pb').Left - $pa.Left) $pa.Width 'OffsetX moves the picture right'
Assert-Close ((Get-Shape 'Actor_Pb').Top - $pa.Top) ($pa.Height / 2) 'OffsetY down'
Assert-Close ((Get-Shape 'Actor_Pc').Left - $pa.Left) (-$pa.Width) 'and left when flipped'
Assert-Equal "$(Get-Var Inv)|$((Get-Shape 'Actor_Tank').Visible)" '0|-1' 'not invincible before a hit'
Press Fire
Assert-Equal "$(Get-Actor Tank HP)|$(Get-Actor Tank Invincible)|$(Get-Var Inv)|$((Get-Shape 'Actor_Tank').Visible)" '4|True|1|0' 'hit: invincible and blinking'
Press Fire
Assert-Equal (Get-Actor Tank HP) 4 'a hit while invincible does nothing'
$null = Invoke-With StepScene 3
Assert-Equal (Get-Shape 'Actor_Tank').Visible -1 'the blink shows it again'
$null = Invoke-With StepScene 45
Assert-Equal "$(Get-Actor Tank Invincible)|$(Get-Var Inv)|$((Get-Shape 'Actor_Tank').Visible)" 'False|0|-1' 'the time ran out'
Press Fire
Assert-Equal (Get-Actor Tank HP) 3 'and the next hit counts'
$null = Invoke-Macro StopGame

# Coyote time and the jump buffer. Two heroes walk off two ledges; only the one with CoyoteMs
# jumps 60 ms later, and neither 200 ms later. Two fall to the ground with Jump pressed before.
$coyoteObjects = @(
    @('Cy1','Lab','','','',$true,'Player',10.05,8,0), @('Ledge1','Lab','','','',$true,'Block',10,9,0)
    @('Cy0','Lab','','','',$true,'Player',4.05,8,0), @('Ledge0','Lab','','','',$true,'Block',4,9,0)
)
$coyoteOverrides = @(
    (Body Cy1 Dynamic), @('Cy1','Controller','Type','Platformer'), @('Cy1','Controller','CoyoteMs',100)
    (Body Cy0 Dynamic), @('Cy0','Controller','Type','Platformer'), (Body Ledge1 Static), @('Ledge1','Body','W',2), (Body Ledge0 Static), @('Ledge0','Body','W',2)
)
Set-Lab $coyoteObjects $coyoteOverrides @() @() @()
Assert-Valid 'シーン 2 ・オブジェクト 4 ・ルール 0' 'coyote validates'
function Step-OffLedge([int]$wait) {
    $null = Invoke-With PlayScene 'Lab'
    Set-Held @('MoveRight')
    $null = Invoke-With StepScene 15
    $null = Invoke-Macro ClearInjectedActions
    Assert-Equal "$(Get-Actor Cy1 Grounded)|$(Get-Actor Cy0 Grounded)" 'False|False' 'both walked off'
    if ($wait -gt 0) { $null = Invoke-With StepScene $wait }
    Set-Held @('Jump')
    $null = Invoke-With StepScene 1
    $null = Invoke-Macro ClearInjectedActions
}
Step-OffLedge 2
if ((Get-Actor Cy1 VY) -ge 0) { throw "no coyote jump: VY $(Get-Actor Cy1 VY)" }
if ((Get-Actor Cy0 VY) -le 0) { throw "a jump in the air without CoyoteMs: VY $(Get-Actor Cy0 VY)" }
$null = Invoke-Macro StopGame
Step-OffLedge 9
if ((Get-Actor Cy1 VY) -le 0) { throw "a coyote jump after 200 ms: VY $(Get-Actor Cy1 VY)" }
$null = Invoke-Macro StopGame
$bufferObjects = @(@('Bf1','Lab','','','',$true,'Player',5,9,0), @('Bf0','Lab','','','',$true,'Player',8,9,0), @('Bf2','Lab','','','',$true,'Player',12,9,0))
$bufferOverrides = @(
    (Body Bf1 Dynamic), @('Bf1','Controller','Type','Platformer'), @('Bf1','Controller','BufferMs',200)
    (Body Bf0 Dynamic), @('Bf0','Controller','Type','Platformer')
    (Body Bf2 Dynamic), @('Bf2','Controller','Type','Platformer'), @('Bf2','Controller','CoyoteMs',100)
)
Set-Lab $bufferObjects $bufferOverrides @() @() @()
function Step-Buffered([int]$before) {
    $null = Invoke-With PlayScene 'Lab'
    $null = Invoke-With StepScene $before
    Set-Held @('Jump')
    $null = Invoke-With StepScene 1
    $null = Invoke-Macro ClearInjectedActions
    $null = Invoke-With StepScene (24 - $before)
}
# The fall takes about 18 steps; pressed at step 13, about 100 ms before landing.
Step-Buffered 12
if ((Get-Actor Bf1 Y) -ge 10.9) { throw "the buffered jump did not happen: Y $(Get-Actor Bf1 Y)" }
Assert-Equal "$(Get-Actor Bf0 Y)|$(Get-Actor Bf0 Grounded)" '11|True' 'no buffer, no jump'
$null = Invoke-Macro StopGame
Step-Buffered 2
Assert-Equal "$(Get-Actor Bf1 Y)|$(Get-Actor Bf1 Grounded)" '11|True' 'a press too early is forgotten'
Assert-Equal "$(Get-Actor Bf2 Y)|$(Get-Actor Bf2 Grounded)" '11|True' 'no coyote jump for one that never stood'
$null = Invoke-Macro StopGame

# Actor variables: each enemy has its own Ammo and Mood, a spawned one starts from Initial,
# and the hero reads the enemy it walks into through Other.Var.
Set-TableRows $typesTable @(,@('Minion','Enemy',0,2))
$ownObjects = @(
    @('E1','Lab','','','',$true,'Enemy',3,3,0), @('E2','Lab','','','',$true,'Enemy',8,8,0), @('Pl','Lab','','','',$true,'Player',2,8,0)
)
$ownOverrides = @((Body E2 Trigger), (Body Pl Kinematic), @('Pl','Body','VX',5))
$ownVars = @(@('Mood','Text','calm','Actor'), @('Ammo','Number',3,'Actor'), @('Seen','Number',0,'Scene'))
$ownRules = @(
    @('Shoot','Lab',1,'OnActionDown','Enemy','AddVariable','Ammo',-1,'',''), @('Anger','Lab',1,'OnActionDown','Enemy','SetVariable','Mood','angry','','')
    @('Call','Lab',1,'OnActionDown','','Spawn','Minion','',10,3), @('Peek','Lab',1,'OnTriggerEnter','Player','AddVariable','Seen',1,'','')
    ,@('Peek2','Lab',1,'OnTriggerEnter','Player','AddVariable','Seen',10,'','')
)
$ownConds = @(
    @('Shoot','Action','EQ','Fire'), @('Anger','Action','EQ','Jump'), @('Anger','Self.X','GT',5), @('Call','Action','EQ','MoveLeft')
    @('Peek','Other.Var.Mood','EQ','angry'), @('Peek2','Var.Ammo','GT','Other.Var.Ammo')
)
Set-Lab $ownObjects $ownOverrides $ownVars $ownRules $ownConds
Assert-Valid 'シーン 2 ・オブジェクト 3 ・ルール 5' 'actor variables validate'
$null = Invoke-With PlayScene 'Lab'
Press Fire
Press Jump
Press MoveLeft
Assert-Equal "$(Get-Own E1 Ammo)|$(Get-Own E2 Ammo)|$(Get-Own Pl Ammo)|$(Get-Own E1 Mood)|$(Get-Own E2 Mood)" '2|2|3|calm|angry' 'each actor its own values'
Assert-Equal "$(Get-Own 'Minion#1' Ammo)|$(Get-Own 'Minion#1' Mood)" '3|calm' 'a spawned one starts from Initial'
$null = Invoke-With StepScene 50
Assert-Equal (Get-Var Seen) 11 'Other.Var. on the left and on the right'
$null = Invoke-Macro Retry
Assert-Equal "$(Get-Own E2 Ammo)|$(Get-Own E2 Mood)|$(Get-Var Seen)" '3|calm|0' 'Retry starts them over'
$null = Invoke-Macro StopGame
$ruleRow = $rulesTable.DataBodyRange.Rows.Item(3)
$ruleRow.Value2 = @('Call','Lab',1,'OnActionDown','','AddVariable','Ammo',1,'','')
Assert-Rejected Scripts (Get-RuleCell 3 7).Address(0,0) 'an actor variable in a rule without Source'
$ruleRow.Value2 = @('Call','Lab',1,'OnActionDown','','SetVariable','Seen','Var.Ammo','','')
Assert-Rejected Scripts (Get-RuleCell 3 8).Address(0,0) 'an actor variable read without Source'
Set-Row $ruleRow $ownRules[2]
$left = $condTable.DataBodyRange.Cells.Item(5, 2)
$left.Value2 = 'Other.Var.Seen'
Assert-Rejected Scripts $left.Address(0,0) 'Other.Var. of a scene variable'
$left.Value2 = 'Other.Var.Mood'
$left = $condTable.DataBodyRange.Cells.Item(4, 2)
$left.Value2 = 'Var.Mood'
Assert-Rejected Scripts $left.Address(0,0) 'an actor variable in a condition without Source'
$left.Value2 = 'Action'
Set-TableRows $hudTable @(,@('Lab',1,'弾','Ammo',''))
Assert-Rejected UI $hudTable.DataBodyRange.Cells.Item(1, 4).Address(0,0) 'an actor variable in the HUD'
Clear-TableRows $hudTable
Clear-TableRows $typesTable

# Timers of an actor: two clocks set Ring, the second for longer; each rings for itself. One
# destroyed before it rings never rings. Timer.<name> reads a scene timer.
$clockObjects = @(@('T1','Lab','','','',$true,'Clock',3,3,0), @('T2','Lab','','','',$true,'Clock',6,3,0))
$clockVars = @(@('Rings','Number',0,'Actor'), @('Long','Number',0,'Actor'), @('Total','Number',0,'Scene'), @('GOn','Number',0,'Scene'))
$clockRules = @(
    @('Arm','Lab',1,'OnActionDown','Clock','SetTimer','Self.Ring',100,'',''), @('Arm2','Lab',1,'OnActionDown','Clock','SetTimer','Self.Ring',300,'','')
    @('Ring','Lab',1,'OnTimer','Clock','AddVariable','Rings',1,'',''), @('Ring','Lab',2,'OnTimer','Clock','AddVariable','Total',1,'','')
    @('Long','Lab',1,'OnAfterUpdate','Clock','SetVariable','Long',1,'',''), @('Kill','Lab',1,'OnActionDown','','Destroy','T1','','','')
    @('G','Lab',1,'OnActionDown','','SetTimer','Global',500,'',''), @('GOn','Lab',1,'OnAfterUpdate','','SetVariable','GOn',1,'','')
    ,@('GOff','Lab',1,'OnAfterUpdate','','SetVariable','GOn',0,'','')
)
$clockConds = @(
    @('Arm','Action','EQ','Fire'), @('Arm2','Action','EQ','Jump'), @('Arm2','Self.X','GT',5), @('Ring','Timer','EQ','Self.Ring')
    @('Long','Self.Timer.Ring','GT',150), @('Kill','Action','EQ','MoveLeft'), @('G','Action','EQ','Fire'), @('GOn','Timer.Global','GT',0)
    ,@('GOff','Timer.Global','EQ',0)
)
Set-Lab $clockObjects @() $clockVars $clockRules $clockConds
Assert-Valid 'シーン 2 ・オブジェクト 2 ・ルール 8' 'actor timers validate'
$null = Invoke-With PlayScene 'Lab'
Press Fire
Press Jump
Assert-Equal "$(Invoke-With2 ActorTimer T1 Ring)|$(Invoke-With2 ActorTimer T2 Ring)|$(Get-Own T1 Long)|$(Get-Own T2 Long)|$(Get-Var GOn)" '40|280|0|1|1' 'each its own time left'
$null = Invoke-With StepScene 2
Assert-Equal "$(Get-Own T1 Rings)|$(Get-Own T2 Rings)|$(Get-Var Total)" '1|0|1' 'the first rings for itself'
$null = Invoke-With StepScene 20
Assert-Equal "$(Get-Own T1 Rings)|$(Get-Own T2 Rings)|$(Get-Var Total)|$(Invoke-With2 ActorTimer T2 Ring)|$(Get-Var GOn)" '1|1|2|0|0' 'then the second; all run out'
Press Fire
Press MoveLeft
$null = Invoke-With StepScene 10
Assert-Equal "$(Get-Actor T1 Alive)|$(Get-Own T1 Rings)|$(Get-Own T2 Rings)|$(Get-Var Total)" 'False|1|2|3' 'a destroyed clock never rings'
$null = Invoke-Macro StopGame
$ruleRow = $rulesTable.DataBodyRange.Rows.Item(6)
$ruleRow.Value2 = @('Kill','Lab',1,'OnActionDown','','SetTimer','Self.Ring',100,'','')
Assert-Rejected Scripts (Get-RuleCell 6 7).Address(0,0) 'an actor timer without Source'
$ruleRow.Value2 = @('Kill','Lab',1,'OnActionDown','Clock','SetTimer','Self.',100,'','')
Assert-Rejected Scripts (Get-RuleCell 6 7).Address(0,0) 'an actor timer without a name'
Set-Row $ruleRow $clockRules[5]
$left = $condTable.DataBodyRange.Cells.Item(8, 2)
$left.Value2 = 'Timer.'
Assert-Rejected Scripts $left.Address(0,0) 'Timer. without a name'
$left.Value2 = 'Timer.Global'

# Shooting at intervals: a turret fires whenever its own Cool timer has run out.
Set-TableRows $typesTable @(,@('Bullet','Shot',0,8))
Set-TableRows $defaultsTable @(@('Bullet','Body','Type','Kinematic'), @('Bullet','Body','VX',2), @('Bullet','Body','Ignore','Turret'))
$turretRules = @(
    @('Fire','Lab',1,'OnAfterUpdate','Turret','Spawn','Bullet','','',''), @('Fire','Lab',2,'OnAfterUpdate','Turret','SetTimer','Self.Cool',200,'','')
    ,@('Fire','Lab',3,'OnAfterUpdate','Turret','AddVariable','Shots',1,'','')
)
Set-Lab @(,@('Gun','Lab','','','',$true,'Turret',3,5,0)) @(,(Body Gun Static)) @(,@('Shots','Number',0,'Scene')) $turretRules @(,@('Fire','Self.Timer.Cool','EQ',0))
Assert-Valid 'シーン 2 ・オブジェクト 1 ・ルール 1' 'a turret validates'
$null = Invoke-With PlayScene 'Lab'
$null = Invoke-With StepScene 50
Assert-Equal "$(Get-Var Shots)|$(Get-Actor 'Bullet#5' Alive)" '5|True' 'one shot every 200 ms, through its own turret'
$null = Invoke-Macro StopGame
Clear-TableRows $typesTable
Clear-TableRows $defaultsTable

# Turn AI. The hunter goes round the wall of column 5 and the rock, 9 steps, then bumps the
# hero. Wander walks the same way again on Retry; Seek with no target in reach walks as it does.
$huntObjects = @(
    @('Me','Grid','','','',$true,'Player',4,2,0), @('Hunter','Grid','','','',$true,'Enemy',6,2,0), @('Rock','Grid','','','',$true,'Block',6,4,0)
)
$huntOverrides = @(
    (Body Me Kinematic), @('Me','Controller','Type','GridTurn'), (Body Hunter Kinematic), @('Hunter','Controller','Type','Seek')
    @('Hunter','Controller','TargetTag','Player'), @('Hunter','Controller','Range',10), (Body Rock Static)
)
$huntRules = @(,@('Hit','Grid',1,'OnInteract','Player','AddVariable','Hits',1,'',''))
Set-Lab $huntObjects $huntOverrides @(,@('Hits','Number',0,'Scene')) $huntRules @(,@('Hit','Other.Tag','EQ','Enemy'))
Assert-Valid 'シーン 2 ・オブジェクト 3 ・ルール 1' 'a hunter validates'
$null = Invoke-With PlayScene 'Grid'
$was = '6|2'
for ($k = 1; $k -le 9; $k++) {
    Press Wait
    $now = Get-Pos Hunter
    $a = $was -split '\|'
    $b = $now -split '\|'
    if ([Math]::Abs($a[0] - $b[0]) + [Math]::Abs($a[1] - $b[1]) -ne 1) { throw "turn ${k}: the hunter went from $was to $now" }
    if ($now -in @('5|2','5|3','5|4','6|4')) { throw "turn ${k}: the hunter is in a wall at $now" }
    $was = $now
}
Assert-Equal "$was|$(Get-Var Hits)" '4|3|0' 'the shortest way round, next to the hero'
Press Wait
Assert-Equal "$(Get-Pos Hunter)|$(Get-Var Hits)|$(Get-Pos Me)" '4|3|1|4|2' 'it bumps the hero instead of moving'
$null = Invoke-Macro StopGame
$overrideTable.DataBodyRange.Cells.Item(4, 4).Value2 = 'Wander'
$null = Invoke-With PlayScene 'Grid'
$walk = Get-Walk 12
$null = Invoke-Macro Retry
Assert-Equal (Get-Walk 12) $walk 'the same seed wanders the same way'
if (($walk -split ' ' | Select-Object -Unique).Count -lt 2) { throw "the wanderer never moved: $walk" }
if (($walk -split ' ') | Where-Object { $_ -in @('5|2','5|3','5|4','6|4','4|2') }) { throw "the wanderer entered a wall or a body: $walk" }
$null = Invoke-Macro StopGame
$overrideTable.DataBodyRange.Cells.Item(4, 4).Value2 = 'Seek'
$overrideTable.DataBodyRange.Cells.Item(5, 4).Value2 = 'Nobody'
$null = Invoke-With PlayScene 'Grid'
Assert-Equal (Get-Walk 12) $walk 'Seek with no target wanders'
$null = Invoke-Macro StopGame
$overrideTable.DataBodyRange.Cells.Item(5, 4).Value2 = 'Player'
$overrideTable.DataBodyRange.Cells.Item(6, 4).Value2 = 3
$null = Invoke-With PlayScene 'Grid'
Assert-Equal (Get-Walk 1) ($walk -split ' ')[0] 'and so with the target beyond Range'
$null = Invoke-Macro StopGame
# Ignore in Turn: the hero walks into the rock's cell.
Set-TableRows $overrideTable ($huntOverrides + @(,@('Me','Body','Ignore','Block')))
$objectTable.DataBodyRange.Rows.Item(3).Value2 = @('Rock','Grid','','','',$true,'Block',3,2,0)
$null = Invoke-With PlayScene 'Grid'
Press MoveLeft
Assert-Equal "$(Get-Pos Me)|$(Get-Var Hits)" '3|2|0' 'into the cell of an ignored body'
$null = Invoke-Macro StopGame
$overrideTable.DataBodyRange.Cells.Item(8, 4).Value2 = 'Block Enemy'
$null = Invoke-With PlayScene 'Grid'
$null = Get-Walk 14
Assert-Equal (Get-Var Hits) 0 'Seek does not hunt one that ignores it'
$null = Invoke-Macro StopGame
$overrideTable.DataBodyRange.Cells.Item(3, 4).Value2 = 'Dynamic'
Assert-Rejected Hierarchy $objectTable.DataBodyRange.Cells.Item(2, 1).Address(0,0) 'Seek on a Dynamic body'
$overrideTable.DataBodyRange.Cells.Item(3, 4).Value2 = 'Kinematic'
$overrideTable.DataBodyRange.Rows.Item(5).Value2 = @('Hunter','Controller','Speed',5)
Assert-Rejected Hierarchy $objectTable.DataBodyRange.Cells.Item(2, 1).Address(0,0) 'Seek without TargetTag'
Set-Row $overrideTable.DataBodyRange.Rows.Item(5) $huntOverrides[4]
$objectTable.DataBodyRange.Cells.Item(2, 2).Value2 = 'Lab'
Assert-Rejected Hierarchy $objectTable.DataBodyRange.Cells.Item(2, 1).Address(0,0) 'Seek in a Realtime scene'
$objectTable.DataBodyRange.Cells.Item(2, 2).Value2 = 'Grid'
Assert-Valid 'シーン 2 ・オブジェクト 3 ・ルール 1' 'the hunter restored'
# A child follows a turn of facing that moved no one: the hero bumps the rock on its left.
Set-Lab @(@('Me','Grid','','','',$true,'Player',4,2,0), @('Badge','Grid','','Me','',$true,'Badge',5,2,0), @('Rock','Grid','','','',$true,'Block',3,2,0)) @(
    (Body Me Kinematic), @('Me','Controller','Type','GridTurn'), (Body Rock Static)) @() @() @()
$null = Invoke-With PlayScene 'Grid'
Press MoveLeft
Assert-Equal "$(Get-Pos Me)|$(Get-Pos Badge)|$(Get-Actor Me Facing)" '4|2|3|2|-1' 'Turn: the badge turned with the hero'
$null = Invoke-Macro StopGame
Set-Lab @() @() @() @() @()
$null = Invoke-With SetManualClock $false
$homeTab.Activate()
Write-Output 'Stage 8 tests passed'

# --- Stage 9: one-shot animations, effects, floating text and particles, tile pictures, camera, audio
# docs/段階9計画.md. The Lab and Grid scenes of stage 7; Wide (a Follow scene) for the camera.
$null = Invoke-With SetManualClock $true
$null = Invoke-Macro ClearInjectedActions
$fxDir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
$null = New-Item -ItemType Directory $fxDir
$tilePng = Join-Path $fxDir 'tile.png'
Write-Png $tilePng 8
Write-Wav (Join-Path $fxDir 'tune.wav') 5000
Write-Wav (Join-Path $fxDir 'pop.wav') 3000
$fxSprites = @(
    @('Box','','Rect',200,200,210,''), @('Wall','','Rect',88,98,118,''), @('Spark','','Oval',250,200,40,'')
    ,@('TilePic',$tilePng,'Rect',90,60,30,'')
)
Set-TableRows $spriteTable $fxSprites
function Get-Fade { [double](Invoke-Macro CurrentFade) }
function Get-Camera([string]$field) { [double](Invoke-With CameraValue $field) }
function Get-Count([string]$joined) { if ($joined) { @($joined -split '\|').Count } else { 0 } }

# A one-shot clip: 100 + 100 + 60 ms. The spawned explosion ends 13 steps after its first one and
# removes itself in OnAnimEnd; the bomb's own clip holds its last frame, restarts when played
# again, and does not end once another picture replaced it.
Set-TableRows $clipTable @(@('Boom',1,'Box',100), @('Boom',2,'Wall',100), @('Boom',3,'Box',60))
Set-TableRows $typesTable @(,@('Boom','Boom',5,2))
Set-TableRows $defaultsTable @(,@('Boom','Sprite','SpriteID','Box'))
$animRules = @(
    @('Go','Lab',1,'OnActionDown','Bomb','Spawn','Boom','',2,0), @('Go','Lab',2,'OnActionDown','Bomb','PlayAnimOnce','Spawned','Boom','','')
    @('End','Lab',1,'OnAnimEnd','Boom','AddVariable','Ends',1,'',''), @('End','Lab',2,'OnAnimEnd','Boom','Destroy','Self','','','')
    @('Swing','Lab',1,'OnActionDown','Bomb','PlayAnimOnce','Self','Boom','',''), @('Swung','Lab',1,'OnAnimEnd','Bomb','AddVariable','Swings',1,'','')
    ,@('Stop','Lab',1,'OnActionDown','Bomb','SetSprite','Self','Wall','','')
)
$animConds = @(@('Go','Action','EQ','Fire'), @('End','Anim','EQ','Boom'), @('Swing','Action','EQ','Jump'), @('Swung','Anim','EQ','Boom'), @('Stop','Action','EQ','MoveLeft'))
Set-Lab @(,@('Bomb','Lab','','','',$true,'Bomb',3,3,0)) @(,@('Bomb','Sprite','SpriteID','Box')) @(@('Ends','Number',0,'Scene'), @('Swings','Number',0,'Scene')) $animRules $animConds
Assert-Valid 'シーン 2 ・オブジェクト 1 ・ルール 5' 'one-shot clips validate'
$null = Invoke-With PlayScene 'Lab'
Set-Held @('Fire')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 12
Assert-Equal "$(Get-Var Ends)|$(Get-Actor 'Boom#1' Alive)|$(Get-Actor 'Boom#1' AnimFrame)|$(Get-Actor 'Boom#1' SpriteID)" '0|True|3|Box' 'the explosion on its last frame'
$null = Invoke-With StepScene 1
Assert-Equal "$(Get-Var Ends)|$(Get-Actor 'Boom#1' Alive)" '1|False' 'it ended once and removed itself'
Press Jump
$null = Invoke-With StepScene 11
Assert-Equal "$(Get-Var Swings)|$(Get-Actor Bomb AnimFrame)" '0|3' 'the bomb on its last frame'
$null = Invoke-With StepScene 1
Assert-Equal (Get-Var Swings) '1' 'the bomb ends its clip'
$null = Invoke-With StepScene 20
Assert-Equal "$(Get-Var Swings)|$(Get-Actor Bomb AnimFrame)|$(Get-Actor Bomb SpriteID)|$(Get-Actor Bomb AnimID)" '1|3|Box|Boom' 'held on the last frame, ended once'
Press Jump
$null = Invoke-With StepScene 5
Press Jump
$null = Invoke-With StepScene 11
Assert-Equal "$(Get-Var Swings)|$(Get-Actor Bomb AnimFrame)" '1|3' 'played again from the first frame'
$null = Invoke-With StepScene 1
Assert-Equal (Get-Var Swings) '2' 'and ended 260 ms after the restart'
Press Jump
$null = Invoke-With StepScene 3
Press MoveLeft
$null = Invoke-With StepScene 20
Assert-Equal "$(Get-Var Swings)|$(Get-Actor Bomb SpriteID)|$(Get-Actor Bomb AnimID)" '2|Wall|' 'SetSprite cut the clip short: no end'
$null = Invoke-Macro StopGame
$cell = Get-RuleCell 3 5
$cell.Value2 = ''
Assert-Rejected Scripts $cell.Address(0,0) 'OnAnimEnd without Source'
$cell.Value2 = 'Boom'
$left = $condTable.DataBodyRange.Cells.Item(1, 2)
$left.Value2 = 'Anim'
Assert-Rejected Scripts $left.Address(0,0) 'Anim outside OnAnimEnd'
$left.Value2 = 'Action'
Clear-TableRows $typesTable
Clear-TableRows $defaultsTable

# Picture effects: Spin 90 turns the star 1.8 degrees a step; SetAngle, Blink, SetOpacity and
# SetScale change only the picture; Opacity 0 hides it.
$fxRules = @(
    @('Flash','Lab',1,'OnActionDown','Star','Blink','Self',300,'',''), @('Turn','Lab',1,'OnActionDown','Star','SetAngle','Self',45,'','')
    @('Dim','Lab',1,'OnActionDown','Star','SetOpacity','Self',40,'',''), @('Grow','Lab',1,'OnActionDown','Star','SetScale','Self','',2,0.5)
    ,@('Gone','Lab',1,'OnActionDown','Star','SetOpacity','Self',0,'','')
)
$fxConds = @(@('Flash','Action','EQ','Fire'), @('Turn','Action','EQ','Jump'), @('Dim','Action','EQ','MoveLeft'), @('Grow','Action','EQ','MoveRight'), @('Gone','Action','EQ','MoveDown'))
Set-Lab @(@('Star','Lab','','','',$true,'Star',5,5,0), @('Pad','Lab','','','',$true,'Pad',9,5,0)) @(@('Star','Sprite','Spin',90), @('Pad','Sprite','SpriteID','Box')) @() $fxRules $fxConds
Assert-Valid 'シーン 2 ・オブジェクト 2 ・ルール 5' 'picture effects validate'
$null = Invoke-With PlayScene 'Lab'
$null = Invoke-With StepScene 10
$star = Get-Shape 'Actor_Star'
Assert-Close (Get-Actor Star Angle) 18 'Spin turns the star'
Assert-Close $star.Rotation 18 'and its shape'
Press Jump
Assert-Close (Get-Actor Star Angle) 46.8 'SetAngle, then Spin goes on'
Assert-Close $star.Rotation 46.8 'the shape turned with it'
Press Fire
Assert-Equal "$($star.Visible)|$(Get-Actor Star Blinking)" '-1|True' 'blinking, shown in its first 100 ms'
$null = Invoke-With StepScene 5
Assert-Equal $star.Visible 0 'hidden in the next 100 ms'
$null = Invoke-With StepScene 10
Assert-Equal "$($star.Visible)|$(Get-Actor Star Blinking)" '-1|False' 'shown again once Blink is over'
Press MoveLeft
Assert-Close $star.Fill.Transparency 0.6 'SetOpacity 40'
Press MoveRight
$pad = Get-Shape 'Actor_Pad'
Assert-Close ($star.Width / $pad.Width) 2 'SetScale doubles the width'
Assert-Close ($star.Height / $pad.Height) 0.5 'and halves the height'
Assert-Equal "$(Get-Actor Star ScaleX)|$(Get-Actor Star ScaleY)" '2|0.5' 'kept on the actor'
Press MoveDown
Assert-Equal $star.Visible 0 'Opacity 0 hides the picture'
$null = Invoke-Macro StopGame
$cell = Get-RuleCell 3 8
$cell.Value2 = 101
Assert-Rejected Scripts $cell.Address(0,0) 'an opacity above 100'
$cell.Value2 = 40
$cell = Get-RuleCell 4 9
$cell.Value2 = 0
Assert-Rejected Scripts $cell.Address(0,0) 'a scale of 0'
$cell.Value2 = 2
$cell = Get-RuleCell 1 8
$cell.Value2 = 0.5
Assert-Rejected Scripts $cell.Address(0,0) 'a blink under 1 ms'
$cell.Value2 = 100000
Assert-Rejected Scripts $cell.Address(0,0) 'a blink over 60000 ms'
$cell.Value2 = 300

# Floating text and particles. The text rises 1.5 cells in 800 ms and goes; the 17th takes the
# oldest one's place. Particles fly at 5 to 10 cells a second, the same way again after Retry.
$popRules = @(
    @('Pop','Lab',1,'OnActionDown','Hitter','PopText','Self','Var.Dmg','',-1), @('Pop','Lab',2,'OnActionDown','Hitter','AddVariable','Dmg',1,'','')
    ,@('Spray','Lab',1,'OnActionDown','Hitter','Burst','Self','Spark',5,10)
)
Set-Lab @(,@('Hit','Lab','','','',$true,'Hitter',5,6,0)) @() @(,@('Dmg','Number',7,'Scene')) $popRules @(@('Pop','Action','EQ','Fire'), @('Spray','Action','EQ','Jump'))
Assert-Valid 'シーン 2 ・オブジェクト 1 ・ルール 2' 'text and particles validate'
$null = Invoke-With PlayScene 'Lab'
Press Fire
$null = Invoke-With StepScene 3
Assert-Equal (Invoke-Macro PopsShown) '7@5,4.85' 'the text 80 ms after it popped'
$pop = Get-Shape 'Pop_1'
Assert-Equal "$($pop.Visible)|$($pop.TextFrame2.TextRange.Text)" '-1|7' 'drawn'
$null = Invoke-With StepScene 36
Assert-Equal "$(Invoke-Macro PopsShown)|$($pop.Visible)" '|0' 'gone after 800 ms'
$null = Invoke-Macro Retry
for ($k = 1; $k -le 17; $k++) { Press Fire }
$shown = Invoke-Macro PopsShown
Assert-Equal "$(Get-Count $shown)|$(($shown -split '\|')[0] -replace '@.*', '')|$(($shown -split '\|')[1] -replace '@.*', '')" '16|23|8' 'the 17th replaced the oldest'
$null = Invoke-Macro Retry
Press Jump
$sparks = Invoke-Macro SparksShown
Assert-Equal (Get-Count $sparks) 5 'five particles'
foreach ($p in $sparks -split '\|') {
    $xy = $p -split ','
    $d = [Math]::Sqrt([Math]::Pow([double]$xy[0] - 5, 2) + [Math]::Pow([double]$xy[1] - 6, 2))
    if ($d -lt 0.099 -or $d -gt 0.201) { throw "a particle 20 ms out is $d cells away" }
}
$spark = Get-Shape 'Spark_1'
Assert-Equal "$($spark.Visible)|$($spark.AutoShapeType)|$($spark.Fill.ForeColor.RGB)|$((Get-Shape 'Spark_6').Visible)" "-1|9|$(Rgb 250 200 40)|0" 'drawn with the sprite shape and color'
$null = Invoke-Macro Retry
Press Jump
Assert-Equal (Invoke-Macro SparksShown) $sparks 'the same seed, the same burst'
$null = Invoke-With StepScene 24
# Retry made the shapes anew.
Assert-Equal "$(Invoke-Macro SparksShown)|$((Get-Shape 'Spark_1').Visible)" '|0' 'gone after 500 ms'
$null = Invoke-Macro StopGame
$cell = Get-RuleCell 3 9
$cell.Value2 = 33
Assert-Rejected Scripts $cell.Address(0,0) 'more than 32 particles'
$cell.Value2 = 5
$cell = Get-RuleCell 3 8
$cell.Value2 = 'Nope'
Assert-Rejected Scripts $cell.Address(0,0) 'particles of an unknown sprite'
$cell.Value2 = 'Spark'

# Damage numbers and particles when a foe is beaten, from the tables alone.
$foeRules = @(
    @('Hurt','Lab',1,'OnActionDown','Enemy','Damage','Self',1,'',''), @('Hurt','Lab',2,'OnActionDown','Enemy','PopText','Self',1,'',-1)
    ,@('Bang','Lab',1,'OnDestroy','Enemy','Burst','Self','Spark',12,6)
)
Set-Lab @(,@('Foe','Lab','','','',$true,'Enemy',8,5,0)) @(@('Foe','Health','HP',3), @('Foe','Sprite','SpriteID','Box')) @() $foeRules @(,@('Hurt','Action','EQ','Fire'))
Assert-Valid 'シーン 2 ・オブジェクト 1 ・ルール 2' 'a foe validates'
$null = Invoke-With PlayScene 'Lab'
Press Fire
Press Fire
Assert-Equal "$(Get-Actor Foe Alive)|$(Get-Count (Invoke-Macro PopsShown))|$(Get-Count (Invoke-Macro SparksShown))" 'True|2|0' 'two hits, two numbers'
Press Fire
Assert-Equal "$(Get-Actor Foe Alive)|$(Get-Count (Invoke-Macro PopsShown))|$(Get-Count (Invoke-Macro SparksShown))" 'False|3|12' 'beaten: a third number and a burst'
$null = Invoke-Macro StopGame

# Tile pictures: the floor's sprite is a picture, the spikes' and the water's are not.
Set-TableRows $tileTable @(
    ,@('#','床',$true,'TilePic','')
    ,@('x','とげ',$true,'Wall','Spike')
    ,@('~','水',$false,'Box','Water')
)
Set-Lab @() @() @() @() @()
Assert-Valid 'シーン 2 ・オブジェクト 0 ・ルール 0' 'tile pictures validate'
$null = Invoke-With PlayScene 'Lab'
Assert-Equal "$(Invoke-With2 ViewTilePicture 12 1)|$(Invoke-With2 ViewTilePicture 12 14)|$(Invoke-With2 ViewTilePicture 11 4)|$(Invoke-Macro TilePictureCount)" '#|||18' 'the floor drawn with its picture'
$tile = Get-Shape 'Tile_1'
Assert-Equal "$($tile.Visible)|$([int]$tile.Width)|$([int]$tile.Height)" "-1|$([int]$game.Cells.Item(4,2).Width)|$([int]$game.Cells.Item(4,2).Height)" 'one picture a cell'
Assert-Equal (Invoke-With2 ViewTile 12 1) 1 'the cell keeps its color underneath'
$null = Invoke-Macro StopGame

# The fade covers the view: FadeOut 200 from clear, FadeIn 100 from black.
$fadeRules = @(@('Dark','Lab',1,'OnActionDown','','FadeOut','',200,'',''), @('Light','Lab',1,'OnActionDown','','FadeIn','',100,'',''))
Set-Lab @() @() @() $fadeRules @(@('Dark','Action','EQ','MoveDown'), @('Light','Action','EQ','Fire'))
Assert-Valid 'シーン 2 ・オブジェクト 0 ・ルール 2' 'fades validate'
$null = Invoke-With PlayScene 'Lab'
$cover = Get-Shape 'Fade'
Assert-Equal "$(Get-Fade)|$($cover.Visible)" '0|0' 'clear at the start'
Press MoveDown
$null = Invoke-With StepScene 4
Assert-Close (Get-Fade) 0.5 'half dark after 100 ms'
Assert-Close $cover.Fill.Transparency 0.5 'the cover half see-through'
Assert-Equal $cover.Visible -1 'and shown'
$null = Invoke-With StepScene 10
Assert-Close (Get-Fade) 1 'black, and it stays'
Press Fire
Assert-Close (Get-Fade) 0.8 'FadeIn starts from black'
$null = Invoke-With StepScene 4
Assert-Equal "$(Get-Fade)|$($cover.Visible)" '0|0' 'clear again'
$null = Invoke-Macro StopGame
$cell = Get-RuleCell 1 8
$cell.Value2 = 0
Assert-Rejected Scripts $cell.Address(0,0) 'a fade of 0 ms'
$cell.Value2 = 200

# Dark, then on to Grid, which starts uncovered and opens with a slow FadeIn from black.
$moveRules = @(
    @('Exit','Lab',1,'OnActionDown','','FadeOut','',100,'',''), @('Exit','Lab',2,'OnActionDown','','SetTimer','Go',100,'','')
    @('Go','Lab',1,'OnTimer','','LoadScene','Grid','','',''), @('In','Grid',1,'OnStart','','FadeIn','',1000,'','')
)
Set-Lab @() @() @() $moveRules @(@('Exit','Action','EQ','Fire'), @('Go','Timer','EQ','Go'))
Assert-Valid 'シーン 2 ・オブジェクト 0 ・ルール 3' 'a dark scene change validates'
$null = Invoke-With PlayScene 'Lab'
Press Fire
Assert-Close (Get-Fade) 0.2 'going dark'
# StepScene stops at the scene change; Grid's OnStart has made it black.
$null = Invoke-With StepScene 10
Assert-Equal "$(Get-Scene)|$(Get-Fade)" 'Grid|1' 'on to Grid, black'
$null = Invoke-With StepScene 5
Assert-Close (Get-Fade) 0.9 'Grid fading in'
$null = Invoke-With StepScene 50
Assert-Equal "$(Get-Fade)|$((Get-Shape 'Fade').Visible)" '0|0' 'Grid fades in'
$null = Invoke-Macro StopGame

# Camera: Wide is 30 x 6 with a 10 x 6 view and floor pictures in its left half. The runner
# looks 3 cells ahead and the camera keeps still while its focus is within 2 of the center.
$wideRow = $sceneTable.ListRows.Add()
$wideRow.Range.Value2 = @('Wide','Realtime',30,6,10,6,'Follow','Runner',0,20,5,1,'',$false,22,24,28)
$wideMap = New-Map Wide 30 6
for ($c = 1; $c -le 30; $c++) { $wideMap.Cells.Item(7, $c).Value2 = $(if ($c -le 15) { '#' } else { 'x' }) }
Set-TableRows $bindTable @(
    @('Lab','MoveLeft','Left'), @('Lab','MoveRight','Right'), @('Lab','MoveDown','Down'), @('Lab','Jump','Space'), @('Lab','Fire','Z')
    @('Grid','MoveLeft','Left'), @('Grid','MoveRight','Right'), @('Grid','MoveUp','Up'), @('Grid','MoveDown','Down'), @('Grid','Wait','Space')
    @('Wide','Fire','Z'), @('Wide','Jump','Space'), @('Wide','MoveLeft','Left')
)
$camRules = @(
    @('Near','Wide',1,'OnActionDown','Runner','MoveTo','Self','',6.5,3), @('Far','Wide',1,'OnActionDown','Runner','MoveTo','Self','',12,3)
    ,@('Look','Wide',1,'OnActionDown','','SetCameraTarget','Post','','','')
)
Set-Lab @(@('Runner','Wide','','','',$true,'Runner',5,3,0), @('Post','Wide','','','',$true,'Post',25,3,0)) @(@('Runner','Camera','LeadX',3), @('Runner','Camera','DeadW',4)) @() $camRules @(
    @('Near','Action','EQ','Fire'), @('Far','Action','EQ','Jump'), @('Look','Action','EQ','MoveLeft'))
Assert-Valid 'シーン 3 ・オブジェクト 2 ・ルール 3' 'camera rules validate'
$null = Invoke-With PlayScene 'Wide'
Assert-Equal "$(Get-Camera Left)|$(Invoke-With2 ViewTilePicture 6 1)|$(Invoke-Macro TilePictureCount)" '3|#|10' 'centered on the point 3 ahead'
Press Fire
$null = Invoke-With StepScene 30
Assert-Equal (Get-Camera Left) 3 'still while the focus stays in the box'
Press Jump
$null = Invoke-With StepScene 60
Assert-Equal "$(Get-Camera Left)|$(Invoke-With2 ViewTilePicture 6 7)|$(Invoke-With2 ViewTilePicture 6 8)" '8|#|' 'out of the box: the box edge on the focus'
Press MoveLeft
$null = Invoke-With StepScene 60
# The post has no Camera component: centered on it, no lead, no box.
Assert-Equal "$(Get-Camera Left)|$(Invoke-With2 ViewTilePicture 6 1)|$(Invoke-Macro TilePictureCount)|$((Get-Shape 'Tile_1').Visible)" '20||10|0' 'SetCameraTarget: on to the post; pictures hidden'
$null = Invoke-Macro Retry
Assert-Equal (Get-Camera Left) 3 'Retry follows the runner again'
$null = Invoke-Macro StopGame
$wideRow.Range.Cells.Item(1, 7).Value2 = 'Fixed'
$wideRow.Range.Cells.Item(1, 8).Value2 = ''
$null = Invoke-With PlayScene 'Wide'
Assert-Equal (Get-Camera Left) 0.5 'a Fixed camera'
Press MoveLeft
$null = Invoke-With StepScene 60
Assert-Equal (Get-Camera Left) 20 'SetCameraTarget makes it follow'
$null = Invoke-Macro StopGame
$cell = Get-RuleCell 3 7
$cell.Value2 = 'Nobody'
Assert-Rejected Scripts $cell.Address(0,0) 'SetCameraTarget of an unknown object'
$cell.Value2 = 'Post'
# A target removed is let go: the next Spawn into its slot is not followed.
Set-TableRows $typesTable @(,@('Drone','Drone',5,1))
Set-TableRows $defaultsTable @(,@('Drone','Sprite','SpriteID','Box'))
$droneRules = @(
    @('Send','Wide',1,'OnActionDown','','Spawn','Drone','',25,3), @('Send','Wide',2,'OnActionDown','','SetCameraTarget','Spawned','','','')
    @('Drop','Wide',1,'OnActionDown','Drone','Destroy','Self','','',''), @('Again','Wide',1,'OnActionDown','','Spawn','Drone','',5,3)
)
Set-Rows $rulesTable $droneRules
Set-Rows $condTable @(@('Send','Action','EQ','Fire'), @('Drop','Action','EQ','Jump'), @('Again','Action','EQ','MoveLeft'))
Assert-Valid 'シーン 3 ・オブジェクト 2 ・ルール 3' 'a spawned camera target validates'
$null = Invoke-With PlayScene 'Wide'
Press Fire
$null = Invoke-With StepScene 60
Assert-Equal (Get-Camera Left) 20 'following the spawned drone'
Press Jump
$null = Invoke-With StepScene 10
Press MoveLeft
$null = Invoke-With StepScene 60
Assert-Equal "$(Get-Actor 'Drone#2' Alive)|$(Get-Camera Left)" 'True|20' 'the next drone in its slot is not followed'
$null = Invoke-Macro StopGame
Clear-TableRows $typesTable
Clear-TableRows $defaultsTable
Set-Lab @() @() @() @() @()
$wideRow.Delete()
$excel.DisplayAlerts = $false
$wideMap.Delete()
Set-TableRows $bindTable @(
    @('Lab','MoveLeft','Left'), @('Lab','MoveRight','Right'), @('Lab','MoveDown','Down'), @('Lab','Jump','Space'), @('Lab','Fire','Z')
    @('Grid','MoveLeft','Left'), @('Grid','MoveRight','Right'), @('Grid','MoveUp','Up'), @('Grid','MoveDown','Down'), @('Grid','Wait','Space')
)

# Audio: three voices of one SE, SetVolume until Retry, FadeBGM to silence, and PlayBGM
# taking over from a fade. Volumes are tiny, MCI's are ten times the table's.
$labRow = $sceneTable.DataBodyRange.Rows.Item(1)
$labRow.Cells.Item(1, 13).Value2 = 'Tune'
$labRow.Cells.Item(1, 14).Value2 = $true
Set-TableRows $audioTable @(@('Tune','BGM',(Join-Path $fxDir 'tune.wav'),2,$true), @('Pop','SE',(Join-Path $fxDir 'pop.wav'),2,$false))
$soundRules = @(
    @('Shot','Lab',1,'OnActionDown','','PlaySE','Pop','','',''), @('Quiet','Lab',1,'OnActionDown','','SetVolume','Tune',1,'','')
    @('Soft','Lab',1,'OnActionDown','','SetVolume','Pop',1,'',''), @('Fade','Lab',1,'OnActionDown','','FadeBGM','',200,'','')
    ,@('Again','Lab',1,'OnActionDown','','PlayBGM','Tune','','','')
)
$soundConds = @(@('Shot','Action','EQ','Fire'), @('Quiet','Action','EQ','Jump'), @('Soft','Action','EQ','MoveLeft'), @('Fade','Action','EQ','MoveDown'), @('Again','Action','EQ','MoveRight'))
Set-Lab @() @() @() $soundRules $soundConds
Assert-Valid 'シーン 2 ・オブジェクト 0 ・ルール 5' 'audio rules validate'
function Get-Volume([string]$alias) { Invoke-With2 AudioStatus $alias volume }
$null = Invoke-With PlayScene 'Lab'
Assert-Equal (Invoke-Macro OpenAudioAliases) 'ee_bgm|ee_se_Pop|ee_se2_Pop|ee_se3_Pop' 'three voices'
Assert-Equal "$(Get-Volume ee_bgm)|$(Get-Volume ee_se3_Pop)" '20|20' 'at the table volume'
Press Fire
Press Fire
Press Fire
Assert-Equal "$(Invoke-With AudioState ee_se_Pop)|$(Invoke-With AudioState ee_se2_Pop)|$(Invoke-With AudioState ee_se3_Pop)" 'playing|playing|playing' 'the same SE three times over'
Start-Sleep -Milliseconds 400
Press Fire
if ([int](Invoke-With2 AudioStatus ee_se_Pop position) -ge [int](Invoke-With2 AudioStatus ee_se2_Pop position)) { throw 'the fourth play did not restart the first voice' }
Press Jump
Press MoveLeft
Assert-Equal "$(Get-Volume ee_bgm)|$(Get-Volume ee_se_Pop)|$(Get-Volume ee_se3_Pop)" '10|10|10' 'SetVolume'
$null = Invoke-Macro Retry
Assert-Equal "$(Get-Volume ee_bgm)|$(Get-Volume ee_se_Pop)" '20|20' 'Retry goes back to the table'
Press MoveDown
Assert-Equal (Get-Volume ee_bgm) 18 'fading'
$null = Invoke-With StepScene 4
Assert-Equal (Get-Volume ee_bgm) 10 'half way'
$null = Invoke-With StepScene 5
Assert-Equal "$(Invoke-With AudioState ee_bgm)|$(Invoke-Macro OpenAudioAliases)" '|ee_se_Pop|ee_se2_Pop|ee_se3_Pop' 'faded out and stopped'
$null = Invoke-Macro Retry
Press MoveDown
Press MoveRight
$null = Invoke-With StepScene 10
Assert-Equal "$(Invoke-With AudioState ee_bgm)|$(Get-Volume ee_bgm)" 'playing|20' 'PlayBGM took over from the fade'
$null = Invoke-Macro StopGame
# A fade to 1 stays at 1 while the BGM plays; played again after StopBGM, it is back at 2.
(Get-RuleCell 4 9).Value2 = 1
$quiet = $rulesTable.DataBodyRange.Rows.Item(2)
$quiet.Cells.Item(1, 6).Value2 = 'StopBGM'
$quiet.Cells.Item(1, 7).Value2 = ''
$quiet.Cells.Item(1, 8).Value2 = ''
Assert-Valid 'シーン 2 ・オブジェクト 0 ・ルール 5' 'a fade to 1 validates'
$null = Invoke-With PlayScene 'Lab'
Press MoveDown
$null = Invoke-With StepScene 10
Assert-Equal "$(Invoke-With AudioState ee_bgm)|$(Get-Volume ee_bgm)" 'playing|10' 'faded to 1, still playing'
Press Jump
Press MoveRight
Assert-Equal "$(Invoke-With AudioState ee_bgm)|$(Get-Volume ee_bgm)" 'playing|20' 'played again at the table volume'
$null = Invoke-Macro StopGame
$labRow.Cells.Item(1, 13).Value2 = ''
$labRow.Cells.Item(1, 14).Value2 = $false
Clear-TableRows $audioTable

Set-Lab @() @() @() @() @()
Clear-TableRows $clipTable
Set-TableRows $spriteTable @(@('Box','','Rect',200,200,210,''), @('Wall','','Rect',88,98,118,''))
Set-TableRows $tileTable @(
    ,@('#','床',$true,'Wall','')
    ,@('x','とげ',$true,'Wall','Spike')
    ,@('~','水',$false,'Box','Water')
)
Remove-Item -LiteralPath $fxDir -Recurse -Force
$null = Invoke-With SetManualClock $false
$homeTab.Activate()
Write-Output 'Stage 9 tests passed'

# --- Stage 10: pause and menus, after the end, save and load, Persistent, mouse ----------
$null = Invoke-With SetManualClock $true
$saveTable = $wb.Sheets.Item('SaveData').ListObjects.Item('Saves')
Clear-TableRows $saveTable
function Set-Mouse([double]$x,[double]$y,[bool]$down) { $null = Invoke-Run InjectMouse @($x,$y,$down) }
function Get-SaveRow([int]$r) {
    $row = $saveTable.DataBodyRange.Rows.Item($r)
    "$($row.Cells.Item(1,1).Text)|$($row.Cells.Item(1,2).Text)|$($row.Cells.Item(1,3).Text)|$($row.Cells.Item(1,4).Text)"
}
Set-TableRows $bindTable @(
    @('Lab','Pause','P'), @('Lab','Confirm','Enter'), @('Lab','MoveUp','Up'), @('Lab','MoveDown','Down')
    @('Lab','Fire','Z'), @('Lab','Jump','Space'), @('Lab','MoveLeft','Left'), @('Lab','MoveRight','Right')
    @('Lab','Go','G'), @('Lab','Warp','W'), @('Lab','Shout','MouseLeft'), @('Grid','Confirm','Enter')
    @('Lab','Talk','T'), @('Lab','Hold','H')
)
Set-TableRows $lineTable @(@('Menu','Menu','Gold {Var.Gold} {Var.Name}',''), @('Note','','メモ',''))
Set-TableRows $choiceTable @(
    @('Menu',1,'Back','戻る',''), @('Menu',2,'Store','セーブ','')
    ,@('Menu',3,'Again','やり直す（{Var.Ticks}）','')
)
$saveVars = @(
    @('Gold','Number',5,'Game'), @('Starts','Number',0,'Game'), @('Name','Text','hero','Game'), @('Ticks','Number',0,'Scene')
    @('Seen','Bool',$false,'Scene'), @('Best','Number',0,'Persistent'), @('Mine','Number',0,'Actor'), @('Taps','Number',0,'Scene')
    @('Pokes','Number',0,'Scene'), @('Over','Bool',$false,'Scene'), @('Shouts','Number',0,'Scene'), @('Title','Text','rookie','Persistent')
)
$saveRules = @(
    @('Tick','Lab',1,'OnAfterUpdate','','AddVariable','Ticks',1,'',''), @('Begin','Lab',1,'OnStart','','AddVariable','Starts',1,'','')
    @('Menu','Lab',1,'OnPause','','ShowDialogue','','Menu','',''), @('Back','Lab',1,'OnChoice','','Resume','','','','')
    @('Again','Lab',1,'OnChoice','','Retry','','','',''), @('Store','Lab',1,'OnChoice','','SaveGame','Slot1','','','')
    @('Hit','Lab',1,'OnActionDown','Hero','AddVariable','Gold',1,'',''), @('Hit','Lab',2,'OnActionDown','Hero','MoveTo','Self','',4,5)
    @('Hit','Lab',3,'OnActionDown','Hero','Damage','Self',2,'',''), @('Hit','Lab',4,'OnActionDown','Hero','SetVariable','Mine',7,'','')
    @('Hit','Lab',5,'OnActionDown','Hero','Destroy','Gem','','',''), @('Hit','Lab',6,'OnActionDown','Hero','SetTimer','Bell',500,'','')
    @('Hit','Lab',7,'OnActionDown','Hero','SetFlag','Rang','','',''), @('Score','Lab',1,'OnActionDown','','AddVariable','Best',10,'','')
    @('Load','Lab',1,'OnActionDown','','LoadGame','Slot1','','',''), @('Drop','Lab',1,'OnActionDown','','DeleteSave','Slot1','','','')
    @('Has','Lab',1,'OnAfterUpdate','','SetVariable','Seen',$true,'',''), @('None','Lab',1,'OnAfterUpdate','','SetVariable','Seen',$false,'','')
    @('Done','Lab',1,'OnActionDown','','Win','Grid','','',''), @('Walk','Lab',1,'OnActionDown','Hero','MoveTo','Self','','Mouse.X','Mouse.Y')
    @('Warp','Lab',1,'OnActionDown','Hero','MoveTo','Self','','Var.Gold',2), @('Tap','Lab',1,'OnClick','','AddVariable','Taps',1,'','')
    @('Poke','Lab',1,'OnClick','Rock','AddVariable','Pokes',1,'',''), @('Inside','Lab',1,'OnAfterUpdate','','SetVariable','Over',$true,'','')
    @('Outside','Lab',1,'OnAfterUpdate','','SetVariable','Over',$false,'',''), @('Shout','Lab',1,'OnActionDown','','AddVariable','Shouts',1,'','')
    @('Lose','Grid',1,'OnActionDown','','GameOver','','','',''), @('Talk','Lab',1,'OnActionDown','','ShowDialogue','','Note','','')
    ,@('Hold','Lab',1,'OnActionDown','','Pause','','','','')
)
$saveConds = @(
    @('Back','Choice','EQ','Back'), @('Again','Choice','EQ','Again'), @('Store','Choice','EQ','Store'), @('Hit','Action','EQ','Fire')
    @('Score','Action','EQ','Jump'), @('Load','Action','EQ','MoveLeft'), @('Drop','Action','EQ','MoveRight'), @('Has','Saved.Slot1','EQ',$true)
    @('None','Saved.Slot1','EQ',$false), @('Done','Action','EQ','MoveDown'), @('Walk','Action','EQ','Go'), @('Warp','Action','EQ','Warp')
    @('Inside','Mouse.InView','EQ',$true), @('Outside','Mouse.InView','EQ',$false), @('Shout','Action','EQ','Shout'), @('Lose','Action','EQ','Confirm')
    @('Talk','Action','EQ','Talk'), @('Hold','Action','EQ','Hold')
)
Set-Lab @(@('Hero','Lab','','','',$true,'Hero',3,5,0), @('Rock','Lab','','','',$true,'Rock',10,5,0), @('Gem','Lab','','','',$true,'Gem',6,5,0)) @(
    @('Hero','Sprite','SpriteID','Box'), @('Hero','Health','HP',5)) $saveVars $saveRules $saveConds
Assert-Valid 'シーン 2 ・オブジェクト 3 ・ルール 23' 'stage 10 rules validate'
# The real pointer is wherever it is; the tests place it.
Set-Mouse 50 50 $false
$null = Invoke-With PlayScene 'Lab'
Assert-Equal "$(Get-Var Starts)|$(Get-Var Gold)|$(Get-Var Ticks)|$(Invoke-Macro SheetGuarded)|$(Get-Var Title)" '1|5|0|True|rookie' 'Lab starts; it reads the mouse, so the sheet is protected'

# Pause: the world stops, OnPause opens the menu, the dialogue works.
$null = Invoke-With StepScene 3
Press Pause
Assert-Equal "$(Get-Var Ticks)|$(Invoke-Macro IsPaused)|$(Get-Message)" '3|True|一時停止' 'Pause stops the world'
Assert-Equal (Get-Dialogue) 'Menu|Gold 5 hero|▶ 戻る|    セーブ|    やり直す（3）' 'OnPause opens the menu, the values inserted'
$null = Invoke-With StepScene 5
Assert-Equal (Get-Var Ticks) 3 'nothing moves while paused'
Press Pause
Assert-Equal "$(Get-Var Ticks)|$(Invoke-Macro IsPaused)|$(Get-Dialogue)|$(Get-Message)" '4|False||プレイ中' 'the Pause key again resumes and closes the menu'
Press Pause
Press Confirm
Assert-Equal "$(Get-Var Ticks)|$(Invoke-Macro IsPaused)|$(Get-Dialogue)" '5|False|' 'the menu resumes'
Press Pause
Press MoveDown
Press MoveDown
Assert-Equal (Get-Dialogue) 'Menu|Gold 5 hero|    戻る|    セーブ|▶ やり直す（5）' 'the cursor moves while paused'
Press Confirm
Assert-Equal "$(Get-Var Ticks)|$(Get-Var Starts)|$(Invoke-Macro IsPaused)|$(Get-LastLog)" '1|1|False|Lab|Retry' 'the menu retries'

# Save from the menu, change the world, load it back.
Press Fire
Assert-Equal "$(Get-Var Gold)|$(Get-Pos Hero)|$(Get-Actor Hero HP)|$(Get-Own Hero Mine)|$(Invoke-With HasActor Gem)|$(Get-Flag Rang)|$(Get-Var Ticks)" '6|4|5|3|7|False|True|3' 'Fire changes the world'
Press Pause
Press MoveDown
Press Confirm
$bell = [double](Invoke-With SceneTimer Bell)
if ($bell -le 0 -or $bell -ge 500) { throw "the timer is running: $bell" }
$sceneRow = (Get-SaveRow 1) -split '\|'
Assert-Equal "$(Invoke-Macro IsPaused)|$(Get-Dialogue)|$($sceneRow[0..2] -join '|')" 'True||Slot1|Scene|Lab' 'SaveGame writes SaveData; still paused'
if ($sceneRow[3] -notmatch '^\d{4}/\d\d/\d\d \d\d:\d\d:\d\d$') { throw "the save time: $($sceneRow[3])" }
Press Pause
Assert-Equal "$(Get-Var Ticks)|$(Get-Var Seen)" '4|True' 'Saved.Slot1 after SaveGame'
Press Fire
Press Warp
Assert-Equal "$(Get-Var Gold)|$(Get-Pos Hero)" '7|7|2' 'changed after the save'
Press MoveLeft
Assert-Equal "$(Get-Var Gold)|$(Get-Var Starts)|$(Get-Var Ticks)|$(Get-Pos Hero)|$(Get-Actor Hero HP)|$(Get-Own Hero Mine)|$(Invoke-With HasActor Gem)|$(Get-Flag Rang)" '6|1|4|4|5|3|7|False|True' 'LoadGame, without OnStart'
Assert-Equal "$(Invoke-With SceneTimer Bell)|$(Get-LastLog)" "$($bell - 20)|Lab|LoadGame" 'the timer goes on from the save'
Press Fire
$null = Invoke-Macro Retry
Assert-Equal "$(Get-Var Gold)|$(Get-Var Ticks)|$(Get-Pos Hero)|$(Invoke-With SceneTimer Bell)" "6|3|4|5|$bell" 'Retry after a load loads the slot again'

# Persistent: kept through Retry, written when the run ends, read at the next Play.
Press Jump
Assert-Equal (Get-Var Best) 10 'a Persistent variable'
$null = Invoke-Macro Retry
Assert-Equal (Get-Var Best) 10 'Retry keeps a Persistent value'
$null = Invoke-Macro StopGame
Assert-Equal "$(Get-SaveRow 1)|$(Invoke-Macro SheetGuarded)" '|Persistent|Best|10|False' 'the value on SaveData; Stop unprotects the sheet'
$null = Invoke-With PlayScene 'Lab'
Assert-Equal "$(Get-Var Best)|$(Get-Var Gold)|$(Get-Var Starts)" '10|5|1' 'Play reads Persistent values from SaveData'
Press MoveLeft
Assert-Equal "$(Get-Var Gold)|$(Get-Var Name)|$(Get-Pos Hero)|$(Get-Own Hero Mine)|$(Get-Actor Hero HP)|$(Get-Flag Rang)|$(Get-Var Best)|$(Invoke-With HasActor Gem)" '6|hero|4|5|7|3|True|10|False' 'a save read back from the sheet'
Press MoveRight
Assert-Equal "$(Get-Var Seen)|$($saveTable.ListRows.Count)" 'False|1' 'DeleteSave leaves the Persistent row'
Press MoveLeft
Assert-Equal "$(Get-Status)|$(Get-Scene)" '警告：セーブ Slot1 がないのでロードしません|Lab' 'loading a missing slot only warns'

# The mouse, injected in world coordinates.
Set-Mouse 10 5 $false
$null = Invoke-With StepScene 1
Assert-Equal "$(Invoke-Macro MouseState)|$(Get-Var Over)" '10|5|True|False|True' 'the pointer over the view'
Set-Mouse 10.2 5.3 $true
$null = Invoke-With StepScene 1
Assert-Equal "$(Get-Var Taps)|$(Get-Var Pokes)|$(Get-Var Shouts)" '1|1|1' 'a click on the rock; MouseLeft is a key too'
$null = Invoke-With StepScene 3
Assert-Equal "$(Get-Var Taps)|$(Get-Var Shouts)" '1|1' 'held, it clicks once'
Set-Mouse 3 5 $false
$null = Invoke-With StepScene 1
Set-Mouse 3 5 $true
$null = Invoke-With StepScene 1
Assert-Equal "$(Get-Var Taps)|$(Get-Var Pokes)" '2|1' 'a click beside the rock'
Set-Mouse 50 5 $true
$null = Invoke-With StepScene 1
Assert-Equal "$(Invoke-Macro MouseState)|$(Get-Var Over)|$(Get-Var Taps)" '3|5|False|True|False|2' 'off the view: no click, the last cell stays, the press goes on'
Set-Mouse 50 5 $false
$null = Invoke-With StepScene 1
Set-Mouse 50 5 $true
$null = Invoke-With StepScene 1
Set-Mouse 10 5 $true
$null = Invoke-With StepScene 1
Assert-Equal "$(Get-Var Taps)|$(Get-Var Shouts)|$(Invoke-Macro MouseState)" '2|2|10|5|True|False' 'a press dragged in from outside is no click'
Set-Mouse 8 9 $false
Press Go
Assert-Equal (Get-Pos Hero) '8|9' 'MoveTo the cell under the mouse'
Press Warp
Assert-Equal (Get-Pos Hero) '6|2' 'MoveTo a Number variable'
Press Pause
Set-Mouse 10 5 $true
$null = Invoke-With StepScene 2
Set-Mouse 10 5 $false
Press Pause
Assert-Equal "$(Get-Var Taps)|$(Get-Var Shouts)|$(Invoke-Macro IsPaused)" '2|2|False' 'no click while paused'
$pane = $null
try { $pane = $excel.ActiveWindow.ActivePane } catch { }
if ($pane) {
    $shape = Get-Shape 'Actor_Hero'
    $px = [double]$pane.PointsToScreenPixelsX($shape.Left + $shape.Width / 2)
    $py = [double]$pane.PointsToScreenPixelsY($shape.Top + $shape.Height / 2)
    Assert-Equal (Invoke-With2 CellAtPixel $px $py) '6|2' 'screen pixels to the cell'
} else { Write-Output 'CellAtPixel skipped: no window' }
Assert-Equal (Invoke-With2 CellAtPixel -100000 -100000) '' 'a pixel off the view'
Assert-Equal "$(Invoke-With2 CentreMargin 1000 600)|$(Invoke-With2 CentreMargin 500 600)" '200|0' 'the margin that centres a screen, none when it does not fit'
$null = Invoke-Macro ClearInjectedMouse
# A key held into the Retry action is held there, not pressed again.
Press Pause
Press MoveDown
Press MoveDown
Set-Held @('Confirm','Fire')
$null = Invoke-With StepScene 1
$null = Invoke-With StepScene 2
Assert-Equal "$(Get-Var Gold)|$(Get-Pos Hero)" '6|4|5' 'Retry loads the slot again; the held Fire does not fire'
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 1

# The Pause key waits while a dialogue of the world is open; the Pause action pauses.
Press Talk
Press Pause
Assert-Equal "$(Invoke-Macro IsPaused)|$(Get-Dialogue)" 'False||メモ  ▼' 'no pause over a dialogue of the world'
Press Confirm
Press Hold
Assert-Equal "$(Invoke-Macro IsPaused)|$(((Get-Dialogue) -split '\|')[0])|$(Get-Message)" 'True|Menu|一時停止' 'the Pause action'
Press Pause
Assert-Equal "$(Invoke-Macro IsPaused)|$(Get-Dialogue)" 'False|' 'and the key resumes'

# Win to a scene, GameOver to play again, both on Confirm.
Press MoveDown
Assert-Equal "$(Get-LastLog)|$(Get-Message)" "Lab|Win|クリア！`nEnter：次へ" 'Win names the next scene'
Press Confirm
Assert-Equal "$(Get-Scene)|$(Get-Var Gold)|$(Invoke-Macro MessageText)|$(Invoke-Macro SheetGuarded)" 'Grid|6|プレイ中|False' 'Confirm goes on with the Game variables'
Set-Held @('Confirm')
$null = Invoke-With StepScene 1
$null = Invoke-With StepScene 3
Assert-Equal "$(Get-LastLog)|$(Invoke-Macro MessageText)|$(Get-Scene)" "Grid|GameOver|ゲームオーバー`nEnter：やり直す|Grid" 'a Confirm held at the end does not go on'
$null = Invoke-Macro ClearInjectedActions
$null = Invoke-With StepScene 1
Press Confirm
Assert-Equal "$(Get-Scene)|$(Invoke-Macro MessageText)|$(Get-Var Gold)" 'Grid|プレイ中|6' 'Confirm plays it again'
$null = Invoke-Macro StopGame

# What the loader refuses.
Assert-RuleRejected 3 5 'Hero' 'OnPause with a Source'
Assert-RuleRejected 4 7 'Hero' 'Resume with a Target'
Assert-RuleRejected 6 8 'x' 'SaveGame with a Value'
Assert-RuleRejected 19 7 'Nowhere' 'Win to an unknown scene'
Assert-RuleRejected 20 9 'Mouse.Z' 'an unknown place'
Assert-RuleRejected 21 9 'Var.Name' 'a Text variable as a place'
Assert-RuleRejected 1 9 'Mouse.X' 'a place outside MoveTo and Spawn'
$textCell = $lineTable.DataBodyRange.Cells.Item(1, 3).Address(0,0)
Test-Cell UI $textCell '{Var.Nope}' 'an unknown variable in a line'
Test-Cell UI $textCell 'Gold {Var.Gold' 'an unclosed insertion'
Test-Cell UI $textCell '{Var.Mine}' 'an Actor variable in a line'
Test-Cell UI ($choiceTable.DataBodyRange.Cells.Item(1, 4).Address(0,0)) '{Var.Nope}' 'an unknown variable in a choice'
Assert-Valid 'シーン 2 ・オブジェクト 3 ・ルール 23' 'restored'

Set-Lab @() @() @() @() @()
foreach ($t in @($lineTable, $choiceTable, $saveTable)) { Clear-TableRows $t }
$null = Invoke-With SetManualClock $false
$homeTab.Activate()
Write-Output 'Stage 10 tests passed'

# --- Stage 11: Functions tables, the debug halt, the Scene sheet, new scenes, partial import --
$null = Invoke-With SetManualClock $true
$funcSheet = $wb.Sheets.Item('Functions')
# Tables left by a template import go first.
foreach ($t in @($funcSheet.ListObjects | ForEach-Object { $_ })) { $t.Delete() }
function New-FunctionTable([string]$name,[int]$row,[int]$column,$rows) {
    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt $rows[$r].Count; $c++) { $funcSheet.Cells.Item($row + $r, $column + $c).Formula = "$($rows[$r][$c])" }
    }
    $area = $funcSheet.Range($funcSheet.Cells.Item($row, $column), $funcSheet.Cells.Item($row + $rows.Count - 1, $column + $rows[0].Count - 1))
    $table = $funcSheet.ListObjects.Add(1, $area, $null, 1)
    $table.Name = $name
    $table
}
function Get-Status { $homeTab.Range('BE3').Text }
# Levels: NeedExp 0, 10, 20 and MaxHP 10, 15, 20, the later rows by formulas.
$levels = New-FunctionTable Levels 6 2 @(
    ,@('Level','NeedExp','MaxHP')
    ,@(1,0,10)
    ,@(2,'=C7+10','=D7+5')
    ,@(3,'=C8*2','=D8+5')
)
$drops = New-FunctionTable Drops 6 6 @(
    ,@('Item','Weight','Gold')
    ,@('Coin',3,5)
    ,@('Gem',1,50)
    ,@('None',0,0)
)
$funcVars = @(
    @('EXP','Number',0,'Scene'), @('Level','Number',1,'Scene'), @('MaxHP','Number',0,'Scene'), @('Item','Text','','Scene')
    ,@('Gain','Number',0,'Scene')
)
$funcRules = @(
    @('Lv','Lab',1,'OnAfterUpdate','','LookupFloor','Level','Levels.Level','Var.EXP','NeedExp'), @('Lv','Lab',2,'OnAfterUpdate','','Lookup','MaxHP','Levels.MaxHP','Var.Level','')
    @('Earn','Lab',1,'OnActionDown','','AddVariable','EXP',7,'',''), @('Draw','Lab',1,'OnActionDown','','PickRow','Item','Drops.Item','','')
    ,@('Miss','Lab',1,'OnActionDown','','Lookup','Gain','Drops.Gold','Ruby','')
)
$funcConds = @(@('Earn','Action','EQ','Fire'), @('Draw','Action','EQ','Jump'), @('Miss','Action','EQ','MoveLeft'))
Set-Lab @() @() $funcVars $funcRules $funcConds
Assert-Valid 'シーン 2 ・オブジェクト 0 ・ルール 4' 'stage 11 lookups validate'
$null = Invoke-With PlayScene 'Lab'
$null = Invoke-With StepScene 1
Assert-Equal "$(Get-Var Level)|$(Get-Var MaxHP)" '1|10' 'the first level'
$seen = @()
foreach ($n in 1..3) { Press Fire; $seen += "$(Get-Var EXP):$(Get-Var Level):$(Get-Var MaxHP)" }
Assert-Equal ($seen -join ' ') '7:1:10 14:2:15 21:3:20' 'LookupFloor by a key column, Lookup by the level; formulas read'
$picks = @(1..30 | ForEach-Object { Press Jump; Get-Var Item })
$coins = @($picks | Where-Object { $_ -eq 'Coin' }).Count
$gems = @($picks | Where-Object { $_ -eq 'Gem' }).Count
if ($picks -contains 'None' -or $coins -le $gems -or $gems -eq 0) { throw "PickRow by weight: $($picks -join ',')" }
$null = Invoke-Macro Retry
$again = @(1..30 | ForEach-Object { Press Jump; Get-Var Item })
Assert-Equal ($again -join ',') ($picks -join ',') 'the same Seed draws the same rows'
Press MoveLeft
Assert-Equal "$(Get-Status)|$(Get-Var Gain)" '警告：表 Drops に鍵 Ruby の行がないので Gain は変わりません|0' 'a key with no row only warns'
$null = Invoke-Macro StopGame
# A parameter changed on the sheet applies from the next Play.
$funcSheet.Range('C8').Formula = '=C7+100'
$null = Invoke-With PlayScene 'Lab'
Press Fire
Press Fire
Assert-Equal "$(Get-Var EXP)|$(Get-Var Level)" '14|1' 'the formula is read again at Play'
$null = Invoke-Macro StopGame
$funcSheet.Range('C8').Formula = '=C7+10'
# What the loader refuses.
Assert-RuleRejected 1 8 'Levels.Nope' 'an unknown column'
Assert-RuleRejected 1 8 'Nope.Level' 'an unknown table'
Assert-RuleRejected 1 7 'Item' 'a Text variable for a Number column'
Assert-RuleRejected 1 10 'Nope' 'an unknown key column'
Assert-RuleRejected 2 9 'Var.Item' 'a Text key for a Number column'
Assert-RuleRejected 4 9 3 'PickRow with a key'
Assert-RuleRejected 5 9 '' 'Lookup without a key'
function Test-Formula([string]$address,[string]$formula,$case) {
    $cell = $funcSheet.Range($address)
    $before = $cell.Formula
    $cell.Formula = $formula
    Assert-Rejected Functions $address $case
    $cell.Formula = $before
}
Test-Formula B8 '1' 'a repeated key'
Test-Formula D9 '=1/0' 'an error value'
Test-Formula D8 'many' 'a column of mixed kinds'
Test-Formula G8 '-1' 'a negative weight'
Test-Formula D9 '=Settings!B6' 'a formula that looks at another sheet'
Assert-Valid 'シーン 2 ・オブジェクト 0 ・ルール 4' 'lookups restored'

# The debug halt: the world, keys and clicks wait; one step at a time.
$manyVars = @(1..45 | ForEach-Object { ,@("V$_",'Number',$_,'Scene') })
Set-Lab @(,@('Ball','Lab','','','',$true,'Ball',3,5,0)) @(
    @('Ball','Sprite','SpriteID','Box'), @('Ball','Body','Type','Kinematic'), @('Ball','Body','VX',5), @('Ball','Health','HP',3)
) ($funcVars + @(,@('Mine','Number',0,'Actor')) + $manyVars) @(
    @('Ready','Lab',1,'OnStart','','SetFlag','Ready','','',''), @('Ready','Lab',2,'OnStart','','SetTimer','Bell',200,'','')
    @('Earn','Lab',1,'OnActionDown','','AddVariable','EXP',7,'',''), @('Ring','Lab',1,'OnTimer','','Win','','','','')
    ,@('Turn','Grid',1,'OnTurn','','AddVariable','EXP',1,'','')
) @(,@('Earn','Action','EQ','Fire'))
Set-TableRows $hudTable @(,@('Lab',1,'経験値','EXP',''))
Assert-Valid 'シーン 2 ・オブジェクト 1 ・ルール 4' 'stage 11 halt validates'
$null = Invoke-With PlayScene 'Lab'
$null = Invoke-With StepScene 1
$x = [double](Get-Actor Ball X)
$steps = Invoke-Macro CurrentSteps
$null = Invoke-Macro DebugHalt
$null = Invoke-With StepScene 5
Set-Held @('Fire')
$null = Invoke-With StepScene 1
$null = Invoke-Macro ClearInjectedActions
Assert-Equal "$(Get-Actor Ball X)|$(Invoke-Macro CurrentSteps)|$(Get-Var EXP)|$(Invoke-Macro IsHalted)|$(Invoke-Macro MessageText)" "$x|$steps|0|True|調べ中" 'halted: nothing moves, no key counts'
Assert-Equal (Invoke-With DebugPanelText 'フラグ') 'Ready,TRUE' 'the flags'
if ((Invoke-With DebugPanelText 'タイマー') -notmatch '^Bell,\d+,シーン$') { throw "the timers: $(Invoke-With DebugPanelText 'タイマー')" }
Assert-Equal (Invoke-With DebugPanelText '個体') "Ball,Ball,$x, 5 / 5, 0,HP 3  Active  Mine=0" 'the actors'
$shownVars = @((Invoke-With DebugPanelText '変数') -split '\|')
Assert-Equal "$($shownVars[0])|$($shownVars.Count)|$($shownVars[-1])" 'EXP,0,Scene|41|ほか 10 件' 'the variables, 40 and the rest counted'
$null = Invoke-Macro DebugStepOnce
Assert-Near (Get-Actor Ball X) ($x + 0.1) 'one step moves 5 x 20 ms'
Assert-Equal "$(Invoke-Macro CurrentSteps)|$(Invoke-Macro IsHalted)|$(Invoke-Macro MessageText)" "$($steps + 1)|True|調べ中" 'still halted after the step'
$null = Invoke-Macro DebugResume
Assert-Equal "$(Invoke-Macro MessageText)|$(Invoke-With DebugPanelText 'フラグ')" 'プレイ中|' 'resumed, the panel cleared'
# The mouse scene's sheet is protected while its HUD changes.
Press Fire
Assert-Equal "$(Invoke-Macro SheetGuarded)|$(Invoke-With HudShownText 1)" 'True|7' 'the HUD changes on a protected sheet'
$null = Invoke-Macro DebugHalt
for ($n = 0; $n -lt 12 -and (Get-LastLog) -ne 'Lab|Win'; $n++) { $null = Invoke-Macro DebugStepOnce }
Assert-Equal "$(Get-LastLog)|$(Invoke-Macro IsHalted)|$(Invoke-Macro MessageText)" 'Lab|Win|True|調べ中' 'a step that wins, waiting for Confirm, stays halted'
$null = Invoke-Macro DebugResume
if ((Invoke-Macro MessageText) -notlike 'クリア！*') { throw "the end shows again: $(Invoke-Macro MessageText)" }
$null = Invoke-Macro StopGame
Clear-TableRows $hudTable
# Without a Confirm key nothing waits after the win: the halt ends with the run.
$confirmRows = @()
for ($i = $bindTable.ListRows.Count; $i -ge 1; $i--) {
    $cells = $bindTable.DataBodyRange.Rows.Item($i)
    if ($cells.Cells.Item(1, 1).Text -eq 'Lab' -and $cells.Cells.Item(1, 2).Text -eq 'Confirm') {
        $confirmRows += ,@(1..3 | ForEach-Object { $cells.Cells.Item(1, $_).Text })
        $null = $bindTable.ListRows.Item($i).Delete()
    }
}
if ($confirmRows.Count -eq 0) { throw 'Lab has no Confirm key to take away' }
$null = Invoke-With PlayScene 'Lab'
$null = Invoke-Macro DebugHalt
$logged = $log.ListRows.Count
for ($n = 0; $n -lt 12 -and $log.ListRows.Count -eq $logged; $n++) { $null = Invoke-Macro DebugStepOnce }
Assert-Equal "$(Get-LastLog)|$(Invoke-Macro IsHalted)|$(Invoke-With DebugPanelText 'フラグ')" 'Lab|Win|False|' 'a step that ends the run ends the halt'
if ((Invoke-Macro MessageText) -notlike 'クリア！*') { throw "the end shows: $(Invoke-Macro MessageText)" }
foreach ($row in $confirmRows) { Set-Row $bindTable.ListRows.Add().Range $row }
$null = Invoke-With PlayScene 'Grid'
$null = Invoke-Macro DebugHalt
$null = Invoke-Macro DebugStepOnce
Assert-Equal "$(Get-Var EXP)|$(Invoke-Macro IsHalted)" '1|True' 'a Turn step is a turn of waiting'
$null = Invoke-Macro StopGame
Assert-Equal (Invoke-Macro IsHalted) 'False' 'Stop ends the halt'

# The Scene sheet: tiles in cells, objects as shapes, edits written back.
$sceneSheet = $wb.Sheets.Item('Scene')
Set-TableRows $typesTable @(,@('Crate','Crate',0,0))
Set-TableRows $defaultsTable @(,@('Crate','Sprite','SpriteID','Box'))
Set-Lab @(
    @('Ball','Lab','','','',$true,'Ball',3,5,0), @('Ghost','Lab','','','',$false,'Ghost',6.25,4,0), @('Kid','Lab','','Ball','',$true,'Kid',4,5,0)
) @(@('Ball','Sprite','SpriteID','Box'), @('Ghost','Body','Type','Static')) $funcVars @() @()
Assert-Valid 'シーン 2 ・オブジェクト 3 ・ルール 0' 'stage 11 editor validates'
$null = Invoke-With ShowScene 'Lab'
function Get-EditorCell([int]$c,[int]$r) { (Invoke-With2 EditorCell $c $r).Text }
Assert-Equal "$(Invoke-Macro SceneEditorState)|$(Get-EditorCell 1 12)|$(Get-EditorCell 14 12)|$(Get-EditorCell 4 11)|$(Get-EditorCell 2 2)" 'Lab|True|#|x|~|' 'the map in the cells'
Assert-Equal "$(Invoke-With EditorShapeCell Ball)|$(Invoke-With EditorShapeCell Ghost)|$($wb.ActiveSheet.Name)" '3|5|6|4|Scene' 'the objects as shapes'
$null = Invoke-Run NudgeEditorShape @('Ball', 2, 1)
(Invoke-With2 EditorCell 2 3).Value2 = '#'
$null = Invoke-Macro ApplySceneEdits
$ballRow = $objectTable.DataBodyRange.Rows.Item(1)
Assert-Equal "$($ballRow.Cells.Item(1,8).Text)|$($ballRow.Cells.Item(1,9).Text)|$($objectTable.DataBodyRange.Cells.Item(2,8).Text)|$($labMap.Cells.Item(4,2).Text)" '5|6|6.25|#' 'a moved shape and a tile written back; the unmoved keep their place'
Assert-Equal (Invoke-Macro SceneEditorState) 'Lab|True' 'shown again after the write'
Assert-Equal (Invoke-Run PlaceObject @('Lab','Crate',8,3)) 'Crate_1' 'a new object from a prefab'
Assert-Equal "$($objectTable.ListRows.Count)|$(Invoke-With EditorShapeCell Crate_1)|$(Invoke-Macro SceneEditorState)" '4|8|3|Lab|True' 'its row and its shape'
$null = Invoke-With DeleteObject 'Ball'
if ((Get-Status) -notlike '*から指されているので消せません*') { throw "a parent is kept: $(Get-Status)" }
$sceneSheet.Activate()
$null = (Invoke-With2 EditorCell 6 4).Select()
$null = Invoke-Macro DeleteSelectedObject
if ((Get-Status) -notlike '*図形を選んでください*') { throw "消す needs a shape: $(Get-Status)" }
$null = Invoke-With DeleteObject 'Ghost'
$null = Invoke-With DeleteObject 'Crate_1'
Assert-Equal "$($objectTable.ListRows.Count)|$($overrideTable.ListRows.Count)|$($overrideTable.DataBodyRange.Cells.Item(1,1).Text)" '2|1|Ball' 'deleted with their overrides'
$objectTable.DataBodyRange.Cells.Item(1, 3).Value2 = 'ball'
$null = Invoke-Macro ApplySceneEdits
if ((Get-Status) -notlike '*し直してください*') { throw "a stale view: $(Get-Status)" }
$null = Invoke-With ShowScene 'Lab'
$null = $sceneSheet.Shapes.Item('Obj_Ball').Select()
$null = Invoke-Macro OpenInspectorFromScene
Assert-Equal "$($wb.ActiveSheet.Name)|$($inspector.Range('B6').Text)" 'Inspector|表示中の個体：Ball' 'Inspector で開く'
$null = Invoke-Macro ShowInspectedInScene
Assert-Equal "$($wb.ActiveSheet.Name)|$($excel.Selection.Name)" 'Scene|Obj_Ball' 'Scene で見る'
$null = Invoke-With PlayScene 'Lab'
$null = Invoke-With ShowScene 'Lab'
if ((Get-Status) -notlike '*プレイ中は Scene シートを使えません*') { throw "refused while playing: $(Get-Status)" }
$null = Invoke-Macro StopGame

# A new scene: rows, a launcher, a map made by the editor, and it plays.
$null = Invoke-With NewScene 'Room'
if ((Get-Status) -notlike '検証 OK*') { throw "a new scene: $(Get-Status)" }
Assert-Equal "$(Invoke-Macro SceneEditorState)|$((Get-Launchers) -like '*Launch_Room=*')" 'Room|True|True' 'a new scene is shown and launchable'
(Invoke-With2 EditorCell 1 1).Value2 = '#'
$null = Invoke-Macro ApplySceneEdits
Assert-Equal $wb.Worksheets.Item('Map_Room').ListObjects.Item('Map_Room').DataBodyRange.Cells.Item(1,1).Text '#' 'the editor makes the map'
$null = Invoke-With PlayScene 'Room'
$null = Invoke-Macro StopGame
Assert-Equal (Get-LastLog) 'Room|Stop' 'the new scene plays'
$null = Invoke-With NewScene 'room'
if ((Get-Status) -notlike '*room はもうあります*') { throw "a repeated scene: $(Get-Status)" }
$null = Invoke-With NewScene '1x'
if ((Get-Status) -notlike '*SceneID は英字で始まる*') { throw "a bad SceneID: $(Get-Status)" }
$null = Invoke-With NewScene 'Big'
$bigRow = $sceneTable.ListRows.Item($sceneTable.ListRows.Count).Range
$bigRow.Cells.Item(1, 3).Value2 = 220
$null = Invoke-With ShowScene 'Big'
if ((Get-Status) -notlike '*大きすぎて*') { throw "a world too large: $(Get-Status)" }
$null = $bigRow.Delete()
$labelTable = $ui.ListObjects.Item('Labels')
$null = $labelTable.ListRows.Item($labelTable.ListRows.Count).Delete()

# Part of an export, imported: only the chosen scene and table change.
$partDir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
$null = New-Item -ItemType Directory $partDir
$partPath = Join-Path $partDir 'parts.xlsx'
$null = Invoke-With ExportProject $partPath
$editor = New-Object -ComObject Excel.Application
$editor.DisplayAlerts = $false
$exported = $editor.Workbooks.Open($partPath)
try {
    $f = $exported.Sheets.Item('Functions')
    Assert-Equal "$($f.Range('C8').HasFormula)|$($f.ListObjects.Item('Levels').Name)" 'True|Levels' 'Functions keeps its formulas'
    $f.Range('D7').Value2 = 12
    $exported.Sheets.Item('UI').ListObjects.Item('Labels').DataBodyRange.Cells.Item(1, 2).Value2 = 'へや'
    $exported.Sheets.Item('Prefabs').ListObjects.Item('Types').DataBodyRange.Cells.Item(1, 3).Value2 = 5
    $added = $exported.Sheets.Item('Hierarchy').ListObjects.Item('GameObjects').ListRows.Add().Range
    $added.Value2 = @('Zed','Room','','','Crate',$true,'',2,2,'')
    $exported.Save()
} finally { $exported.Close($false); $exported = $null; $editor.Quit(); $editor = $null }
# Changed here after the export: Lab's Fire key.
$fireKey = $bindTable.DataBodyRange.Cells.Item(4, 3)
$fireKey.Value2 = 'X'
$null = Invoke-With ListParts $partPath
$list = (Invoke-Macro PartsListText) -split '\|'
foreach ($want in @('シーン,Lab,変更あり（2 行）,True', 'シーン,Grid,同じ,False', 'シーン,Room,変更あり（3 行）,True', '表,Prefabs,変更あり（2 行）,True', '表,Functions,変更あり（2 行）,True', '表,Sprites,同じ,False')) {
    if ($list -notcontains $want) { throw "the part list lacks [$want]: $($list -join ' / ')" }
}
# A merge that breaks the whole (Zed twice) writes nothing.
$zedRow = $objectTable.ListRows.Add().Range
Set-Row $zedRow @('Zed','Lab','','','Crate','TRUE','',9,9,'')
$hashBefore = Invoke-Macro DefinitionHash
$null = Invoke-Run ImportParts @($partPath, 'Scene:Room')
if ((Get-Status) -notlike '*元に戻しました*') { throw "a broken merge: $(Get-Status)" }
Assert-Equal (Invoke-Macro DefinitionHash) $hashBefore 'nothing written'
$null = $zedRow.Delete()
# The list goes stale when the definitions change.
$fireKey.Value2 = 'Y'
$null = Invoke-Macro ImportCheckedParts
if ((Get-Status) -notlike '*もう一度*') { throw "a stale list: $(Get-Status)" }
$fireKey.Value2 = 'X'
$null = Invoke-Run ImportParts @($partPath, 'Scene:LAB')
if ((Get-Status) -notlike '*大文字・小文字*') { throw "a scene in neither book: $(Get-Status)" }
# A map sheet of a scene not chosen is not touched, notes outside its table included.
$wb.Worksheets.Item('Map_Grid').Cells.Item(1, 12).Value2 = 'メモ'
$null = Invoke-Run ImportParts @($partPath, 'Scene:Lab|Scene:Room|Table:Functions')
if ((Get-Status) -notlike '検証 OK    /    一部を読み込みました*') { throw "a part import: $(Get-Status)" }
Assert-Equal "$($wb.Worksheets.Item('Map_Grid').Cells.Item(1, 12).Text)|$(@($sceneTable.DataBodyRange.Columns.Item(1).Value2) -join ',')" 'メモ|Lab,Grid,Room' 'other maps kept; each scene in its place'
$fireKey = $bindTable.DataBodyRange.Cells.Item(4, 3)
Assert-Equal "$($fireKey.Text)|$($labelTable.DataBodyRange.Cells.Item(1,2).Text)|$($typesTable.DataBodyRange.Cells.Item(1,3).Text)|$($funcSheet.Range('D7').Text)|$($funcSheet.Range('C8').HasFormula)|$((Invoke-Macro PartsListText))" 'Z|へや|0|12|True|' 'only Lab, Room and Functions change'
Assert-Equal "$(Invoke-Macro ProjectSummary)" 'シーン 3 ・オブジェクト 3 ・ルール 0' 'Zed arrives with Room'
Remove-Item -LiteralPath $partDir -Recurse -Force

Set-Lab @() @() @() @() @()
foreach ($t in @($typesTable, $defaultsTable)) { Clear-TableRows $t }
foreach ($t in @($funcSheet.ListObjects | ForEach-Object { $_ })) { $t.Delete() }
$null = Invoke-With SetManualClock $false
$homeTab.Activate()
Write-Output 'Stage 11 tests passed'
