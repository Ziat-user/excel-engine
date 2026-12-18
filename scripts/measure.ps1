# Measures the frame time with 1, 32, 64 and 128 moving boxes (stage 1 of docs/v2実装計画.md).
# -Animate gives every box a four-frame clip that changes its picture every 100 ms (stage 4).
# -Effects turns and fades every box, and an emitter bursts 8 particles and pops a text every
# step (stage 9). -Tiles makes the world 80 wide, paved with four picture tiles that differ from
# cell to cell, and the camera follows the first box across at 8 cells a second (stage 9). It
# measures one box unless -Counts says otherwise.
# Excel repaints only when visible, so this opens a visible Excel window for the run.
param([string]$Path = "$PSScriptRoot/../ExcelEngine.xlsm", [int[]]$Counts = @(1,32,64,128), [int]$Frames = 150, [int]$LoopMs = 3000, [switch]$Animate, [switch]$Effects, [switch]$Tiles)
$ErrorActionPreference = 'Stop'
$target = (Resolve-Path -LiteralPath $Path).Path

# Replace a table's rows with a two-dimensional array in one write.
function Set-TableRows($table,$rows) {
    $width = $table.ListColumns.Count
    $matrix = [object[,]]::new($rows.Count,$width)
    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt $width; $c++) {
            $value = $rows[$r][$c]
            if ("$value" -ne '') { $matrix[$r,$c] = $value }
        }
    }
    $table.DataBodyRange.ClearContents()
    $null = $table.Resize($table.HeaderRowRange.Resize($rows.Count + 1, $width))
    $body = $table.DataBodyRange
    $null = $body.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $body, (, $matrix))
}

if ($Tiles -and -not $PSBoundParameters.ContainsKey('Counts')) { $Counts = @(1) }
$excel = New-Object -ComObject Excel.Application
$results = @()
try {
    $excel.DisplayAlerts = $false
    $excel.Visible = $true
    $wb = $excel.Workbooks.Open($target,0,$true)
    $book = "'$($wb.Name)'!"
    $objects = $wb.Sheets.Item('Hierarchy').ListObjects.Item('GameObjects')
    $overrides = $wb.Sheets.Item('Components').ListObjects.Item('Overrides')
    $null = $excel.Run("${book}SetManualClock", $true)
    $sprites = $wb.Sheets.Item('Assets').ListObjects.Item('Sprites')
    if ($Effects) {
        Set-TableRows $sprites @(@('Box','','Rect',200,200,210,''), @('Wall','','Rect',88,98,118,''), @('Spark','','Oval',250,200,40,''))
        Set-TableRows $wb.Sheets.Item('Scripts').ListObjects.Item('Rules') @(
            @('Emit','Main',1,'OnAfterUpdate','Emitter','Burst','Self','Spark',8,6), @('Emit','Main',2,'OnAfterUpdate','Emitter','PopText','Self','hit','',0)
        )
    }
    if ($Tiles) {
        $assets = (Resolve-Path -LiteralPath "$PSScriptRoot/../assets").Path
        Set-TableRows $sprites @(
            @('Box','','Rect',200,200,210,''), @('Wall','','Rect',88,98,118,'')
            @('T1',"$assets\ground.png",'Rect',130,90,60,''), @('T2',"$assets\grass.png",'Rect',70,140,80,'')
            @('T3',"$assets\stone.png",'Rect',100,105,120,''), @('T4',"$assets\floor.png",'Rect',55,58,70,'')
        )
        Set-TableRows $wb.Sheets.Item('Assets').ListObjects.Item('Tiles') @(@('a','a',$false,'T1',''), @('b','b',$false,'T2',''), @('c','c',$false,'T3',''), @('d','d',$false,'T4',''))
        $scene = $wb.Sheets.Item('Settings').ListObjects.Item('SceneSettings').DataBodyRange
        $scene.Cells.Item(1,3).Value2 = 80
        $scene.Cells.Item(1,7).Value2 = 'Follow'
        $scene.Cells.Item(1,8).Value2 = 'Box0'
        $map = $wb.Worksheets.Add([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
        $map.Name = 'Map_Main'
        $codes = [object[,]]::new(13, 80)
        for ($c = 0; $c -lt 80; $c++) {
            $codes[0,$c] = 'X{0:00}' -f ($c + 1)
            for ($r = 1; $r -le 12; $r++) { $codes[$r,$c] = 'abcd'[($r + $c) % 4].ToString() }
        }
        $area = $map.Range($map.Cells.Item(1,1), $map.Cells.Item(13,80))
        $null = $area.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $area, (, $codes))
        $table = $map.ListObjects.Add(1, $area, $null, 1)
        $table.Name = 'Map_Main'
    }
    if ($Animate) {
        Set-TableRows $wb.Sheets.Item('Assets').ListObjects.Item('Sprites') @(
            @('Box','','Rect',200,200,210,''), @('Wall','','Rect',88,98,118,'')
            @('Spin1','','Rect',230,80,80,''), @('Spin2','','Oval',80,230,80,''), @('Spin3','','Triangle',80,80,230,''), @('Spin4','','RoundedRect',230,230,80,'')
        )
        Set-TableRows $wb.Sheets.Item('Animation').ListObjects.Item('Clips') @(@('Spin',1,'Spin1',100), @('Spin',2,'Spin2',100), @('Spin',3,'Spin3',100), @('Spin',4,'Spin4',100))
    }
    foreach ($count in $Counts) {
        # Elastic Dynamic boxes without gravity, spread over the 20 x 12 view and bouncing off
        # the world edges and each other, so every shape moves and collides.
        $objectRows = @()
        $overrideRows = @()
        for ($i = 0; $i -lt $count; $i++) {
            $id = "Box$i"
            $objectRows += ,@($id,'Main','','','',$true,'Box',(1 + ($i % 16) * 1.2),(1 + [Math]::Floor($i / 16) * 1.3),0)
            $overrideRows += ,@($id,'Body','Type','Dynamic')
            $overrideRows += ,@($id,'Body','GravityScale',0)
            $overrideRows += ,@($id,'Body','Bounce',1)
            $overrideRows += ,@($id,'Body','W',0.8)
            $overrideRows += ,@($id,'Body','H',0.8)
            $overrideRows += ,@($id,'Sprite','W',0.8)
            $overrideRows += ,@($id,'Sprite','H',0.8)
            $overrideRows += ,@($id,'Body','VX',(3 + ($i * 7) % 11))
            $overrideRows += ,@($id,'Body','VY',(2 + ($i * 5) % 9))
            $overrideRows += ,@($id,'Body','Bounds','Bounce')
            $overrideRows += ,@($id,'Sprite','SpriteID','Box')
            if ($Animate) { $overrideRows += ,@($id,'Animator','AnimID','Spin') }
            if ($Effects) {
                $overrideRows += ,@($id,'Sprite','Spin',180)
                $overrideRows += ,@($id,'Sprite','Opacity',60)
            }
        }
        # The first box is the emitter, so the count stays within 128.
        if ($Effects) { $objectRows[0][6] = 'Emitter' }
        # The camera's target runs across the paved world and back.
        if ($Tiles) {
            $overrideRows = @($overrideRows | Where-Object { -not ($_[0] -eq 'Box0' -and $_[2] -in 'VX','VY') })
            $overrideRows += ,@('Box0','Body','VX',8)
            $overrideRows += ,@('Box0','Body','VY',0)
        }
        Set-TableRows $objects $objectRows
        Set-TableRows $overrides $overrideRows
        $wb.Sheets.Item('Home').Activate()
        $null = $excel.Run("${book}PlayScene", 'Main')
        if ($wb.ActiveSheet.Name -ne 'Game') { throw "Play failed with $count boxes: $($wb.Sheets.Item('Debug').Range('B4').Text)" }
        # Warm up first so shape creation and the first repaint are not counted.
        $null = $excel.Run("${book}MeasureFrames", 10)
        $fields = $excel.Run("${book}MeasureFrames", $Frames)
        $null = $excel.Run("${book}StopGame")
        # Then the real frame loop for a fixed time: it stops by itself, and the Profiler row
        # counts the frames it drew. No COM call reaches Excel while it runs.
        $null = $excel.Run("${book}SetManualClock", $false)
        $null = $excel.Run("${book}SetClockBudget", $LoopMs)
        $null = $excel.Run("${book}PlayScene", 'Main')
        Start-Sleep -Milliseconds ($LoopMs + 2000)
        $null = $excel.Run("${book}StopGame")
        $null = $excel.Run("${book}SetManualClock", $true)
        $loopFrames = $wb.Sheets.Item('Profiler').ListObjects.Item('Measurements').DataBodyRange.Cells.Item(1,3).Value2
        $results += [pscustomobject]@{
            Boxes = $count
            PhysicsMs = [double]$fields[1]
            DrawMs = [double]$fields[2]
            MaxDrawMs = [double]$fields[3]
            FrameMs = [double]$fields[4]
            FPS = [Math]::Round(1000 / [double]$fields[4], 1)
            LoopFPS = [Math]::Round($loopFrames / ($LoopMs / 1000), 1)
        }
    }
} finally {
    $objects = $null
    $overrides = $null
    if ($wb) { $wb.Close($false) }
    $wb = $null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    $excel.Quit()
    $null = [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
}
$results | Format-Table -AutoSize
