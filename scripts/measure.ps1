# Measures the frame time with 1, 32, 64 and 128 moving boxes (stage 1 of docs/v2実装計画.md).
# -Animate gives every box a four-frame clip that changes its picture every 100 ms (stage 4).
# Excel repaints only when visible, so this opens a visible Excel window for the run.
param([string]$Path = "$PSScriptRoot/../ExcelEngine.xlsm", [int[]]$Counts = @(1,32,64,128), [int]$Frames = 150, [int]$LoopMs = 3000, [switch]$Animate)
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
