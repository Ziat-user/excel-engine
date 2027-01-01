param([string[]]$Name = @('Breakout','Platformer','TopDownShooter','DungeonRPG'))
# Writes templates/<Name>.xlsx from scripts/templates/<Name>.ps1 (docs/v2段階6計画.md 5.1):
# a new build gets the template's rows, must validate, and is exported by the engine itself.
# Needs Windows PowerShell 5.1, Excel and the build's NuGet access.
$ErrorActionPreference = 'Stop'
# powershell.exe -File passes -Name A,B as one string.
$Name = @($Name | ForEach-Object { $_ -split ',' })
$root = Split-Path $PSScriptRoot
$outDir = Join-Path $root 'templates'
$null = New-Item -ItemType Directory -Force $outDir
$work = Join-Path $env:TEMP ("templates-" + [guid]::NewGuid().ToString())
$null = New-Item -ItemType Directory $work
$built = Join-Path $work 'engine.xlsm'
# A PSModulePath inherited from PowerShell 7 hides Get-FileHash from 5.1; unset, 5.1 uses its own.
$modules = $env:PSModulePath
$env:PSModulePath = $null
& powershell.exe -NoProfile -File (Join-Path $PSScriptRoot 'build.ps1') -Output $built
$env:PSModulePath = $modules
if ($LASTEXITCODE -ne 0) { throw 'Build failed' }

# Table name -> sheet, as in src/ProjectIO.bas DefinitionTables (Schema is never written).
$sheets = [ordered]@{
    SceneSettings = 'Settings'; GameObjects = 'Hierarchy'; Types = 'Prefabs'; Defaults = 'Prefabs'
    Overrides = 'Components'; Sprites = 'Assets'; Audio = 'Assets'; Tiles = 'Assets'; Clips = 'Animation'
    Labels = 'UI'; HUD = 'UI'; Dialogues = 'UI'; Choices = 'UI'; Rules = 'Scripts'; Conditions = 'Scripts'
    GameVariables = 'Variables'; Bindings = 'Input'
}
function Set-TableRows($table,$rows) {
    $width = $table.ListColumns.Count
    if ($table.DataBodyRange) { $table.DataBodyRange.ClearContents() }
    $count = [Math]::Max(1, $rows.Count)
    $null = $table.Resize($table.HeaderRowRange.Resize($count + 1, $width))
    if ($rows.Count -eq 0) { return }
    $matrix = [object[,]]::new($rows.Count,$width)
    for ($r = 0; $r -lt $rows.Count; $r++) {
        if ($rows[$r].Count -ne $width) { throw "$($table.Name) row $($r + 1) has $($rows[$r].Count) values, not $width" }
        for ($c = 0; $c -lt $width; $c++) {
            $value = $rows[$r][$c]
            if ($null -ne $value) { $value = $value.psobject.BaseObject }
            if ("$value" -ne '') { $matrix[$r,$c] = $value }
        }
    }
    $body = $table.HeaderRowRange.Offset(1,0).Resize($rows.Count, $width)
    # Text cells stay text, so a code such as '#' or '.' is not read as anything else.
    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt $width; $c++) { if ($matrix[$r,$c] -is [string]) { $body.Cells.Item($r + 1, $c + 1).NumberFormat = '@' } }
    }
    $null = $body.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $body, (, $matrix))
}

$excel = New-Object -ComObject Excel.Application
try {
    $excel.DisplayAlerts = $false
    foreach ($template in $Name) {
        $data = & (Join-Path $PSScriptRoot "templates/$template.ps1")
        $wb = $excel.Workbooks.Open($built, 0, $true)
        $book = "'$($wb.Name)'!"
        foreach ($table in $sheets.Keys) {
            $rows = @()
            if ($data.Tables.Contains($table) -and $null -ne $data.Tables[$table]) { $rows = @($data.Tables[$table]) }
            Set-TableRows $wb.Sheets.Item($sheets[$table]).ListObjects.Item($table) $rows
        }
        foreach ($scene in $data.Maps.Keys) {
            $lines = @($data.Maps[$scene])
            $sheet = $wb.Worksheets.Add([Type]::Missing, $wb.Sheets.Item($wb.Sheets.Count))
            $sheet.Name = "Map_$scene"
            $w = $lines[0].Length
            $matrix = [object[,]]::new($lines.Count + 1, $w)
            for ($c = 0; $c -lt $w; $c++) { $matrix[0,$c] = 'X{0:00}' -f ($c + 1) }
            for ($r = 0; $r -lt $lines.Count; $r++) {
                if ($lines[$r].Length -ne $w) { throw "Map_$scene row $($r + 1) is $($lines[$r].Length) wide, not $w" }
                for ($c = 0; $c -lt $w; $c++) { $matrix[($r + 1),$c] = [string]$lines[$r][$c] }
            }
            $area = $sheet.Range($sheet.Cells.Item(5,2), $sheet.Cells.Item(5 + $lines.Count, 1 + $w))
            $area.NumberFormat = '@'
            $null = $area.GetType().InvokeMember('Value2', [Reflection.BindingFlags]::SetProperty, $null, $area, (, $matrix))
            $map = $sheet.ListObjects.Add(1, $area, $null, 1)
            $map.Name = "Map_$scene"
            $map.TableStyle = 'EngineTable'
            $map.ShowAutoFilter = $false
            $sheet.Range($sheet.Cells.Item(1,2), $sheet.Cells.Item(1,1 + $w)).EntireColumn.ColumnWidth = 4.5
            $sheet.Cells.Item(2,2).Value2 = "Map_$scene    /    1 マスに 1 つの TileCode（Assets の Tiles）"
        }
        if ($data.Contains('Functions')) {
            $fsheet = $wb.Sheets.Item('Functions')
            foreach ($fname in $data.Functions.Keys) {
                $spec = $data.Functions[$fname]
                $top = $fsheet.Range($spec.At)
                $rows = @($spec.Rows)
                for ($r = 0; $r -lt $rows.Count; $r++) {
                    for ($c = 0; $c -lt $rows[$r].Count; $c++) { $top.Offset($r, $c).Formula = "$($rows[$r][$c])" }
                }
                $ftable = $fsheet.ListObjects.Add(1, $top.Resize($rows.Count, $rows[0].Count), $null, 1)
                $ftable.Name = $fname
                $ftable.TableStyle = 'EngineTable'
                $ftable.ShowAutoFilter = $false
            }
        }
        $null = $excel.Run("${book}CheckProject")
        $status = $wb.Sheets.Item('Home').Range('BE3').Text
        if ($status -notlike '検証 OK*') { throw "$template does not validate: $status" }
        $target = Join-Path $outDir "$template.xlsx"
        if (Test-Path $target) { Remove-Item $target }
        $null = $excel.Run("${book}ExportProject", $target)
        $status = $wb.Sheets.Item('Home').Range('BE3').Text
        if ($status -notlike '書き出しました*') { throw "$template was not exported: $status" }
        Write-Output "$template -> $target"
        $wb.Close($false)
    }
} finally {
    $excel.DisplayAlerts = $false
    while ($excel.Workbooks.Count) { $excel.Workbooks.Item(1).Close($false) }
    $excel.Quit()
    $null = [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel)
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}
