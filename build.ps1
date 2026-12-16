param([string]$Output = "ExcelEngine.xlsm", [switch]$Test)
$ErrorActionPreference = "Stop"
$target = [IO.Path]::GetFullPath((Join-Path (Get-Location) $Output))
if (Test-Path -LiteralPath $target) { throw "Output already exists: $target" }
if ($Test) {
    # Release all builder COM references before loading the embedded VBA project.
    & powershell.exe -NoProfile -File $PSCommandPath -Output $Output
    if ($LASTEXITCODE -ne 0) { throw "Generation failed" }
    & "$PSScriptRoot/verify.ps1" -Path $target
    return
}
$temp = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
$null = New-Item -ItemType Directory $temp
$zip = "$temp/pkg.zip"
Invoke-WebRequest -UseBasicParsing https://api.nuget.org/v3-flatcontainer/epplus/4.5.3.3/epplus.4.5.3.3.nupkg -OutFile $zip
if ((Get-FileHash $zip).Hash -ne '5432A85FA9D7CD0A8B2EE1F1263515FEC0424722F4DF7C2B37E35BC1DF44B87B') { throw 'Package checksum mismatch' }
Expand-Archive $zip $temp
$null = [Reflection.Assembly]::Load([IO.File]::ReadAllBytes("$temp/lib/net40/EPPlus.dll"))
$package = New-Object OfficeOpenXml.ExcelPackage
try {
    $book = $package.Workbook
    foreach ($name in 'Home','Scene','Game','Hierarchy','Prefabs','Components','Inspector','Assets','Tilemap','Animation','UI','Scripts','Variables','Functions','Input','Physics','Settings','Debug','Profiler') { $null = $book.Worksheets.Add($name) }
    $book.CreateVBAProject()
    $project = $book.VbaProject
    if ($project.CodePage -ne 932) { throw "Japanese Windows locale required" }
    $project.Modules['ThisWorkbook'].Code = (Get-Content "$PSScriptRoot/src/ThisWorkbook.cls" -Encoding UTF8) -join "`r`n"
    foreach ($file in Get-ChildItem "$PSScriptRoot/src/*.bas") {
        $module = $project.Modules.AddModule($file.BaseName)
        $module.Code = (Get-Content $file.FullName -Encoding UTF8) -join "`r`n"
    }
    $package.SaveAs([IO.FileInfo]"$temp/game.xlsm")
} finally { $package.Dispose() }

function Set-Label($sheet,$address,$value,$bg=0xEFE7DC,$fg=0x422919,$size=10) {
    $r = $sheet.Range($address)
    $r.Merge()
    $r.HorizontalAlignment = -4108
    $r.Interior.Color = $bg
    $r.Font.Color = $fg
    $r.Font.Bold = $true
    $r.Font.Size = $size
    $r.WrapText = $true
    $r.Value2 = $value
}
function Add-Action($sheet,$address,$caption,$macro,$color) {
    $r = $sheet.Range($address)
    $shape = $sheet.Shapes.AddShape(5,$r.Left,$r.Top,$r.Width,$r.Height)
    $shape.Fill.ForeColor.RGB = $color
    $shape.Line.Visible = 0
    $shape.TextFrame.Characters().Text = $caption
    $shape.TextFrame.Characters().Font.Bold = $true
    $shape.TextFrame.HorizontalAlignment = -4108
    $shape.TextFrame.VerticalAlignment = -4108
    $shape.OnAction = $macro
}
$navy = 0x422919
$teal = 0x736609
$white = 0xFFFFFF
$palette = [ordered]@{F=0xF7F4EF;W=$navy;S=0xF9D9B5;K=0x75D6FF;G=0xBDEDA7;'@'=0x5754D8}
$excel = New-Object -ComObject Excel.Application
try {
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $wb = $excel.Workbooks.Open("$temp/game.xlsm")
    $scene = $wb.Sheets.Item('Scene')
    $game = $wb.Sheets.Item('Game')
    $debug = $wb.Sheets.Item('Debug')
    foreach ($sheet in @($scene,$game,$debug)) {
        $sheet.Activate()
        $excel.ActiveWindow.DisplayGridlines = $false
        $excel.ActiveWindow.Zoom = 85
        $sheet.Tab.Color = $teal
        $canvas = $sheet.Range('A1:W22')
        $canvas.Font.Name = 'Yu Gothic UI'
        $canvas.Font.Size = 10
        $canvas.RowHeight = 24
        $canvas.HorizontalAlignment = -4108
        $canvas.VerticalAlignment = -4108
        $sheet.Columns.Item(1).ColumnWidth = 2
        if ($sheet.Name -eq 'Debug') { continue }
        $sheet.Range('B:Q').ColumnWidth = 5
        $sheet.Range('R:R').ColumnWidth = 2
        $sheet.Range('S:V').ColumnWidth = 12
        Set-Label $sheet 'B2:Q2' '閉館後の図書館' $navy $white 14
        $grid = $sheet.Range('B5:Q20')
        $grid.Value2 = 'F'
        $sheet.Range('B5').Value2 = 'S'
        $sheet.Range('C5').Value2 = 'W'
        $sheet.Range('D5').Value2 = 'G'
        $sheet.Range('B6').Value2 = 'K'
        for ($i=1;$i -le 16;$i++) { $sheet.Cells.Item(4,$i+1).Value2 = 'X{0:D2}' -f $i }
        if ($sheet.Name -eq 'Scene') {
            $table = $sheet.ListObjects.Add(1,$sheet.Range('B4:Q20'),$null,1)
            # Map_<SceneID> ties this terrain to the Library scene.
            $table.Name = 'Map_Library'
            $table.ShowAutoFilter = $false
            $table.TableStyle = 'TableStyleLight1'
            $grid.Validation.Add(3,1,1,'F,W,S,K,G')
        }
        $sheet.Range('B4:Q4').Font.Size = 9
        $grid.Borders.Color = $white
        $grid.Font.Bold = $true
        foreach ($key in $palette.Keys) {
            $rule = $grid.FormatConditions.Add(1,3,('="' + $key + '"'))
            $rule.Interior.Color = $palette[$key]
            $rule.Font.Color = if ($key -in 'W','@') { $white } elseif ($key -eq 'F') {0x998878} else {$navy}
        }
        Set-Label $sheet 'S13:V13' 'MESSAGE' $navy $white
        Set-Label $sheet 'S14:V16' 'Play でマップを検証します'
    }
    Set-Label $scene 'S2:V2' 'SCENE    /    マップ編集' $teal $white 12
    $i = 5
    foreach ($entry in 'F床','W壁','S開始','K取得物','G出口') {
        $k = $entry.Substring(0,1)
        Set-Label $scene "S$i" $k $palette[$k] $(if ($k -eq 'W') {$white} else {$navy})
        Set-Label $scene "T${i}:U$i" $entry.Substring(1)
        $scene.Range("V$i").Formula = '=COUNTIF(B5:Q20,"'+$k+'")'
        $i++
    }
    Set-Label $scene 'S10:V11' 'S・K・G は各 1 個。編集は B5:Q20 に値のみ貼り付け。'
    Add-Action $scene 'S18:V19' 'Play    /    開始' 'PlayMap' $teal
    Set-Label $game 'S2:V2' 'GAME    /    学生証を拾って出口へ' $teal $white 12
    Set-Label $game 'S4:V4' '@ 自分     W 本棚     K 学生証     G 出口'
    Set-Label $game 'S6:V6' '学生証' $navy $white
    Set-Label $game 'S7:V7' '未取得'
    Set-Label $game 'S9:T9' '歩数' $navy $white
    Set-Label $game 'U9:V9' '最短' $navy $white
    Set-Label $game 'S10:T11' '0' 0xEFE7DC $teal 16
    Set-Label $game 'U10:V11' '4' 0xEFE7DC $navy 16
    Add-Action $game 'S18:T19' 'Retry' 'Retry' $teal
    Add-Action $game 'U18:V19' 'Stop' 'StopGame' $navy
    $debug.Range('B:I').ColumnWidth = 15
    $debug.Range('B:B').ColumnWidth = 26
    $debug.Columns.Item(10).ColumnWidth = 0
    Set-Label $debug 'B2:H2' 'DEBUG    /    プレイ履歴' $navy $white 14
    Set-Label $debug 'B4:H4' '未検証'
    $debug.Range('B6:I6').Value2 = @('開始日時','マップ版','結果','歩数','基準歩数','壁への衝突','超過歩数','シーン')
    $log = $debug.ListObjects.Add(1,$debug.Range('B6:I6'),$null,1)
    $log.Name = 'PlayLog'
    $log.TableStyle = 'TableStyleMedium4'
    . "$PSScriptRoot/editor.ps1"
    . "$PSScriptRoot/studio.ps1"
    $wb.SaveAs($target,52)
    $wb.Close($false)
} finally {
    $excel.DisplayAlerts = $false
    while ($excel.Workbooks.Count) { $excel.Workbooks.Item(1).Close($false) }
    $excel.Quit()
    if ((Resolve-Path -LiteralPath $temp).Path -eq $temp -and (Split-Path $temp) -eq $env:TEMP) {
        Remove-Item -LiteralPath $temp -Recurse -Force
    }
}
