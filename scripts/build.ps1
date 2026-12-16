param([string]$Output = "ExcelEngine.xlsm", [switch]$Test)
$ErrorActionPreference = "Stop"
# Scripts live in scripts/; the VBA sources are in the sibling src folder.
$sources = Join-Path (Split-Path $PSScriptRoot) "src"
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
    foreach ($name in 'Start','Home','Scene','Game','Hierarchy','Prefabs','Components','Inspector','Assets','Tilemap','Animation','UI','Scripts','Variables','Functions','Input','Physics','Settings','Debug','Profiler') { $null = $book.Worksheets.Add($name) }
    $book.CreateVBAProject()
    $project = $book.VbaProject
    if ($project.CodePage -ne 932) { throw "Japanese Windows locale required" }
    $project.Modules['ThisWorkbook'].Code = (Get-Content "$sources/ThisWorkbook.cls" -Encoding UTF8) -join "`r`n"
    foreach ($file in Get-ChildItem "$sources/*.bas") {
        $module = $project.Modules.AddModule($file.BaseName)
        $module.Code = (Get-Content $file.FullName -Encoding UTF8) -join "`r`n"
    }
    $package.SaveAs([IO.FileInfo]"$temp/game.xlsm")
} finally { $package.Dispose() }

# Excel colors are BGR longs; Rgb keeps the theme readable as ordinary RGB triples.
function Rgb([int]$red,[int]$green,[int]$blue) { $red + 256*$green + 65536*$blue }
# Dark editor theme: base is the sheet itself, panels sit on it, raised marks headers and tool buttons.
$chrome = Rgb 20 21 23
$base = Rgb 30 31 34
$card = Rgb 43 45 49
$raised = Rgb 56 59 64
$edgeLine = Rgb 74 78 86
$ink = Rgb 220 223 228
$muted = Rgb 140 145 153
$accent = Rgb 61 139 217
# Deeper blue for filled buttons so white captions stay legible.
$press = Rgb 45 112 186
$go = Rgb 46 139 79
$halt = Rgb 196 70 68
$caution = Rgb 214 132 52
$field = Rgb 28 44 66
$white = 0xFFFFFF
$palette = [ordered]@{F=(Rgb 46 49 56);W=(Rgb 88 98 118);S=$accent;K=(Rgb 229 181 61);G=(Rgb 76 175 106);'@'=(Rgb 232 96 122)}
$glyphInk = @{F=(Rgb 72 76 85);W=(Rgb 205 212 225);S=$white;K=$chrome;G=$chrome;'@'=$white}
function Set-Label($sheet,$address,$value,$bg=$card,$fg=$ink,$size=10) {
    $r = $sheet.Range($address)
    $r.Merge()
    $r.HorizontalAlignment = -4108
    $r.Interior.Color = $bg
    $r.Font.Color = $fg
    # Plain panels read as body text; anything on a colored ground is a heading or a value.
    $r.Font.Bold = ($bg -ne $card)
    $r.Font.Size = $size
    $r.WrapText = $true
    $r.Value2 = $value
}
function Set-Title($sheet,$address,$value,$size=13) {
    Set-Label $sheet $address $value $chrome $ink $size
    $r = $sheet.Range($address)
    $r.HorizontalAlignment = -4131
    $r.IndentLevel = 1
    $edge = $r.Borders.Item(9)
    $edge.Color = $accent
    $edge.Weight = -4138
}
function Set-Section($sheet,$address,$value,[int]$align=-4131) {
    Set-Label $sheet $address $value $raised $muted 9
    $r = $sheet.Range($address)
    $r.HorizontalAlignment = $align
    if ($align -eq -4131) { $r.IndentLevel = 1 }
}
function Set-HeaderRow($range) {
    $range.Interior.Color = $raised
    $range.Font.Color = $muted
    $range.Font.Bold = $true
    $range.Font.Size = 9
}
function Add-Action($sheet,$address,$caption,$macro,$color) {
    $r = $sheet.Range($address)
    $shape = $sheet.Shapes.AddShape(5,$r.Left,$r.Top,$r.Width,$r.Height)
    $shape.Adjustments.Item(1) = 0.12
    $shape.Fill.ForeColor.RGB = $color
    # Tool buttons share the header gray and need an outline to read as buttons.
    if ($color -eq $raised) {
        $shape.Line.ForeColor.RGB = $edgeLine
        $shape.Line.Weight = 0.75
    } else { $shape.Line.Visible = 0 }
    $text = $shape.TextFrame2.TextRange
    $text.Text = $caption
    $text.Font.Bold = $true
    $text.Font.Size = 10
    $text.Font.Name = 'Segoe UI'
    $text.Font.NameFarEast = 'Yu Gothic UI'
    $text.Font.Fill.ForeColor.RGB = $(if ($color -eq $raised) { $ink } else { $white })
    $shape.TextFrame.HorizontalAlignment = -4108
    $shape.TextFrame.VerticalAlignment = -4108
    $shape.OnAction = $macro
}
function Add-StatusColors($range) {
    $cell = $range.Cells.Item(1,1).Address()
    $ok = $range.FormatConditions.Add(2,[Reflection.Missing]::Value,"=LEFT($cell,5)=""検証 OK""")
    $ok.Font.Color = Rgb 110 201 140
    $bad = $range.FormatConditions.Add(2,[Reflection.Missing]::Value,"=OR(LEFT($cell,3)=""エラー"",LEFT($cell,5)=""検証エラー"",LEFT($cell,3)=""未対応"",ISNUMBER(FIND(""!"",$cell)))")
    $bad.Font.Color = Rgb 240 113 108
}
function Get-TabColor($name) {
    switch ($name) {
        'Home' { $accent }
        { $_ -in 'Scene','Game' } { $go }
        { $_ -in 'Debug','Profiler' } { $caution }
        default { $raised }
    }
}
$excel = New-Object -ComObject Excel.Application
try {
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $wb = $excel.Workbooks.Open("$temp/game.xlsm")
    # The Normal style paints every cell, including rows a table grows into, in the dark theme.
    $normal = $wb.Styles.Item('Normal')
    $normal.Interior.Color = $base
    $normal.Font.Color = $ink
    $engineStyle = $wb.TableStyles.Add('EngineDark')
    $whole = $engineStyle.TableStyleElements.Item(0)
    $whole.Interior.Color = $card
    $whole.Borders.Item(11).Color = $base
    $header = $engineStyle.TableStyleElements.Item(1)
    $header.Interior.Color = $raised
    $header.Font.Bold = $true
    $header.Borders.Item(9).Color = $accent
    $engineStyle.TableStyleElements.Item(5).Interior.Color = Rgb 49 51 56
    $scene = $wb.Sheets.Item('Scene')
    $game = $wb.Sheets.Item('Game')
    $debug = $wb.Sheets.Item('Debug')
    foreach ($sheet in @($scene,$game,$debug)) {
        $sheet.Activate()
        $excel.ActiveWindow.DisplayGridlines = $false
        $excel.ActiveWindow.Zoom = 85
        $sheet.Tab.Color = Get-TabColor $sheet.Name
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
        Set-Title $sheet 'B2:Q2' '閉館後の図書館' 14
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
            $table.TableStyle = 'EngineDark'
            $grid.Validation.Add(3,1,1,'F,W,S,K,G')
        }
        # Coordinate ruler above the viewport, like an editor's grid labels.
        $ruler = $sheet.Range('B4:Q4')
        Set-HeaderRow $ruler
        $ruler.Font.Name = 'Consolas'
        $ruler.Font.Size = 8
        # Grid lines take the sheet color so the tiles read as separate cells.
        $grid.Borders.Color = $base
        $grid.Font.Bold = $true
        foreach ($key in $palette.Keys) {
            $rule = $grid.FormatConditions.Add(1,3,('="' + $key + '"'))
            $rule.Interior.Color = $palette[$key]
            $rule.Font.Color = $glyphInk[$key]
        }
        Set-Section $sheet 'S13:V13' 'MESSAGE'
        Set-Label $sheet 'S14:V16' 'Play でマップを検証します'
    }
    Set-Title $scene 'S2:V2' 'SCENE    /    マップ編集' 12
    $i = 5
    foreach ($entry in 'F床','W壁','S開始','K取得物','G出口') {
        $k = $entry.Substring(0,1)
        Set-Label $scene "S$i" $k $palette[$k] $glyphInk[$k]
        Set-Label $scene "T${i}:U$i" $entry.Substring(1)
        $scene.Range("V$i").Formula = '=COUNTIF(B5:Q20,"'+$k+'")'
        $i++
    }
    Set-Label $scene 'S10:V11' 'S・K・G は各 1 個。編集は B5:Q20 に値のみ貼り付け。'
    Add-Action $scene 'S18:V19' '▶  Play    /    開始' 'PlayMap' $go
    Set-Title $game 'S2:V2' 'GAME    /    学生証を拾って出口へ' 12
    Set-Label $game 'S4:V4' '@ 自分     W 本棚     K 学生証     G 出口'
    Set-Section $game 'S6:V6' '学生証'
    Set-Label $game 'S7:V7' '未取得'
    Set-Section $game 'S9:T9' '歩数' -4108
    Set-Section $game 'U9:V9' '最短' -4108
    Set-Label $game 'S10:T11' '0' $chrome $accent 18
    Set-Label $game 'U10:V11' '4' $chrome $ink 18
    $game.Range('S10:V11').Font.Name = 'Consolas'
    Add-Action $game 'S18:T19' '↻  Retry' 'Retry' $raised
    Add-Action $game 'U18:V19' '■  Stop' 'StopGame' $halt
    $debug.Range('B:I').ColumnWidth = 15
    $debug.Range('B:B').ColumnWidth = 26
    $debug.Columns.Item(10).ColumnWidth = 0
    Set-Title $debug 'B2:H2' 'DEBUG    /    プレイ履歴' 14
    Set-Label $debug 'B4:H4' '未検証'
    $debug.Range('B4:H4').HorizontalAlignment = -4131
    $debug.Range('B4:H4').IndentLevel = 1
    Add-StatusColors $debug.Range('B4:H4')
    $debug.Range('B6:I6').Value2 = @('開始日時','マップ版','結果','歩数','基準歩数','壁への衝突','超過歩数','シーン')
    $log = $debug.ListObjects.Add(1,$debug.Range('B6:I6'),$null,1)
    $log.Name = 'PlayLog'
    $log.TableStyle = 'EngineDark'
    . "$PSScriptRoot/editor.ps1"
    . "$PSScriptRoot/studio.ps1"
    . "$PSScriptRoot/start.ps1"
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
