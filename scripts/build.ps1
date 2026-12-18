param([string]$Output = "ExcelEngine.xlsm", [switch]$Test)
$ErrorActionPreference = "Stop"
# Scripts live in scripts/; the VBA sources are in the sibling src folder.
$sources = Join-Path (Split-Path $PSScriptRoot) "src"
# Combine keeps an absolute -Output as it is.
$target = [IO.Path]::GetFullPath([IO.Path]::Combine((Get-Location).Path, $Output))
if (Test-Path -LiteralPath $target) { throw "Output already exists: $target" }
if ($Test) {
    # Release all builder COM references before loading the embedded VBA project.
    & powershell.exe -NoProfile -File $PSCommandPath -Output $Output
    if ($LASTEXITCODE -ne 0) { throw "Generation failed" }
    & "$PSScriptRoot/verify.ps1" -Path $target
    return
}
$sheetNames = 'Home','Scene','Game','Hierarchy','Inspector','Components','Prefabs','Assets','Animation','UI','Scripts','Variables','Functions','Input','Settings','Debug','Profiler','SaveData','CopilotGuide'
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
    foreach ($name in $sheetNames) { $null = $book.Worksheets.Add($name) }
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
# src/CoreTypes.bas repeats these values as constants for the shapes VBA draws.
function Rgb([int]$red,[int]$green,[int]$blue) { $red + 256*$green + 65536*$blue }
$chrome = Rgb 20 21 23
$base = Rgb 30 31 34
$card = Rgb 43 45 49
$raised = Rgb 56 59 64
$edgeLine = Rgb 74 78 86
$ink = Rgb 220 223 228
$muted = Rgb 140 145 153
$accent = Rgb 61 139 217
$press = Rgb 45 112 186
$go = Rgb 46 139 79
$caution = Rgb 214 132 52
$white = 0xFFFFFF
function Set-Label($sheet,$address,$value,$bg=$card,$fg=$ink,$size=10) {
    $r = $sheet.Range($address)
    $r.Merge()
    $r.HorizontalAlignment = -4131
    $r.IndentLevel = 1
    $r.Interior.Color = $bg
    $r.Font.Color = $fg
    # Plain panels read as body text; anything on a colored ground is a heading or a value.
    $r.Font.Bold = ($bg -ne $card)
    $r.Font.Size = $size
    $r.WrapText = $true
    $r.Value2 = $value
}
function Set-Title($sheet,$address,$value,$size=14) {
    Set-Label $sheet $address $value $chrome $ink $size
    $edge = $sheet.Range($address).Borders.Item(9)
    $edge.Color = $accent
    $edge.Weight = -4138
}
function Set-Section($sheet,$address,$value) {
    Set-Label $sheet $address $value $raised $muted 9
}
function Add-Action($sheet,$address,$caption,$macro,$color) {
    $r = $sheet.Range($address)
    $shape = $sheet.Shapes.AddShape(5,$r.Left,$r.Top,$r.Width,$r.Height)
    $shape.Adjustments.Item(1) = 0.12
    $shape.Fill.ForeColor.RGB = $color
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
    $bad = $range.FormatConditions.Add(2,[Reflection.Missing]::Value,"=OR(LEFT($cell,3)=""エラー"",ISNUMBER(FIND(""!"",$cell)))")
    $bad.Font.Color = Rgb 240 113 108
}
function Get-TabColor($name) {
    switch ($name) {
        'Home' { $accent }
        { $_ -in 'Scene','Game' } { $go }
        { $_ -in 'Debug','Profiler','SaveData' } { $caution }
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
    foreach ($name in $sheetNames) {
        $tab = $wb.Sheets.Item($name)
        $tab.Activate()
        $excel.ActiveWindow.Zoom = 85
        $excel.ActiveWindow.DisplayGridlines = $false
        $tab.Tab.Color = Get-TabColor $name
        # Game is laid out by RenderEngine.PrepareScreen on every Play.
        if ($name -eq 'Game') { continue }
        $tab.Columns.Item(1).ColumnWidth = 2
        $panel = $tab.Range('B1:Z40')
        $panel.ColumnWidth = 14
        $panel.RowHeight = 22
        $panel.Font.Name = 'Yu Gothic UI'
        $panel.Font.Size = 10
        $panel.VerticalAlignment = -4108
        Set-Title $tab 'B2:H2' "EXCEL ENGINE    /    $name"
    }
    . "$PSScriptRoot/tables.ps1"
    $homeTab = $wb.Sheets.Item('Home')
    Set-Title $homeTab 'B2:H2' 'EXCEL ENGINE    /    2.0'
    # Home holds the validation button and status in D4, export and import in row 8, the
    # templates in row 12 and scene launchers from row 16 (src/EditorUI.bas).
    Add-Action $homeTab 'B4:C5' '✓  全体を検証' 'CheckProject' $press
    Set-Label $homeTab 'D4:H5' '未検証'
    Add-StatusColors $homeTab.Range('D4:H5')
    Add-Action $homeTab 'B8:C9' '書き出し（.xlsx）' 'ExportFromHome' $raised
    Add-Action $homeTab 'D8:E9' '読み込み（.xlsx）' 'ImportFromHome' $raised
    Add-Action $homeTab 'F8:G9' '一部を読み込む' 'ListPartsFromHome' $raised
    Add-Action $homeTab 'H8:I9' '＋ 新しいシーン' 'NewSceneFromHome' $raised
    Add-Action $homeTab 'B12:C13' 'Breakout' 'TemplateBreakout' $raised
    Add-Action $homeTab 'D12:E13' 'Platformer' 'TemplatePlatformer' $raised
    Add-Action $homeTab 'F12:G13' 'TopDownShooter' 'TemplateShooter' $raised
    Add-Action $homeTab 'H12:I13' 'DungeonRPG' 'TemplateDungeon' $raised
    foreach ($caption in @(@('B3','TOOLS'),@('B7','PROJECT'),@('B11','TEMPLATES    /    読み込むと今の定義を置き換えます'),@('B15','SCENES'))) {
        $cell = $homeTab.Range($caption[0])
        $cell.Value2 = $caption[1]
        $cell.Font.Color = $muted
        $cell.Font.Bold = $true
        $cell.Font.Size = 8
        $cell.VerticalAlignment = -4107
    }
    $debug = $wb.Sheets.Item('Debug')
    $debug.Range('B:F').ColumnWidth = 18
    Set-Label $debug 'B4:H4' '未検証'
    Add-StatusColors $debug.Range('B4:H4')
    $debug.Range('B6:F6').Value2 = @('StartedAt','SceneID','Result','Steps','Seconds')
    $log = $debug.ListObjects.Add(1,$debug.Range('B6:F6'),$null,1)
    $log.Name = 'PlayLog'
    $log.TableStyle = 'EngineDark'
    $log.ShowAutoFilter = $false
    Set-Label $wb.Sheets.Item('Functions') 'B4:Z4' 'レベル表やドロップ表を、Excel のテーブルで 5 行目から下に置きます。テーブル名が表の名前、1 列目が鍵です。数式を使えます。ルールの Lookup・LookupFloor・PickRow で引きます（Play したときの計算結果を読みます）。'
    # Inspector: an ObjectID in C4, then one row per Schema property from row 7 (src/InspectorPanel.bas).
    $inspector = $wb.Sheets.Item('Inspector')
    Set-Section $inspector 'B4' 'ObjectID'
    $idCell = $inspector.Range('C4')
    $idCell.Interior.Color = $raised
    $idCell.NumberFormat = '@'
    Add-Action $inspector 'D4' '表示' 'ShowInspectorFromSheet' $press
    Add-Action $inspector 'E4:F4' '上書きを反映' 'ApplyInspector' $go
    Add-Action $inspector 'G4' 'Scene で見る' 'ShowInspectedInScene' $raised
    Set-Label $inspector 'B5:H5' '上書きの列を書き換えて「上書きを反映」を押すと Components の Overrides に書き戻します。空にした行は上書きを消し、ひな型か Schema の値に戻ります。値のない上書きは（空欄）と書きます。'
    $inspector.Range('G:G').ColumnWidth = 60
    $guide = $wb.Sheets.Item('CopilotGuide')
    foreach ($w in @(@('B',22),@('C',20),@('D',30),@('E',40),@('F',12),@('G',12),@('H',30),@('I',60))) { $guide.Range("$($w[0]):$($w[0])").ColumnWidth = $w[1] }
    foreach ($surface in 'Home','Game') {
        $wb.Sheets.Item($surface).Activate()
        $excel.ActiveWindow.DisplayHeadings = $false
    }
    # Launchers are generated by VBA from Settings / SceneSettings and UI / Labels.
    # The Scene sheet's controls are laid out by VBA (src/SceneEditor.bas).
    $excel.Run("'$($wb.Name)'!PrepareSceneSheet")
    $excel.Run("'$($wb.Name)'!RefreshHome")
    $excel.Run("'$($wb.Name)'!WriteCopilotGuide")
    $homeTab.Activate()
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
# Keep the Office user name and the folder it was saved in out of the committed workbook.
# RemovePersonalInformation would do it, but a macro workbook with it set warns on every
# save, also SaveCopyAs in the tests.
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::Open($target, 'Update')
function Edit-Entry([string]$name,[scriptblock]$change) {
    $entry = $zip.GetEntry($name)
    $reader = New-Object IO.StreamReader $entry.Open()
    $text = $reader.ReadToEnd()
    $reader.Dispose()
    $entry.Delete()
    $writer = New-Object IO.StreamWriter ($zip.CreateEntry($name).Open()), (New-Object Text.UTF8Encoding $false)
    $writer.Write((& $change $text))
    $writer.Dispose()
}
try {
    Edit-Entry 'docProps/core.xml' { param($xml) $xml -replace '<dc:creator>[^<]*</dc:creator>', '<dc:creator></dc:creator>' -replace '<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>', '<cp:lastModifiedBy></cp:lastModifiedBy>' }
    Edit-Entry 'xl/workbook.xml' { param($xml) $xml -replace '<mc:AlternateContent[^>]*><mc:Choice Requires="x15"><x15ac:absPath [^>]*/></mc:Choice></mc:AlternateContent>', '' }
} finally { $zip.Dispose() }
