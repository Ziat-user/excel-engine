# Sourced by build.ps1. Draws Home on square cells: the logo and the hero are painted cells, the
# rest is merged cells and buttons. Scene launchers go down the left from row 21 and the parts
# list opens from column 75 (src/EditorUI.bas, src/ProjectIO.bas).

# ColumnWidth is in characters of the Normal font; measure two widths to convert points.
$cellPoints = 12
$probe = $homeTab.Columns.Item(1)
$probe.ColumnWidth = 10
$w10 = $probe.Width
$probe.ColumnWidth = 20
$w20 = $probe.Width
$homeTab.Range('A:BV').ColumnWidth = 10 + ($cellPoints - $w10) * 10 / ($w20 - $w10)
$homeTab.Range('1:60').RowHeight = $cellPoints
$homeTab.Range('BW:CD').ColumnWidth = 14
$homeTab.Cells.Font.Name = 'Yu Gothic UI'
$homeTab.Cells.Font.Size = 9
$homeTab.Cells.VerticalAlignment = -4108

# The squares end where the page does. Around it the sheet is plain, because column A and row 1
# are the margins that centre the page (CentreHome in src/EditorUI.bas).
foreach ($address in 'A:A','1:1','BU:XFD','51:1048576') { $homeTab.Range($address).Interior.Color = $card }

$letters = @{
    E = '11111','10000','10000','11110','10000','10000','11111'
    X = '10001','10001','01010','00100','01010','10001','10001'
    C = '01111','10000','10000','10000','10000','10000','01111'
    L = '10000','10000','10000','10000','10000','10000','11111'
    N = '10001','11001','10101','10101','10011','10001','10001'
    G = '01111','10000','10000','10111','10001','10001','01111'
    I = '11111','00100','00100','00100','00100','00100','11111'
}
function Set-PixelWord([string]$word,[int]$top,[int]$left,[int]$color) {
    for ($i = 0; $i -lt $word.Length; $i++) {
        $rows = $letters[[string]$word[$i]]
        for ($r = 0; $r -lt 7; $r++) {
            for ($c = 0; $c -lt 5; $c++) {
                if ($rows[$r][$c] -eq '1') { $homeTab.Cells.Item($top + $r, $left + 6 * $i + $c).Interior.Color = $color }
            }
        }
    }
}
Set-PixelWord 'EXCEL' 3 2 $go
Set-PixelWord 'ENGINE' 11 2 $ink

# The hero of the templates, one cell for every second pixel of the 32 x 32 picture.
$assets = Join-Path (Split-Path $PSScriptRoot) 'assets'
Add-Type -AssemblyName System.Drawing
$hero = New-Object Drawing.Bitmap (Join-Path $assets 'hero.png')
try {
    for ($y = 0; $y -lt 16; $y++) {
        for ($x = 0; $x -lt 16; $x++) {
            $pixel = $hero.GetPixel(2 * $x + 1, 2 * $y + 1)
            if ($pixel.A -gt 128) { $homeTab.Cells.Item(2 + $y, 39 + $x).Interior.Color = Rgb $pixel.R $pixel.G $pixel.B }
        }
    }
} finally { $hero.Dispose() }

function Set-Frame($range,[int]$color) {
    foreach ($side in 7,8,9,10) {
        $line = $range.Borders.Item($side)
        $line.LineStyle = 1
        $line.Color = $color
    }
}
# Text without a panel, two rows tall so it is not cut off.
function Set-Note($address,$value) {
    $cell = $homeTab.Range($address)
    $cell.Merge()
    $cell.Value2 = $value
    $cell.Font.Color = $muted
}
function Set-Heading($address,$value) {
    $cell = $homeTab.Range($address)
    $cell.Merge()
    $cell.Value2 = $value
    $cell.Font.Bold = $true
    $cell.Font.Size = 11
}

# The validation status: long enough for an error with its cell and reason.
Set-Label $homeTab 'BE3:BT8' '未検証' $card $ink 9
$homeTab.Range('BE3').VerticalAlignment = -4160
Add-StatusColors $homeTab.Range('BE3:BT8')
Set-Frame $homeTab.Range('BE3:BT8') $edgeLine
Add-Action $homeTab 'BE10:BT12' '全体を検証' 'CheckProject' $go
Add-Action $homeTab 'BE14:BT16' '＋ 新しいシーン' 'NewSceneFromHome' $raised
Set-Note 'BE17:BT18' 'バージョン 2.1'

Set-Heading 'B19:X20' '今の作品'
Set-Heading 'AB19:AJ20' 'テンプレート'
Set-Note 'AK19:BT20' '選ぶと今の定義を置き換えます'
$cards = @(
    @(21,28,'ブロック崩し','1 画面・パドル','home_breakout.png','TemplateBreakout'),
    @(21,51,'アクション','横スクロール','home_platformer.png','TemplatePlatformer'),
    @(32,28,'シューティング','見下ろし・撃ち合い','home_topdownshooter.png','TemplateShooter'),
    @(32,51,'ダンジョン RPG','ターン制・会話','home_dungeonrpg.png','TemplateDungeon')
)
foreach ($entry in $cards) {
    $top = $entry[0]
    $left = $entry[1]
    $area = $homeTab.Cells.Item($top, $left).Resize(10, 22)
    $area.Interior.Color = $card
    Set-Frame $area $ink
    $view = $homeTab.Cells.Item($top, $left).Resize(10, 10)
    $picture = $homeTab.Shapes.AddPicture((Join-Path $assets $entry[4]), 0, -1, $view.Left, $view.Top, $view.Width, $view.Height)
    $picture.AlternativeText = $entry[2]
    $picture.OnAction = $entry[5]
    Set-Label $homeTab $homeTab.Cells.Item($top + 1, $left + 10).Resize(2, 12).Address(0,0) $entry[2] $card $ink 13
    $homeTab.Cells.Item($top + 1, $left + 10).Font.Bold = $true
    Set-Label $homeTab $homeTab.Cells.Item($top + 3, $left + 10).Resize(2, 12).Address(0,0) $entry[3] $card $muted 9
    Add-Action $homeTab $homeTab.Cells.Item($top + 6, $left + 11).Resize(3, 10).Address(0,0) '読み込む' $entry[5] $raised
}

Set-Heading 'AB43:BD44' '作品のファイル'
Add-Action $homeTab 'AB45:AO47' '書き出し（.xlsx）' 'ExportFromHome' $raised
Add-Action $homeTab 'AQ45:BD47' '読み込み（.xlsx）' 'ImportFromHome' $raised
Add-Action $homeTab 'BF45:BT47' '一部を読み込む' 'ListPartsFromHome' $raised
Set-Note 'AB48:BT49' '1 テンプレートを選ぶ  →  2 遊ぶ  →  3 表を変える  →  4 検証'
