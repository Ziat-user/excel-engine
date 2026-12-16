# Sourced by build.ps1 after the three original sheets have been configured.
function Add-DefinitionTable($sheet,$name,$start,$rows) {
    $columns = $rows[0].Split('|').Count
    $area = $sheet.Cells.Item($start,2).Resize($rows.Count,$columns)
    $matrix = [object[,]]::new($rows.Count,$columns)
    for ($r=0;$r -lt $rows.Count;$r++) {
        $cells = $rows[$r].Split('|')
        for ($c=0;$c -lt $columns;$c++) {
            $value = $cells[$c]
            if ($value -match '^-?\d+(\.\d+)?$') { $value = [double]$value }
            elseif ($value -eq 'TRUE') { $value = $true }
            elseif ($value -eq 'FALSE') { $value = $false }
            $matrix[$r,$c] = $value.PSObject.BaseObject
        }
    }
    $null = $area.GetType().InvokeMember("Value2", [Reflection.BindingFlags]::SetProperty, $null, $area, (, $matrix))
    $list = $sheet.ListObjects.Add(1,$area,$null,1)
    $list.Name = $name
    $list.TableStyle = 'TableStyleMedium4'
}
foreach ($name in 'Home','Hierarchy','Prefabs','Components','Inspector','Assets','Tilemap','Animation','UI','Scripts','Variables','Functions','Input','Physics','Settings','Profiler') {
    $tab = $wb.Sheets.Item($name)
    $tab.Activate()
    $excel.ActiveWindow.Zoom = 85
    $excel.ActiveWindow.DisplayGridlines = $false
    $tab.Tab.Color = $navy
    $tab.Columns.Item(1).ColumnWidth = 2
    $panel = $tab.Range('B1:H24')
    $panel.ColumnWidth = 18
    $panel.RowHeight = 25
    $panel.Font.Name = 'Yu Gothic UI'
    $panel.Font.Size = 11
    $panel.VerticalAlignment = -4108
    Set-Label $tab 'B2:H2' "EXCEL ENGINE    /    $name" $navy $white 14
}
$homeTab = $wb.Sheets.Item('Home')
Set-Label $homeTab 'B4:H5' '01    /    閉館後の図書館                                      02    /    ブロック崩し' $teal $white 16
Set-Label $homeTab 'B6:H7' '図書館は矢印キーで移動。ブロック崩しは ↑ で発射、← → でパドルを操作、↓ で一時停止。'
Add-Action $homeTab 'B9:C10' '図書館    /    Play' 'Play' $teal
Add-Action $homeTab 'D9:E10' 'ブロック崩し    /    Play' 'PlayArcade' $navy
Add-Action $homeTab 'F9:H10' 'Scene    /    地形を編集' 'OpenScene' $navy
Set-Label $homeTab 'B13:H13' '制作の流れ' $navy $white
Set-Label $homeTab 'B14:C15' '01    Hierarchy' $teal $white
Set-Label $homeTab 'D14:H15' '個体の ID・親・役割・使用する Prefab を指定します。'
Set-Label $homeTab 'B16:C17' '02    Prefabs' $teal $white
Set-Label $homeTab 'D16:H17' '共通の表示記号や座標をまとめて変更します。'
Set-Label $homeTab 'B18:C19' '03    Components' $teal $white
Set-Label $homeTab 'D18:H19' 'Overrides の行を追加して特定の個体だけを調整します。'
$entities = @('Orb|Breakout|ボール||Orb|TRUE|Ball','Bat|Breakout|パドル||Bat|TRUE|Paddle')
$positions = @()
for ($i = 0; $i -lt 20; $i++) {
    $id = 'Brick{0:00}' -f ($i+1)
    $entities += "$id|Breakout|ブロック||Brick|TRUE|Brick"
    $positions += "$id|Transform|X|$(2+3*($i%5))", "$id|Transform|Y|$(3+[Math]::Floor($i/5))"
}
$hier = $wb.Sheets.Item('Hierarchy')
Set-Label $hier 'B3:H3' 'Scene の S・K・G は Player・Pickup・Exit に対応します。Barrier は通行を遮る追加の個体です。'
Add-DefinitionTable $hier GameObjects 5 (@(
    'ID|SceneID|Name|ParentID|PrefabID|Active|Tag'
    'Student|Library|学生||Hero|TRUE|Player'
    'Card|Library|学生証||Collectible|TRUE|Pickup'
    'Door|Library|出口||Gateway|TRUE|Exit'
    'ShelfA|Library|可動棚 A||Shelf|FALSE|Barrier'
    'ShelfB|Library|可動棚 B||Shelf|FALSE|Barrier'
) + $entities)
$hier.Range('G6:G32').Validation.Add(3,1,1,'TRUE,FALSE')
$pref = $wb.Sheets.Item('Prefabs')
Set-Label $pref 'B3:H3' 'Defaults    /    同じ PrefabID を持つ個体に共通の設定です。'
Add-DefinitionTable $pref Defaults 5 @(
    'PrefabID|Component|Property|Value'
    'Hero|CellRenderer|Glyph|@'
    'Collectible|CellRenderer|Glyph|K'
    'Gateway|CellRenderer|Glyph|G'
    'Shelf|CellRenderer|Glyph|#'
    'Shelf|Transform|Y|4'
    'Orb|Transform|X|8'
    'Orb|Transform|Y|13'
    'Orb|CellRenderer|Glyph|●'
    'Bat|Transform|X|8'
    'Bat|Transform|Y|15'
    'Bat|CellRenderer|Glyph|━'
    'Brick|CellRenderer|Glyph|■'
    'Orb|ShapeRenderer|Sprite|Ball'
    'Bat|ShapeRenderer|Sprite|Paddle'
    'Brick|ShapeRenderer|Sprite|Brick'
)
$comp = $wb.Sheets.Item('Components')
Set-Label $comp 'B3:H3' 'Schema    /    エンジンの対応項目。優先順位（弱 → 強）は Schema → Scene → Prefab → Override です。'
Add-DefinitionTable $comp Schema 5 @(
    'Component|Property|Type|Default|Min|Max'
    'Transform|X|Integer|1|1|16'
    'Transform|Y|Integer|1|1|16'
    'CellRenderer|Glyph|Text|?||'
    'ShapeRenderer|Sprite|Text|Brick||'
)
Set-Label $comp 'B11:H11' 'Overrides    /    個体ごとの設定です。行を削除すると継承値に戻ります。'
Add-DefinitionTable $comp Overrides 13 (@(
    'ObjectID|Component|Property|Value'
    'ShelfA|Transform|X|5'
    'ShelfB|Transform|X|7'
    'ShelfB|CellRenderer|Glyph|%'
) + $positions)
$inspect = $wb.Sheets.Item('Inspector')
$inspect.Columns.Item(4).ColumnWidth = 26
$inspect.Columns.Item(6).ColumnWidth = 28
Set-Label $inspect 'B3:F3' 'G 列に値を入力し、そのセルを選択して「適用」。空欄で適用すると継承に戻ります。'
Add-Action $inspect 'G3:G4' '再検証・更新' 'InspectObjects' $teal
Add-Action $inspect 'H3:H4' '選択行を適用' 'ApplySetting' $navy
$inspect.Range('G5').Value2 = '新しい値'
$inspect.Range('G6:G150').Interior.Color = 0xF8EBD9
$inspect.Columns.Item(8).ColumnWidth = 32
$inspect.Range('H6').WrapText = $true
$inspect.Range('B5:F5').Value2 = @('ID','有効','項目','実効値','出所')
$inspect.Range('B5:F5').Interior.Color = $navy
$inspect.Range('B5:F5').Font.Color = $white
Add-Action $scene 'S21:V22' 'Inspector    /    設定を確認' 'InspectObjects' $navy
$homeTab.Activate()
