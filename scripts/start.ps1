# Sourced by build.ps1 last. The workbook is saved on the Start sheet with every other tab hidden;
# ProjectStart.bas reveals them once the template or an empty scene is chosen.
$start = $wb.Sheets.Item('Start')
$start.Activate()
$excel.ActiveWindow.Zoom = 85
$excel.ActiveWindow.DisplayGridlines = $false
$excel.ActiveWindow.DisplayHeadings = $false
$start.Tab.Color = $accent
$start.Columns.Item(1).ColumnWidth = 2
$start.Range('B:D').ColumnWidth = 16
$start.Range('E:E').ColumnWidth = 3
$start.Range('F:H').ColumnWidth = 16
$surface = $start.Range('A1:H20')
$surface.RowHeight = 24
$surface.Font.Name = 'Yu Gothic UI'
$surface.Font.Size = 10
$surface.VerticalAlignment = -4108
Set-Title $start 'B2:H2' 'EXCEL ENGINE    /    新しいプロジェクト' 14
Set-Label $start 'B3:H3' 'どこから作り始めるかを選びます。選んだあとは通常の Home から編集します。' $base $muted
foreach ($option in @(
    @{Columns='B','D'; Tag='TEMPLATE'; Name='テンプレート'; Text='閉館後の図書館（Turn）とブロック崩し（Realtime）を収録。各表に記入例が入った状態から改造できます。'; Caption='テンプレートで始める'; Macro='StartFromTemplate'; Color=$press}
    @{Columns='F','H'; Tag='EMPTY'; Name='空のシーン'; Text='床だけの 16×16 マップを持つ Turn シーン Main を 1 つ作ります。開始 S・取得物 K・出口 G と操作だけを用意し、サンプルの個体とルールは削除します。'; Caption='空のシーンで始める'; Macro='StartEmpty'; Color=$go}
)) {
    $from = $option.Columns[0]; $to = $option.Columns[1]
    Set-Section $start "${from}5:${to}5" $option.Tag
    Set-Label $start "${from}6:${to}7" $option.Name $chrome $ink 16
    Set-Label $start "${from}8:${to}11" $option.Text
    $start.Range("${from}8:${to}11").HorizontalAlignment = -4131
    $start.Range("${from}8:${to}11").VerticalAlignment = -4160
    $start.Range("${from}8:${to}11").IndentLevel = 1
    $start.Range("${from}12:${to}14").Interior.Color = $card
    Add-Action $start "${from}12:${to}13" $option.Caption $option.Macro $option.Color
}
Set-Label $start 'B16:H17' 'ボタンが反応しないときは、マクロを有効にして開き直してください。保存するまでは、閉じて開き直せば選び直せます。' $base $muted 9
foreach ($note in 'B3:H3','B16:H17') {
    $start.Range($note).HorizontalAlignment = -4131
    $start.Range($note).Font.Bold = $false
}
# StartEmpty reports a failure here.
Set-Label $start 'B18:H18' '' $base $ink
Add-StatusColors $start.Range('B18:H18')
foreach ($sheet in $wb.Worksheets) {
    if ($sheet.Name -ne 'Start') { $sheet.Visible = 2 }
}
$null = $start.Range('A1').Select()
