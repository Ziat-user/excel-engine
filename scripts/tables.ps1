# Sourced by build.ps1. Creates every definition table of a new project: the empty 2D scene Main.
# Column layouts must match the RowsOf calls in src/DataLoader.bas.

# Rows are 'a|b|c' strings, or arrays when a value itself contains '|'.
# The first row is the header; a table with only a header gets one blank row.
function Add-DefinitionTable($sheet,$name,[int]$column,$caption,$rows) {
    $cells = @($rows | ForEach-Object { if ($_ -is [string]) { ,$_.Split('|') } else { ,$_ } })
    $width = $cells[0].Count
    $matrix = [object[,]]::new($cells.Count,$width)
    for ($r=0;$r -lt $cells.Count;$r++) {
        for ($c=0;$c -lt $width;$c++) {
            $value = [string]$cells[$r][$c]
            if ($r -eq 0) { $matrix[$r,$c] = $value; continue }
            if ($value -match '^-?\d+(\.\d+)?$') { $matrix[$r,$c] = [double]$value }
            elseif ($value -eq 'TRUE') { $matrix[$r,$c] = $true }
            elseif ($value -eq 'FALSE') { $matrix[$r,$c] = $false }
            elseif ($value -ne '') { $matrix[$r,$c] = $value }
        }
    }
    $area = $sheet.Cells.Item(5,$column).Resize($cells.Count,$width)
    $null = $area.GetType().InvokeMember("Value2", [Reflection.BindingFlags]::SetProperty, $null, $area, (, $matrix))
    $list = $sheet.ListObjects.Add(1,$area,$null,1)
    $list.Name = $name
    $list.TableStyle = 'EngineTable'
    $list.ShowAutoFilter = $false
    # Keep one blank row so validation lists and the first entry have a row to sit in.
    if ($list.ListRows.Count -eq 0) { $null = $list.ListRows.Add() }
    $last = $sheet.Cells.Item(4,$column+$width-1).Address(0,0)
    Set-Section $sheet "$($sheet.Cells.Item(4,$column).Address(0,0)):$last" "$name    /    $caption"
    $list
}
# Drop-down lists for columns with a fixed set of values. They follow the table as it grows.
function Set-Choices($list,[string]$column,[string]$values) {
    $list.ListColumns.Item($column).DataBodyRange.Validation.Add(3,1,1,$values)
}
$bool = 'TRUE,FALSE'

$scenes = Add-DefinitionTable $wb.Sheets.Item('Settings') SceneSettings 2 'シーンの登録簿。最初の行が Game タブを開いたときのシーンです' @(
    'SceneID|Mode|WorldW|WorldH|ViewW|ViewH|CameraMode|CameraTarget|Gravity|StepMs|MaxSteps|Seed|BGM|AudioEnabled|BGRed|BGGreen|BGBlue'
    'Main|Realtime|20|12|20|12|Fixed||20|20|5|1||FALSE|22|24|28'
)
Set-Choices $scenes Mode 'Turn,Realtime'
Set-Choices $scenes CameraMode 'Fixed,Follow'
Set-Choices $scenes AudioEnabled $bool

$objects = Add-DefinitionTable $wb.Sheets.Item('Hierarchy') GameObjects 2 'シーンに置く個体。配置座標 X・Y はこの表だけで指定します' @(
    'ID|SceneID|Name|ParentID|PrefabID|Active|Tag|X|Y|SortOrder'
)
Set-Choices $objects Active $bool

$prefabSheet = $wb.Sheets.Item('Prefabs')
$null = Add-DefinitionTable $prefabSheet Types 2 'ひな型の Tag・描画順・生成枠' @(
    'PrefabID|Tag|SortOrder|PoolSize'
)
$null = Add-DefinitionTable $prefabSheet Defaults 7 'ひな型の部品の初期値' @(
    'PrefabID|Component|Property|Value'
)

$componentSheet = $wb.Sheets.Item('Components')
$schema = Add-DefinitionTable $componentSheet Schema 2 'エンジンが対応する部品と項目。Type と Options は変更できません' @(
    ,@('Component','Property','Type','Default','Min','Max','Options','Description')
    ,@('Sprite','SpriteID','SpriteID','Box','','','','表示する素材。Assets の Sprites の SpriteID')
    ,@('Sprite','W','Number','1','0.1','64','','表示の幅（マス）')
    ,@('Sprite','H','Number','1','0.1','64','','表示の高さ（マス）')
    ,@('Sprite','FlipX','Bool','FALSE','','','','左右反転')
    ,@('Sprite','OffsetX','Number','0','-32','32','','絵を当たりの中心から右へずらす量（マス）。FlipX のときは左へ')
    ,@('Sprite','OffsetY','Number','0','-32','32','','絵を当たりの中心から下へずらす量（マス）')
    ,@('Sprite','Angle','Number','0','-360','360','','絵の角度（度、画面の時計回り）。当たりは回らない')
    ,@('Sprite','Spin','Number','0','-3600','3600','','毎秒この角度だけ絵が回り続ける（度）')
    ,@('Sprite','Opacity','Integer','100','0','100','','絵の不透明度。0 で見えない、100 で透けない')
    ,@('Body','Type','Enum','Static','','','Static|Dynamic|Kinematic|Trigger','Static は動かない、Dynamic は重力と速度、Kinematic は速度だけ、Trigger は接触の通知だけ')
    ,@('Body','W','Number','1','0.1','64','','衝突矩形の幅（マス）')
    ,@('Body','H','Number','1','0.1','64','','衝突矩形の高さ（マス）')
    ,@('Body','VX','Number','0','-100','100','','初速の X 成分（マス毎秒）')
    ,@('Body','VY','Number','0','-100','100','','初速の Y 成分（マス毎秒、下が正）')
    ,@('Body','GravityScale','Number','1','-10','10','','シーンの重力に掛ける倍率')
    ,@('Body','Drag','Number','0','0','100','','1 秒あたりの減速の割合')
    ,@('Body','Bounce','Number','0','0','1','','反発係数。1 で速さを保って跳ね返る')
    ,@('Body','Bounds','Enum','None','','','None|Clamp|Bounce|Destroy','ワールドの端に着いたときの動作')
    ,@('Body','Ignore','Tags','','','','','当たらない相手の Tag を空白で区切って並べる。どちらか一方が書けば、その組は止め合わず接触も数えない')
    ,@('Body','OneWay','Bool','FALSE','','','','一方通行の床。上から下りてくる個体だけを止める。Static か Kinematic だけ')
    ,@('Controller','Type','Enum','None','','','None|Platformer|TopDown|GridTurn|Paddle|Patrol|Chase|Projectile|Wander|Seek','入力や AI による標準の動き')
    ,@('Controller','Speed','Number','5','0','100','','移動の速さ（マス毎秒）')
    ,@('Controller','JumpSpeed','Number','10','0','100','','ジャンプの初速（マス毎秒）')
    ,@('Controller','Range','Number','3','0','256','','Patrol が往復する幅と、Chase が標的を探す距離（マス）、Seek が標的を探す歩数。Patrol は 0 で幅の制限なし')
    ,@('Controller','TargetTag','Tag','','','','','Chase と Seek が追う Tag')
    ,@('Controller','LifetimeMs','Integer','0','0','600000','','Projectile が消えるまでのミリ秒。0 は無期限')
    ,@('Controller','CoyoteMs','Integer','0','0','1000','','Platformer：床から落ちてこのミリ秒までは、まだジャンプできる')
    ,@('Controller','BufferMs','Integer','0','0','1000','','Platformer：着地のこのミリ秒前までに押した Jump で、着地と同時に跳ぶ')
    ,@('Health','HP','Integer','1','0','999999','','体力。Damage で 0 以下になると削除')
    ,@('Health','MaxHP','Integer','0','0','999999','','Heal で回復できる上限。0 なら HP の初期値')
    ,@('Health','InvincibleMs','Integer','0','0','60000','','Damage を受けて生き残った後、このミリ秒は Damage を受けない（絵が点滅する）')
    ,@('Animator','AnimID','AnimID','','','','','再生するアニメーション。Animation の Clips の AnimID')
    ,@('Camera','LeadX','Number','0','0','16','','カメラが追う個体のとき、向いている方へこの分だけ先を見せる（マス）')
    ,@('Camera','DeadW','Number','0','0','64','','カメラが追う個体のとき、追う点がビューの中央のこの幅の中にいる間は横に動かない（マス）')
    ,@('Camera','DeadH','Number','0','0','48','','同じく縦の高さ（マス）')
)
$componentSheet.Range('I:I').ColumnWidth = 60
$componentSheet.Range('H:H').ColumnWidth = 30
$null = Add-DefinitionTable $componentSheet Overrides 11 '個体ごとの上書き。行を消すとひな型の値に戻ります' @(
    'ObjectID|Component|Property|Value'
)

$assetSheet = $wb.Sheets.Item('Assets')
$sprites = Add-DefinitionTable $assetSheet Sprites 2 '画像がないときは Shape と RGB で表示' @(
    'SpriteID|ImagePath|Shape|Red|Green|Blue|Glyph'
    'Box||Rect|200|200|210|'
    'Wall||Rect|88|98|118|'
)
Set-Choices $sprites Shape 'Rect,RoundedRect,Oval,Triangle'
$audio = Add-DefinitionTable $assetSheet Audio 10 'BGM と効果音のファイル' @(
    'AudioID|Kind|FilePath|Volume|Loop'
)
Set-Choices $audio Kind 'BGM,SE'
Set-Choices $audio Loop $bool
$tiles = Add-DefinitionTable $assetSheet Tiles 16 'タイルマップの記号' @(
    'TileCode|Name|Solid|SpriteID|Tag'
    '.|Empty|FALSE||'
    '#|Wall|TRUE|Wall|'
)
Set-Choices $tiles Solid $bool

$null = Add-DefinitionTable $wb.Sheets.Item('Animation') Clips 2 'AnimID ごとに FrameIndex 1 から順に再生' @(
    'AnimID|FrameIndex|SpriteID|DurationMs'
)

$uiSheet = $wb.Sheets.Item('UI')
$null = Add-DefinitionTable $uiSheet Labels 2 'Title は Home のボタン名' @(
    'SceneID|Title|Goal'
    'Main|新しいシーン|Hierarchy に個体を置いて Play しましょう'
)
$uiSheet.Range('D:D').ColumnWidth = 40
$null = Add-DefinitionTable $uiSheet HUD 6 'プレイ中に表示する変数' @(
    'SceneID|Slot|Label|Variable|MaxVariable'
)
$null = Add-DefinitionTable $uiSheet Dialogues 12 '会話。NextID が空なら終了' @(
    'LineID|Speaker|Text|NextID'
)
$null = Add-DefinitionTable $uiSheet Choices 17 '会話の選択肢' @(
    'LineID|Order|ChoiceID|Label|NextID'
)

$scriptSheet = $wb.Sheets.Item('Scripts')
$rules = Add-DefinitionTable $scriptSheet Rules 2 '同じ RuleID の行を Order 順に実行' @(
    'RuleID|SceneID|Order|Event|Source|Action|Target|Value|X|Y'
)
Set-Choices $rules Event 'OnStart,OnAfterUpdate,OnTurn,OnActionDown,OnActionHeld,OnActionUp,OnCollisionEnter,OnCollisionExit,OnTriggerEnter,OnTriggerExit,OnTileEnter,OnTileExit,OnInteract,OnChoice,OnTimer,OnDestroy,OnAnimEnd,OnPause,OnClick'
# A list written into the rule is limited to 255 characters, so the actions sit in a hidden
# column of the same sheet (a range on another sheet would become a link once exported).
$actionNames = 'SetVariable,AddVariable,MulVariable,DivVariable,ClampVariable,RandomInt,SetFlag,ClearFlag,SetVelocity,AddVelocity,Launch,Aim,MoveTo,Jump,Spawn,Destroy,SetActive,Damage,Heal,PlaySE,PlayBGM,StopBGM,SetVolume,FadeBGM,PlayAnim,PlayAnimOnce,SetSprite,Blink,SetAngle,SetOpacity,SetScale,PopText,Burst,CameraShake,SetCameraTarget,FadeOut,FadeIn,ShowText,ShowDialogue,SetTimer,CancelTimer,LoadScene,Win,GameOver,Pause,Resume,Retry,SaveGame,LoadGame,DeleteSave,Lookup,LookupFloor,PickRow' -split ','
$listColumn = 25
for ($i = 0; $i -lt $actionNames.Count; $i++) { $scriptSheet.Cells.Item(5 + $i, $listColumn).Value2 = $actionNames[$i] }
$scriptSheet.Columns.Item($listColumn).Hidden = $true
$listAddress = $scriptSheet.Range($scriptSheet.Cells.Item(5, $listColumn), $scriptSheet.Cells.Item(4 + $actionNames.Count, $listColumn)).Address()
Set-Choices $rules Action "=$listAddress"
$conditions = Add-DefinitionTable $scriptSheet Conditions 13 '同じ RuleID の条件がすべて成立したら実行' @(
    'RuleID|Left|Op|Right'
)
Set-Choices $conditions Op 'EQ,NE,LT,LE,GT,GE'

$variables = Add-DefinitionTable $wb.Sheets.Item('Variables') GameVariables 2 'Game は作品全体、Scene はシーン開始時に初期化、Persistent は遊び終えても残る' @(
    'Name|Type|Initial|Scope'
)
Set-Choices $variables Type 'Number,Text,Bool'
Set-Choices $variables Scope 'Game,Scene,Actor,Persistent'

# Written by the engine: saves and Persistent variables, one value a row (src/SaveStore.bas).
$null = Add-DefinitionTable $wb.Sheets.Item('SaveData') Saves 2 'セーブと Persistent の変数。エンジンが書きます。行を消すとそのセーブは消えます' @(
    'Slot|Kind|Name|Value'
)
$wb.Sheets.Item('SaveData').Range('B:E').ColumnWidth = 18

# Written by the engine when a run ends: the newest run only. Times are milliseconds.
$measurements = Add-DefinitionTable $wb.Sheets.Item('Profiler') Measurements 2 '直近のプレイの計測値。時間は 1 回あたりのミリ秒' @(
    'SceneID|Actors|Frames|Steps|AvgPhysicsMs|AvgDrawMs|MaxDrawMs'
)
$measurements.DataBodyRange.Columns.Item(5).Resize(1,3).NumberFormat = '0.000'

$null = Add-DefinitionTable $wb.Sheets.Item('Input') Bindings 2 '1 行に 1 キー。複数のキーは行を増やします' @(
    'SceneID|Action|Key'
    'Main|MoveLeft|Left'
    'Main|MoveLeft|A'
    'Main|MoveRight|Right'
    'Main|MoveRight|D'
    'Main|MoveUp|Up'
    'Main|MoveUp|W'
    'Main|MoveDown|Down'
    'Main|MoveDown|S'
    'Main|Jump|Space'
    'Main|Fire|Z'
    'Main|Confirm|Enter'
)
