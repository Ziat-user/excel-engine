# Platformer: a side-scrolling run to the flag over pits, past slimes, picking up coins. The camera
# looks ahead of the hero and keeps still for small moves; coins turn, a hit makes the hero blink.
# Read by make-templates.ps1. The map is 64 x 16: '#' ground, '=' blocks, '.' air.
$w = 64; $h = 16
# The comma keeps each row an array of its own instead of spilling its characters.
$grid = @(1..$h | ForEach-Object { ,[char[]]('.' * $w) })
function Set-Cells([int]$row,[int]$from,[int]$to,[char]$code) { for ($x = $from; $x -le $to; $x++) { $grid[$row - 1][$x - 1] = $code } }
Set-Cells 15 1 $w '#'
Set-Cells 16 1 $w '#'
$gaps = @(@(15,16), @(30,32), @(46,47))
foreach ($g in $gaps) { Set-Cells 15 $g[0] $g[1] '.'; Set-Cells 16 $g[0] $g[1] '.' }
Set-Cells 11 20 23 '='
Set-Cells 10 36 40 '='
Set-Cells 11 52 55 '='
Set-Cells 14 58 58 '='
$map = @($grid | ForEach-Object { -join $_ })

$objects = @(
    ,@('Hero','Stage1','主人公','','Hero',$true,'',3,14,5)
    ,@('Flag','Stage1','ゴール','','Goal',$true,'',62,13.5,1)
)
# On the ground at the hero's height, and on top of the blocks.
$coins = @(@(8,14), @(10,14), @(12,14), @(21,10), @(22.5,10), @(34,14), @(37,9), @(39,9), @(50,14), @(53,10), @(55,10), @(61,14))
$n = 0
foreach ($c in $coins) { $n++; $objects += ,@("Coin$n",'Stage1','','','Coin',$true,'',$c[0],$c[1],2) }
$slimes = @(@(25,14), @(42,14), @(57,14))
$n = 0
foreach ($s in $slimes) { $n++; $objects += ,@("Slime$n",'Stage1','','','Slime',$true,'',$s[0],$s[1],3) }
$n = 0
foreach ($g in $gaps) { $n++; $objects += ,@("Pit$n",'Stage1','','','Pit',$true,'',(($g[0] + $g[1]) / 2),16.2,0) }
$pitWidths = @()
$n = 0
foreach ($g in $gaps) { $n++; $pitWidths += ,@("Pit$n",'Body','W',($g[1] - $g[0] + 1)) }

@{
    Tables = [ordered]@{
        SceneSettings = @(,@('Stage1','Realtime',$w,$h,24,14,'Follow','Hero',30,20,5,1,'Action',$true,120,180,230))
        GameObjects = $objects
        Types = @(
            ,@('Hero','Player',5,0)
            ,@('Goal','Goal',1,0)
            ,@('Coin','Coin',2,0)
            ,@('Slime','Enemy',3,0)
            ,@('Pit','Pit',0,0)
        )
        Defaults = @(
            ,@('Hero','Body','Type','Dynamic')
            ,@('Hero','Body','W',0.8)
            ,@('Hero','Body','H',0.9)
            ,@('Hero','Body','Bounds','Clamp')
            ,@('Hero','Controller','Type','Platformer')
            ,@('Hero','Controller','Speed',7)
            ,@('Hero','Controller','JumpSpeed',15)
            ,@('Hero','Controller','CoyoteMs',80)
            ,@('Hero','Controller','BufferMs',100)
            ,@('Hero','Sprite','SpriteID','Hero')
            ,@('Hero','Camera','LeadX',3)
            ,@('Hero','Camera','DeadW',4)
            ,@('Goal','Body','Type','Trigger')
            ,@('Goal','Body','W',1)
            ,@('Goal','Body','H',2)
            ,@('Goal','Sprite','SpriteID','Flag')
            ,@('Goal','Sprite','H',2)
            ,@('Coin','Body','Type','Trigger')
            ,@('Coin','Body','W',0.7)
            ,@('Coin','Body','H',0.7)
            ,@('Coin','Body','GravityScale',0)
            ,@('Coin','Sprite','SpriteID','Coin')
            ,@('Coin','Sprite','W',0.7)
            ,@('Coin','Sprite','H',0.7)
            ,@('Coin','Sprite','Spin',180)
            ,@('Slime','Body','Type','Dynamic')
            ,@('Slime','Body','W',0.9)
            ,@('Slime','Body','H',0.8)
            ,@('Slime','Controller','Type','Patrol')
            ,@('Slime','Controller','Speed',2)
            ,@('Slime','Controller','Range',2)
            ,@('Slime','Sprite','SpriteID','Slime')
            ,@('Slime','Sprite','H',0.8)
            ,@('Pit','Body','Type','Trigger')
            ,@('Pit','Body','H',0.6)
            ,@('Pit','Body','GravityScale',0)
        )
        # Each pit is as wide as its gap.
        Overrides = $pitWidths
        Sprites = @(
            ,@('Box','','Rect',200,200,210,'')
            ,@('Hero','assets/hero.png','Rect',60,120,220,'')
            ,@('Flag','assets/flag.png','Triangle',230,70,70,'')
            ,@('Coin','assets/coin.png','Oval',240,190,40,'')
            ,@('Slime','assets/slime.png','Oval',80,200,110,'')
            ,@('Ground','assets/ground.png','Rect',130,90,60,'')
            ,@('Block','assets/block.png','Rect',190,110,70,'')
            ,@('Spark','','Oval',255,220,90,'')
        )
        Audio = @(
            ,@('Action','BGM','assets/bgm_action.wav',15,$true)
            ,@('Jump','SE','assets/jump.wav',70,$false)
            ,@('Coin','SE','assets/coin.wav',70,$false)
            ,@('Hurt','SE','assets/hurt.wav',80,$false)
            ,@('Stomp','SE','assets/hit.wav',80,$false)
            ,@('Clear','SE','assets/win.wav',80,$false)
        )
        Tiles = @(
            ,@('.','Air',$false,'','')
            ,@('#','Ground',$true,'Ground','')
            ,@('=','Block',$true,'Block','')
        )
        Labels = @(,@('Stage1','アクション','穴を跳び越えて右端の旗へ。スライムは上から踏める（← → で移動、Space でジャンプ。短く押すと低く跳ぶ。Esc で一時停止）'))
        HUD = @(
            ,@('Stage1',1,'コイン','Coins','')
            ,@('Stage1',2,'ライフ','Life','LifeMax')
            ,@('Stage1',3,'最多','PlatformerBest','')
        )
        Dialogues = @(,@('Paused','','一時停止中　コイン {Var.Coins}　最多 {Var.PlatformerBest}',''))
        Choices = @(
            ,@('Paused',1,'Go','続ける','')
            ,@('Paused',2,'Again','やり直す','')
        )
        Rules = @(
            ,@('Pick','Stage1',1,'OnTriggerEnter','Coin','AddVariable','Coins',1,'','')
            ,@('Pick','Stage1',2,'OnTriggerEnter','Coin','PopText','Self','+1','',-0.5)
            ,@('Pick','Stage1',3,'OnTriggerEnter','Coin','Destroy','Self','','','')
            ,@('Pick','Stage1',4,'OnTriggerEnter','Coin','PlaySE','Coin','','','')
            ,@('Hop','Stage1',1,'OnActionDown','Player','PlaySE','Jump','','','')
            ,@('Short','Stage1',1,'OnActionUp','Player','SetVelocity','Self','','',-5)
            ,@('Stomp','Stage1',1,'OnCollisionEnter','Enemy','Burst','Self','Spark',8,5)
            ,@('Stomp','Stage1',2,'OnCollisionEnter','Enemy','Destroy','Self','','','')
            ,@('Stomp','Stage1',3,'OnCollisionEnter','Enemy','SetVelocity','Other','','',-10)
            ,@('Stomp','Stage1',4,'OnCollisionEnter','Enemy','PlaySE','Stomp','','','')
            ,@('Hurt','Stage1',1,'OnCollisionEnter','Enemy','AddVariable','Life',-1,'','')
            ,@('Hurt','Stage1',2,'OnCollisionEnter','Enemy','SetVelocity','Other','','',-12)
            ,@('Hurt','Stage1',3,'OnCollisionEnter','Enemy','PlaySE','Hurt','','','')
            ,@('Hurt','Stage1',4,'OnCollisionEnter','Enemy','CameraShake','',250,0.3,0.3)
            ,@('Hurt','Stage1',5,'OnCollisionEnter','Enemy','Blink','Other',800,'','')
            ,@('Fall','Stage1',1,'OnTriggerEnter','Pit','PlaySE','Hurt','','','')
            ,@('Fall','Stage1',2,'OnTriggerEnter','Pit','GameOver','','','','')
            ,@('Goal','Stage1',1,'OnTriggerEnter','Goal','PlaySE','Clear','','','')
            ,@('Goal','Stage1',2,'OnTriggerEnter','Goal','Win','','','','')
            ,@('Down','Stage1',1,'OnAfterUpdate','','GameOver','','','','')
            ,@('Record','Stage1',1,'OnAfterUpdate','','SetVariable','PlatformerBest','Var.Coins','','')
            ,@('Menu','Stage1',1,'OnPause','','ShowDialogue','','Paused','','')
            ,@('Go','Stage1',1,'OnChoice','','Resume','','','','')
            ,@('Again','Stage1',1,'OnChoice','','Retry','','','','')
        )
        Conditions = @(
            ,@('Pick','Other.Tag','EQ','Player')
            ,@('Hop','Action','EQ','Jump')
            ,@('Hop','Self.Grounded','EQ',$true)
            ,@('Short','Action','EQ','Jump')
            ,@('Short','Self.VY','LT',-5)
            ,@('Stomp','Other.Tag','EQ','Player')
            ,@('Stomp','Side','EQ','Top')
            ,@('Hurt','Other.Tag','EQ','Player')
            ,@('Hurt','Side','NE','Top')
            ,@('Fall','Other.Tag','EQ','Player')
            ,@('Goal','Other.Tag','EQ','Player')
            ,@('Down','Var.Life','LE',0)
            ,@('Record','Var.Coins','GT','Var.PlatformerBest')
            ,@('Go','Choice','EQ','Go')
            ,@('Again','Choice','EQ','Again')
        )
        GameVariables = @(
            ,@('Coins','Number',0,'Scene')
            ,@('Life','Number',3,'Scene')
            ,@('LifeMax','Number',3,'Scene')
            ,@('PlatformerBest','Number',0,'Persistent')
        )
        Bindings = @(
            ,@('Stage1','MoveLeft','Left')
            ,@('Stage1','MoveLeft','A')
            ,@('Stage1','MoveRight','Right')
            ,@('Stage1','MoveRight','D')
            ,@('Stage1','Jump','Space')
            ,@('Stage1','MoveUp','Up')
            ,@('Stage1','Jump','W')
            ,@('Stage1','MoveDown','Down')
            ,@('Stage1','MoveDown','S')
            ,@('Stage1','Confirm','Enter')
            ,@('Stage1','Pause','Escape')
            ,@('Stage1','Pause','P')
        )
    }
    Maps = @{ Stage1 = $map }
}
