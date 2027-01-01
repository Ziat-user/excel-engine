# Breakout: return the ball with the paddle and break every brick. Read by make-templates.ps1.
# Rows follow the columns of scripts/tables.ps1; a table left out keeps no rows.
$objects = @(
    ,@('Paddle','Breakout','パドル','','Paddle',$true,'',10.5,14,1)
    ,@('Ball','Breakout','球','','Ball',$true,'',10.5,12.5,2)
    ,@('Pit','Breakout','落とし穴','','Pit',$true,'',10.5,15.3,0)
)
$brickRows = @(@('BrickRed',2), @('BrickGold',3), @('BrickTeal',4))
foreach ($row in $brickRows) {
    for ($c = 0; $c -lt 10; $c++) { $objects += ,@(("{0}{1}" -f $row[0], $c), 'Breakout', '', '', $row[0], $true, '', (1.5 + 2 * $c), $row[1], 0) }
}
$brickDefaults = @()
foreach ($row in $brickRows) {
    $brickDefaults += ,@($row[0],'Body','Type','Static')
    $brickDefaults += ,@($row[0],'Body','W',1.8)
    $brickDefaults += ,@($row[0],'Body','H',0.8)
    $brickDefaults += ,@($row[0],'Sprite','SpriteID',$row[0])
    $brickDefaults += ,@($row[0],'Sprite','W',1.8)
    $brickDefaults += ,@($row[0],'Sprite','H',0.8)
}
@{
    Tables = [ordered]@{
        SceneSettings = @(,@('Breakout','Realtime',20,15,20,15,'Fixed','',0,20,5,1,'Action',$true,18,20,30))
        GameObjects = $objects
        Types = @(
            ,@('Paddle','Paddle',1,0)
            ,@('Ball','Ball',2,0)
            ,@('Pit','Pit',0,0)
            ,@('BrickRed','Brick',0,0)
            ,@('BrickGold','Brick',0,0)
            ,@('BrickTeal','Brick',0,0)
        )
        Defaults = @(
            ,@('Paddle','Body','Type','Kinematic')
            ,@('Paddle','Body','W',3)
            ,@('Paddle','Body','H',0.5)
            ,@('Paddle','Body','Bounds','Clamp')
            ,@('Paddle','Controller','Type','Paddle')
            ,@('Paddle','Controller','Speed',14)
            ,@('Paddle','Sprite','SpriteID','Paddle')
            ,@('Paddle','Sprite','W',3)
            ,@('Paddle','Sprite','H',0.5)
            ,@('Ball','Body','Type','Dynamic')
            ,@('Ball','Body','W',0.5)
            ,@('Ball','Body','H',0.5)
            ,@('Ball','Body','VX',5)
            ,@('Ball','Body','VY',-7)
            ,@('Ball','Body','GravityScale',0)
            ,@('Ball','Body','Bounce',1)
            ,@('Ball','Body','Bounds','Bounce')
            ,@('Ball','Sprite','SpriteID','Ball')
            ,@('Ball','Sprite','W',0.5)
            ,@('Ball','Sprite','H',0.5)
            ,@('Pit','Body','Type','Trigger')
            ,@('Pit','Body','W',20)
            ,@('Pit','Body','H',0.4)
        ) + $brickDefaults
        Sprites = @(
            ,@('Box','','Rect',200,200,210,'')
            ,@('Paddle','assets/paddle.png','RoundedRect',70,200,230,'')
            ,@('Ball','assets/ball.png','Oval',240,240,250,'')
            ,@('BrickRed','assets/brick_red.png','Rect',230,90,90,'')
            ,@('BrickGold','assets/brick_gold.png','Rect',235,180,60,'')
            ,@('BrickTeal','assets/brick_teal.png','Rect',60,190,170,'')
        )
        Audio = @(
            ,@('Action','BGM','assets/bgm_action.wav',15,$true)
            ,@('Hit','SE','assets/hit.wav',80,$false)
            ,@('Bounce','SE','assets/bounce.wav',70,$false)
            ,@('Miss','SE','assets/hurt.wav',80,$false)
            ,@('Clear','SE','assets/win.wav',80,$false)
        )
        Labels = @(,@('Breakout','ブロック崩し','球をパドルで返して、ブロックをすべて壊そう（← → で移動）'))
        HUD = @(
            ,@('Breakout',1,'スコア','Score','')
            ,@('Breakout',2,'残り','Lives','LivesMax')
            ,@('Breakout',3,'ベスト','BreakoutBest','')
        )
        Rules = @(
            ,@('Break','Breakout',1,'OnCollisionEnter','Brick','AddVariable','Score',10,'','')
            ,@('Break','Breakout',2,'OnCollisionEnter','Brick','Destroy','Self','','','')
            ,@('Break','Breakout',3,'OnCollisionEnter','Brick','PlaySE','Hit','','','')
            ,@('Return','Breakout',1,'OnCollisionEnter','Paddle','PlaySE','Bounce','','','')
            ,@('Miss','Breakout',1,'OnTriggerEnter','Pit','AddVariable','Lives',-1,'','')
            ,@('Miss','Breakout',2,'OnTriggerEnter','Pit','MoveTo','Other','',10.5,12)
            ,@('Miss','Breakout',3,'OnTriggerEnter','Pit','SetVelocity','Other','',5,-7)
            ,@('Miss','Breakout',4,'OnTriggerEnter','Pit','PlaySE','Miss','','','')
            ,@('Record','Breakout',1,'OnAfterUpdate','','SetVariable','BreakoutBest','Var.Score','','')
            ,@('Clear','Breakout',1,'OnAfterUpdate','','PlaySE','Clear','','','')
            ,@('Clear','Breakout',2,'OnAfterUpdate','','Win','','','','')
            ,@('Lost','Breakout',1,'OnAfterUpdate','','GameOver','','','','')
        )
        Conditions = @(
            ,@('Break','Other.Tag','EQ','Ball')
            ,@('Return','Other.Tag','EQ','Ball')
            ,@('Miss','Other.Tag','EQ','Ball')
            ,@('Record','Var.Score','GT','Var.BreakoutBest')
            ,@('Clear','Count.Brick','EQ',0)
            ,@('Lost','Var.Lives','LE',0)
        )
        GameVariables = @(
            ,@('Score','Number',0,'Game')
            ,@('Lives','Number',3,'Scene')
            ,@('LivesMax','Number',3,'Scene')
            ,@('BreakoutBest','Number',0,'Persistent')
        )
        Bindings = @(
            ,@('Breakout','MoveLeft','Left')
            ,@('Breakout','MoveLeft','A')
            ,@('Breakout','MoveRight','Right')
            ,@('Breakout','MoveRight','D')
            ,@('Breakout','Confirm','Enter')
        )
    }
    Maps = @{}
}
