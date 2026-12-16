# TopDownShooter: shoot down the saucers and the divers that come for the ship. Bullets are
# Triggers, so they pass the enemies (Patrol needs Dynamic, Chase flies as Kinematic) and report the hit;
# the ship is Dynamic without gravity, so an enemy flying into it is a collision.
# Read by make-templates.ps1.
$objects = @(,@('Ship','Shooter','自機','','Ship',$true,'',10.5,14.5,5))
$n = 0
foreach ($p in @(@(3.5,3), @(7.5,3), @(11.5,3), @(15.5,3), @(5.5,5), @(9.5,5), @(13.5,5), @(17.5,5))) {
    $n++
    $objects += ,@("Saucer$n",'Shooter','','','Saucer',$true,'',$p[0],$p[1],2)
}
$objects += ,@('Diver1','Shooter','','','Diver',$true,'',1.5,1.5,3)
$objects += ,@('Diver2','Shooter','','','Diver',$true,'',19.5,1.5,3)

@{
    Tables = [ordered]@{
        SceneSettings = @(,@('Shooter','Realtime',20,16,20,16,'Fixed','',0,20,5,1,'Action',$true,10,12,24))
        GameObjects = $objects
        Types = @(
            ,@('Ship','Player',5,0)
            ,@('Bullet','Bullet',4,8)
            ,@('Saucer','Enemy',2,0)
            ,@('Diver','Enemy',3,0)
        )
        Defaults = @(
            ,@('Ship','Body','Type','Dynamic')
            ,@('Ship','Body','GravityScale',0)
            ,@('Ship','Body','W',0.9)
            ,@('Ship','Body','H',0.9)
            ,@('Ship','Body','Bounds','Clamp')
            ,@('Ship','Controller','Type','TopDown')
            ,@('Ship','Controller','Speed',9)
            ,@('Ship','Sprite','SpriteID','Ship')
            ,@('Bullet','Body','Type','Trigger')
            ,@('Bullet','Body','W',0.3)
            ,@('Bullet','Body','H',0.6)
            ,@('Bullet','Body','VY',-16)
            ,@('Bullet','Body','Bounds','Destroy')
            ,@('Bullet','Sprite','SpriteID','Bullet')
            ,@('Bullet','Sprite','W',0.3)
            ,@('Bullet','Sprite','H',0.6)
            ,@('Saucer','Body','Type','Dynamic')
            ,@('Saucer','Body','GravityScale',0)
            ,@('Saucer','Body','W',1.4)
            ,@('Saucer','Body','H',0.8)
            ,@('Saucer','Controller','Type','Patrol')
            ,@('Saucer','Controller','Speed',3)
            ,@('Saucer','Controller','Range',2)
            ,@('Saucer','Sprite','SpriteID','Saucer')
            ,@('Saucer','Sprite','W',1.4)
            ,@('Saucer','Sprite','H',0.8)
            ,@('Diver','Body','Type','Kinematic')
            ,@('Diver','Body','W',0.9)
            ,@('Diver','Body','H',0.9)
            ,@('Diver','Controller','Type','Chase')
            ,@('Diver','Controller','Speed',2)
            ,@('Diver','Controller','Range',40)
            ,@('Diver','Controller','TargetTag','Player')
            ,@('Diver','Sprite','SpriteID','Diver')
        )
        Sprites = @(
            ,@('Box','','Rect',200,200,210,'')
            ,@('Ship','assets/ship.png','Triangle',90,170,250,'')
            ,@('Bullet','assets/bullet.png','Oval',255,240,120,'')
            ,@('Saucer','assets/saucer.png','Oval',170,110,230,'')
            ,@('Diver','assets/diver.png','Triangle',240,90,70,'')
        )
        Audio = @(
            ,@('Action','BGM','assets/bgm_action.wav',50,$true)
            ,@('Shoot','SE','assets/shoot.wav',60,$false)
            ,@('Boom','SE','assets/boom.wav',80,$false)
            ,@('Hurt','SE','assets/hurt.wav',80,$false)
            ,@('Clear','SE','assets/win.wav',80,$false)
        )
        Labels = @(,@('Shooter','シューティング','敵をすべて撃ち落とそう（← → ↑ ↓ で移動、Z で撃つ）'))
        HUD = @(
            ,@('Shooter',1,'スコア','Score','')
            ,@('Shooter',2,'シールド','Shield','ShieldMax')
        )
        Rules = @(
            ,@('Shoot','Shooter',1,'OnActionDown','Player','Spawn','Bullet','',0,-0.8)
            ,@('Shoot','Shooter',2,'OnActionDown','Player','PlaySE','Shoot','','','')
            ,@('Down','Shooter',1,'OnTriggerEnter','Enemy','Destroy','Other','','','')
            ,@('Down','Shooter',2,'OnTriggerEnter','Enemy','Destroy','Self','','','')
            ,@('Down','Shooter',3,'OnTriggerEnter','Enemy','AddVariable','Score',100,'','')
            ,@('Down','Shooter',4,'OnTriggerEnter','Enemy','PlaySE','Boom','','','')
            ,@('Crash','Shooter',1,'OnCollisionEnter','Enemy','Destroy','Self','','','')
            ,@('Crash','Shooter',2,'OnCollisionEnter','Enemy','AddVariable','Shield',-1,'','')
            ,@('Crash','Shooter',3,'OnCollisionEnter','Enemy','PlaySE','Hurt','','','')
            ,@('Crash','Shooter',4,'OnCollisionEnter','Enemy','CameraShake','',300,0.4,0.4)
            ,@('Clear','Shooter',1,'OnAfterUpdate','','PlaySE','Clear','','','')
            ,@('Clear','Shooter',2,'OnAfterUpdate','','Win','','','','')
            ,@('Lost','Shooter',1,'OnAfterUpdate','','GameOver','','','','')
        )
        Conditions = @(
            ,@('Shoot','Action','EQ','Fire')
            ,@('Down','Other.Tag','EQ','Bullet')
            ,@('Crash','Other.Tag','EQ','Player')
            ,@('Clear','Count.Enemy','EQ',0)
            ,@('Lost','Var.Shield','LE',0)
        )
        GameVariables = @(
            ,@('Score','Number',0,'Game')
            ,@('Shield','Number',3,'Scene')
            ,@('ShieldMax','Number',3,'Scene')
        )
        Bindings = @(
            ,@('Shooter','MoveLeft','Left')
            ,@('Shooter','MoveLeft','A')
            ,@('Shooter','MoveRight','Right')
            ,@('Shooter','MoveRight','D')
            ,@('Shooter','MoveUp','Up')
            ,@('Shooter','MoveUp','W')
            ,@('Shooter','MoveDown','Down')
            ,@('Shooter','MoveDown','S')
            ,@('Shooter','Fire','Z')
            ,@('Shooter','Fire','Space')
        )
    }
    Maps = @{}
}
