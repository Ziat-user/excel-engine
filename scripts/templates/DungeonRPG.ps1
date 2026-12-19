# DungeonRPG: two Turn scenes. Talk to the elder for the key, go through the door into the
# cave, which fades in from black, beat the slimes in the way and reach the chest.
# Read by make-templates.ps1.
# Maps: '#' wall, ',' grass, '.' floor.
$town = @(
    '############'
    '#,,,,,,,,,,#'
    '#,,,,,,,,,,#'
    '#,,,,,,,,,,#'
    '#,,,,,,,,,,,'
    '#,,,,,,,,,,#'
    '#,,,,,,,,,,#'
    '#,,,,,,,,,,#'
    '############'
)
$cave = @(
    '##############'
    '#..#.........#'
    '#..#.###.###.#'
    '#..#...#...#.#'
    '#.####.###.#.#'
    '#......#...#.#'
    '###.####.###.#'
    '#...#....#...#'
    '#.#...##...#.#'
    '##############'
)
$keys = @(
    @('MoveLeft','Left'), @('MoveLeft','A'), @('MoveRight','Right'), @('MoveRight','D')
    @('MoveUp','Up'), @('MoveUp','W'), @('MoveDown','Down'), @('MoveDown','S')
    @('Confirm','Enter'), @('Confirm','Z'), @('Wait','Space'), @('Pause','Escape')
)
$bindings = @()
foreach ($scene in 'Town','Cave') { foreach ($k in $keys) { $bindings += ,@($scene, $k[0], $k[1]) } }
# The pause menu of both scenes: the status, save and load (slot Slot1).
$menuRules = @()
$menuConds = @()
$menuRules += ,@('TownMenu','Town',1,'OnPause','','ShowDialogue','','Menu','','')
$menuRules += ,@('TownGo','Town',1,'OnChoice','','Resume','','','','')
$menuRules += ,@('TownStore','Town',1,'OnChoice','','SaveGame','Slot1','','','')
$menuRules += ,@('TownRestore','Town',1,'OnChoice','','LoadGame','Slot1','','','')
$menuRules += ,@('TownNoSave','Town',1,'OnChoice','','ShowDialogue','','NoSave','','')
$menuConds += ,@('TownGo','Choice','EQ','Go')
$menuConds += ,@('TownStore','Choice','EQ','Store')
$menuConds += ,@('TownRestore','Choice','EQ','Restore')
$menuConds += ,@('TownRestore','Saved.Slot1','EQ',$true)
$menuConds += ,@('TownNoSave','Choice','EQ','Restore')
$menuConds += ,@('TownNoSave','Saved.Slot1','EQ',$false)
$menuRules += ,@('CaveMenu','Cave',1,'OnPause','','ShowDialogue','','Menu','','')
$menuRules += ,@('CaveGo','Cave',1,'OnChoice','','Resume','','','','')
$menuRules += ,@('CaveStore','Cave',1,'OnChoice','','SaveGame','Slot1','','','')
$menuRules += ,@('CaveRestore','Cave',1,'OnChoice','','LoadGame','Slot1','','','')
$menuRules += ,@('CaveNoSave','Cave',1,'OnChoice','','ShowDialogue','','NoSave','','')
$menuConds += ,@('CaveGo','Choice','EQ','Go')
$menuConds += ,@('CaveStore','Choice','EQ','Store')
$menuConds += ,@('CaveRestore','Choice','EQ','Restore')
$menuConds += ,@('CaveRestore','Saved.Slot1','EQ',$true)
$menuConds += ,@('CaveNoSave','Choice','EQ','Restore')
$menuConds += ,@('CaveNoSave','Saved.Slot1','EQ',$false)

@{
    Tables = [ordered]@{
        SceneSettings = @(
            ,@('Town','Turn',12,9,12,9,'Fixed','',0,20,5,1,'Calm',$true,30,40,30)
            ,@('Cave','Turn',14,10,14,10,'Fixed','',0,20,5,1,'Calm',$true,20,20,26)
        )
        GameObjects = @(
            ,@('Hero','Town','主人公','','Hero',$true,'',3,5,5)
            ,@('Elder','Town','長老','','Elder',$true,'',6,3,4)
            ,@('Door','Town','扉','','Door',$true,'',12,5,1)
            ,@('CaveHero','Cave','主人公','','Hero',$true,'',2,2,5)
            ,@('Slime1','Cave','','','Slime',$true,'',2,5,4)
            ,@('Slime2','Cave','','','Slime',$true,'',13,8,4)
            ,@('Chest','Cave','宝箱','','Chest',$true,'',13,9,1)
        )
        Types = @(
            ,@('Hero','Player',5,0)
            ,@('Elder','Elder',4,0)
            ,@('Door','Door',1,0)
            ,@('Slime','Slime',4,0)
            ,@('Chest','Chest',1,0)
        )
        Defaults = @(
            ,@('Hero','Body','Type','Kinematic')
            ,@('Hero','Controller','Type','GridTurn')
            ,@('Hero','Sprite','SpriteID','Hero')
            ,@('Elder','Body','Type','Kinematic')
            ,@('Elder','Sprite','SpriteID','Elder')
            ,@('Door','Body','Type','Trigger')
            ,@('Door','Sprite','SpriteID','Door')
            ,@('Slime','Body','Type','Kinematic')
            ,@('Slime','Sprite','SpriteID','Slime')
            ,@('Chest','Body','Type','Trigger')
            ,@('Chest','Sprite','SpriteID','Chest')
        )
        Sprites = @(
            ,@('Box','','Rect',200,200,210,'')
            ,@('Hero','assets/hero.png','Rect',60,120,220,'')
            ,@('Elder','assets/elder.png','Triangle',130,80,170,'')
            ,@('Door','assets/door.png','Rect',140,90,50,'')
            ,@('Slime','assets/slime.png','Oval',80,200,110,'')
            ,@('Chest','assets/chest.png','Rect',200,140,70,'')
            ,@('Stone','assets/stone.png','Rect',100,105,120,'')
            ,@('Floor','assets/floor.png','Rect',55,58,70,'')
            ,@('Grass','assets/grass.png','Rect',70,140,80,'')
        )
        Audio = @(
            ,@('Calm','BGM','assets/bgm_town.wav',50,$true)
            ,@('Talk','SE','assets/blip.wav',60,$false)
            ,@('Key','SE','assets/coin.wav',70,$false)
            ,@('Hit','SE','assets/hit.wav',80,$false)
            ,@('Clear','SE','assets/win.wav',80,$false)
        )
        Tiles = @(
            ,@('#','Wall',$true,'Stone','')
            ,@('.','Floor',$false,'Floor','')
            ,@(',','Grass',$false,'Grass','')
        )
        Labels = @(
            ,@('Town','ダンジョン RPG','長老に話を聞き、右の扉から洞くつへ（矢印で移動、Enter で会話、Space で待つ、Esc でメニュー）')
            ,@('Cave','洞くつ','スライムを倒して宝箱をめざそう')
        )
        HUD = @(
            ,@('Town',1,'ターン','Turns','')
            ,@('Town',2,'経験値','EXP','')
            ,@('Cave',1,'ターン','Turns','')
            ,@('Cave',2,'経験値','EXP','')
            ,@('Town',3,'レベル','Level','')
            ,@('Cave',3,'レベル','Level','')
        )
        Dialogues = @(
            ,@('Elder1','長老','よく来たな。洞くつの奥に宝箱があるそうじゃ。','Elder2')
            ,@('Elder2','長老','扉の鍵を持っていくかね？','')
            ,@('ElderYes','長老','気をつけてな。扉は右の壁にある。','')
            ,@('ElderNo','長老','そうか。気が変わったら、また話しかけておくれ。','')
            ,@('ElderAgain','長老','宝箱は洞くつのいちばん奥じゃ。','')
            ,@('Locked','','扉には鍵がかかっている。','')
            ,@('CaveIntro','','洞くつに入った。スライムに体当たりすると倒せる。','')
            ,@('Menu','メニュー','レベル {Var.Level}　経験値 {Var.EXP}　ターン {Var.Turns}','')
            ,@('Saved','','セーブしました。','Menu')
            ,@('NoSave','','セーブがありません。','Menu')
        )
        Choices = @(
            ,@('Elder2',1,'Yes','はい','ElderYes')
            ,@('Elder2',2,'No','いいえ','ElderNo')
            ,@('Menu',1,'Go','続ける','')
            ,@('Menu',2,'Store','セーブ','Saved')
            ,@('Menu',3,'Restore','ロード','')
        )
        Rules = @(
            ,@('Talk','Town',1,'OnInteract','Elder','PlaySE','Talk','','','')
            ,@('Talk','Town',2,'OnInteract','Elder','ShowDialogue','','Elder1','','')
            ,@('TalkAgain','Town',1,'OnInteract','Elder','ShowDialogue','','ElderAgain','','')
            ,@('Key','Town',1,'OnChoice','','SetFlag','HasKey','','','')
            ,@('Key','Town',2,'OnChoice','','PlaySE','Key','','','')
            ,@('Enter','Town',1,'OnTriggerEnter','Door','LoadScene','Cave','','','')
            ,@('Locked','Town',1,'OnTriggerEnter','Door','ShowDialogue','','Locked','','')
            ,@('TownTurn','Town',1,'OnTurn','','AddVariable','Turns',1,'','')
            ,@('Intro','Cave',1,'OnStart','','FadeIn','',600,'','')
            ,@('Intro','Cave',2,'OnStart','','ShowDialogue','','CaveIntro','','')
            ,@('Fight','Cave',1,'OnInteract','Slime','AddVariable','EXP',5,'','')
            ,@('Fight','Cave',2,'OnInteract','Slime','PlaySE','Hit','','','')
            ,@('Fight','Cave',3,'OnInteract','Slime','Destroy','Self','','','')
            ,@('Fight','Cave',4,'OnInteract','Slime','LookupFloor','Level','Levels.Level','Var.EXP','NeedExp')
            ,@('Treasure','Cave',1,'OnTriggerEnter','Chest','PlaySE','Clear','','','')
            ,@('Treasure','Cave',2,'OnTriggerEnter','Chest','Win','','','','')
            ,@('CaveTurn','Cave',1,'OnTurn','','AddVariable','Turns',1,'','')
        ) + $menuRules
        Conditions = @(
            ,@('Talk','Flag.HasKey','EQ',$false)
            ,@('TalkAgain','Flag.HasKey','EQ',$true)
            ,@('Key','Choice','EQ','Yes')
            ,@('Enter','Other.Tag','EQ','Player')
            ,@('Enter','Flag.HasKey','EQ',$true)
            ,@('Locked','Other.Tag','EQ','Player')
            ,@('Locked','Flag.HasKey','EQ',$false)
            ,@('Treasure','Other.Tag','EQ','Player')
        ) + $menuConds
        GameVariables = @(
            ,@('Turns','Number',0,'Scene')
            ,@('EXP','Number',0,'Game')
            ,@('Level','Number',1,'Game')
        )
        Bindings = $bindings
    }
    # The Functions sheet: NeedExp doubles from level 3 on, by formulas.
    Functions = [ordered]@{
        Levels = @{ At = 'B6'; Rows = @(
            ,@('Level','NeedExp')
            ,@(1,0)
            ,@(2,5)
            ,@(3,'=C8*2')
            ,@(4,'=C9*2')
        ) }
    }
    Maps = @{ Town = $town; Cave = $cave }
}
