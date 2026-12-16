param([string]$Output = (Join-Path (Split-Path $PSScriptRoot) 'assets'))
# Draws the sample PNGs and writes the sample WAVs the templates use (docs/v2段階6計画.md 5.1).
# Everything is generated, so the files carry no third-party rights. Run with Windows
# PowerShell 5.1: System.Drawing is part of .NET Framework.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$null = New-Item -ItemType Directory -Force $Output

function Color([int]$r,[int]$g,[int]$b,[int]$a = 255) { [Drawing.Color]::FromArgb($a,$r,$g,$b) }
function Brush($c) { New-Object Drawing.SolidBrush $c }
function Pen($c,[float]$w = 2) { New-Object Drawing.Pen $c, $w }
# Each picture is drawn by a script block on a transparent canvas, then saved as PNG.
function Save-Png([string]$name,[int]$w,[int]$h,[scriptblock]$draw) {
    $bmp = New-Object Drawing.Bitmap $w, $h
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'
    $g.Clear([Drawing.Color]::Transparent)
    & $draw $g
    $g.Dispose()
    $bmp.Save((Join-Path $Output "$name.png"), [Drawing.Imaging.ImageFormat]::Png)
    $bmp.Dispose()
}
function Eyes($g,[int]$y,[int]$x1,[int]$x2) {
    $g.FillEllipse((Brush (Color 255 255 255)), $x1 - 4, $y - 4, 8, 8)
    $g.FillEllipse((Brush (Color 255 255 255)), $x2 - 4, $y - 4, 8, 8)
    $g.FillEllipse((Brush (Color 20 20 30)), $x1 - 2, $y - 2, 4, 4)
    $g.FillEllipse((Brush (Color 20 20 30)), $x2 - 2, $y - 2, 4, 4)
}

Save-Png hero 32 32 { param($g)
    $g.FillRectangle((Brush (Color 60 120 220)), 8, 12, 16, 16)
    $g.FillEllipse((Brush (Color 250 220 180)), 7, 1, 18, 16)
    $g.FillRectangle((Brush (Color 200 60 60)), 6, 2, 20, 5)
    Eyes $g 10 12 20
    $g.FillRectangle((Brush (Color 40 40 60)), 9, 28, 5, 4)
    $g.FillRectangle((Brush (Color 40 40 60)), 18, 28, 5, 4)
}
Save-Png slime 32 32 { param($g)
    $g.FillEllipse((Brush (Color 80 200 110)), 2, 8, 28, 24)
    $g.FillEllipse((Brush (Color 160 240 170)), 8, 12, 8, 5)
    Eyes $g 20 11 21
}
Save-Png elder 32 32 { param($g)
    $g.FillPolygon((Brush (Color 130 80 170)), [Drawing.Point[]]@((New-Object Drawing.Point 16,8),(New-Object Drawing.Point 28,32),(New-Object Drawing.Point 4,32)))
    $g.FillEllipse((Brush (Color 250 220 180)), 9, 2, 14, 14)
    $g.FillEllipse((Brush (Color 235 235 235)), 10, 11, 12, 10)
    Eyes $g 8 13 19
    $g.DrawLine((Pen (Color 150 110 70) 3), 27, 6, 27, 32)
}
Save-Png coin 32 32 { param($g)
    $g.FillEllipse((Brush (Color 240 190 40)), 4, 4, 24, 24)
    $g.FillEllipse((Brush (Color 255 225 110)), 8, 8, 16, 16)
    $g.FillRectangle((Brush (Color 240 190 40)), 14, 10, 4, 12)
}
Save-Png flag 32 64 { param($g)
    $g.FillRectangle((Brush (Color 220 220 220)), 6, 2, 4, 62)
    $g.FillPolygon((Brush (Color 230 70 70)), [Drawing.Point[]]@((New-Object Drawing.Point 10,4),(New-Object Drawing.Point 30,14),(New-Object Drawing.Point 10,24)))
}
Save-Png ball 16 16 { param($g)
    $g.FillEllipse((Brush (Color 240 240 250)), 1, 1, 14, 14)
    $g.FillEllipse((Brush (Color 255 255 255)), 4, 3, 5, 4)
}
Save-Png paddle 96 16 { param($g)
    $g.FillRectangle((Brush (Color 70 200 230)), 2, 2, 92, 12)
    $g.FillRectangle((Brush (Color 170 240 255)), 6, 4, 84, 3)
}
# The block runs inside Save-Png, called from here, so it sees $red, $green and $blue.
function Save-Brick([string]$name,[int]$red,[int]$green,[int]$blue) {
    Save-Png $name 64 32 { param($g)
        $g.FillRectangle((Brush (Color $red $green $blue)), 1, 1, 62, 30)
        $g.FillRectangle((Brush (Color 255 255 255 90)), 3, 3, 58, 6)
        $g.DrawRectangle((Pen (Color 0 0 0 80) 2), 1, 1, 62, 30)
    }
}
Save-Brick brick_red 230 90 90
Save-Brick brick_gold 235 180 60
Save-Brick brick_teal 60 190 170
Save-Png ship 32 32 { param($g)
    $g.FillPolygon((Brush (Color 90 170 250)), [Drawing.Point[]]@((New-Object Drawing.Point 16,1),(New-Object Drawing.Point 30,30),(New-Object Drawing.Point 16,24),(New-Object Drawing.Point 2,30)))
    $g.FillEllipse((Brush (Color 220 240 255)), 12, 10, 8, 9)
}
Save-Png bullet 8 16 { param($g)
    $g.FillEllipse((Brush (Color 255 240 120)), 1, 0, 6, 16)
}
Save-Png saucer 40 24 { param($g)
    $g.FillEllipse((Brush (Color 170 110 230)), 1, 8, 38, 14)
    $g.FillEllipse((Brush (Color 140 230 220)), 12, 1, 16, 14)
    $g.FillEllipse((Brush (Color 255 230 120)), 7, 13, 4, 4)
    $g.FillEllipse((Brush (Color 255 230 120)), 29, 13, 4, 4)
}
Save-Png diver 32 32 { param($g)
    $g.FillPolygon((Brush (Color 240 90 70)), [Drawing.Point[]]@((New-Object Drawing.Point 16,31),(New-Object Drawing.Point 30,6),(New-Object Drawing.Point 16,12),(New-Object Drawing.Point 2,6)))
    Eyes $g 14 12 20
}
Save-Png door 32 32 { param($g)
    $g.FillRectangle((Brush (Color 140 90 50)), 4, 2, 24, 30)
    $g.DrawRectangle((Pen (Color 90 55 30) 2), 4, 2, 24, 30)
    $g.FillEllipse((Brush (Color 240 200 80)), 21, 16, 4, 4)
}
Save-Png chest 32 32 { param($g)
    $g.FillRectangle((Brush (Color 170 110 50)), 3, 10, 26, 19)
    $g.FillRectangle((Brush (Color 200 140 70)), 3, 6, 26, 8)
    $g.FillRectangle((Brush (Color 240 200 80)), 13, 12, 6, 7)
}
# Tiles fill their cell, so they have no transparent margin.
Save-Png ground 32 32 { param($g)
    $g.FillRectangle((Brush (Color 130 90 60)), 0, 0, 32, 32)
    $g.FillRectangle((Brush (Color 90 180 80)), 0, 0, 32, 8)
}
Save-Png block 32 32 { param($g)
    $g.FillRectangle((Brush (Color 190 110 70)), 0, 0, 32, 32)
    $g.DrawRectangle((Pen (Color 120 60 40) 2), 1, 1, 30, 30)
    $g.DrawLine((Pen (Color 120 60 40) 2), 0, 16, 32, 16)
}
Save-Png stone 32 32 { param($g)
    $g.FillRectangle((Brush (Color 100 105 120)), 0, 0, 32, 32)
    $g.DrawRectangle((Pen (Color 70 72 85) 2), 1, 1, 30, 14)
    $g.DrawRectangle((Pen (Color 70 72 85) 2), 1, 17, 30, 14)
}
Save-Png floor 32 32 { param($g)
    $g.FillRectangle((Brush (Color 55 58 70)), 0, 0, 32, 32)
    $g.DrawRectangle((Pen (Color 65 68 82) 1), 0, 0, 31, 31)
}
Save-Png grass 32 32 { param($g)
    $g.FillRectangle((Brush (Color 70 140 80)), 0, 0, 32, 32)
    foreach ($p in @(@(6,8),@(20,5),@(12,20),@(26,24))) { $g.DrawLine((Pen (Color 110 190 110) 2), $p[0], $p[1] + 5, $p[0] + 2, $p[1]) }
}

# WAV: 22050 Hz, 8-bit unsigned mono. A sound is a list of notes, each [Hz, ms, wave], where
# wave is square, tri or noise; Hz 0 is a rest. Each note fades out a little at its end.
$rate = 22050
function Write-Wav([string]$name, $notes, [double]$volume = 0.35) {
    $samples = New-Object Collections.Generic.List[byte]
    $rand = New-Object Random 7
    foreach ($n in $notes) {
        $hz = [double]$n[0]; $count = [int]($rate * $n[1] / 1000); $wave = $n[2]
        for ($i = 0; $i -lt $count; $i++) {
            $t = $i / $rate
            $env = [Math]::Min(1.0, ($count - $i) / ($rate * 0.02))
            if ($hz -le 0) { $v = 0 }
            elseif ($wave -eq 'noise') { $v = $rand.NextDouble() * 2 - 1; $env *= (1 - $i / $count) }
            elseif ($wave -eq 'tri') { $p = ($t * $hz) % 1; $v = 4 * [Math]::Abs($p - 0.5) - 1 }
            else { $v = if ((($t * $hz) % 1) -lt 0.5) { 1 } else { -1 } }
            $samples.Add([byte](128 + 127 * $volume * $env * $v))
        }
    }
    $data = $samples.ToArray()
    $stream = New-Object IO.MemoryStream
    $w = New-Object IO.BinaryWriter $stream
    $w.Write([Text.Encoding]::ASCII.GetBytes('RIFF')); $w.Write([int](36 + $data.Length))
    $w.Write([Text.Encoding]::ASCII.GetBytes('WAVEfmt ')); $w.Write([int]16); $w.Write([int16]1); $w.Write([int16]1)
    $w.Write([int]$rate); $w.Write([int]$rate); $w.Write([int16]1); $w.Write([int16]8)
    $w.Write([Text.Encoding]::ASCII.GetBytes('data')); $w.Write([int]$data.Length); $w.Write($data)
    $w.Flush()
    [IO.File]::WriteAllBytes((Join-Path $Output "$name.wav"), $stream.ToArray())
}
function Sweep($from,$to,[int]$ms,[string]$wave = 'square') {
    $steps = [Math]::Max(1, [int]($ms / 15))
    @(0..($steps - 1) | ForEach-Object { ,@(($from + ($to - $from) * $_ / $steps), ($ms / $steps), $wave) })
}
Write-Wav jump (Sweep 300 900 140)
Write-Wav coin @(@(988,70,'square'), @(1319,160,'square'))
Write-Wav shoot (Sweep 1200 300 110)
Write-Wav hit @(,@(1,120,'noise'))
Write-Wav boom @(,@(1,320,'noise')) 0.5
Write-Wav hurt (Sweep 400 120 220)
Write-Wav blip @(,@(1568,45,'square'))
Write-Wav bounce @(,@(660,50,'tri'))
Write-Wav win @(@(523,120,'square'), @(659,120,'square'), @(784,120,'square'), @(1047,360,'square'))
# Two short loops: a quick arpeggio for the action templates, a slow tune for the dungeon.
$action = @()
foreach ($root in 220, 220, 175, 196) {
    foreach ($k in 1, 1.25, 1.5, 2, 1.5, 1.25, 1, 1.5) { $action += ,@(($root * $k), 125, 'square') }
}
Write-Wav bgm_action $action 0.18
$town = @()
foreach ($note in 392, 330, 294, 330, 392, 440, 392, 0, 349, 294, 262, 294, 330, 294, 262, 0) { $town += ,@($note, 400, 'tri') }
Write-Wav bgm_town $town 0.3
Write-Output "Assets written to $Output"
