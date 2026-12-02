# Reproducible render & stitch script for Chapter 09 Analytical Review 20-min BG Video
# Renders 6 modular 200s scenes in 720p30 and concatenates into one silent H.264 MP4.
param(
    [string]$ManimExe = ""
)
$ErrorActionPreference = "Stop"
$srcDir = Split-Path -Parent $MyInvocation.MyCommand.Path
if (-not $ManimExe) {
    $cmd = Get-Command manim -ErrorAction SilentlyContinue
    if ($cmd) {
        $ManimExe = $cmd.Source
    } elseif (Test-Path "C:\Users\HP\.gemini\antigravity\scratch\isl-talklet\.venv\Scripts\manim.exe") {
        $ManimExe = "C:\Users\HP\.gemini\antigravity\scratch\isl-talklet\.venv\Scripts\manim.exe"
    } else {
        throw "Could not find 'manim'. Pass -ManimExe <path> or activate your Python environment."
    }
}
$manim = $ManimExe
$mediaDir = Join-Path $srcDir "media"
$outVideo = Join-Path (Split-Path -Parent $srcDir) "Chapter09_Analytical_Review_BG_20min.mp4"

Set-Location $srcDir
for ($i = 1; $i -le 6; $i++) {
    $file = "speaker_0$i.py"
    $cls = "Speaker0${i}Scene"
    Write-Host "Rendering $cls..."
    & $manim -qm --media_dir $mediaDir $file $cls
}

$concatFile = Join-Path $srcDir "concat_list.txt"
$lines = 1..6 | ForEach-Object {
    $mp4 = Join-Path $mediaDir "videos\speaker_0$_\720p30\Speaker0${_}Scene.mp4"
    "file '$($mp4.Replace('\', '/'))'"
}
$lines | Set-Content -Encoding ASCII $concatFile

ffmpeg -y -f concat -safe 0 -i $concatFile -c copy -an -movflags +faststart $outVideo
ffprobe -v error -show_entries format=duration,size -show_entries stream=codec_name,width,height,r_frame_rate -of default=noprint_wrappers=1 $outVideo
