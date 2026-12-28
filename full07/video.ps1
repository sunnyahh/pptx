$ErrorActionPreference='Stop'
$app=New-Object -ComObject PowerPoint.Application
$p=$null
try {
    $path=(Resolve-Path "$PSScriptRoot\..\07-让Agent自动化操作浏览器.pptx").Path
    $p=$app.Presentations.Open($path,-1,0,0)
    foreach ($s in $p.Slides) {
        Write-Output "Slide $($s.SlideIndex) effects $($s.TimeLine.MainSequence.Count)"
        $s.Export("$PSScriptRoot\slide-$($s.SlideIndex).png",'PNG',1600,900)
        $s.SlideShowTransition.AdvanceOnTime=-1
        $s.SlideShowTransition.AdvanceTime=[single](@(4,7,4,4,4,4,4,4,4,4,6,4)[$s.SlideIndex-1])
    }
    $p.CreateVideo("$PSScriptRoot\完整版预览.mp4",$true,4,900,30,90)
    Start-Sleep -Seconds 2
    for ($i=0; $i -lt 240; $i++) {
        $state=[int]$p.CreateVideoStatus
        if ($state -eq 3 -or $state -eq 4) {break}
        Start-Sleep -Seconds 1
    }
    Write-Output "Video status $state"
} finally {
    if ($p) {$p.Saved=-1; $p.Close()}
    if ($app.Presentations.Count -eq 0) {$app.Quit()}
}


