$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject PowerPoint.Application
$p = $null
function Add-Entrance($s, $number, $kind, [single]$duration, [single]$delay) {
    $seq = $s.TimeLine.MainSequence
    $effect = $seq.AddEffect($s.Shapes.Item($number), $kind, 0, 2)
    $effect.Timing.Duration = $duration
    $effect.Timing.TriggerDelayTime = $delay
    if ($kind -eq 22) { $effect.EffectParameters.Direction = 2 }
    return $effect
}
try {
    $p = $app.Presentations.Open("$PSScriptRoot\source.pptx",0,0,0)
    $names = @(@('浏览器与光标','期数','让 Agent','自动化操作浏览器','操作示例'),@('浏览器搜索框','Playwright MCP','分工','示例指令','关键词'))
    foreach ($s in $p.Slides) {
        $s.SlideShowTransition.EntryEffect = 3849
        $s.SlideShowTransition.Duration = 0.55
        $s.SlideShowTransition.AdvanceOnTime = 0
        $s.SlideShowTransition.AdvanceOnClick = -1
        for ($j=1; $j -le $s.Shapes.Count; $j++) {
            $shape = $s.Shapes.Item($j)
            if ($s.SlideIndex -le 2) { $shape.Name=$names[$s.SlideIndex-1][$j-1] }
            if ($s.SlideIndex -gt 2) { $shape.Name=@("主视觉","主题","标题","重点","说明")[$j-1] }
            if (!$shape.HasTextFrame) {continue}
            $shape.TextFrame.TextRange.Font.NameFarEast='Microsoft YaHei'
            $r=$shape.TextFrame.TextRange
            Write-Output "$($s.SlideIndex) $($r.Text)  $([int]$r.BoundLeft) - $([int]($r.BoundLeft+$r.BoundWidth))"
        }
    }

    $s=$p.Slides.Item(1)
    $null=Add-Entrance $s 1 48 0.82 0
    $null=Add-Entrance $s 2 10 0.36 0.24
    $null=Add-Entrance $s 3 48 0.48 0.39
    $null=Add-Entrance $s 4 22 0.55 0.81
    $null=Add-Entrance $s 5 10 0.55 1.32
    $s=$p.Slides.Item(2)
    $null=Add-Entrance $s 1 10 0.62 0
    $null=Add-Entrance $s 2 10 0.35 0.16
    $null=Add-Entrance $s 3 22 0.78 0.38
    $null=Add-Entrance $s 4 10 0.5 1.17
    $typing=Add-Entrance $s 5 1 0.1 1.95
    $typed=$s.TimeLine.MainSequence.ConvertToTextUnitEffect($typing,1)
    $typed.Timing.TriggerDelayTime=[single]1.95
    $typed.Timing.Duration=[single]0.12
    foreach ($i in 3..12) {
        $s=$p.Slides.Item($i)
        $entry=48
        if ($i -in 5,7,10,12) { $entry=10 }
        $null=Add-Entrance $s 1 $entry 0.68 0
        $null=Add-Entrance $s 2 10 0.39 0.15
        $null=Add-Entrance $s 3 22 0.52 0.41
        $emphasis=48
        if ($i -in 4,7,8,12) { $emphasis=22 }
        $null=Add-Entrance $s 4 $emphasis 0.49 0.93
        if ($i -eq 11) {
            $e=Add-Entrance $s 5 1 0.1 1.46
            $fx=$s.TimeLine.MainSequence.ConvertToTextUnitEffect($e,1)
            $fx.Timing.TriggerDelayTime=[single]1.46
            $fx.Timing.Duration=[single]0.10
            continue
        }
        $null=Add-Entrance $s 5 10 0.45 1.47
    }
    $p.SaveAs("$PSScriptRoot\preview.pptx",24)
    foreach ($s in $p.Slides) {
        $s.Export("$PSScriptRoot\slide-$($s.SlideIndex).png",'PNG',1600,900)
    }
} finally {
    if ($p) { $p.Saved=-1; $p.Close() }
    if ($app.Presentations.Count -eq 0) {$app.Quit()}
}


