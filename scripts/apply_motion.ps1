param(
    [Parameter(Mandatory=$true)][string]$InputPptx,
    [Parameter(Mandatory=$true)][string]$SpecFile,
    [Parameter(Mandatory=$true)][string]$OutputPptx,
    [switch]$ExportVideo
)
$ErrorActionPreference='Stop'
$inputPath=(Resolve-Path -LiteralPath $InputPptx).Path
$specPath=(Resolve-Path -LiteralPath $SpecFile).Path
$outputPath=[IO.Path]::GetFullPath($OutputPptx)
$videoPath=[IO.Path]::ChangeExtension($outputPath,'.mp4')
if($outputPath -eq $inputPath){throw 'Output must differ from the original.'}
if(Test-Path -LiteralPath $outputPath){throw 'Output already exists; choose another name.'}
if($ExportVideo -and (Test-Path -LiteralPath $videoPath)){throw 'Video already exists; choose another name.'}
$spec=Get-Content -LiteralPath $specPath -Raw -Encoding UTF8 | ConvertFrom-Json
New-Item -ItemType Directory -Path ([IO.Path]::GetDirectoryName($outputPath)) -Force | Out-Null
$app=$null;$deck=$null
try {
    $app=New-Object -ComObject PowerPoint.Application
    $deck=$app.Presentations.Open($inputPath,0,0,0)
    if(@($spec.slide_seconds).Count -ne $deck.Slides.Count){throw 'Provide one slide_seconds value per slide.'}
    # Validate all targets before changing the presentation.
    foreach($item in $spec.effects){
        if([int]$item.slide -lt 1 -or [int]$item.slide -gt $deck.Slides.Count){throw 'Slide index out of range.'}
        if($item.kind -notin @('move','fade','exit')){throw 'Unknown animation kind.'}
        if($null -eq $item.duration -or [double]$item.duration -le 0 -or $null -eq $item.delay -or [double]$item.delay -lt 0){throw 'Invalid animation timing.'}
        $s=$deck.Slides.Item([int]$item.slide)
        $matches=0
        for($j=1;$j -le $s.Shapes.Count;$j++){if($s.Shapes.Item($j).Name -ceq [string]$item.shape){$matches++}}
        if($matches -ne 1){throw ('Shape name must uniquely identify a top-level object: '+$item.shape)}
        if($item.kind -eq 'move' -and ($null -eq $item.to_x -or $null -eq $item.to_y)){throw 'A move requires to_x and to_y in inches.'}
        if($s.TimeLine.MainSequence.Count -ne 0){throw 'Use a static input deck; existing timelines are preserved by refusing to append.'}
    }
    for($i=1;$i -le $deck.Slides.Count;$i++){
        if([double]$spec.slide_seconds[$i-1] -le 0){throw 'Slide durations must be positive.'}
        $tr=$deck.Slides.Item($i).SlideShowTransition
        $tr.AdvanceOnClick=0;$tr.AdvanceOnTime=-1;$tr.AdvanceTime=[single]$spec.slide_seconds[$i-1]
    }
    foreach($item in $spec.effects){
        $s=$deck.Slides.Item([int]$item.slide)
        $shape=$s.Shapes.Item([string]$item.shape)
        $effectId=10
        if($item.kind -eq 'move'){$effectId=149}
        $e=$s.TimeLine.MainSequence.AddEffect($shape,$effectId,0,2)
        $e.Timing.Duration=[single]$item.duration
        $e.Timing.TriggerDelayTime=[single]$item.delay
        if($item.kind -eq 'exit'){$e.Exit=-1}
        if($item.kind -eq 'move'){
            $dx=(([double]$item.to_x*72)-$shape.Left)/$deck.PageSetup.SlideWidth
            $dy=(([double]$item.to_y*72)-$shape.Top)/$deck.PageSetup.SlideHeight
            $culture=[cultureinfo]::InvariantCulture
            $path='M 0 0 L '+$dx.ToString('0.########',$culture)+' '+$dy.ToString('0.########',$culture)+' E'
            $e.Behaviors.Item(1).MotionEffect.Path=$path
        }
    }
    $deck.SaveAs($outputPath,24)
    Write-Output ('Saved '+$outputPath)
    if($ExportVideo){
        $deck.CreateVideo($videoPath,$true,6,720,24,85)
        $timer=[Diagnostics.Stopwatch]::StartNew()
        $old=-1
        do {
            $status=[int]$deck.CreateVideoStatus
            if($status -ne $old){Write-Output ('Video status='+$status);$old=$status}
            if($status -eq 4){throw 'PowerPoint video export failed.'}
            if($timer.Elapsed.TotalSeconds -gt 300){throw 'PowerPoint video export timed out; the saved PPTX is preserved.'}
            if($status -ne 3){Start-Sleep -Milliseconds 500}
        } while($status -ne 3)
        Write-Output ('Video complete: '+$videoPath)
    }
} finally {
    if($null -ne $deck){$deck.Close()}
    if($null -ne $app){$app.Quit()}
}
