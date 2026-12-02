param(
    [Parameter(Mandatory=$true)][string]$InputPptx,
    [Parameter(Mandatory=$true)][string]$OutputDir
)
$ErrorActionPreference='Stop'
$inputPath=(Resolve-Path -LiteralPath $InputPptx).Path
$outputPath=[IO.Path]::GetFullPath($OutputDir)
if(Test-Path -LiteralPath $outputPath){throw 'Choose a new output directory; existing renders are preserved.'}
New-Item -ItemType Directory -Path $outputPath | Out-Null
$app=$null;$deck=$null
try {
    $app=New-Object -ComObject PowerPoint.Application
    $deck=$app.Presentations.Open($inputPath,-1,0,0)
    $deck.SaveAs((Join-Path $outputPath 'slides.pdf'),32)
    for($i=1;$i -le $deck.Slides.Count;$i++){
        $deck.Slides.Item($i).Export((Join-Path $outputPath ('slide-{0:00}.png' -f $i)),'PNG',1280,720)
    }
    Write-Output ('Rendered '+$deck.Slides.Count+' slides to '+$outputPath)
} finally {
    if($null -ne $deck){$deck.Close()}
    if($null -ne $app){$app.Quit()}
}
