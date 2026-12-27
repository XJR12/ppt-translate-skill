param([Parameter(Mandatory)][string]$File,[Parameter(Mandatory)][string]$Folder,[string]$Pages="")
$ErrorActionPreference="Stop"
$path=(Resolve-Path -LiteralPath $File).Path
$dest=[IO.Directory]::CreateDirectory($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Folder)).FullName
$app=New-Object -ComObject PowerPoint.Application
$deck=$null
try {
    foreach ($p in $app.Presentations) {
        if ($p.FullName -eq $path) {throw "Please close this file before exporting: $path"}
    }
    $deck=$app.Presentations.Open($path,-1,0,0)
    $w=[int][Math]::Round(900*$deck.PageSetup.SlideWidth/$deck.PageSetup.SlideHeight)
    $selection=if ($Pages) {$Pages.Split(',')} else {1..$deck.Slides.Count}
    foreach ($i in $selection) {
        $deck.Slides.Item([int]$i).Export((Join-Path $dest "$i.png"),"PNG",$w,900)
    }
    Write-Output "$($deck.Slides.Count) slides, $w x 900"
} finally {
    if($null -ne $deck){$deck.Close()}
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)
}
