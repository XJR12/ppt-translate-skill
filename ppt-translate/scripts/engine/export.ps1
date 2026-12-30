param([Parameter(Mandatory)][string]$File,[Parameter(Mandatory)][string]$Folder,[string]$Pages="",[string]$ConvertTo="")
$ErrorActionPreference="Stop"
$path=(Resolve-Path -LiteralPath $File).Path
$dest=[IO.Directory]::CreateDirectory($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Folder)).FullName
$app=New-Object -ComObject PowerPoint.Application
$deck=$null
try {
    foreach ($p in $app.Presentations) {
        if ($p.FullName -eq $path) {throw "Please close this file before exporting: $path"}
    }
    $security=$app.AutomationSecurity
    try {
        $app.AutomationSecurity=3
        $deck=$app.Presentations.Open($path,-1,0,0)
    } finally { $app.AutomationSecurity=$security }
    if ($ConvertTo) {
        if (Test-Path -LiteralPath $ConvertTo) {throw "Output exists: $ConvertTo"}
        $deck.SaveAs($ConvertTo,24)
        Write-Output "Converted $($deck.Slides.Count) slides to PPTX"
        return
    }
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
