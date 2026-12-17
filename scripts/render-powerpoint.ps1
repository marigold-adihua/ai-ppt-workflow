param(
    [Parameter(Mandatory)][string] $Deck,
    [Parameter(Mandatory)][string] $OutputDir,
    [ValidateRange(320, 7680)][int] $Width = 1920
)
$ErrorActionPreference = 'Stop'
$deckPath = (Resolve-Path -LiteralPath $Deck).Path
$folder = (New-Item -ItemType Directory -Force -Path $OutputDir).FullName
$powerPoint = New-Object -ComObject PowerPoint.Application
$presentation = $null
try {
    $presentation = $powerPoint.Presentations.Open($deckPath, -1, 0, 0)
    $height = [int][Math]::Round($Width * $presentation.PageSetup.SlideHeight / $presentation.PageSetup.SlideWidth)
    for ($index = 1; $index -le $presentation.Slides.Count; $index++) {
        $file = Join-Path $folder ('{0:D2}.png' -f $index)
        $presentation.Slides.Item($index).Export($file, 'PNG', $Width, $height)
        Write-Output $file
    }
} finally {
    if ($null -ne $presentation) { $presentation.Close() }
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($powerPoint)
}
