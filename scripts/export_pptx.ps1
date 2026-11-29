param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [Parameter(Mandatory = $true)][string]$OutputDir
)
$ErrorActionPreference = 'Stop'
$source = (Resolve-Path -LiteralPath $Pptx).Path
$out = [System.IO.Path]::GetFullPath($OutputDir)
[System.IO.Directory]::CreateDirectory($out) | Out-Null
$copy = [System.IO.Path]::Combine(
    [System.IO.Path]::GetTempPath(), ('speaker-slides-' + [guid]::NewGuid() + '.pptx')
)
$office = $null
$deck = $null
try {
    [System.IO.File]::Copy($source, $copy)
    $office = New-Object -ComObject PowerPoint.Application
    $deck = $office.Presentations.Open($copy, -1, 0, 0)
    $width = 1280
    $height = [int][Math]::Round($width * $deck.PageSetup.SlideHeight / $deck.PageSetup.SlideWidth)
    $paths = @(for ($i = 1; $i -le $deck.Slides.Count; $i++) {
        Join-Path $out ('{0:D2}.png' -f $i)
    })
    foreach ($path in $paths) {
        if (Test-Path -LiteralPath $path) { throw "Screenshot already exists: $path" }
    }
    for ($i = 1; $i -le $deck.Slides.Count; $i++) {
        $deck.Slides.Item($i).Export($paths[$i - 1], 'PNG', $width, $height)
    }
    Write-Output ("Exported {0} slides to {1}" -f $paths.Count, $out)
}
finally {
    if ($null -ne $deck) {
        $deck.Close()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($deck)
    }
    if ($null -ne $office) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($office)
    }
    if ([System.IO.File]::Exists($copy)) { [System.IO.File]::Delete($copy) }
}

