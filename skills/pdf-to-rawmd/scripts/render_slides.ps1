param(
    [Parameter(Mandatory=$true)][string]$InputPath,
    [Parameter(Mandatory=$true)][string]$OutputDir,
    [string]$Slides = '',
    [ValidateRange(320, 7680)][int]$Width = 1600
)
$ErrorActionPreference = 'Stop'
$source = (Resolve-Path -LiteralPath $InputPath).Path
$destination = [System.IO.Path]::GetFullPath($OutputDir)
if (Test-Path -LiteralPath $destination) { throw 'OutputDir must be a new directory.' }
if ([System.IO.Path]::GetExtension($source) -ne '.pptx') { throw 'Expected .pptx input.' }
$app = $null
$deck = $null
$previousSecurity = $null
try {
    $app = New-Object -ComObject PowerPoint.Application
    $previousSecurity = $app.AutomationSecurity
    $app.AutomationSecurity = 3
    $deck = $app.Presentations.Open($source, -1, 0, 0)
    $numbers = if ($Slides) { @($Slides.Split(',') | ForEach-Object { [int]$_.Trim() } | Sort-Object -Unique) } else { @(1..$deck.Slides.Count) }
    foreach ($number in $numbers) {
        if ($number -lt 1 -or $number -gt $deck.Slides.Count) { throw "Invalid slide: $number" }
    }
    [System.IO.Directory]::CreateDirectory($destination) | Out-Null
    $height = [int][Math]::Round($Width * $deck.PageSetup.SlideHeight / $deck.PageSetup.SlideWidth)
    foreach ($number in $numbers) {
        $path = Join-Path $destination ('slide_{0:D3}.png' -f $number)
        $deck.Slides.Item($number).Export($path, 'PNG', $Width, $height)
        if (!(Test-Path -LiteralPath $path)) { throw "Missing render: $number" }
    }
    @{ output=$destination; slides=$numbers; width=$Width; height=$height } | ConvertTo-Json -Compress
}
finally {
    if ($null -ne $deck) {
        $deck.Close()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($deck)
    }
    # PowerPoint may share a process with the user's open decks; never Quit it.
    if ($null -ne $app) {
        if ($null -ne $previousSecurity) { $app.AutomationSecurity = $previousSecurity }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    }
}
