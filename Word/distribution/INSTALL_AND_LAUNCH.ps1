$ErrorActionPreference = "Stop"

function Get-AddInId {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ManifestPath
    )

    $manifestContent = Get-Content -Path $ManifestPath -Raw -Encoding UTF8
    $match = [regex]::Match($manifestContent, "<Id>([^<]+)</Id>")
    if (-not $match.Success) {
        throw "Unable to read add-in Id from manifest.xml."
    }

    return $match.Groups[1].Value
}

$packageDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$installDir = Join-Path $env:LOCALAPPDATA "WordFormatterAddin"
$manifestSource = Join-Path $packageDir "manifest.xml"
$launchDocSource = Join-Path $packageDir "Launch-WordFormatter.docx"
$supportShortcut = Join-Path $packageDir "SUPPORT.url"

if (-not (Test-Path $manifestSource)) {
    throw "manifest.xml not found in distribution folder."
}

if (-not (Test-Path $launchDocSource)) {
    throw "Launch-WordFormatter.docx not found in distribution folder."
}

New-Item -ItemType Directory -Path $installDir -Force | Out-Null

$manifestDest = Join-Path $installDir "manifest.xml"
$launchDocDest = Join-Path $installDir "Launch-WordFormatter.docx"
$readmeDest = Join-Path $installDir "README.txt"
$supportDest = Join-Path $installDir "SUPPORT.url"

Copy-Item $manifestSource $manifestDest -Force
Copy-Item $launchDocSource $launchDocDest -Force

if (Test-Path (Join-Path $packageDir "README.txt")) {
    Copy-Item (Join-Path $packageDir "README.txt") $readmeDest -Force
}

if (Test-Path $supportShortcut) {
    Copy-Item $supportShortcut $supportDest -Force
}

$addInId = Get-AddInId -ManifestPath $manifestDest
$registryPath = "HKCU:\SOFTWARE\Microsoft\Office\16.0\Wef\Developer"

New-Item -Path $registryPath -Force | Out-Null
New-ItemProperty -Path $registryPath -Name $addInId -Value $manifestDest -PropertyType String -Force | Out-Null

Start-Process $launchDocDest

Write-Host "WordFormatter has been registered for the current user." -ForegroundColor Green
Write-Host "Install path: $installDir"
Write-Host "Word launch document: $launchDocDest"
Write-Host "If the add-in does not appear immediately, close all Word windows and run this launcher again."
