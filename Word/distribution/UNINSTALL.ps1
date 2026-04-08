$ErrorActionPreference = "Stop"

$installDir = Join-Path $env:LOCALAPPDATA "WordFormatterAddin"
$manifestPath = Join-Path $installDir "manifest.xml"

if (-not (Test-Path $manifestPath)) {
    Write-Host "No local WordFormatter installation was found."
    exit 0
}

$manifestContent = Get-Content -Path $manifestPath -Raw -Encoding UTF8
$match = [regex]::Match($manifestContent, "<Id>([^<]+)</Id>")
if (-not $match.Success) {
    throw "Unable to read add-in Id from installed manifest.xml."
}

$addInId = $match.Groups[1].Value
$registryPath = "HKCU:\SOFTWARE\Microsoft\Office\16.0\Wef\Developer"

if (Test-Path $registryPath) {
    Remove-ItemProperty -Path $registryPath -Name $addInId -ErrorAction SilentlyContinue
}

if (Test-Path $installDir) {
    Remove-Item $installDir -Recurse -Force
}

Write-Host "WordFormatter has been removed for the current user." -ForegroundColor Green
