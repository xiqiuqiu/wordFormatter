$ErrorActionPreference = "Stop"

$rootDir = Resolve-Path (Join-Path $PSScriptRoot "..")
$distributionDir = Join-Path $rootDir "distribution"
$zipPath = Join-Path $rootDir "WordFormatter-package.zip"

if (-not (Test-Path (Join-Path $distributionDir "manifest.xml"))) {
    throw "distribution/manifest.xml not found. Run npm run prepare:distribution first."
}

if (Test-Path $zipPath) {
    Remove-Item $zipPath -Force
}

Compress-Archive -Path (Join-Path $distributionDir "*") -DestinationPath $zipPath -Force
Write-Host "Created package: $zipPath"
