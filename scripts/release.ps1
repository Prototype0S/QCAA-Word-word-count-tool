# Build, package and zip the add-in for a GitHub release.
#
#   powershell -ExecutionPolicy Bypass -File scripts\release.ps1
#
# Prints the version, the .dotm hash and the zip hash to check after uploading,
# so the three numbers that must agree can be compared at a glance.

$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$dist = Join-Path $repo 'dist'
$outDir = Join-Path $repo '_build\release'
$zip = Join-Path $outDir 'QCAA Word Count Tool.zip'

if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
    throw 'Close Word first: the template cannot be replaced while it is loaded.'
}

Write-Host '== version check =='
& python (Join-Path $PSScriptRoot 'check_version.py')
if ($LASTEXITCODE -ne 0) { throw 'version.json and QCAA_TOOL_VERSION disagree.' }

Write-Host '== build =='
& powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'build_dotm.ps1')

Write-Host '== package (ribbon) =='
$packagedLine = & python (Join-Path $PSScriptRoot 'package_dotm.py') | Select-String '^packaged:'
if (-not $packagedLine) { throw 'package_dotm.py did not report a packaged file.' }
$packaged = (($packagedLine -replace '^packaged:\s*', '') -replace '\s+\d+ bytes\s*$', '').Trim()
if (-not (Test-Path $packaged)) { throw "Packaged file not found: $packaged" }
Copy-Item $packaged (Join-Path $dist 'QCAA Word Count Tool.dotm') -Force

Write-Host '== zip =='
New-Item -ItemType Directory -Force $outDir | Out-Null
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path (Join-Path $dist '*') -DestinationPath $zip -CompressionLevel Optimal

$manifest = Get-Content (Join-Path $repo 'version.json') -Raw | ConvertFrom-Json
$dotm = Join-Path $dist 'QCAA Word Count Tool.dotm'
Write-Host ''
Write-Host '== ready to release ==' -ForegroundColor Green
Write-Host ("  version.json      " + $manifest.version)
Write-Host ("  dotm              " + (Get-Item $dotm).Length + " bytes  " + (Get-FileHash $dotm -Algorithm SHA256).Hash.ToLower())
Write-Host ("  zip               " + (Get-Item $zip).Length + " bytes  " + (Get-FileHash $zip -Algorithm SHA256).Hash.ToLower())
Write-Host ("  zip path          " + $zip)
Write-Host ''
Write-Host 'Next: create the release for this version, attach the zip, publish, then'
Write-Host 'install the same zip locally and confirm Check for updates says up to date.'
