# Build, package and zip the add-in for a GitHub release.
#
#   powershell -ExecutionPolicy Bypass -File scripts\release.ps1
#
# Refuses to continue unless the number baked into the template, the number in
# version.json and the version the packaged template actually reports all agree.
# That last check is the one that matters: a release can be named 1.2.5 and
# still contain the 1.2.4 build, which leaves every teacher on 1.2.4 being told
# about an update that will never arrive.
#
# The STARTUP copy is left alone: this produces the file to upload, it does not
# install it.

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

$manifest = Get-Content (Join-Path $repo 'version.json') -Raw | ConvertFrom-Json
$dotm = Join-Path $dist 'QCAA Word Count Tool.dotm'

Write-Host '== verify the packaged template reports the intended version =='
$probe = Join-Path $repo 'tests\probe_installed.ps1'
$probeOut = & powershell -NoProfile -ExecutionPolicy Bypass -File $probe -Path $dotm
$reportedLine = $probeOut | Select-String '^installedVersion='
if (-not $reportedLine) { throw "The probe did not report a version. Output: $probeOut" }
$reported = ($reportedLine.ToString() -split '=')[1].Trim()
if ($reported -ne $manifest.version) {
    throw "The template reports '$reported' but version.json says '$($manifest.version)'. Publishing this would leave teachers being told about an update that does not exist."
}
Write-Host "  template reports $reported - matches version.json"

Write-Host '== zip =='
New-Item -ItemType Directory -Force $outDir | Out-Null
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path (Join-Path $dist '*') -DestinationPath $zip -CompressionLevel Optimal

Write-Host ''
Write-Host '== ready to release ==' -ForegroundColor Green
Write-Host ("  version.json      " + $manifest.version)
Write-Host ("  dotm              " + (Get-Item $dotm).Length + " bytes  " + (Get-FileHash $dotm -Algorithm SHA256).Hash.ToLower())
Write-Host ("  zip               " + (Get-Item $zip).Length + " bytes  " + (Get-FileHash $zip -Algorithm SHA256).Hash.ToLower())
Write-Host ("  zip path          " + $zip)
Write-Host ''
Write-Host 'Next: create or edit the release for THIS version, attach the zip above, publish,'
Write-Host 'then install the same zip locally and confirm Check for updates says up to date.'
