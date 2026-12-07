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

# The released build must be reproducible from the repository. If src or
# version.json have uncommitted changes, the zip will not match what anyone
# clones, and the mismatch only shows up as a confusing failure a week later.
Write-Host '== git state =='
$dirty = & git -C $repo status --porcelain -- src version.json
if ($LASTEXITCODE -ne 0) { throw "git could not read $repo." }
if ($dirty) {
    throw ("Commit these first, so the published build matches the repository:`n  " + ($dirty -join "`n  "))
}
Write-Host '  src and version.json are committed'

Write-Host '== version check =='
& python (Join-Path $PSScriptRoot 'check_version.py')
if ($LASTEXITCODE -ne 0) { throw 'version.json and QCAA_TOOL_VERSION disagree.' }

Write-Host '== regression cases =='
& python (Join-Path $repo 'tests\make_cases.py') | Out-Null
if ($LASTEXITCODE -ne 0) { throw 'Could not generate regression cases.' }
& python (Join-Path $repo 'tests\make_cases2.py') | Out-Null
if ($LASTEXITCODE -ne 0) { throw 'Could not generate regression cases.' }
& powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repo 'tests\run_cases.ps1')
if ($LASTEXITCODE -ne 0) { throw 'Regression cases failed; do not release this build.' }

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

# Check the zip itself, not just the file that went into it: the template
# inside the archive is what a teacher installs.
Write-Host '== verify the zip =='
Add-Type -AssemblyName System.IO.Compression.FileSystem
$expected = @('QCAA Word Count Tool.dotm', 'Install QCAA Word Count Tool.bat', 'README.txt')
$hashBuilt = (Get-FileHash $dotm -Algorithm SHA256).Hash.ToLower()
$archive = [System.IO.Compression.ZipFile]::OpenRead($zip)
try {
    $entries = @($archive.Entries | Where-Object { $_.Name -ne '' })
    $names = @($entries | ForEach-Object { $_.Name })
    foreach ($name in $expected) {
        if ($names -notcontains $name) { throw "The zip is missing $name." }
    }
    $stray = @($names | Where-Object { $expected -notcontains $_ })
    if ($stray.Count -gt 0) {
        Write-Warning ('Unexpected files in the zip: ' + ($stray -join ', '))
    }
    $entry = $entries | Where-Object { $_.Name -eq 'QCAA Word Count Tool.dotm' } | Select-Object -First 1
    $stream = $entry.Open()
    try {
        $sha = [System.Security.Cryptography.SHA256]::Create()
        $hashInside = ([System.BitConverter]::ToString($sha.ComputeHash($stream)) -replace '-', '').ToLower()
    }
    finally {
        $stream.Dispose()
        if ($sha) { $sha.Dispose() }
    }
}
finally { $archive.Dispose() }
if ($hashInside -ne $hashBuilt) {
    throw "The zip contains $hashInside but the build just made $hashBuilt. Do not publish this zip."
}
Write-Host "  zip contains the build just made ($($hashBuilt.Substring(0,16)))"

# Record the template hash that was actually opened and verified. The release
# workflow cannot run Word, so it checks this file instead: if dist\ was not
# committed after being verified, the hash here will not match the committed
# template and no release is published.
Write-Host '== record release-manifest.json =='
$manifestPath = Join-Path $repo 'release-manifest.json'
$record = [ordered]@{
    version     = $manifest.version
    dotm_sha256 = $hashBuilt
    dotm_bytes  = (Get-Item $dotm).Length
    built       = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ssK')
}
($record | ConvertTo-Json) | Set-Content $manifestPath -Encoding utf8
Write-Host "  $manifestPath"

Write-Host ''
Write-Host '== ready to release ==' -ForegroundColor Green
Write-Host ("  version.json      " + $manifest.version)
Write-Host ("  dotm              " + (Get-Item $dotm).Length + " bytes  " + (Get-FileHash $dotm -Algorithm SHA256).Hash.ToLower())
Write-Host ("  zip               " + (Get-Item $zip).Length + " bytes  " + (Get-FileHash $zip -Algorithm SHA256).Hash.ToLower())
Write-Host ("  zip path          " + $zip)
Write-Host ''
Write-Host 'Next:'
Write-Host '  1. Commit dist\ and release-manifest.json and push them. The release'
Write-Host '     workflow refuses to publish unless they match this verified build.'
Write-Host '  2. Tag the commit (vX.Y.Z) and push the tag: publishing the release is'
Write-Host '     what tells every installed copy an update exists.'
Write-Host '  3. Run scripts\verify_published.ps1 - it downloads the published asset'
Write-Host '     and fails unless that asset reports the number in version.json.'
