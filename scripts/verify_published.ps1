# Check the release that is actually published on GitHub, not the one on disk.
#
#   powershell -ExecutionPolicy Bypass -File scripts\verify_published.ps1
#
# release.ps1 can only prove that the zip it just built is correct. This script
# closes the loop: it downloads the asset from the latest release, opens the
# template inside it, and reads the version that template reports.
#
# That is the check that was missing when a release named 1.2.5 shipped the
# 1.2.4 build: every other check compared numbers that agreed, and the file
# being handed to teachers was never opened.
#
# Exit code 0 means the published asset matches version.json.
# Requires Word to be closed. Reads owner, repo and branch from the VBA module,
# so there is only one place to edit them.

param()

$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$module = Join-Path $repo 'src\QCAA_Word_Count.bas'

function Get-Constant([string]$name) {
    $found = Select-String -Path $module -Pattern ('Public Const ' + $name + ' As String = "([^"]*)"')
    if (-not $found) { throw "Could not read $name from $module" }
    return $found.Matches[0].Groups[1].Value
}

$owner = Get-Constant 'QCAA_UPDATE_OWNER'
$repoName = Get-Constant 'QCAA_UPDATE_REPO'
$branch = Get-Constant 'QCAA_UPDATE_BRANCH'
if ($owner -eq 'REPLACE_OWNER' -or $repoName -eq 'REPLACE_REPO') {
    throw 'QCAA_UPDATE_OWNER / QCAA_UPDATE_REPO are still placeholders.'
}

$manifest = Get-Content (Join-Path $repo 'version.json') -Raw | ConvertFrom-Json
$localVersion = $manifest.version
$localDotm = Join-Path $repo 'dist\QCAA Word Count Tool.dotm'
$failures = @()

Write-Host "== published release for $owner/$repoName =="
$headers = @{ 'User-Agent' = 'QCAA-release-check'; 'Accept' = 'application/vnd.github+json' }
$release = Invoke-RestMethod "https://api.github.com/repos/$owner/$repoName/releases/latest" -Headers $headers
Write-Host "  latest release  $($release.tag_name)  (published $($release.published_at))"
Write-Host "  version.json    $localVersion"

$zipAsset = @($release.assets | Where-Object { $_.name -like '*.zip' })
if ($zipAsset.Count -eq 0) { throw 'The latest release has no .zip asset.' }
if ($zipAsset.Count -gt 1) {
    Write-Warning ('More than one zip on the release: ' + (($zipAsset | ForEach-Object { $_.name }) -join ', '))
}
$asset = $zipAsset | Select-Object -First 1
Write-Host "  asset           $($asset.name)  $($asset.size) bytes"

$temp = Join-Path ([System.IO.Path]::GetTempPath()) ('qcaa_verify_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force $temp | Out-Null
try {
    $downloaded = Join-Path $temp 'asset.zip'
    Write-Host '  downloading...'
    Invoke-WebRequest $asset.browser_download_url -OutFile $downloaded -Headers @{ 'User-Agent' = 'QCAA-release-check' }

    $extracted = Join-Path $temp 'unpacked'
    Expand-Archive -Path $downloaded -DestinationPath $extracted -Force
    $names = @(Get-ChildItem $extracted -File | ForEach-Object { $_.Name })
    foreach ($required in @('QCAA Word Count Tool.dotm', 'Install QCAA Word Count Tool.bat', 'README.txt')) {
        if ($names -notcontains $required) {
            $failures += "The published zip is missing $required."
        }
    }

    $assetDotm = Join-Path $extracted 'QCAA Word Count Tool.dotm'
    if (-not (Test-Path $assetDotm)) { throw 'The published zip has no template, so nothing else can be checked.' }

    $hashAsset = (Get-FileHash $assetDotm -Algorithm SHA256).Hash.ToLower()
    if (Test-Path $localDotm) {
        $hashLocal = (Get-FileHash $localDotm -Algorithm SHA256).Hash.ToLower()
        if ($hashAsset -ne $hashLocal) {
            Write-Warning "The published template differs from dist\ ($($hashAsset.Substring(0,16)) vs $($hashLocal.Substring(0,16)))."
            Write-Warning 'That is expected after a rebuild and fatal after a publish - check it is the build you meant.'
        }
        else {
            Write-Host "  template hash matches dist\ ($($hashAsset.Substring(0,16)))"
        }
    }

    Write-Host '  opening the published template to read the version it reports...'
    $probe = Join-Path $repo 'tests\probe_installed.ps1'
    $probeOut = & powershell -NoProfile -ExecutionPolicy Bypass -File $probe -Path $assetDotm
    $reportedLine = $probeOut | Select-String '^installedVersion='
    if (-not $reportedLine) {
        $failures += ('The published template could not be opened: ' + ($probeOut -join ' '))
    }
    else {
        $reported = ($reportedLine.ToString() -split '=')[1].Trim()
        Write-Host "  published asset reports $reported"
        if ($reported -ne $localVersion) {
            $failures += "The published asset reports $reported but version.json says $localVersion. Teachers downloading it will install $reported and be told about $localVersion again."
        }
    }
}
finally {
    if (Test-Path $temp) { Remove-Item $temp -Recurse -Force }
}

# What an installed copy sees. If this still shows the old number the release
# is correct but nothing has told teachers about it yet - push version.json.
try {
    $published = (Invoke-RestMethod "https://api.github.com/repos/$owner/$repoName/contents/version.json?ref=$branch" -Headers @{ 'User-Agent' = 'QCAA-release-check'; 'Accept' = 'application/vnd.github.raw' })
    # The raw media type can come back as text or as bytes depending on the
    # PowerShell host, so normalise before looking for the number.
    $publishedText = ''
    $publishedVersion = ''
    if ($published -is [string]) {
        $publishedText = $published
    }
    elseif ($null -ne $published.version) {
        $publishedVersion = [string]$published.version
    }
    else {
        $bytes = [byte[]]@($published | ForEach-Object { [byte]$_ })
        $publishedText = [System.Text.Encoding]::UTF8.GetString($bytes)
    }
    if ($publishedVersion -eq '' -and $publishedText -match '"version"\s*:\s*"([^"]*)"') {
        $publishedVersion = $Matches[1]
    }
    if ($publishedVersion -eq '') {
        Write-Warning "Could not read a version number from version.json on $branch."
    }
    else {
        Write-Host "  version.json on $branch : $publishedVersion"
        if ($publishedVersion -ne $localVersion) {
            Write-Host ''
            Write-Host "  Teachers are still being told $publishedVersion, so this release is not live to them." -ForegroundColor Yellow
            Write-Host '  Push the version.json bump once the check above has passed.' -ForegroundColor Yellow
        }
    }
}
catch {
    Write-Warning "Could not read version.json from $branch : $($_.Exception.Message)"
}

Write-Host ''
if ($failures.Count -gt 0) {
    Write-Host '== PUBLISH CHECK FAILED ==' -ForegroundColor Red
    foreach ($item in $failures) { Write-Host "  - $item" -ForegroundColor Red }
    exit 1
}
Write-Host '== PUBLISH CHECK PASSED ==' -ForegroundColor Green
Write-Host "  the asset on the latest release is the $localVersion build"
exit 0
