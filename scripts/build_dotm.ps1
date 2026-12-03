$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$root = Join-Path $repo "dist"
$src = Join-Path $repo "src"
$check = Join-Path $PSScriptRoot "check_version.py"
if (Test-Path $check) {
    python $check
    if ($LASTEXITCODE -ne 0) { throw "version.json and QCAA_TOOL_VERSION disagree; fix both before building." }
}
$dotm = Join-Path $root "QCAA Word Count Tool.dotm"
New-Item -ItemType Directory -Force $root | Out-Null
if (Test-Path $dotm) { Remove-Item $dotm -Force }

$wordWasRunning = [bool](Get-Process WINWORD -ErrorAction SilentlyContinue)
$app = New-Object -ComObject Word.Application
$app.Visible = $true
$app.DisplayAlerts = 0
try {
    $document = $app.Documents.Add()
    $null = $document.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count.bas'))
    $null = $document.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count_Rules.bas'))
    [string]$path = $dotm
    $document.SaveAs([ref]$path, [ref]15)
    Write-Host "template saved: $dotm"
    Write-Host "NEXT: run scripts/package_dotm.py to inject the QCAA ribbon tab, then copy to STARTUP."
    Write-Host "      the template alone has no customUI part, so the QCAA tab will not appear."
    $document.Close(0)
}
finally {
    if (-not $wordWasRunning) { $app.Quit() }
}
