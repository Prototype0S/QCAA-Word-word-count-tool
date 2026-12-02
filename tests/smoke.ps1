$ErrorActionPreference = 'Stop'
$temp = Join-Path $env:TEMP 'qcqa-test'
$build = Join-Path $temp 'build'
$out = Join-Path $temp 'out'
New-Item -ItemType Directory -Force $build, $out | Out-Null
$log = Join-Path $out 'smoke.log'
if (Test-Path $log) { Remove-Item $log -Force }
$env:QCAA_TEST_LOG = $log

$app = New-Object -ComObject Word.Application
$app.Visible = $true
$app.DisplayAlerts = 0
$app.AutomationSecurity = 1
try {
    $doc = $app.Documents.Add()
    $doc.Content.Text = "smoke"
    $scratch = Join-Path $build 'smoke.docm'
    if (Test-Path $scratch) { Remove-Item $scratch -Force }
    [string]$sp = $scratch
    $doc.SaveAs([ref]$sp, [ref]13)
    Write-Host "saved scratch"
    $doc.VBProject.VBComponents.Import((Join-Path $build 'qcaa_stub.bas')) | Out-Null
    Write-Host "imported module"
    $app.Run("QCT_Smoke")
    Write-Host "smoke ran"
    Start-Sleep -Seconds 1
    Write-Host "--- log ---"
    if (Test-Path $log) { Get-Content $log } else { "NO LOG" }
    $doc.Close(0)
}
catch {
    Write-Host "ERROR: $($_.Exception.Message)"
    Start-Sleep -Seconds 1
    Write-Host "--- windows ---"
    Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object Id, MainWindowTitle
}
finally {
    $app.Quit()
}
