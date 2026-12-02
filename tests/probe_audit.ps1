param(
    [Parameter(Mandatory = $true)][string]$DocPath,
    [Parameter(Mandatory = $true)][string]$OutFile
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$src = Join-Path $root 'src'

$wasRunning = @(Get-Process WINWORD -ErrorAction SilentlyContinue).Count -gt 0
$app = New-Object -ComObject Word.Application
$app.Visible = $true
$app.DisplayAlerts = 0
$app.AutomationSecurity = 1
try {
    $document = $app.Documents.Open($DocPath, $false, $false)
    foreach ($c in @($document.VBProject.VBComponents)) {
        if ($c.Name -ne 'ThisDocument') { $document.VBProject.VBComponents.Remove($c) }
    }
    $null = $document.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count.bas'))
    $null = $document.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count_Rules.bas'))
    $null = $document.VBProject.VBComponents.Import((Join-Path $PSScriptRoot 'probe_audit.bas'))
    Write-Host "modules imported"
    [string]$outRef = $OutFile
    $app.Run('QCAA_AuditDump', [ref]$outRef)
    Write-Host "probe done"
    $document.Close(0)
}
finally {
    $app.Quit()
    Write-Host "probe word closed (user Word was running: $wasRunning)"
}
