param(
    [Parameter(Mandatory = $true)][string]$DocPath,
    [Parameter(Mandatory = $true)][string]$OutFile,
    [string]$ModuleDir = ""
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
if ($ModuleDir -eq "") { $ModuleDir = Join-Path $root 'src' }

$app = New-Object -ComObject Word.Application
$app.Visible = $true
$app.DisplayAlerts = 0
$app.AutomationSecurity = 1
try {
    $document = $app.Documents.Open((Resolve-Path $DocPath).Path, $false, $false)
    foreach ($c in @($document.VBProject.VBComponents)) {
        if ($c.Name -ne 'ThisDocument') { $document.VBProject.VBComponents.Remove($c) }
    }
    $null = $document.VBProject.VBComponents.Import((Join-Path $ModuleDir 'QCAA_Word_Count.bas'))
    $null = $document.VBProject.VBComponents.Import((Join-Path $ModuleDir 'QCAA_Word_Count_Rules.bas'))
    $null = $document.VBProject.VBComponents.Import((Join-Path $PSScriptRoot 'probe_reasons.bas'))
    [string]$outRef = $OutFile
    $app.Run('QCAA_ProbeReasons', [ref]$outRef)
    $document.Close(0)
}
finally {
    $app.Quit()
}
