param(
    [string]$DocPath = "",
    [Parameter(Mandatory = $true)][string]$OutFile
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$src = Join-Path $root 'src'

$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
$app.AutomationSecurity = 1
try {
    if ([string]::IsNullOrWhiteSpace($DocPath)) { $document = $app.Documents.Add() }
    else { $document = $app.Documents.Open((Resolve-Path $DocPath).Path, $false, $false) }

    $m = $document.VBProject.VBComponents.Add(1)
    $m.Name = 'QCT_Ping'
    $m.CodeModule.AddFromString("Public Sub QCAA_Ping(ByVal p As String)`r`n    Open p For Output As #1`r`n    Print #1, ""ping ok""`r`n    Close #1`r`nEnd Sub")
    [string]$o = $OutFile
    try { $app.Run('QCAA_Ping', [ref]$o); Write-Host "ping: ran" }
    catch { Write-Host ("ping: FAILED " + $_.Exception.Message) }

    $null = $document.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count.bas'))
    $null = $document.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count_Rules.bas'))
    $null = $document.VBProject.VBComponents.Import((Join-Path $PSScriptRoot 'probe_counts.bas'))
    $names = ($document.VBProject.VBComponents | ForEach-Object { $_.Name }) -join ', '
    Write-Host "modules: $names"
    try { $app.Run('QCAA_ProbeDump', [ref]$o); Write-Host "probe: ran" }
    catch { Write-Host ("probe: FAILED " + $_.Exception.Message) }
    $document.Close(0)
}
finally {
    $app.Quit()
}
