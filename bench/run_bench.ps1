param(
    [string]$DocPath = (Join-Path $PSScriptRoot 'bench.docx'),
    [int]$Repeats = 1,
    [string]$OutFile = 'result.txt',
    [string]$ModuleDir = 'src',
    [string]$Profile = ''
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$src = Join-Path $root $ModuleDir

$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
$app.AutomationSecurity = 1
try {
    $document = $app.Documents.Open((Resolve-Path $DocPath).Path, $false, $true)
    foreach ($c in @($document.VBProject.VBComponents)) {
        if ($c.Name -ne 'ThisDocument') { $document.VBProject.VBComponents.Remove($c) }
    }
    $null = $document.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count.bas'))
    $null = $document.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count_Rules.bas'))
    [string]$outRef = (Join-Path $PSScriptRoot $OutFile)
    if ($Profile -ne '') {
        $null = $document.VBProject.VBComponents.Import((Join-Path $PSScriptRoot $Profile))
        $app.Run('QCAA_ProfileBuild', [ref]$outRef)
    } else {
        $null = $document.VBProject.VBComponents.Import((Join-Path $PSScriptRoot 'bench_run.bas'))
        $app.Run('QCAA_Bench', [ref]$outRef, [ref]$Repeats)
    }
    $document.Close(0)
}
finally {
    $app.Quit()
}
Get-Content (Join-Path $PSScriptRoot $OutFile)

