param(
    [Parameter(Mandatory = $true)][string]$Dir,
    [Parameter(Mandatory = $true)][string]$OutDir
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$src = Join-Path $root 'src'
if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Force $OutDir | Out-Null }

$wasRunning = @(Get-Process WINWORD -ErrorAction SilentlyContinue).Count -gt 0
$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
$app.AutomationSecurity = 1
try {
    foreach ($file in Get-ChildItem $Dir -Filter *.docx | Sort-Object Name) {
        $out = Join-Path $OutDir ($file.BaseName + '-count.txt')
        $document = $app.Documents.Open($file.FullName, $false, $false)
        foreach ($c in @($document.VBProject.VBComponents)) {
            if ($c.Name -ne 'ThisDocument') { $document.VBProject.VBComponents.Remove($c) }
        }
        $null = $document.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count.bas'))
        $null = $document.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count_Rules.bas'))
        $null = $document.VBProject.VBComponents.Import((Join-Path $PSScriptRoot 'probe_counts.bas'))
        [string]$outRef = $out
        $app.Run('QCAA_ProbeDump', [ref]$outRef)
        $document.Close(0)
        $line = (Get-Content $out -Encoding Default | Select-String -Pattern '^(adjusted|standard)=|^ranges=' | ForEach-Object { $_.Line }) -join ' '
        "{0,-32} {1}" -f $file.Name, $line
    }
}
finally {
    if (-not $wasRunning) { $app.Quit() }
    Write-Host "done (user Word was running: $wasRunning)"
}
