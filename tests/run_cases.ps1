param(
    [string]$CaseDir = "$env:TEMP\qcqa-test\cases",
    [string]$ModuleDir = "",
    [string]$Pattern = "*.docx"
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
if ($ModuleDir -eq "") { $ModuleDir = Join-Path $root 'src' }

$expected = @{}
foreach ($line in Get-Content (Join-Path $CaseDir 'expected.txt')) {
    $parts = $line.Trim() -split '\s+'
    if ($parts.Count -ge 2) { $expected[$parts[0]] = [int]$parts[1] }
}

$wordWasRunning = [bool](Get-Process WINWORD -ErrorAction SilentlyContinue)
$app = New-Object -ComObject Word.Application
$app.Visible = $true
$app.DisplayAlerts = 0
$app.AutomationSecurity = 1
$fail = 0
try {
    foreach ($file in Get-ChildItem $CaseDir -Filter '*.docx' | Where-Object { $_.Name -like $Pattern } | Sort-Object Name) {
        $document = $app.Documents.Open($file.FullName, $false, $false)
        try {
            foreach ($c in @($document.VBProject.VBComponents)) {
                if ($c.Name -ne 'ThisDocument') { $document.VBProject.VBComponents.Remove($c) }
            }
            $null = $document.VBProject.VBComponents.Import((Join-Path $ModuleDir 'QCAA_Word_Count.bas'))
            $null = $document.VBProject.VBComponents.Import((Join-Path $ModuleDir 'QCAA_Word_Count_Rules.bas'))
            $null = $document.VBProject.VBComponents.Import((Join-Path $PSScriptRoot 'probe_counts.bas'))
            $outFile = Join-Path $CaseDir ($file.BaseName + '.txt')
            [string]$outRef = $outFile
            $app.Run('QCAA_ProbeDump', [ref]$outRef)
        }
        finally {
            $document.Close(0)
        }
        $text = Get-Content $outFile -ErrorAction SilentlyContinue
        $adjusted = ($text | Where-Object { $_ -like 'adjusted=*' }) -replace 'adjusted=', ''
        $want = $expected[$file.Name]
        if (-not $text) {
            $fail++
            Write-Host ("FAIL {0}: no probe output" -f $file.Name)
        }
        elseif ($text[0] -like 'ERROR*') {
            $fail++
            Write-Host ("FAIL {0}: {1}" -f $file.Name, $text[0])
        }
        elseif ($adjusted -ne '' -and $want -ne $null -and [int]$adjusted -ne $want) {
            $fail++
            Write-Host ("FAIL {0}: adjusted={1} expected={2}" -f $file.Name, $adjusted, $want)
        }
        else {
            Write-Host ("ok   {0}: adjusted={1}" -f $file.Name, $adjusted)
        }
    }
}
finally {
    if (-not $wordWasRunning) { $app.Quit() }
}
Write-Host ("cases failed: {0}" -f $fail)
exit $fail
