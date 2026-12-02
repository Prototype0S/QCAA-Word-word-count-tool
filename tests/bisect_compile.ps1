param(
    [string]$ModuleDir = "",
    [string]$OutFile = ""
)
# Finds the procedure that stops the VBA project compiling.
#
# Word only reports "macro cannot be found" (0x800A9C68) when the project has a
# compile error, with no line number. This stubs procedures in halves: a module
# whose stubbed bodies compile tells us the bad statement lives in the half that
# was kept.
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
if ($ModuleDir -eq "") { $ModuleDir = Join-Path $root 'src' }
if ($OutFile -eq "") { $OutFile = Join-Path $env:TEMP 'qcqa-test\bisect.txt' }

$rulesPath = Join-Path $ModuleDir 'QCAA_Word_Count_Rules.bas'
$wordPath = Join-Path $ModuleDir 'QCAA_Word_Count.bas'
$work = Join-Path $env:TEMP 'qcqa-test\bisect'
New-Item -ItemType Directory -Force $work | Out-Null

$text = [System.IO.File]::ReadAllText($rulesPath)
$lines = $text -split "`r`n"

$starts = New-Object System.Collections.ArrayList
for ($i = 0; $i -lt $lines.Count; $i++) {
    if ($lines[$i] -match '^(Public |Private |Friend )?(Static )?(Sub|Function)\s+\w+') {
        [void]$starts.Add($i)
    }
}
$n = $starts.Count
$headerEnd = if ($n -gt 0) { $starts[0] - 1 } else { $lines.Count - 1 }
$header = ($lines[0..$headerEnd]) -join "`r`n"

$procs = @()
for ($k = 0; $k -lt $n; $k++) {
    $s = $starts[$k]
    $e = if ($k -lt $n - 1) { $starts[$k + 1] - 1 } else { $lines.Count - 1 }
    $procs += ,@($s, $e)
}

function Get-Stub($start, $end) {
    $sigEnd = $start
    while ($sigEnd -lt $end -and $lines[$sigEnd].TrimEnd().EndsWith(" _")) { $sigEnd++ }
    $sig = ($lines[$start..$sigEnd]) -join "`r`n"
    $isFunction = $lines[$start] -match '\bFunction\b'
    $tail = if ($isFunction) { "End Function" } else { "End Sub" }
    return $sig + "`r`n    " + $tail
}

function Build-Module($keep) {
    $parts = New-Object System.Collections.ArrayList
    [void]$parts.Add($header)
    for ($k = 0; $k -lt $n; $k++) {
        if ($keep -contains $k) {
            [void]$parts.Add(($lines[$procs[$k][0]..$procs[$k][1]]) -join "`r`n")
        }
        else {
            [void]$parts.Add((Get-Stub $procs[$k][0] $procs[$k][1]))
        }
    }
    return ($parts -join "`r`n")
}

$pingPath = Join-Path $work 'QCT_Ping.bas'
[System.IO.File]::WriteAllText($pingPath, "Option Explicit`r`nPublic Sub QCT_Ping()`r`nEnd Sub`r`n")

$app = New-Object -ComObject Word.Application
$app.Visible = $true
$app.DisplayAlerts = 0
$app.AutomationSecurity = 1
$log = New-Object System.Collections.ArrayList
$script:variantPath = Join-Path $work 'QCAA_Word_Count_Rules.bas'

function Test-Keep($keep) {
    [System.IO.File]::WriteAllText($script:variantPath, (Build-Module $keep))
    $doc = $app.Documents.Add()
    try {
        $null = $doc.VBProject.VBComponents.Import($wordPath)
        $null = $doc.VBProject.VBComponents.Import($pingPath)
        $null = $doc.VBProject.VBComponents.Import($script:variantPath)
        try {
            $app.Run('QCT_Ping')
            return $true
        }
        catch {
            return $false
        }
    }
    finally {
        $doc.Close(0)
    }
}

try {
    $all = 0..($n - 1)
    if (Test-Keep $all) {
        $msg = "project compiles with all $n procedures intact - error is not in the rules module"
        [void]$log.Add($msg)
    }
    else {
        [void]$log.Add("baseline: fails with all $n procedures")
        $range = @($all)
        while ($range.Count -gt 1) {
            $half = [int][math]::Ceiling($range.Count / 2)
            $a = @($range[0..($half - 1)])
            $b = @($range[$half..($range.Count - 1)])
            if (Test-Keep $a) {
                [void]$log.Add("keep A ($($a.Count)) compiles -> error in B ($($b.Count))")
                $range = $b
            }
            elseif (Test-Keep $b) {
                [void]$log.Add("keep B ($($b.Count)) compiles -> error in A ($($a.Count))")
                $range = $a
            }
            else {
                [void]$log.Add("neither half compiles alone -> error is shared or in the header")
                break
            }
        }
        if ($range.Count -eq 1) {
            $k = $range[0]
            [void]$log.Add("CULPRIT procedure index $k, lines $($procs[$k][0] + 1)-$($procs[$k][1] + 1):")
            [void]$log.Add($lines[$procs[$k][0]])
        }
    }
}
finally {
    $app.Quit()
}
$log | ForEach-Object { Write-Host $_ }
$log -join "`r`n" | Set-Content -Path $OutFile
