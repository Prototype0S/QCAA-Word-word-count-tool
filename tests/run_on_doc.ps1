param(
    [Parameter(Mandatory = $true)][string]$DocPath,
    [string]$Choice = "",
    [int]$Limit = 800,
    [string]$Tag = "run"
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$src = Join-Path $root 'src'
$out = Join-Path $root 'tests\out'
New-Item -ItemType Directory -Force $out | Out-Null

$app = New-Object -ComObject Word.Application
$app.Visible = $true
$app.DisplayAlerts = 0
$app.AutomationSecurity = 1
try {
    $document = $app.Documents.Open((Resolve-Path $DocPath).Path, $false, $false)
    foreach ($c in @($document.VBProject.VBComponents)) {
        if ($c.Name -ne 'ThisDocument') { $document.VBProject.VBComponents.Remove($c) }
    }
    $null = $document.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count.bas'))
    $null = $document.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count_Rules.bas'))
    $setup = $document.VBProject.VBComponents.Add(1)
    $setup.Name = 'QCT_Setup'
    $setup.CodeModule.AddFromString("Public Sub QCAA_Setup(ByVal limit As Long)`r`n    QCAA_Silent = True`r`n    QCAA_SilentLimit = limit`r`nEnd Sub")

    $names = ($document.VBProject.VBComponents | ForEach-Object { $_.Name }) -join ', '
    Write-Host "modules: $names"

    $limitRef = $Limit
    $choiceRef = $Choice
    $before = @($app.Documents | ForEach-Object { $_.FullName })
    $app.Run('QCAA_Setup', [ref]$limitRef)
    $app.Run('QCAA_Run', [ref]$choiceRef)
    Write-Host "macro returned (choice '$Choice')"

    $i = 0
    foreach ($d in @($app.Documents)) {
        if ($d.FullName -and ($before -contains $d.FullName)) { continue }
        $i++
        $target = Join-Path $out ("{0}_doc{1}.docx" -f $Tag, $i)
        if (Test-Path $target) { Remove-Item $target -Force }
        [string]$tp = $target
        $d.SaveAs([ref]$tp, [ref]16)
    }
    Write-Host "saved $i output document(s)"
    $document.Close(0)
}
finally {
    $app.Quit()
}
