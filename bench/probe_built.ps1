param(
    [Parameter(Mandatory = $true)][string]$DocPath,
    [Parameter(Mandatory = $true)][string]$OutFile
)
$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$dotm = Join-Path $root 'dist\QCAA Word Count Tool.dotm'
if (Get-Process WINWORD -ErrorAction SilentlyContinue) { throw 'Close Word first.' }
$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
$doc = $app.Documents.Open($dotm, $false, $false, $false)
try {
    $mod = $doc.VBProject.VBComponents.Add(1)
    $mod.Name = 'QCAA_BuiltProbe'
    $code = @'
Public Sub QCAA_BuiltProbeRun(ByVal docPath As String, ByVal outPath As String)
    Dim d As Document
    Dim n As Long
    Dim s As String
    Dim statedPhrase As String
    Dim fnum As Integer
    On Error GoTo failed
    Set d = Documents.Open(docPath, False, True)
    d.Activate
    QCAA_Silent = True
    QCAA_BuildExclusions d
    n = QCAA_CountIncludedWords(d)
    s = "ok adjusted=" & n & " ranges=" & QCAARangeCount & _
        " standard=" & d.ComputeStatistics(0, True) & _
        " stated=" & QCAA_FindStatedWordCount(d, statedPhrase) & vbCrLf
    d.Close 0
    fnum = FreeFile
    Open outPath For Output As #fnum
    Print #fnum, s
    Close #fnum
    Exit Sub
failed:
    fnum = FreeFile
    Open outPath For Output As #fnum
    Print #fnum, "ERROR " & Err.Number & ": " & Err.Description
    Close #fnum
    If Not d Is Nothing Then d.Close 0
End Sub
'@
    $mod.CodeModule.AddFromString($code)
    $outRef = [string]$OutFile
    $docRef = [string](Resolve-Path $DocPath).Path
    $app.Run('QCAA_BuiltProbeRun', [ref]$docRef, [ref]$outRef)
}
finally {
    $doc.Close(0)
    $app.Quit()
}
Get-Content $OutFile
