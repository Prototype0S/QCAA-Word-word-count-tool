# Compile the source modules in a throwaway Word document and run the update
# check against the live repository. Catches compile errors and version drift
# without needing the add-in to be installed.
$ErrorActionPreference = 'Stop'
$src = Join-Path (Split-Path -Parent $PSScriptRoot) "src"
$log = Join-Path $env:TEMP "qcqa_probe_update.txt"
if (Test-Path $log) { Remove-Item $log -Force }
$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
$doc = $app.Documents.Add()
try {
    $null = $doc.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count.bas'))
    $null = $doc.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count_Rules.bas'))
    $mod = $doc.VBProject.VBComponents.Add(1)
    $mod.Name = "QCAA_UpdateProbe"
    $code = @'
Public Sub QCAA_UpdateProbeRun()
    Dim body As String
    Dim remote As String
    Dim ok As Boolean
    Dim fnum As Integer
    On Error GoTo failed
    QCAA_Silent = True
    QCAA_SetBusy True
    QCAA_CheckForUpdates
    QCAA_SetBusy False
    QCAA_Silent = False
    ok = QCAA_HttpGet(QCAA_VersionFileUrl(), body)
    remote = QCAA_JsonString(body, "version")
    fnum = FreeFile
    Open "LOG_PATH" For Output As #fnum
    Print #fnum, "status=check returned without error"
    Print #fnum, "toolVersion=" & QCAA_TOOL_VERSION
    Print #fnum, "versionUrl=" & QCAA_VersionFileUrl()
    Print #fnum, "fetchOk=" & ok
    Print #fnum, "remoteVersion=" & remote
    Print #fnum, "compare=" & QCAA_CompareVersions(QCAA_TOOL_VERSION, remote)
    Close #fnum
    Exit Sub
failed:
    QCAA_Silent = False
    fnum = FreeFile
    Open "LOG_PATH" For Output As #fnum
    Print #fnum, "status=ERROR " & Err.Number & ": " & Err.Description
    Close #fnum
End Sub
'@
    $mod.CodeModule.AddFromString($code.Replace("LOG_PATH", $log))
    $app.Run("QCAA_UpdateProbeRun") | Out-Null
}
finally {
    $doc.Close(0)
    $app.Quit()
}
Start-Sleep -Milliseconds 300
if (Test-Path $log) { Get-Content $log -Encoding Default; Remove-Item $log -Force } else { "LOG MISSING - probe did not run" }
