# Compile and run the installed add-in's update check in a hidden Word instance.
# This is the check that catches code which only fails when a procedure is first
# called (VBA compiles on demand, so an unused branch can hide a compile error).
$ErrorActionPreference = 'Stop'
$installed = Join-Path $env:APPDATA "Microsoft\Word\STARTUP\QCAA Word Count Tool.dotm"
$log = Join-Path $env:TEMP "qcqa_probe_installed.txt"
if (-not (Test-Path $installed)) { throw "Not installed: $installed" }
if (Test-Path $log) { Remove-Item $log -Force }
$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
$doc = $app.Documents.Open($installed, $false, $true, $false)
try {
    $names = @()
    foreach ($c in $doc.VBProject.VBComponents) { $names += $c.Name + "(" + $c.CodeModule.CountOfLines + ")" }
    $mod = $doc.VBProject.VBComponents.Add(1)
    $mod.Name = "QCAA_InstalledProbe"
    $code = @'
Public Sub QCAA_InstalledProbeRun()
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
    Print #fnum, "status=installed template ran without error"
    Print #fnum, "installedVersion=" & QCAA_TOOL_VERSION
    Print #fnum, "versionUrl=" & QCAA_VersionFileUrl()
    Print #fnum, "fetchOk=" & ok
    Print #fnum, "publishedVersion=" & remote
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
    "modules: " + ($names -join ", ")
    $app.Run("QCAA_InstalledProbeRun") | Out-Null
}
finally {
    $doc.Close(0)
    $app.Quit()
}
Start-Sleep -Milliseconds 300
if (Test-Path $log) { Get-Content $log -Encoding Default; Remove-Item $log -Force } else { "LOG MISSING - probe did not run" }
