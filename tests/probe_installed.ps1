param([string]$Path = (Join-Path $env:APPDATA "Microsoft\Word\STARTUP\QCAA Word Count Tool.dotm"))
$ErrorActionPreference = 'Stop'
$src = "C:\Users\Edward Carroll\OneDrive\Documents\deepseek-harness\default-workspace\qcqa-word-count\src"
$installed = $Path
$log = "C:\Users\Edward Carroll\OneDrive\Documents\deepseek-harness\default-workspace\_qcqa-build\probe_installed.txt"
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
    ok = QCAA_HttpGet(QCAA_VersionJsonApiUrl(), body, "application/vnd.github.raw")
    If Not ok Then ok = QCAA_HttpGet(QCAA_VersionFileUrl() & "?t=" & Format$(Now, "yyyymmddhhnnss"), body)
    remote = QCAA_JsonString(body, "version")
    fnum = FreeFile
    Open "LOG_PATH" For Output As #fnum
    Print #fnum, "status=installed template ran without error"
    Print #fnum, "installedVersion=" & QCAA_TOOL_VERSION
    Print #fnum, "versionUrl=" & QCAA_VersionFileUrl()
    Print #fnum, "fetchOk=" & ok
    Print #fnum, "publishedVersion=" & remote
    Print #fnum, "compare=" & QCAA_CompareVersions(QCAA_TOOL_VERSION, remote)
    Print #fnum, "bodyBytes=" & Len(body)
    Print #fnum, "bodyText=" & Replace(body, Chr(10), " | ")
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
if (Test-Path $log) { Get-Content $log -Encoding Default } else { "LOG MISSING - probe did not run" }
