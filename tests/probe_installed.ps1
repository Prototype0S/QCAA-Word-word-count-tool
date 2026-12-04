param([string]$Path = (Join-Path $env:APPDATA "Microsoft\Word\STARTUP\QCAA Word Count Tool.dotm"))
# Opens the named template in Word and reports what it says about itself.
# Used by scripts\release.ps1 and scripts\verify_published.ps1.
$ErrorActionPreference = 'Stop'
$installed = $Path
$repo = Split-Path -Parent $PSScriptRoot
$logDir = Join-Path $repo '_build'
$log = Join-Path $logDir 'probe_installed.txt'
New-Item -ItemType Directory -Force $logDir | Out-Null
if (Test-Path $log) { Remove-Item $log -Force }
if (-not (Test-Path $installed)) { throw "No template at: $installed" }
# Refuse rather than quit: this probe owns its Word instance, but a session the
# user already had open may hold unsaved work and must not be closed from here.
if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
    throw 'Word is running. Close it first: this probe opens and closes its own copy.'
}
$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
$doc = $null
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
    Dim tagBody As String
    Dim tagOk As Boolean
    Dim tagName As String
    On Error GoTo failed
    QCAA_Silent = True
    QCAA_SetBusy True
    QCAA_CheckForUpdates
    QCAA_SetBusy False
    QCAA_Silent = False
    ok = QCAA_HttpGet(QCAA_VersionJsonApiUrl(), body, "application/vnd.github.raw")
    If Not ok Then ok = QCAA_HttpGet(QCAA_VersionFileUrl() & "?t=" & Format$(Now, "yyyymmddhhnnss"), body)
    remote = QCAA_JsonString(body, "version")
    tagOk = QCAA_HttpGet(QCAA_LatestReleaseApiUrl(), tagBody, "application/vnd.github+json")
    tagName = QCAA_JsonString(tagBody, "tag_name")
    fnum = FreeFile
    Open "LOG_PATH" For Output As #fnum
    Print #fnum, "status=installed template ran without error"
    Print #fnum, "installedVersion=" & QCAA_TOOL_VERSION
    Print #fnum, "versionUrl=" & QCAA_VersionFileUrl()
    Print #fnum, "fetchOk=" & ok
    Print #fnum, "publishedVersion=" & remote
    Print #fnum, "compare=" & QCAA_CompareVersions(QCAA_TOOL_VERSION, remote)
    Print #fnum, "latestReleaseOk=" & tagOk
    Print #fnum, "latestReleaseTag=" & tagName
    Print #fnum, "releaseCompare=" & QCAA_CompareVersions(QCAA_TOOL_VERSION, QCAA_CleanVersion(tagName))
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
    if ($null -ne $doc) { $doc.Close(0) }
    $app.Quit()
}
Start-Sleep -Milliseconds 300
if (Test-Path $log) { Get-Content $log -Encoding Default } else { "LOG MISSING - probe did not run" }
