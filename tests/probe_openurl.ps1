# Exercises the two procedures that only run from the update dialog: the check
# itself, and the "Yes, open the page" button. The button call opens a blank
# browser tab on purpose - that is the only way to prove it compiles AND runs.
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
try {
    $url = [object]"about:blank"
    $app.Run("QCAA_OpenUrl", [ref]$url) | Out-Null
    "QCAA_OpenUrl: compiled and ran (a blank browser tab will have opened)"

    $file = [object]$app.Run("QCAA_VersionFileUrl")
    "versionFileUrl: $file"

    $local = [object]"1.2.1"
    $remote = [object]"1.2.2"
    "compare 1.2.1 vs 1.2.2 = " + [string]$app.Run("QCAA_CompareVersions", [ref]$local, [ref]$remote)
}
finally {
    $app.Quit()
}
