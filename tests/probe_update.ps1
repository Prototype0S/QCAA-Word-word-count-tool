$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
$results = New-Object System.Collections.Generic.List[string]
try {
    $results.Add("versionFileUrl=" + [string]$app.Run("QCAA_VersionFileUrl"))
    $results.Add("releasesUrl=" + [string]$app.Run("QCAA_ReleasesPageUrl"))

    $pairs = @(
        @("1.0.0", "1.0.1", -1),
        @("1.10.0", "1.9.9", 1),
        @("1.0", "1.0.0", 0),
        @("v1.2", "1.2.0", 0),
        @("1.2.0-beta", "1.2", 0),
        @("2.0.0", "1.99.99", 1)
    )
    foreach ($p in $pairs) {
        $a = [object]$p[0]
        $b = [object]$p[1]
        $got = [int]$app.Run("QCAA_CompareVersions", [ref]$a, [ref]$b)
        $flag = if ($got -eq $p[2]) { "ok" } else { "MISMATCH" }
        $results.Add("compare $($p[0]) vs $($p[1]) = $got (want $($p[2])) $flag")
    }

    $json = [object]'{"version":"1.4.2","url":"https://example.com/x"}'
    $k1 = [object]"version"; $k2 = [object]"url"; $k3 = [object]"notes"
    $results.Add("json.version=" + [string]$app.Run("QCAA_JsonString", [ref]$json, [ref]$k1))
    $results.Add("json.url=" + [string]$app.Run("QCAA_JsonString", [ref]$json, [ref]$k2))
    $results.Add("json.notes=[" + [string]$app.Run("QCAA_JsonString", [ref]$json, [ref]$k3) + "]")

    $u1 = [object]"https://raw.githubusercontent.com/github/gitignore/main/Ruby.gitignore"
    $u2 = [object]"https://raw.githubusercontent.com/github/gitignore/main/does-not-exist-xyz.txt"
    $junk = [object]""
    $results.Add("http200=" + [string]$app.Run("QCAA_HttpGet", [ref]$u1, [ref]$junk))
    $results.Add("http404=" + [string]$app.Run("QCAA_HttpGet", [ref]$u2, [ref]$junk))
}
finally {
    $app.Quit()
}
$results | ForEach-Object { $_ }


