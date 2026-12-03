$ErrorActionPreference = 'Stop'
$src = "C:\Users\Edward Carroll\OneDrive\Documents\deepseek-harness\default-workspace\qcqa-word-count\src"
$docPath = "C:\Users\Edward Carroll\OneDrive\Documents\deepseek-harness\default-workspace\qcqa-word-count\tests\edge-cases\e4_equation_tokens.docx"
$log = "C:\Users\Edward Carroll\OneDrive\Documents\deepseek-harness\default-workspace\_qcqa-build\probe_copy.txt"
if (Test-Path $log) { Remove-Item $log -Force }
$work = Join-Path $env:TEMP ("qcqa_copy_" + [guid]::NewGuid().ToString("N") + ".docx")
Copy-Item $docPath $work
$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
$doc = $app.Documents.Open($work, $false, $false)
try {
    $null = $doc.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count.bas'))
    $null = $doc.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count_Rules.bas'))
    $mod = $doc.VBProject.VBComponents.Add(1)
    $mod.Name = "QCAA_CopyProbe"
    $code = @'
Public Sub QCAA_CopyProbeRun()
    Dim i As Long
    Dim reasons As String
    Dim turquoise As Long
    Dim rng As Range
    Dim fnum As Integer
    QCAA_BuildExclusions ActiveDocument
    QCAA_ApplyExclusionHighlights ActiveDocument
    For i = 1 To QCAARangeCount
        If InStr(1, QCAARanges(i).reason, "Equation", vbTextCompare) > 0 _
           Or InStr(1, QCAARanges(i).reason, "calculation", vbTextCompare) > 0 _
           Or InStr(1, QCAARanges(i).reason, "Ordinal", vbTextCompare) > 0 Then
            reasons = reasons & QCAARanges(i).reason & " [" & QCAARanges(i).category & "]" & Chr(10)
        End If
    Next i
    For Each rng In ActiveDocument.StoryRanges(wdMainTextStory).Characters
        If rng.HighlightColorIndex = wdTurquoise Then turquoise = turquoise + 1
    Next rng
    fnum = FreeFile
    Open "LOG_PATH" For Output As #fnum
    Print #fnum, "ranges=" & QCAARangeCount
    Print #fnum, "turquoiseChars=" & turquoise
    Print #fnum, "newRuleRanges:" & Chr(10) & reasons
    Close #fnum
End Sub
'@
    $mod.CodeModule.AddFromString($code.Replace("LOG_PATH", $log))
    $app.Run("QCAA_CopyProbeRun") | Out-Null
}
finally {
    $doc.Close(0)
    $app.Quit()
    Remove-Item $work -Force -ErrorAction SilentlyContinue
}
Start-Sleep -Milliseconds 300
if (Test-Path $log) { Get-Content $log -Encoding Default } else { "LOG MISSING" }
