$ErrorActionPreference = 'Stop'
$src = "C:\Users\Edward Carroll\OneDrive\Documents\deepseek-harness\default-workspace\qcqa-word-count\src"
$log = "C:\Users\Edward Carroll\OneDrive\Documents\deepseek-harness\default-workspace\_qcqa-build\probe_note.txt"
if (Test-Path $log) { Remove-Item $log -Force }
$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
$doc = $app.Documents.Add()
try {
    $null = $doc.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count.bas'))
    $null = $doc.VBProject.VBComponents.Import((Join-Path $src 'QCAA_Word_Count_Rules.bas'))
    $mod = $doc.VBProject.VBComponents.Add(1)
    $mod.Name = "QCAA_NoteProbe"
    $code = @'
Public Sub QCAA_NoteProbeRun()
    Dim d As Document
    Dim rng As Range
    Dim marked As Long
    Dim yellow As Long
    Dim fnum As Integer
    Set d = ActiveDocument
    d.Content.InsertAfter "The reaction was measured twice"
    Set rng = d.Content
    rng.Collapse wdCollapseEnd
    d.Footnotes.Add rng, Reference:="1", Text:="Smith, J. (2020). Rates. Journal of Things, 4(2), 10-20. https://example.org/x"
    Set rng = d.Content
    rng.Collapse wdCollapseEnd
    rng.InsertAfter " and the result supported the claim"
    Set rng = d.Content
    rng.Collapse wdCollapseEnd
    d.Footnotes.Add rng, Reference:="2", Text:="According to (Jones, 2019) the rate doubles."
    marked = QCAA_HighlightNoteExclusions(d)
    For Each rng In d.StoryRanges(wdFootnotesStory).Characters
        If rng.HighlightColorIndex = wdYellow Then yellow = yellow + 1
    Next rng
    fnum = FreeFile
    Open "LOG_PATH" For Output As #fnum
    Print #fnum, "notesSeen=" & d.Footnotes.count
    Print #fnum, "markedSpans=" & marked
    Print #fnum, "yellowCharsInNotes=" & yellow
    Close #fnum
End Sub
'@
    $mod.CodeModule.AddFromString($code.Replace("LOG_PATH", $log))
    $app.Run("QCAA_NoteProbeRun") | Out-Null
}
finally {
    $doc.Close(0)
    $app.Quit()
}
Start-Sleep -Milliseconds 300
if (Test-Path $log) { Get-Content $log -Encoding Default } else { "LOG MISSING" }
