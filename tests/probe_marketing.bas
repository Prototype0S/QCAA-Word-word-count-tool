Option Explicit

' Test-only probe: per-paragraph counts, per-word inclusion and a token list,
' so the VBA engine can be diffed word by word against another implementation.
Public Sub QCAA_ProbeMarketing(ByVal outPath As String)
    Dim doc As Document
    Dim para As Paragraph
    Dim lines As String
    Dim prev As Long
    Dim cur As Long
    Dim idx As Long
    Dim txt As String
    Dim hit As Long
    Dim startPos As Long
    Dim endPos As Long
    Dim words As Object
    Dim m As Object
    Dim toks As String
    Dim n As Long
    On Error GoTo Fail
    Set doc = ActiveDocument
    QCAA_BuildExclusions doc
    lines = "adjusted=" & QCAA_CountIncludedWords(doc) & vbCrLf & _
            "worst=" & (QCAA_CountIncludedWords(doc) + QCAA_JudgementWords) & vbCrLf & _
            "judgement=" & QCAA_JudgementWords & vbCrLf & _
            "ranges=" & QCAARangeCount & vbCrLf & _
            "standard=" & doc.ComputeStatistics(0, True) & vbCrLf
    Set words = QCAA_Regex(QCAA_WordPattern)
    prev = 0
    idx = 0
    For Each para In doc.StoryRanges(wdMainTextStory).Paragraphs
        idx = idx + 1
        cur = QCAA_CountIncludedWordsBeforePosition(doc, para.Range.End + 1)
        txt = QCAA_CountText(para.Range.text)
        toks = ""
        n = 0
        For Each m In words.Execute(txt)
            startPos = para.Range.Start + m.FirstIndex
            endPos = startPos + m.Length
            If Not QCAA_IsRangeOverlappingExcluded(startPos, endPos) Then
                n = n + 1
                toks = toks & " " & m.value
            End If
        Next m
        lines = lines & "P" & idx & " cum=" & (cur - prev) & " tok=" & n & " ::" & toks & vbCrLf
        prev = cur
    Next para
    QCAA_ProbeWriteMarketing outPath, lines
    Exit Sub
Fail:
    QCAA_ProbeWriteMarketing outPath, "ERROR " & Err.Number & ": " & Err.Description & vbCrLf
End Sub

Private Sub QCAA_ProbeWriteMarketing(ByVal outPath As String, ByVal text As String)
    On Error Resume Next
    Open outPath For Output As #1
    Print #1, text
    Close #1
End Sub
