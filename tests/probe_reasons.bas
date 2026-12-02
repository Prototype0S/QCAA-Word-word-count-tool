Option Explicit

' Test-only probe: dumps the merged exclusion ranges so two builds can be diffed.
Public Sub QCAA_ProbeReasons(ByVal outPath As String)
    Dim doc As Document
    Dim i As Long
    Dim lines As String
    On Error GoTo Fail
    Set doc = ActiveDocument
    QCAA_BuildExclusions doc
    lines = "ranges=" & QCAARangeCount & " judgement=" & QCAA_JudgementWords & vbCrLf
    For i = 1 To QCAARangeCount
        Dim snippet As String
        snippet = ""
        On Error Resume Next
        snippet = Replace(Replace(doc.Range(QCAARanges(i).startPos, QCAARanges(i).endPos).text, Chr(13), " "), vbTab, " ")
        On Error GoTo 0
        If Len(snippet) > 90 Then snippet = Left$(snippet, 90)
        lines = lines & QCAARanges(i).category & "|" & QCAARanges(i).startPos & "|" & QCAARanges(i).endPos & "|" & QCAARanges(i).reason & "|" & snippet & vbCrLf
    Next i
    Dim writer As Integer
    writer = FreeFile
    Open outPath For Output As #writer
    Print #writer, lines
    Close #writer
    Exit Sub
Fail:
    Dim bad As Integer
    bad = FreeFile
    Open outPath For Output As #bad
    Print #bad, "ERROR " & Err.Number & ": " & Err.Description
    Close #bad
End Sub
