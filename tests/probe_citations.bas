Option Explicit

' Test-only probe: lists every citation the cascade claims, so the loose
' patterns can be eyeballed for false positives on a real document.
Public Sub QCAA_ProbeCitationList(ByVal outPath As String)
    Dim doc As Document
    Dim para As Paragraph
    Dim paraText As String
    Dim patterns As Variant
    Dim pi As Long
    Dim rx As Object
    Dim m As Object
    Dim claimed As Collection
    Dim startPos As Long
    Dim endPos As Long
    Dim lines As String
    Dim shown As Long
    On Error GoTo Fail
    Set doc = ActiveDocument
    patterns = QCAA_CitationPatterns()
    For Each para In doc.StoryRanges(wdMainTextStory).Paragraphs
        paraText = QCAA_CountText(para.Range.text)
        If QCAA_TextHasCitationCue(paraText) Then
            Set claimed = New Collection
            For pi = 0 To UBound(patterns)
                Set rx = QCAA_RegexCase(CStr(patterns(pi)))
                If rx.Test(paraText) Then
                    For Each m In rx.Execute(paraText)
                        startPos = m.FirstIndex
                        endPos = startPos + m.Length
                        If Not QCAA_CitationSpanClaimed(claimed, startPos, endPos) Then
                            If QCAA_CitationAuthorIsPlausible(m.value) Then
                                claimed.Add startPos & ":" & endPos
                                shown = shown + 1
                                If shown <= 120 Then
                                    lines = lines & "p" & pi & " [" & m.value & "]" & vbCrLf
                                End If
                            End If
                        End If
                    Next m
                End If
            Next pi
        End If
    Next para
    lines = "count=" & shown & vbCrLf & lines
    QCAA_ProbeWriteCitationList outPath, lines
    Exit Sub
Fail:
    QCAA_ProbeWriteCitationList outPath, "ERROR " & Err.Number & ": " & Err.Description & vbCrLf
End Sub

Private Sub QCAA_ProbeWriteCitationList(ByVal outPath As String, ByVal text As String)
    On Error Resume Next
    Open outPath For Output As #1
    Print #1, text
    Close #1
End Sub
