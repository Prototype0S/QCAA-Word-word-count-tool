Option Explicit

' Test-only probe: for paragraphs containing a needle, list every word token
' with its include/exclude decision, then dump the public breakdown counters.
Public Sub QCAA_ProbeTokens(ByVal outPath As String)
    Dim doc As Document
    Dim para As Paragraph
    Dim txt As String
    Dim words As Object
    Dim m As Object
    Dim startPos As Long
    Dim endPos As Long
    Dim lines As String
    Dim shown As Long
    Dim needle As String
    Dim needles As Variant
    Dim k As Long
    On Error GoTo Fail
    Set doc = ActiveDocument
    QCAA_BuildExclusions doc
    lines = "adjusted=" & QCAA_CountIncludedWords(doc) & vbCrLf & _
            "worst=" & (QCAA_CountIncludedWords(doc) + QCAA_JudgementWords) & vbCrLf & _
            "body=" & QCAA_BodyWords & " table=" & QCAA_TableWords & " notes=" & QCAA_NoteWordsCount & _
            " boxes=" & QCAA_TextBoxWordsCount & vbCrLf & _
            "excludedMajor=" & QCAA_ExclMajorWords & " excludedNumber=" & QCAA_ExclNumberWords & _
            " excludedCitation=" & QCAA_ExclCitationWords & " excludedHeader=" & QCAA_ExclHeaderWords & vbCrLf
    Set words = QCAA_Regex(QCAA_WordPattern)
    needles = Array("Assuming 22 schools", "81,917", "216 Secondary", "Census data indicates")
    For k = LBound(needles) To UBound(needles)
        needle = CStr(needles(k))
        For Each para In doc.StoryRanges(wdMainTextStory).Paragraphs
            txt = QCAA_CountText(para.Range.text)
            If InStr(1, txt, needle, vbTextCompare) > 0 Then
                shown = shown + 1
                lines = lines & "== " & Left$(needle, 20) & " :: " & Left$(txt, 70) & vbCrLf
                For Each m In words.Execute(txt)
                    startPos = para.Range.Start + m.FirstIndex
                    endPos = startPos + m.Length
                    If QCAA_IsRangeOverlappingExcluded(startPos, endPos) Then
                        lines = lines & "   - " & m.value & vbCrLf
                    Else
                        lines = lines & "   + " & m.value & vbCrLf
                    End If
                Next m
                Exit For
            End If
        Next para
    Next k
    QCAA_ProbeWriteTokens outPath, lines
    Exit Sub
Fail:
    QCAA_ProbeWriteTokens outPath, "ERROR " & Err.Number & ": " & Err.Description & vbCrLf
End Sub

Private Sub QCAA_ProbeWriteTokens(ByVal outPath As String, ByVal text As String)
    On Error Resume Next
    Open outPath For Output As #1
    Print #1, text
    Close #1
End Sub
