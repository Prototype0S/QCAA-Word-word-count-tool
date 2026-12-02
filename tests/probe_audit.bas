Option Explicit

' Test-only probe: per-paragraph counted words plus the full exclusion range list.
Public Sub QCAA_AuditDump(ByVal outPath As String)
    Dim doc As Document
    Dim para As Paragraph
    Dim paraText As String
    Dim regex As Object
    Dim matches As Object
    Dim m As Object
    Dim lines As String
    Dim paraNet As Long
    Dim tokenTotal As Long
    Dim i As Long
    Dim r As Long
    Dim tokStart As Long
    Dim tokEnd As Long
    Dim netTotal As Long
    Dim exclTokens As Long
    On Error GoTo Fail
    Set doc = ActiveDocument
    QCAA_BuildExclusions doc
    netTotal = QCAA_CountIncludedWords(doc)
    lines = "adjusted=" & netTotal & vbCrLf & _
            "worst=" & (netTotal + QCAA_JudgementWords) & vbCrLf & _
            "standard=" & doc.ComputeStatistics(0, True) & vbCrLf & _
            "ranges=" & QCAARangeCount & vbCrLf & _
            "body=" & QCAA_BodyWords & " table=" & QCAA_TableWords & _
            " notes=" & QCAA_NoteWordsCount & " textbox=" & QCAA_TextBoxWordsCount & vbCrLf & _
            "exclMajor=" & QCAA_ExclMajorWords & " exclNum=" & QCAA_ExclNumberWords & _
            " exclCite=" & QCAA_ExclCitationWords & vbCrLf
    lines = lines & "-- PARAGRAPHS --" & vbCrLf
    For Each para In doc.StoryRanges(wdMainTextStory).Paragraphs
        paraText = QCAA_CountText(para.Range.text)
        If Len(Trim$(paraText)) > 0 Then
            Set regex = QCAA_Regex(QCAA_WordPattern)
            paraNet = 0
            exclTokens = 0
            If regex.Test(paraText) Then
                Set matches = regex.Execute(paraText)
                tokenTotal = matches.count
                For i = 1 To tokenTotal
                    Set m = matches(i - 1)
                    tokStart = para.Range.Start + m.FirstIndex
                    tokEnd = tokStart + m.Length
                    If QCAA_IsRangeOverlappingExcluded(tokStart, tokEnd) Then
                        exclTokens = exclTokens + 1
                    Else
                        paraNet = paraNet + 1
                    End If
                Next i
            End If
            lines = lines & "P" & paraNet & "/" & tokenTotal & "/x" & exclTokens & " | " & _
                    Replace(Left$(paraText, 90), vbTab, " ") & vbCrLf
        End If
    Next para
    lines = lines & "-- RANGES --" & vbCrLf
    For r = 1 To QCAARangeCount
        lines = lines & r & " [" & QCAARanges(r).category & "] " & QCAARanges(r).startPos & "-" & _
                QCAARanges(r).endPos & " :: " & _
                Replace(Left$(doc.Range(QCAARanges(r).startPos, QCAARanges(r).endPos).text, 80), vbCr, " ") & vbCrLf
    Next r
    QCAA_ProbeWrite outPath, lines
    Exit Sub
Fail:
    QCAA_ProbeWrite outPath, "ERROR " & Err.Number & ": " & Err.Description & vbCrLf
End Sub

Private Sub QCAA_ProbeWrite(ByVal outPath As String, ByVal text As String)
    On Error Resume Next
    Open outPath For Output As #1
    Print #1, text
    Close #1
End Sub
