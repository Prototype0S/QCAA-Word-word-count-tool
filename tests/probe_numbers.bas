Option Explicit

' Test-only probe: is each numeric run actually covered by an exclusion range,
' and with which category?
Public Sub QCAA_ProbeNumbers(ByVal outPath As String)
    Dim doc As Document
    Dim para As Paragraph
    Dim txt As String
    Dim numRx As Object
    Dim m As Object
    Dim startPos As Long
    Dim endPos As Long
    Dim lines As String
    Dim needle As String
    Dim needles As Variant
    Dim k As Long
    On Error GoTo Fail
    Set doc = ActiveDocument
    QCAA_BuildExclusions doc
    lines = "adjusted=" & QCAA_CountIncludedWords(doc) & " ranges=" & QCAARangeCount & vbCrLf
    Set numRx = QCAA_Regex("\d[\d,]*(?:\.\d+)?%?")
    needles = Array("Assuming 22 schools", "81,917", "216 Secondary", "Census data indicates")
    For k = LBound(needles) To UBound(needles)
        needle = CStr(needles(k))
        lines = lines & "== " & needle & vbCrLf
        For Each para In doc.StoryRanges(wdMainTextStory).Paragraphs
            txt = QCAA_CountText(para.Range.text)
            If InStr(1, txt, needle, vbTextCompare) > 0 Then
                lines = lines & "   fields=" & QCAA_ParagraphContainsFields(para) & " text: " & Left$(txt, 60) & vbCrLf
                For Each m In numRx.Execute(txt)
                    startPos = para.Range.Start + m.FirstIndex
                    endPos = startPos + m.Length
                    lines = lines & "   " & m.value & " -> [" & QCAA_ExcludedCategoryAt(startPos, endPos) & "]" & vbCrLf
                Next m
                Exit For
            End If
        Next para
    Next k
    QCAA_ProbeWriteNumbers outPath, lines
    Exit Sub
Fail:
    QCAA_ProbeWriteNumbers outPath, "ERROR " & Err.Number & ": " & Err.Description & vbCrLf
End Sub

Private Sub QCAA_ProbeWriteNumbers(ByVal outPath As String, ByVal text As String)
    On Error Resume Next
    Open outPath For Output As #1
    Print #1, text
    Close #1
End Sub
