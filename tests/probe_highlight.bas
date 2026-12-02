Option Explicit

' Test-only probe: why a NumberSymbol range is not highlighted.
Public Sub QCAA_ProbeHighlightWhy(ByVal outPath As String)
    Dim doc As Document
    Dim i As Long
    Dim lines As String
    Dim insideWord As Boolean
    Dim n As Long
    On Error GoTo Fail
    Set doc = ActiveDocument
    QCAA_BuildExclusions doc
    lines = "ranges=" & QCAARangeCount & vbCrLf
    For i = 1 To QCAARangeCount
        If QCAARanges(i).category = "NumberSymbol" Then
            n = n + 1
            If n <= 12 Then
                insideWord = QCAA_RangeIsInsideWord(doc, QCAARanges(i).startPos, QCAARanges(i).endPos)
                lines = lines & "range " & QCAARanges(i).startPos & "-" & QCAARanges(i).endPos & _
                        " insideWord=" & insideWord & _
                        " text=[" & doc.Range(QCAARanges(i).startPos, QCAARanges(i).endPos).text & "]" & vbCrLf
            End If
        End If
    Next i
    lines = lines & "numberSymbolRanges=" & n & vbCrLf
    ' Now try the highlight pass again and re-check one number.
    QCAA_ApplyExclusionHighlights doc
    Dim rng As Range
    Set rng = doc.Range(0, doc.Content.End)
    With rng.Find
        .ClearFormatting
        .Text = "81,917"
        If .Execute Then
            lines = lines & "after pass: 81,917 colour=" & rng.HighlightColorIndex & vbCrLf
        End If
    End With
    QCAA_ProbeWriteHighlightWhy outPath, lines
    Exit Sub
Fail:
    QCAA_ProbeWriteHighlightWhy outPath, "ERROR " & Err.Number & ": " & Err.Description & vbCrLf
End Sub

Private Sub QCAA_ProbeWriteHighlightWhy(ByVal outPath As String, ByVal text As String)
    On Error Resume Next
    Open outPath For Output As #1
    Print #1, text
    Close #1
End Sub
