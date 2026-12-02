Option Explicit

' Test-only probe: the exact text of the first popup, without showing it.
Public Sub QCAA_ProbeStated(ByVal outPath As String)
    Dim doc As Document
    Dim stated As Long
    Dim phrase As String
    Dim adjusted As Long
    Dim standard As Long
    Dim worst As Long
    Dim msg As String
    On Error GoTo Fail
    Set doc = ActiveDocument
    stated = QCAA_FindStatedWordCount(doc, phrase)
    QCAA_BuildExclusions doc
    adjusted = QCAA_CountIncludedWords(doc)
    worst = adjusted + QCAA_JudgementWords
    standard = doc.ComputeStatistics(0, True)
    msg = QCAA_CountMessage(adjusted, standard, worst, stated, phrase)
    QCAA_ProbeWriteStated outPath, msg
    Exit Sub
Fail:
    QCAA_ProbeWriteStated outPath, "ERROR " & Err.Number & ": " & Err.Description & vbCrLf
End Sub

Private Sub QCAA_ProbeWriteStated(ByVal outPath As String, ByVal text As String)
    On Error Resume Next
    Open outPath For Output As #1
    Print #1, text
    Close #1
End Sub
