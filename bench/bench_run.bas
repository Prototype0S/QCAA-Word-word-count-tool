Option Explicit

' Benchmark-only module. Not part of the add-in.
Public Sub QCAA_Bench(ByVal outPath As String, ByVal repeats As Long)
    Dim doc As Document
    Dim t0 As Double
    Dim t1 As Double
    Dim i As Long
    Dim buildTotal As Double
    Dim countTotal As Double
    Dim adjusted As Long
    On Error GoTo Fail
    Set doc = ActiveDocument
    Application.ScreenUpdating = False
    For i = 1 To repeats
        t0 = Timer
        QCAA_BuildExclusions doc
        t1 = Timer
        buildTotal = buildTotal + (t1 - t0)
        t0 = Timer
        adjusted = QCAA_CountIncludedWords(doc)
        t1 = Timer
        countTotal = countTotal + (t1 - t0)
        QCAA_ReleaseCaches
    Next i
    Application.ScreenUpdating = True
    QCAA_BenchWrite outPath, "adjusted=" & adjusted & vbCrLf & _
            "worst=" & (adjusted + QCAA_JudgementWords) & vbCrLf & _
            "ranges=" & QCAARangeCount & vbCrLf & _
            "paras=" & doc.StoryRanges(wdMainTextStory).Paragraphs.Count & vbCrLf & _
            "build=" & Format$(buildTotal / repeats, "0.000") & vbCrLf & _
            "count=" & Format$(countTotal / repeats, "0.000") & vbCrLf & _
            "total=" & Format$((buildTotal + countTotal) / repeats, "0.000") & vbCrLf
    Exit Sub
Fail:
    QCAA_BenchWrite outPath, "ERROR " & Err.Number & ": " & Err.Description & vbCrLf
End Sub
Private Sub QCAA_BenchWrite(ByVal outPath As String, ByVal text As String)
    On Error Resume Next
    Open outPath For Output As #1
    Print #1, text
    Close #1
End Sub
