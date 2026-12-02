Option Explicit

' Test-only probe: runs the three verification-copy outputs and reports whether
' each one produced a document without raising an error.
Public Sub QCAA_OutputProbe(ByVal outPath As String)
    Dim doc As Document
    Dim copy1 As Document
    Dim copy2 As Document
    Dim lines As String
    Dim count As Long
    Dim before As Long
    Dim startDocs As Long
    On Error GoTo Fail
    Set doc = ActiveDocument
    QCAA_Silent = True
    QCAA_BuildExclusions doc
    count = QCAA_CountIncludedWords(doc)
    lines = "count=" & count & vbCrLf
    before = Documents.Count

    On Error Resume Next
    Err.Clear
    QCAA_CreateHighlightedCopy doc, count
    lines = lines & "highlight=" & IIf(Err.Number = 0, "ok", "ERROR " & Err.Number & " " & Err.Description) & _
            " docs=" & Documents.Count & vbCrLf
    Err.Clear
    Set copy1 = ActiveDocument
    If Documents.Count > before Then
        If Not copy1 Is Nothing Then
            If copy1.Name <> doc.Name Then
                lines = lines & "highlight paragraphs=" & copy1.Paragraphs.Count & vbCrLf
                copy1.Close 0
            End If
        End If
    End If

    before = Documents.Count
    Err.Clear
    Set copy2 = QCAA_CreateDeletedCopyWithLog(doc, count, False)
    lines = lines & "deleted=" & IIf(copy2 Is Nothing, "nothing", "ok") & _
            " docs=" & Documents.Count & vbCrLf
    If Not copy2 Is Nothing Then
        lines = lines & "deleted paragraphs=" & copy2.Paragraphs.Count & vbCrLf
        copy2.Close 0
    End If
    Err.Clear
    On Error GoTo Fail
    QCAA_ProbeWrite outPath, lines
    Exit Sub
Fail:
    QCAA_ProbeWrite outPath, lines & "ERROR " & Err.Number & ": " & Err.Description & vbCrLf
End Sub

Private Sub QCAA_ProbeWrite(ByVal outPath As String, ByVal text As String)
    On Error Resume Next
    Open outPath For Output As #1
    Print #1, text
    Close #1
End Sub
