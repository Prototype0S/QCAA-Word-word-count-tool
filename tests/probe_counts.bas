Option Explicit

' Test-only probe: dumps counts, caption matches and table shape to a text file.
Public Sub QCAA_ProbeDump(ByVal outPath As String)
    Dim doc As Document
    Dim para As Paragraph
    Dim capText As String
    Dim capCount As Long
    Dim adjusted As Long
    Dim worst As Long
    Dim lines As String
    Dim tbl As Table
    Dim cel As Cell
    Dim t As Long
    Dim cells As Long
    Dim numericCells As Long
    Dim shown As Long
    Dim cellText As String
    On Error GoTo Fail
    Set doc = ActiveDocument
    QCAA_BuildExclusions doc
    adjusted = QCAA_CountIncludedWords(doc)
    worst = adjusted + QCAA_JudgementWords
    lines = "adjusted=" & adjusted & vbCrLf & _
            "worst=" & worst & vbCrLf & _
            "judgement=" & QCAA_JudgementWords & vbCrLf & _
            "ranges=" & QCAARangeCount & vbCrLf & _
            "tables=" & doc.Tables.Count & vbCrLf & _
            "standard=" & doc.ComputeStatistics(0, True) & vbCrLf & _
            "paras=" & doc.StoryRanges(wdMainTextStory).Paragraphs.Count & vbCrLf
    lines = lines & "selfcheck=" & QCAA_Regex("\d").Test("0.5") & "/" & QCAA_IsLetterChar("5") & vbCrLf
    For Each tbl In doc.Tables
        t = t + 1
        cells = 0
        numericCells = 0
        shown = 0
        For Each cel In tbl.Range.Cells
            cells = cells + 1
            cellText = Trim$(Replace(Replace(cel.Range.text, Chr(7), ""), Chr(13), ""))
            If shown < 3 Then
                shown = shown + 1
                lines = lines & "sample len=" & Len(cellText) & " num=" & QCAA_Regex("\d").Test(cellText) & " [" & Left$(cellText, 16) & "]" & vbCrLf
            End If
            If QCAA_Regex("\d").Test(cellText) Then numericCells = numericCells + 1
        Next cel
        lines = lines & "table" & t & " cells=" & cells & " numeric=" & numericCells & _
                " raw=" & QCAA_IsRawDataTable(tbl) & vbCrLf
    Next tbl
    For Each para In doc.StoryRanges(wdMainTextStory).Paragraphs
        capText = QCAA_NormaliseHeadingText(para.Range.text)
        If QCAA_IsTableOrFigureCaption(capText) Then
            capCount = capCount + 1
            If capCount <= 8 Then lines = lines & "caption" & capCount & "=" & Left$(capText, 70) & vbCrLf
        End If
    Next para
    lines = lines & "footnotes=" & doc.Footnotes.Count & " endnotes=" & doc.Endnotes.Count & vbCrLf
    Dim totalPages As Long
    totalPages = doc.ComputeStatistics(wdStatisticPages, True)
    lines = lines & "wordpages=" & totalPages & " evidpages=" & QCAA_EvidencePageCount(doc, totalPages) & vbCrLf
    lines = lines & "urlvalid=" & QCAA_IsUpdateUrl(QCAA_LatestReleaseApiUrl()) & "/" & _
            QCAA_IsUpdateUrl("file:///C:/Windows/System32/cmd.exe") & vbCrLf
    lines = lines & "json=" & QCAA_JsonString("{""other"": ""tag_name"", ""tag_name"": ""v2.3""}", "tag_name") & vbCrLf
    lines = lines & "noteWords=" & QCAA_CountNoteWords(doc) & vbCrLf
    On Error Resume Next
    For Each para In doc.StoryRanges(wdFootnotesStory).Paragraphs
        lines = lines & "note[" & Left$(Trim$(para.Range.text), 40) & "] biblio=" & QCAA_NoteLooksBibliographic(para.Range.text) & vbCrLf
    Next para
    On Error GoTo 0
    lines = lines & "captionCount=" & capCount & vbCrLf
    lines = lines & "-- equation-heavy paragraphs --" & vbCrLf
    Dim eqPara As Paragraph
    Dim eqText As String
    Dim eqLetters As Long
    Dim eqMath As Long
    Dim eqi As Long
    For Each eqPara In doc.StoryRanges(wdMainTextStory).Paragraphs
        eqText = QCAA_CountText(eqPara.Range.text)
        If QCAA_Regex("[=+" & ChrW(215) & ChrW(247) & ChrW(8594) & "]").Test(eqText) Then
            eqLetters = 0
            eqMath = 0
            For eqi = 1 To Len(eqText)
                If QCAA_IsLetterChar(Mid$(eqText, eqi, 1)) Then
                    eqLetters = eqLetters + 1
                ElseIf Len(Trim$(Mid$(eqText, eqi, 1))) > 0 Then
                    eqMath = eqMath + 1
                End If
            Next eqi
            If eqMath >= eqLetters Then
                lines = lines & "eqheavy[" & eqLetters & "/" & eqMath & "] " & Left$(eqText, 70) & vbCrLf
            End If
        End If
    Next eqPara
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
