Option Explicit

' Profiling-only probe: times each exclusion pass and the count.
Public Sub QCAA_ProfileBuild(ByVal outPath As String)
    Dim doc As Document
    Dim t As Double
    Dim lines As String
    Set doc = ActiveDocument
    Application.ScreenUpdating = False
    t = Timer
    QCAA_InitPattern
    QCAA_InvalidateParagraphCache
    QCAA_ResetRanges
    lines = "init=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddSpecificFieldExclusions doc: lines = lines & "fields=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddEquationExclusions doc: lines = lines & "equations=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddDeletedTextExclusions doc: lines = lines & "deleted=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddContentsParagraphExclusions doc: lines = lines & "contents=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddTitlePageExclusions doc: lines = lines & "title=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddNamedSectionExclusions doc: lines = lines & "named=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddTrailingReferenceExclusions doc: lines = lines & "trailing=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddTableCaptionExclusions doc: lines = lines & "captions=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddDataTableExclusions doc: lines = lines & "tables=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddTypedCitationExclusions doc: lines = lines & "citations=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddUrlExclusions doc: lines = lines & "urls=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddNumericExpressionExclusions doc: lines = lines & "numbers=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddSymbolExclusions doc: lines = lines & "symbols=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_AddEquationVariableExclusions doc: lines = lines & "variables=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer: QCAA_SortRanges: QCAA_MergeRanges: lines = lines & "sortmerge=" & Format$(Timer - t, "0.000") & vbCrLf
    t = Timer
    lines = lines & "count=" & Format$(QCAA_CountIncludedWords(doc), "0") & " in " & Format$(Timer - t, "0.000") & vbCrLf
    Application.ScreenUpdating = True
    Open outPath For Output As #1
    Print #1, lines
    Close #1
End Sub
