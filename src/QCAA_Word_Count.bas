Attribute VB_Name = "QCAA_Word_Count"
Option Explicit
' ============================================================
' QCAA Word Count Tool - add-in entry points and output copies
' Matched module: QCAA_Word_Count_Rules
' ============================================================

' ============================================================
' QCAA Word Count Tool
'
' Public macro:
'   QCAA_Word_Count_Tool
'
' Made by Edward Carroll and DeepSeek AI
'
' Purpose:
'   QCAA-adjusted word count with optional verification copies.
'
' QCAA inclusions: body text, titles/headings, table and figure content,
' quotations, footnotes and endnotes (unless bibliographic), abbreviations,
' units and chemical formulas.
'
' QCAA exclusions: title pages, contents pages, abstract, visual elements
' (captions, by-lines, banners, call-outs), data and calculation tables,
' numbers/symbols/equations/calculations, bibliography, appendices,
' page numbers and in-text citations.
'
' Design:
'   - Builds exclusion ranges once, sorts them, merges them, then counts.
'   - Counts main text, table text, text boxes, footnotes and endnotes.
'   - Handles Table of Contents paragraph by paragraph, not by TOC field.
'   - Treats live Word citation fields separately so highlighting does not
'     shift: they are counted as excluded and highlighted directly.
'   - Skips inline number/symbol detection inside paragraphs that contain
'     fields, to avoid corrupting field results.
'
' Output options:
'   Cancel/blank = count only
'   1 = Highlighted exclusion copy
'   2 = Deleted-exclusions copy with log
'   3 = Combined copy
'   4 = Excess-word highlight copy only (asks for the word limit)
' ============================================================
' ============================================================
Public Type QCAAExclusionRange
    startPos As Long
    endPos As Long
    reason As String
    category As String
End Type
Public QCAARanges() As QCAAExclusionRange
Public QCAARangeCount As Long
' Content.End of the document the current ranges were built from. A formatted
' copy preserves character offsets, so ranges may be reused only when this
' matches both the original and the copy.
Public QCAA_RangesDocEnd As Long

Public Const QCAA_DEFAULT_WORD_LIMIT As Long = 2000

' ---- Version and update source ----
' Raise QCAA_TOOL_VERSION for every release, and keep version.json in the
' repository at the same number. The "Check for updates" ribbon button
' compares the two.
Public Const QCAA_TOOL_VERSION As String = "3.0"
Public Const QCAA_UPDATE_OWNER As String = "Prototype0S"
Public Const QCAA_UPDATE_REPO As String = "QCAA-Word-word-count-tool"
Public Const QCAA_UPDATE_BRANCH As String = "main"

Public Const QCAA_LOG_BOOKMARK As String = "QCAA_Log_Start"
Public QCAA_WordLimit As Long
Public QCAA_Silent As Boolean
Public QCAA_SilentLimit As Long
Public QCAARangeCapacity As Long
Public QCAA_JudgementWords As Long

' One operation at a time. DoEvents lets Word pump messages while the macro
' runs, so a second ribbon click used to start a nested run and reset the
' global exclusion ranges underneath the first one. The flag blocks that.
Private QCAA_Busy As Boolean
Private QCAA_OldDisplayAlerts As Long
Private QCAA_AlertsSaved As Boolean

Private Sub QCAA_BeginOperation()
    QCAA_Busy = True
    QCAA_OldDisplayAlerts = Application.DisplayAlerts
    QCAA_AlertsSaved = True
    Application.DisplayAlerts = wdAlertsNone
End Sub

Private Sub QCAA_EndOperation()
    If QCAA_AlertsSaved Then
        On Error Resume Next
        Application.DisplayAlerts = QCAA_OldDisplayAlerts
        Err.Clear
        On Error GoTo 0
        QCAA_AlertsSaved = False
    End If
    ' The run is over, including any output copies it produced. Drop the
    ' paragraph and range working sets so a count-only run does not leave a
    ' copy of the document's text and thousands of ranges in Word's memory.
    On Error Resume Next
    QCAA_ResetRanges
    QCAA_ReleaseCaches
    Err.Clear
    On Error GoTo 0
    QCAA_Busy = False
End Sub

Private Function QCAA_OperationBusy(ByVal actionName As String) As Boolean
    If Not QCAA_Busy Then
        QCAA_OperationBusy = False
        Exit Function
    End If
    QCAA_Say "The QCAA Word Count Tool is already running." & vbCrLf & vbCrLf & _
             "Please wait for the current operation to finish, then try " & actionName & " again.", _
             vbInformation, "QCAA Word Count Tool"
    QCAA_OperationBusy = True
End Function

' ============================================================
' PUBLIC MACRO
' ============================================================

Public Sub QCAA_Word_Count_Tool()
    QCAA_Run ""
End Sub

' Shared entry point: "1".."4" runs that output without the input box,
' "" shows the prompt. Used by the ribbon button and the test harness.
Public Sub QCAA_Run(ByVal presetChoice As String)
    Dim doc As Document
    Dim qcaaCount As Long
    Dim standardCount As Long
    Dim difference As Long
    Dim worstCase As Long
    Dim statedCount As Long
    Dim statedPhrase As String
    Dim pageCount As Long
    Dim msg As String
    Dim choice As Variant
    Dim prompt As String
    Dim errNumber As Long
    Dim errDescription As String
    On Error GoTo ErrorHandler
    If Application.Documents.Count = 0 Then
        QCAA_Say "Open the document you want to count, then run the tool again.", _
                 vbInformation, "QCAA Word Count Tool"
        Exit Sub
    End If
    On Error Resume Next
    Set doc = ActiveDocument
    Err.Clear
    On Error GoTo ErrorHandler
    If doc Is Nothing Then
        QCAA_Say "Click into the document you want to count, then run the tool again.", _
                 vbInformation, "QCAA Word Count Tool"
        Exit Sub
    End If
    If QCAA_OperationBusy("counting") Then Exit Sub
    QCAA_BeginOperation
    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    Application.StatusBar = "QCAA Word Count Tool: building exclusion ranges..."
    QCAA_BuildExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: counting included words, including text boxes..."
    qcaaCount = QCAA_CountIncludedWords(doc)
    ' Word's own count is only a reference figure. On a document Word refuses
    ' to measure (protected or damaged), report the QCAA count rather than
    ' stopping with an error.
    standardCount = -1
    On Error Resume Next
    standardCount = doc.ComputeStatistics(wdStatisticWords, True)
    If Err.Number <> 0 Then
        standardCount = -1
        Err.Clear
    End If
    On Error GoTo ErrorHandler
    difference = standardCount - qcaaCount
    worstCase = qcaaCount + QCAA_JudgementWords
    ' QCAA counts only pages used as evidence: title, contents, abstract,
    ' bibliography, appendixes and blank pages are excluded. Word's raw page
    ' total is shown beside it for transparency.
    pageCount = -1
    On Error Resume Next
    pageCount = doc.ComputeStatistics(wdStatisticPages, True)
    If Err.Number <> 0 Then
        pageCount = -1
        Err.Clear
    End If
    On Error GoTo ErrorHandler
    pageCount = QCAA_EvidencePageCount(doc, pageCount)
    ' A student often types "Word count: 796" on the title page. Compare the
    ' detected count with it so a mismatch is visible straight away.
    statedCount = QCAA_FindStatedWordCount(doc, statedPhrase)
    Application.StatusBar = False
    Application.ScreenUpdating = True
    msg = QCAA_CountMessage(qcaaCount, standardCount, worstCase, statedCount, statedPhrase, pageCount)
    QCAA_Say msg, vbInformation, "QCAA Word Count Tool"
    prompt = "Optional: choose an output to generate." & vbCrLf & vbCrLf & _
             "Press Cancel or leave blank for count only / no output." & vbCrLf & vbCrLf & _
             "1 = Highlighted exclusion copy" & vbCrLf & _
             "2 = Deleted-exclusions copy with log" & vbCrLf & _
             "3 = Combined copy: deleted-log version followed by highlighted version" & vbCrLf & _
             "4 = Excess-word highlight copy only" & vbCrLf & vbCrLf & _
             "Enter 1, 2, 3 or 4."
    If presetChoice <> "" Then
        QCAA_ExecuteOutput presetChoice, doc, qcaaCount, True
        GoTo CleanExit
    End If
    choice = InputBox(prompt, "QCAA Word Count Tool")
    QCAA_ExecuteOutput Trim$(CStr(choice)), doc, qcaaCount, True
CleanExit:
    Application.StatusBar = False
    Application.ScreenUpdating = True
    QCAA_EndOperation
    Exit Sub
ErrorHandler:
    ' QCAA_EndOperation clears Err, so capture the real error before it runs.
    errNumber = Err.Number
    errDescription = Err.Description
    Application.StatusBar = False
    Application.ScreenUpdating = True
    QCAA_EndOperation
    ' ATTRIBUTION LINE 2 of 2 - the same credit, shown if the tool fails.
    QCAA_Say "QCAA Word Count Tool stopped unexpectedly." & vbCrLf & vbCrLf & _
           "Error " & errNumber & ": " & errDescription & vbCrLf & vbCrLf & _
           "Made by Edward Carroll and DeepSeek AI", _
           vbExclamation, "QCAA Word Count Tool"
End Sub

Public Function QCAA_CountMessage(ByVal qcaaCount As Long, ByVal standardCount As Long, _
                                   ByVal worstCase As Long, ByVal statedCount As Long, _
                                   ByVal statedPhrase As String, _
                                   Optional ByVal pageCount As Long = -1) As String
    ' Everything the first popup says. Kept in one function so the wording can
    ' be read back by the test harness without opening a modal message box.
    Dim msg As String
    Dim difference As Long
    difference = standardCount - qcaaCount
    msg = "QCAA-adjusted word count: " & qcaaCount & vbCrLf
    If statedCount > 0 Then
        msg = msg & "Count written in the document (" & statedPhrase & "): " & statedCount
        If statedCount = qcaaCount Then
            msg = msg & " - matches" & vbCrLf
        Else
            msg = msg & " - off by " & Abs(statedCount - qcaaCount)
            If statedCount > qcaaCount Then
                msg = msg & " (the document states more than was detected)" & vbCrLf
            Else
                msg = msg & " (the document states fewer than was detected)" & vbCrLf
            End If
        End If
    End If
    If standardCount >= 0 Then
        msg = msg & "Standard Word count (includes text boxes and notes): " & standardCount & vbCrLf
    Else
        msg = msg & "Standard Word count: not available for this document" & vbCrLf
    End If
    msg = msg & _
          "Worst case (also counts captions, data tables and web links): " & worstCase & vbCrLf & _
          "Included: body " & QCAA_BodyWords & " | tables " & QCAA_TableWords & " | notes " & QCAA_NoteWordsCount & " | text boxes " & QCAA_TextBoxWordsCount & vbCrLf & _
          "Excluded words: sections/captions/links " & QCAA_ExclMajorWords & " | equation/ordinal tokens " & QCAA_ExclNumberWords & " | citations " & QCAA_ExclCitationWords & vbCrLf
    If pageCount >= 0 Then
        msg = msg & "Pages (QCAA evidence, excluding title/contents/abstract/references/appendices/blank): " & pageCount & vbCrLf
    Else
        msg = msg & "Pages: not available for this document" & vbCrLf
    End If
    If standardCount >= 0 Then
        msg = msg & "Difference: " & difference & vbCrLf
    End If
    msg = msg & vbCrLf & _
          "Excluded from adjusted count:" & vbCrLf & _
          "- numbers, decimals, inequalities, ranges and scientific notation-style values" & vbCrLf & _
          "- mathematical operators, Greek-letter symbols and symbol-only items" & vbCrLf & _
          "- equation objects" & vbCrLf & _
          "- table and figure captions" & vbCrLf & _
          "- data and calculation tables (50% or more cells are mostly numbers)" & vbCrLf & _
          "- live Word citation fields" & vbCrLf & _
          "- table of contents paragraphs" & vbCrLf & _
          "- typed in-text citations such as (Smith, 2020)" & vbCrLf & _
          "- web links and email addresses" & vbCrLf & _
          "- abstract, reference list and bibliography sections" & vbCrLf & _
          "- appendices" & vbCrLf & _
          "- title pages (a page break at the top, or a short block of Word count / Date / Prepared by / Name lines)" & vbCrLf & _
          "- headers, footers and page numbers" & vbCrLf & vbCrLf & _
          "Included: headings, body text, table text that is not raw data, footnotes, endnotes and body text boxes." & vbCrLf & _
          "Use output option 1 to check borderline cases before relying on the count."
    If qcaaCount = 0 And standardCount > 0 Then
        msg = msg & vbCrLf & vbCrLf & _
              "Warning: every word in this document was excluded, which almost always means a rule" & vbCrLf & _
              "matched more than it should. Run output option 1 and check the highlighting before" & vbCrLf & _
              "reporting this count."
    End If
    ' ATTRIBUTION LINE 1 of 2 - change the wording here if you want it to say
    ' something else.
    msg = msg & vbCrLf & vbCrLf & "Made by Edward Carroll and DeepSeek AI"
    QCAA_CountMessage = msg
End Function

Public Sub QCAA_ExecuteOutput(ByVal choice As String, ByVal doc As Document, ByVal qcaaCount As Long, _
                              Optional ByVal reuseRanges As Boolean = False)
    choice = Trim$(choice)
    If choice = "" Then Exit Sub
    Select Case choice
        Case "1"
            QCAA_CreateHighlightedCopy doc, qcaaCount, reuseRanges
        Case "2"
            QCAA_CreateDeletedCopyWithLog doc, qcaaCount, True, reuseRanges
        Case "3"
            QCAA_CreateCombinedCopy doc, qcaaCount
        Case "4"
            QCAA_WordLimit = QCAA_AskWordLimit()
            QCAA_CreateExcessWordCopy doc, qcaaCount, reuseRanges
        Case Else
            QCAA_Say "No output was generated. Please run the macro again and enter 1, 2, 3 or 4, or press Cancel for count only.", _
                    vbExclamation, "QCAA Word Count Tool"
    End Select
End Sub

Public Sub QCAA_Say(ByVal text As String, ByVal buttons As Long, ByVal title As String)
    If QCAA_Silent Then Exit Sub
    MsgBox text, buttons, title
End Sub

Public Sub QCAA_CreateHighlightedCopy(ByVal originalDoc As Document, ByVal originalQcaaCount As Long, _
                                      Optional ByVal reuseRanges As Boolean = False)
    Dim copyDoc As Document
    Dim rangeCount As Long
    Dim citationFieldCount As Long
    Dim noteMarkCount As Long
    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    Application.StatusBar = "QCAA Word Count Tool: creating highlighted copy..."
    Set copyDoc = QCAA_PrepareHighlightedCopy(originalDoc, reuseRanges, rangeCount, _
                                              citationFieldCount, noteMarkCount)
    If copyDoc Is Nothing Then Exit Sub
    copyDoc.Activate
    Application.StatusBar = False
    Application.ScreenUpdating = True
    QCAA_Say "Highlighted exclusion copy created as a new unsaved document." & vbCrLf & vbCrLf & _
           "Original QCAA-adjusted count: " & originalQcaaCount & vbCrLf & _
           "Merged exclusion ranges highlighted: " & rangeCount & vbCrLf & _
           "Live citation fields highlighted directly: " & citationFieldCount & vbCrLf & _
           "Footnote and endnote exclusions highlighted: " & noteMarkCount, _
           vbInformation, "QCAA Word Count Tool"
    Exit Sub
ErrorHandler:
    Dim errorNumber As Long
    Dim errorText As String
    errorNumber = Err.Number
    errorText = Err.Description
    On Error Resume Next
    If Not copyDoc Is Nothing Then copyDoc.Close wdDoNotSaveChanges
    Application.StatusBar = False
    Application.ScreenUpdating = True
    On Error GoTo 0
    QCAA_Say "Could not create the highlighted copy." & vbCrLf & vbCrLf & _
           "Error " & errorNumber & ": " & errorText, _
           vbExclamation, "QCAA Word Count Tool"
End Sub

Private Function QCAA_CanReuseRanges(ByVal copyDoc As Document, _
                                     ByVal originalDoc As Document, _
                                     ByVal reuseRanges As Boolean) As Boolean
    ' A formatted copy preserves every character offset of the original, but
    ' Word can append one final paragraph mark, so its Content.End is either
    ' equal or one greater. The old equality-only test never matched, which
    ' meant every output copy silently rebuilt the exclusion list.
    Dim originalEnd As Long
    Dim copyEnd As Long
    If Not reuseRanges Then Exit Function
    If QCAARangeCount = 0 Then Exit Function
    originalEnd = originalDoc.Content.End
    copyEnd = copyDoc.Content.End
    If QCAA_RangesDocEnd <> originalEnd Then Exit Function
    If copyEnd = originalEnd Or copyEnd = originalEnd + 1 Then
        QCAA_CanReuseRanges = True
    End If
End Function

Private Function QCAA_PrepareHighlightedCopy(ByVal originalDoc As Document, _
                                             ByVal reuseRanges As Boolean, _
                                             ByRef rangeCount As Long, _
                                             ByRef citationFieldCount As Long, _
                                             ByRef noteMarkCount As Long) As Document
    ' Builds the highlighted copy without announcing it, so the combined output
    ' can prepare it first and reuse the original exclusion ranges. Returns
    ' Nothing on failure, after closing any partial copy.
    Dim tempDoc As Document
    On Error GoTo Failed
    Set tempDoc = QCAA_MakeFormattedCopy(originalDoc)
    QCAA_InvalidateParagraphCache
    QCAA_ClearExistingHighlighting tempDoc
    tempDoc.Activate
    If Not QCAA_CanReuseRanges(tempDoc, originalDoc, reuseRanges) Then
        QCAA_BuildExclusions tempDoc
    End If
    rangeCount = QCAARangeCount
    QCAA_ApplyExclusionHighlights tempDoc
    citationFieldCount = QCAA_HighlightCitationFieldsDirectly(tempDoc)
    QCAA_HighlightHeadersAndFooters tempDoc
    noteMarkCount = QCAA_HighlightNoteExclusions(tempDoc)
    QCAA_InsertHighlightLegend tempDoc, rangeCount, citationFieldCount
    Set QCAA_PrepareHighlightedCopy = tempDoc
    Exit Function
Failed:
    Dim errorNumber As Long
    Dim errorText As String
    errorNumber = Err.Number
    errorText = Err.Description
    On Error Resume Next
    If Not tempDoc Is Nothing Then tempDoc.Close wdDoNotSaveChanges
    Set QCAA_PrepareHighlightedCopy = Nothing
    On Error GoTo 0
    Err.Raise errorNumber, , errorText
End Function

Public Sub QCAA_ApplyExclusionHighlights(ByVal doc As Document)
    Dim i As Long
    Dim rng As Range
    Dim colour As WdColorIndex
    If QCAARangeCount = 0 Then Exit Sub
    For i = 1 To QCAARangeCount
        If i Mod 500 = 0 Then
            Application.StatusBar = "QCAA Word Count Tool: highlighting exclusion range " & i & " of " & QCAARangeCount & "..."
            DoEvents
        End If
        If QCAARanges(i).category <> "CitationField" Then
            If QCAARanges(i).category = "NumberSymbol" Then
                If QCAA_RangeIsInsideWord(doc, QCAARanges(i).startPos, QCAARanges(i).endPos) Then GoTo NextRange
                colour = wdTurquoise
            Else
                colour = wdYellow
            End If
            On Error Resume Next
            Set rng = doc.Range(QCAARanges(i).startPos, QCAARanges(i).endPos)
            rng.HighlightColorIndex = colour
            Err.Clear
            On Error GoTo 0
        End If
NextRange:
    Next i
End Sub

Public Sub QCAA_HighlightHeadersAndFooters(ByVal doc As Document)
    Dim sec As Section
    Dim hf As HeaderFooter
    On Error Resume Next
    For Each sec In doc.Sections
        For Each hf In sec.Headers
            If hf.Exists Then hf.Range.HighlightColorIndex = wdPink
            Err.Clear
        Next hf
        For Each hf In sec.Footers
            If hf.Exists Then hf.Range.HighlightColorIndex = wdPink
            Err.Clear
        Next hf
    Next sec
    On Error GoTo 0
End Sub

Public Sub QCAA_InsertHighlightLegend(ByVal doc As Document, ByVal rangeCount As Long, ByVal citationFieldCount As Long)
    Dim intro As String
    intro = "Highlighted exclusion copy" & vbCrLf & _
            "Yellow = citations, equations, captions, contents, abstract, references, bibliography, appendices or data tables" & vbCrLf & _
            "Turquoise = excluded numbers and symbols, including equation variables (x2, pr2, R^2) and ordinal suffixes" & vbCrLf & _
            "Pink = excluded headers and footers" & vbCrLf & _
            "Footnotes and endnotes: bibliographic notes, citations and links are highlighted in yellow" & vbCrLf & _
            "Live Word citation fields are highlighted directly to avoid shifted highlighting." & vbCrLf & _
            "Inline number/symbol detection skips paragraphs containing live Word fields to avoid random highlights." & vbCrLf & _
            "Merged exclusion ranges highlighted: " & rangeCount & vbCrLf & _
            "Live citation fields highlighted directly: " & citationFieldCount & vbCrLf & _
            String(70, "-") & vbCrLf & vbCrLf
    On Error Resume Next
    doc.Range(0, 0).InsertBefore intro
    Err.Clear
    On Error GoTo 0
End Sub

Public Function QCAA_CreateDeletedCopyWithLog(ByVal originalDoc As Document, _
                                               ByVal originalQcaaCount As Long, _
                                               ByVal showMessage As Boolean, _
                                               Optional ByVal reuseRanges As Boolean = False) As Document
    Dim copyDoc As Document
    Dim logStart As Long
    Dim cleanCount As Long
    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    Application.StatusBar = "QCAA Word Count Tool: creating deleted-exclusions copy..."
    Set copyDoc = QCAA_MakeFormattedCopy(originalDoc)
    QCAA_InvalidateParagraphCache
    QCAA_ClearExistingHighlighting copyDoc
    copyDoc.Activate
    ' The count already built these ranges on the original. A formatted copy
    ' preserves every character offset, so rebuild only when the lengths differ.
    If Not QCAA_CanReuseRanges(copyDoc, originalDoc, reuseRanges) Then
        QCAA_BuildExclusions copyDoc
    End If
    logStart = QCAA_CreateDeletionLogPage(copyDoc)
    QCAA_CopyDeletedRangesToLog copyDoc, logStart
    QCAA_CopyHeadersFootersToLog copyDoc
    QCAA_DeleteExcludedRanges copyDoc, logStart
    QCAA_ClearHeadersAndFooters copyDoc
    QCAA_TidyDocumentSpacingBefore copyDoc, logStart
    If copyDoc.Bookmarks.Exists(QCAA_LOG_BOOKMARK) Then
        logStart = copyDoc.Bookmarks(QCAA_LOG_BOOKMARK).Start
    End If
    QCAA_BuildExclusions copyDoc
    cleanCount = QCAA_CountIncludedWordsBeforePosition(copyDoc, logStart)
    copyDoc.Activate
    Application.StatusBar = False
    Application.ScreenUpdating = True
    If showMessage Then
        QCAA_Say "Deleted-exclusions copy created as a new unsaved document." & vbCrLf & vbCrLf & _
               "Original QCAA-adjusted count: " & originalQcaaCount & vbCrLf & _
               "Approximate cleaned main response count: " & cleanCount & vbCrLf & vbCrLf & _
               "The log page is for checking and should not be included in a normal Word count.", _
               vbInformation, "QCAA Word Count Tool"
    End If
    Set QCAA_CreateDeletedCopyWithLog = copyDoc
    Exit Function
ErrorHandler:
    Dim errorNumber As Long
    Dim errorText As String
    errorNumber = Err.Number
    errorText = Err.Description
    On Error Resume Next
    If Not copyDoc Is Nothing Then copyDoc.Close wdDoNotSaveChanges
    Application.StatusBar = False
    Application.ScreenUpdating = True
    On Error GoTo 0
    QCAA_Say "Could not create the deleted-exclusions copy." & vbCrLf & vbCrLf & _
           "Error " & errorNumber & ": " & errorText, _
           vbExclamation, "QCAA Word Count Tool"
    Set QCAA_CreateDeletedCopyWithLog = Nothing
End Function

Public Function QCAA_CreateDeletionLogPage(ByVal doc As Document) As Long
    Dim endRng As Range
    Dim startPos As Long
    Dim bmRng As Range
    ' Inserting at the very end fails, or lands inside the last cell, when the
    ' document finishes with a table, so make sure there is a paragraph after
    ' the content first.
    On Error Resume Next
    If doc.Tables.Count > 0 Then
        If doc.Tables(doc.Tables.Count).Range.End >= doc.Content.End - 1 Then
            doc.Content.InsertParagraphAfter
        End If
    End If
    Err.Clear
    Set endRng = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
    startPos = endRng.Start
    If doc.Bookmarks.Exists(QCAA_LOG_BOOKMARK) Then
        doc.Bookmarks(QCAA_LOG_BOOKMARK).Delete
    End If
    Set bmRng = doc.Range(startPos, startPos)
    doc.Bookmarks.Add Name:=QCAA_LOG_BOOKMARK, Range:=bmRng
    endRng.InsertBreak Type:=wdPageBreak
    endRng.Collapse wdCollapseEnd
    endRng.InsertAfter "Deleted-exclusions version" & vbCrLf & _
                       "Excluded material removed from main response" & vbCrLf & _
                       "Major excluded ranges are copied below. Inline numbers and symbols are removed but not individually logged to reduce processing load." & vbCrLf & _
                       String(70, "-") & vbCrLf & vbCrLf
    QCAA_CreateDeletionLogPage = startPos
End Function

Public Sub QCAA_CopyDeletedRangesToLog(ByVal doc As Document, ByVal logStart As Long)
    Dim i As Long
    Dim src As Range
    Dim dest As Range
    Dim startPos As Long
    Dim endPos As Long
    Dim inlineCount As Long
    If QCAARangeCount = 0 Then Exit Sub
    inlineCount = 0
    For i = 1 To QCAARangeCount
        If i Mod 500 = 0 Then
            Application.StatusBar = "QCAA Word Count Tool: copying exclusion log range " & i & " of " & QCAARangeCount & "..."
            DoEvents
        End If
        If QCAARanges(i).category = "NumberSymbol" Then
            inlineCount = inlineCount + 1
        Else
            startPos = QCAARanges(i).startPos
            endPos = QCAARanges(i).endPos
            If endPos > logStart Then endPos = logStart
            If endPos > startPos Then
                Set src = doc.Range(startPos, endPos)
                Set dest = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
                dest.InsertAfter "[" & QCAARanges(i).reason & "]" & vbCrLf
                dest.Collapse wdCollapseEnd
                Set dest = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
                dest.FormattedText = src.FormattedText
                dest.Collapse wdCollapseEnd
                Set dest = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
                dest.InsertAfter vbCrLf & String(40, "-") & vbCrLf
            End If
        End If
    Next i
    If inlineCount > 0 Then
        Set dest = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
        dest.InsertAfter "[Inline number/symbol exclusions]" & vbCrLf & _
                         inlineCount & " merged inline number/symbol ranges were removed from the main response but not individually copied to this log." & vbCrLf & _
                         String(40, "-") & vbCrLf
    End If
End Sub

Public Sub QCAA_DeleteExcludedRanges(ByVal doc As Document, ByVal logStart As Long)
    Dim i As Long
    Dim rng As Range
    Dim startPos As Long
    Dim endPos As Long
    If QCAARangeCount = 0 Then Exit Sub
    For i = QCAARangeCount To 1 Step -1
        If i Mod 500 = 0 Then
            Application.StatusBar = "QCAA Word Count Tool: deleting exclusion range " & i & "..."
            DoEvents
        End If
        startPos = QCAARanges(i).startPos
        endPos = QCAARanges(i).endPos
        If endPos > logStart Then endPos = logStart
        If endPos > startPos Then
            If QCAARanges(i).category <> "NumberSymbol" Or Not QCAA_RangeIsInsideWord(doc, startPos, endPos) Then
                On Error Resume Next
                Set rng = doc.Range(startPos, endPos)
                rng.Delete
                Err.Clear
                On Error GoTo 0
            End If
        End If
    Next i
End Sub

Public Sub QCAA_CopyHeadersFootersToLog(ByVal doc As Document)
    Dim sec As Section
    Dim hf As HeaderFooter
    Dim dest As Range
    On Error Resume Next
    For Each sec In doc.Sections
        For Each hf In sec.Headers
            If hf.Exists Then
                If Len(Trim$(hf.Range.text)) > 2 Then
                    Set dest = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
                    dest.InsertAfter "[Header/footer material]" & vbCrLf
                    dest.Collapse wdCollapseEnd
                    dest.FormattedText = hf.Range.FormattedText
                    dest.Collapse wdCollapseEnd
                    dest.InsertAfter vbCrLf & String(40, "-") & vbCrLf
                End If
            End If
            Err.Clear
        Next hf
        For Each hf In sec.Footers
            If hf.Exists Then
                If Len(Trim$(hf.Range.text)) > 2 Then
                    Set dest = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
                    dest.InsertAfter "[Header/footer material]" & vbCrLf
                    dest.Collapse wdCollapseEnd
                    dest.FormattedText = hf.Range.FormattedText
                    dest.Collapse wdCollapseEnd
                    dest.InsertAfter vbCrLf & String(40, "-") & vbCrLf
                End If
            End If
            Err.Clear
        Next hf
    Next sec
    On Error GoTo 0
End Sub

Public Sub QCAA_ClearHeadersAndFooters(ByVal doc As Document)
    Dim sec As Section
    Dim hf As HeaderFooter
    On Error Resume Next
    For Each sec In doc.Sections
        For Each hf In sec.Headers
            If hf.Exists Then
                hf.LinkToPrevious = False
                hf.Range.Delete
            End If
            Err.Clear
        Next hf
        For Each hf In sec.Footers
            If hf.Exists Then
                hf.LinkToPrevious = False
                hf.Range.Delete
            End If
            Err.Clear
        Next hf
    Next sec
    On Error GoTo 0
End Sub

Public Sub QCAA_TidyDocumentSpacingBefore(ByVal doc As Document, ByVal stopPos As Long)
    Dim rng As Range
    If stopPos <= 1 Then Exit Sub
    Set rng = doc.Range(0, stopPos)
    On Error Resume Next
    With rng.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .text = " {2,}"
        .Replacement.text = " "
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = True
        .Execute Replace:=wdReplaceAll
    End With
    Set rng = doc.Range(0, stopPos)
    With rng.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .text = " ^13"
        .Replacement.text = "^13"
        .Forward = True
        .Wrap = wdFindStop
        .MatchWildcards = False
        .Execute Replace:=wdReplaceAll
    End With
    On Error GoTo 0
End Sub

Public Sub QCAA_CreateCombinedCopy(ByVal originalDoc As Document, ByVal originalQcaaCount As Long)
    Dim outputDoc As Document
    Dim tempDoc As Document
    Dim rangeCount As Long
    Dim citationFieldCount As Long
    Dim noteMarkCount As Long
    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    ' Prepare the highlighted copy first so it can reuse the ranges the count
    ' already built on the original. The deleted copy is made afterwards and
    ' also reuses them, so a combined output needs one exclusion build, not two.
    Application.StatusBar = "QCAA Word Count Tool: preparing highlighted copy..."
    Set tempDoc = QCAA_PrepareHighlightedCopy(originalDoc, True, rangeCount, _
                                              citationFieldCount, noteMarkCount)
    If tempDoc Is Nothing Then Exit Sub
    Set outputDoc = QCAA_CreateDeletedCopyWithLog(originalDoc, originalQcaaCount, False, True)
    If outputDoc Is Nothing Then
        On Error Resume Next
        tempDoc.Close wdDoNotSaveChanges
        On Error GoTo 0
        Exit Sub
    End If
    Application.StatusBar = "QCAA Word Count Tool: appending highlighted copy..."
    QCAA_AppendHighlightedSection outputDoc, tempDoc
    outputDoc.Activate
    Application.StatusBar = False
    Application.ScreenUpdating = True
    QCAA_Say "Combined copy created as a new unsaved document." & vbCrLf & vbCrLf & _
           "Section 1 contains the deleted-exclusions version and log." & vbCrLf & _
           "Section 2 contains the highlighted-exclusion version.", _
           vbInformation, "QCAA Word Count Tool"
    Exit Sub
ErrorHandler:
    Dim errorNumber As Long
    Dim errorText As String
    errorNumber = Err.Number
    errorText = Err.Description
    On Error Resume Next
    If Not tempDoc Is Nothing Then tempDoc.Close wdDoNotSaveChanges
    Application.StatusBar = False
    Application.ScreenUpdating = True
    On Error GoTo 0
    QCAA_Say "Could not create the combined copy." & vbCrLf & vbCrLf & _
           "Error " & errorNumber & ": " & errorText, _
           vbExclamation, "QCAA Word Count Tool"
End Sub

Public Sub QCAA_AppendHighlightedSection(ByVal outputDoc As Document, ByVal tempDoc As Document)
    ' Appends an already highlighted copy as section 2. The caller owns tempDoc
    ' and closes it; this procedure never builds a second copy.
    Dim dest As Range
    On Error GoTo CleanFail
    outputDoc.Activate
    Set dest = outputDoc.Range(outputDoc.Content.End - 1, outputDoc.Content.End - 1)
    dest.InsertBreak Type:=wdSectionBreakNextPage
    dest.Collapse wdCollapseEnd
    Set dest = outputDoc.Range(outputDoc.Content.End - 1, outputDoc.Content.End - 1)
    dest.InsertAfter "SECTION 2 - Highlighted-exclusion version" & vbCrLf & _
                     "The following copy shows excluded material using highlighting." & vbCrLf & _
                     String(70, "-") & vbCrLf & vbCrLf
    dest.Collapse wdCollapseEnd
    Set dest = outputDoc.Range(outputDoc.Content.End - 1, outputDoc.Content.End - 1)
    dest.FormattedText = tempDoc.Range.FormattedText
    ' FormattedText copies body content only: header/footer highlighting and
    ' page setup from the highlighted copy would otherwise be lost.
    QCAA_CopyHeadersToLastSections tempDoc, outputDoc
    outputDoc.Activate
    tempDoc.Close SaveChanges:=wdDoNotSaveChanges
    Exit Sub
CleanFail:
    On Error Resume Next
    If Not tempDoc Is Nothing Then tempDoc.Close SaveChanges:=wdDoNotSaveChanges
    outputDoc.Activate
    On Error GoTo 0
End Sub

Public Sub QCAA_CreateExcessWordCopy(ByVal originalDoc As Document, ByVal originalQcaaCount As Long, _
                                     Optional ByVal reuseRanges As Boolean = False)
    Dim copyDoc As Document
    Dim overLimitCount As Long
    On Error GoTo ErrorHandler
    Application.ScreenUpdating = False
    Application.StatusBar = "QCAA Word Count Tool: creating excess-word copy..."
    Set copyDoc = QCAA_MakeFormattedCopy(originalDoc)
    QCAA_InvalidateParagraphCache
    QCAA_ClearExistingHighlighting copyDoc
    copyDoc.Activate
    If Not QCAA_CanReuseRanges(copyDoc, originalDoc, reuseRanges) Then
        QCAA_BuildExclusions copyDoc
    End If
    overLimitCount = 0
    If originalQcaaCount > QCAA_WordLimit Then
        overLimitCount = QCAA_HighlightIncludedWordsAfterLimit(copyDoc, QCAA_WordLimit)
    End If
    copyDoc.Activate
    Application.StatusBar = False
    Application.ScreenUpdating = True
    QCAA_Say "Excess-word highlight copy created as a new unsaved document." & vbCrLf & vbCrLf & _
           "Original QCAA-adjusted count: " & originalQcaaCount & vbCrLf & _
           "Word limit used: " & QCAA_WordLimit & vbCrLf & _
           "Included words after the limit highlighted: " & overLimitCount, _
           vbInformation, "QCAA Word Count Tool"
    Exit Sub
ErrorHandler:
    Dim errorNumber As Long
    Dim errorText As String
    errorNumber = Err.Number
    errorText = Err.Description
    On Error Resume Next
    If Not copyDoc Is Nothing Then copyDoc.Close wdDoNotSaveChanges
    Application.StatusBar = False
    Application.ScreenUpdating = True
    On Error GoTo 0
    QCAA_Say "Could not create the excess-word copy." & vbCrLf & vbCrLf & _
           "Error " & errorNumber & ": " & errorText, _
           vbExclamation, "QCAA Word Count Tool"
End Sub

Public Function QCAA_HighlightIncludedWordsAfterLimit(ByVal doc As Document, ByVal wordLimit As Long) As Long
    Dim mainStory As Range
    Dim para As Paragraph
    Dim paraText As String
    Dim regex As Object
    Dim matches As Object
    Dim m As Object
    Dim tokenStart As Long
    Dim tokenEnd As Long
    Dim includedCount As Long
    Dim highlightedCount As Long
    Dim rng As Range
    Dim paraCounter As Long
    Dim equationHeavy As Boolean
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    Set regex = QCAA_Regex(QCAA_WordPattern)
    includedCount = 0
    highlightedCount = 0
    paraCounter = 0
    For Each para In mainStory.Paragraphs
        paraCounter = paraCounter + 1
        If paraCounter Mod 100 = 0 Then
            Application.StatusBar = "QCAA Word Count Tool: highlighting excess words in paragraph " & paraCounter & "..."
            DoEvents
        End If
        paraText = QCAA_CountText(QCAA_ParaRaw(para))
        Set matches = regex.Execute(paraText)
        If matches.count > 0 Then
            equationHeavy = QCAA_ParagraphIsEquationHeavy(paraText)
            For Each m In matches
                tokenStart = para.Range.Start + m.FirstIndex
                tokenEnd = tokenStart + m.Length
                If Not QCAA_IsRangeOverlappingExcluded(tokenStart, tokenEnd) Then
                    ' Same per-token rules as the headline count: equation
                    ' variables, ordinals and single-letter variables do not
                    ' consume budget, so the green highlight starts where the
                    ' count says it starts.
                    If QCAA_TokenIsCounted(paraText, m.FirstIndex, m.Value, equationHeavy) Then
                        includedCount = includedCount + 1
                        If includedCount > wordLimit Then
                            Set rng = doc.Range(tokenStart, tokenEnd)
                            rng.HighlightColorIndex = wdBrightGreen
                            highlightedCount = highlightedCount + 1
                        End If
                    End If
                End If
            Next m
        End If
    Next para
    highlightedCount = highlightedCount + QCAA_HighlightTextBoxWordsAfterLimit(doc, wordLimit, includedCount)
    ' The headline count includes footnotes and endnotes, so the excess copy
    ' must consume them too or it highlights nothing when the notes alone push
    ' a response over the limit.
    highlightedCount = highlightedCount + QCAA_HighlightNoteWordsAfterLimit(doc, wordLimit, includedCount)
    QCAA_HighlightIncludedWordsAfterLimit = highlightedCount
End Function

Public Function QCAA_HighlightNoteWordsAfterLimit(ByVal doc As Document, ByVal wordLimit As Long, ByRef includedCount As Long) As Long
    ' Mirrors QCAA_CountStoryWords: skips struck, hidden and bibliographic
    ' notes, and skips citation and link text inside the notes it counts.
    Dim storyTypes As Variant
    Dim s As Long
    Dim storyRng As Range
    Dim textRng As Range
    Dim para As Paragraph
    Dim paraText As String
    Dim words As Object
    Dim cites As Object
    Dim links As Object
    Dim wordMatches As Object
    Dim citeMatches As Object
    Dim linkMatches As Object
    Dim m As Object
    Dim skipped As Boolean
    Dim rng As Range
    Dim highlighted As Long
    Dim tokenStart As Long
    Dim tokenEnd As Long
    Dim strikeStarts() As Long
    Dim strikeEnds() As Long
    Dim strikeCount As Long
    Dim hiddenStarts() As Long
    Dim hiddenEnds() As Long
    Dim hiddenCount As Long
    ' Build the list from the note counts. Relying on StoryRanges(wdEndnotesStory)
    ' being Nothing can process a phantom story when the document has only
    ' footnotes, which double-counted note words in the excess copy.
    If doc.Footnotes.Count > 0 And doc.Endnotes.Count > 0 Then
        storyTypes = Array(wdFootnotesStory, wdEndnotesStory)
    ElseIf doc.Footnotes.Count > 0 Then
        storyTypes = Array(wdFootnotesStory)
    ElseIf doc.Endnotes.Count > 0 Then
        storyTypes = Array(wdEndnotesStory)
    Else
        Exit Function
    End If
    Set words = QCAA_Regex(QCAA_WordPattern)
    Set cites = QCAA_RegexCase(QCAA_CitationPatternCombined())
    Set links = QCAA_Regex("(https?://|www\.)[^\s<>]+")
    On Error Resume Next
    For s = LBound(storyTypes) To UBound(storyTypes)
        Set storyRng = doc.StoryRanges(storyTypes(s))
        Set textRng = storyRng
        Do While Not textRng Is Nothing
            For Each para In textRng.Paragraphs
                Err.Clear
                skipped = (para.Range.Font.StrikeThrough = True) Or (para.Range.Font.Hidden = True)
                paraText = QCAA_CountText(para.Range.text)
                If Len(paraText) > 0 And Not skipped Then
                    ' A story-level Find does not always reach footnote text.
                    QCAA_CollectFormatSpans para.Range, strikeStarts, strikeEnds, strikeCount, _
                                            hiddenStarts, hiddenEnds, hiddenCount
                    If Not QCAA_NoteLooksBibliographic(paraText) Then
                        Set wordMatches = words.Execute(paraText)
                        If wordMatches.count > 0 Then
                            Set citeMatches = cites.Execute(paraText)
                            Set linkMatches = links.Execute(paraText)
                            For Each m In wordMatches
                                tokenStart = para.Range.Start + m.FirstIndex
                                tokenEnd = tokenStart + m.Length
                                If QCAA_NoteTokenIsCounted(m.FirstIndex, m.Length, tokenStart, tokenEnd, _
                                                           citeMatches, linkMatches, _
                                                           strikeStarts, strikeEnds, strikeCount, _
                                                           hiddenStarts, hiddenEnds, hiddenCount) Then
                                    includedCount = includedCount + 1
                                    If includedCount > wordLimit Then
                                        Set rng = para.Range.Duplicate
                                        rng.SetRange tokenStart, tokenEnd
                                        rng.HighlightColorIndex = wdBrightGreen
                                        highlighted = highlighted + 1
                                    End If
                                End If
                            Next m
                        End If
                    End If
                End If
                Err.Clear
            Next para
            Set textRng = textRng.NextStoryRange
        Loop
    Next s
    On Error GoTo 0
    QCAA_HighlightNoteWordsAfterLimit = highlighted
End Function

Public Function QCAA_HighlightTextBoxWordsAfterLimit(ByVal doc As Document, ByVal wordLimit As Long, ByRef includedCount As Long) As Long
    ' Walks body text boxes only, exactly like QCAA_CountTextBoxWords. The old
    ' version walked every text-frame story, which includes header and footer
    ' banners that the count never includes, so the highlight positions
    ' drifted away from the counted words.
    Dim shp As Shape
    Dim i As Long
    Dim highlightedCount As Long
    On Error Resume Next
    If doc.Shapes.Count = 0 Then
        If Err.Number = 0 Then
            On Error GoTo 0
            Exit Function
        End If
    End If
    Err.Clear
    On Error Resume Next
    For i = 1 To doc.Shapes.Count
        Err.Clear
        Set shp = doc.Shapes(i)
        If Err.Number = 0 Then
            If shp.TextFrame.HasText Then
                highlightedCount = highlightedCount + QCAA_HighlightTextRunAfterLimit(shp.TextFrame.TextRange, wordLimit, includedCount)
            End If
            If shp.Type = msoGroup Then
                highlightedCount = highlightedCount + QCAA_HighlightGroupAfterLimit(shp, wordLimit, includedCount)
            End If
        End If
        Err.Clear
    Next i
    On Error GoTo 0
    QCAA_HighlightTextBoxWordsAfterLimit = highlightedCount
End Function

Public Function QCAA_HighlightGroupAfterLimit(ByVal shp As Shape, ByVal wordLimit As Long, ByRef includedCount As Long) As Long
    Dim child As Shape
    Dim i As Long
    Dim highlightedCount As Long
    On Error Resume Next
    For i = 1 To shp.GroupItems.Count
        Err.Clear
        Set child = shp.GroupItems(i)
        If Err.Number = 0 Then
            If child.TextFrame.HasText Then
                highlightedCount = highlightedCount + QCAA_HighlightTextRunAfterLimit(child.TextFrame.TextRange, wordLimit, includedCount)
            End If
            If child.Type = msoGroup Then
                highlightedCount = highlightedCount + QCAA_HighlightGroupAfterLimit(child, wordLimit, includedCount)
            End If
        End If
        Err.Clear
    Next i
    On Error GoTo 0
    QCAA_HighlightGroupAfterLimit = highlightedCount
End Function

Public Function QCAA_HighlightTextRunAfterLimit(ByVal textRange As Range, ByVal wordLimit As Long, ByRef includedCount As Long) As Long
    ' Mirrors QCAA_WordCountInText: same token pattern, same citation and
    ' link skipping, so highlighting starts at the same word the count does.
    Dim para As Paragraph
    Dim paraText As String
    Dim words As Object
    Dim urls As Object
    Dim wordMatches As Object
    Dim urlMatches As Object
    Dim m As Object
    Dim rng As Range
    Dim highlightedCount As Long
    On Error Resume Next
    If textRange Is Nothing Then GoTo SafeExit
    Set words = QCAA_Regex(QCAA_WordPattern)
    Set urls = QCAA_Regex("(https?://|www\.)[^\s<>]+")
    For Each para In textRange.Paragraphs
        paraText = QCAA_CountText(para.Range.text)
        If Not QCAA_TextLooksLikeCitation(paraText) Then
            Set wordMatches = words.Execute(paraText)
            If wordMatches.count > 0 Then
                Set urlMatches = urls.Execute(paraText)
                For Each m In wordMatches
                    If Not QCAA_MatchOverlaps(m.FirstIndex, m.Length, urlMatches) Then
                        includedCount = includedCount + 1
                        If includedCount > wordLimit Then
                            Set rng = para.Range.Duplicate
                            rng.SetRange Start:=para.Range.Start + m.FirstIndex, End:=para.Range.Start + m.FirstIndex + m.Length
                            rng.HighlightColorIndex = wdBrightGreen
                            highlightedCount = highlightedCount + 1
                        End If
                    End If
                Next m
            End If
        End If
    Next para
SafeExit:
    QCAA_HighlightTextRunAfterLimit = highlightedCount
End Function

Public Function QCAA_MakeFormattedCopy(ByVal sourceDoc As Document) As Document
    Dim newDoc As Document
    On Error GoTo Failed
    Set newDoc = Documents.Add
    newDoc.Range.FormattedText = sourceDoc.Range.FormattedText
    QCAA_CopyHeadersFooters sourceDoc, newDoc
    Set QCAA_MakeFormattedCopy = newDoc
    Exit Function
Failed:
    Dim errorNumber As Long
    Dim errorText As String
    errorNumber = Err.Number
    errorText = Err.Description
    On Error Resume Next
    If Not newDoc Is Nothing Then newDoc.Close wdDoNotSaveChanges
    On Error GoTo 0
    Err.Raise errorNumber, , errorText
End Function

Public Sub QCAA_ClearExistingHighlighting(ByVal doc As Document)
    Dim sec As Section
    Dim hf As HeaderFooter
    Dim storyTypes As Variant
    Dim s As Long
    Dim storyRng As Range
    On Error Resume Next
    doc.StoryRanges(wdMainTextStory).HighlightColorIndex = wdNoHighlight
    doc.StoryRanges(wdMainTextStory).Shading.BackgroundPatternColor = wdColorAutomatic
    ' Running output option 1 twice used to leave old yellow and shading in
    ' footnote and endnote text, because only the main story was cleared.
    storyTypes = Array(wdFootnotesStory, wdEndnotesStory)
    For s = LBound(storyTypes) To UBound(storyTypes)
        Set storyRng = doc.StoryRanges(storyTypes(s))
        Do While Not storyRng Is Nothing
            storyRng.HighlightColorIndex = wdNoHighlight
            storyRng.Shading.BackgroundPatternColor = wdColorAutomatic
            Set storyRng = storyRng.NextStoryRange
        Loop
    Next s
    For Each sec In doc.Sections
        For Each hf In sec.Headers
            If hf.Exists Then hf.Range.HighlightColorIndex = wdNoHighlight
            Err.Clear
        Next hf
        For Each hf In sec.Footers
            If hf.Exists Then hf.Range.HighlightColorIndex = wdNoHighlight
            Err.Clear
        Next hf
    Next sec
    On Error GoTo 0
End Sub

Public Sub QCAA_CopyHeadersFooters(ByVal sourceDoc As Document, ByVal targetDoc As Document)
    Dim i As Long
    Dim j As Long
    Dim sectionCount As Long
    On Error Resume Next
    sectionCount = sourceDoc.Sections.count
    If targetDoc.Sections.count < sectionCount Then sectionCount = targetDoc.Sections.count
    For i = 1 To sectionCount
        For j = 1 To 3
            If sourceDoc.Sections(i).Headers(j).Exists Then
                targetDoc.Sections(i).Headers(j).LinkToPrevious = False
                targetDoc.Sections(i).Headers(j).Range.FormattedText = sourceDoc.Sections(i).Headers(j).Range.FormattedText
                targetDoc.Sections(i).Headers(j).Range.ParagraphFormat.SpaceAfter = 0
            End If
            If sourceDoc.Sections(i).Footers(j).Exists Then
                targetDoc.Sections(i).Footers(j).LinkToPrevious = False
                targetDoc.Sections(i).Footers(j).Range.FormattedText = sourceDoc.Sections(i).Footers(j).Range.FormattedText
                targetDoc.Sections(i).Footers(j).Range.ParagraphFormat.SpaceAfter = 0
            End If
            Err.Clear
        Next j
    Next i
    On Error GoTo 0
End Sub

Public Sub QCAA_CopyHeadersToLastSections(ByVal sourceDoc As Document, ByVal targetDoc As Document)
    ' Used after appending a section: copy headers/footers into the matching
    ' trailing sections rather than overwriting the first section.
    Dim offset As Long
    Dim i As Long
    Dim j As Long
    On Error Resume Next
    offset = targetDoc.Sections.count - sourceDoc.Sections.count
    If offset < 0 Then offset = 0
    For i = 1 To sourceDoc.Sections.count
        For j = 1 To 3
            If sourceDoc.Sections(i).Headers(j).Exists Then
                targetDoc.Sections(offset + i).Headers(j).LinkToPrevious = False
                targetDoc.Sections(offset + i).Headers(j).Range.FormattedText = sourceDoc.Sections(i).Headers(j).Range.FormattedText
            End If
            If sourceDoc.Sections(i).Footers(j).Exists Then
                targetDoc.Sections(offset + i).Footers(j).LinkToPrevious = False
                targetDoc.Sections(offset + i).Footers(j).Range.FormattedText = sourceDoc.Sections(i).Footers(j).Range.FormattedText
            End If
            Err.Clear
        Next j
    Next i
    On Error GoTo 0
End Sub

Public Function QCAA_AskWordLimit() As Long
    Dim answer As String
    If QCAA_Silent Then
        If QCAA_SilentLimit > 0 Then
            QCAA_AskWordLimit = QCAA_SilentLimit
        Else
            QCAA_AskWordLimit = QCAA_DEFAULT_WORD_LIMIT
        End If
        Exit Function
    End If
    Dim value As Long
    Dim numericText As String
    answer = InputBox("Enter the word limit for this task (for example 2000)." & vbCrLf & vbCrLf & _
                      "Leave blank or press Cancel to use " & QCAA_DEFAULT_WORD_LIMIT & ".", _
                      "QCAA Word Count Tool - word limit", CStr(QCAA_DEFAULT_WORD_LIMIT))
    answer = Trim$(answer)
    If answer = "" Then
        QCAA_AskWordLimit = QCAA_DEFAULT_WORD_LIMIT
        Exit Function
    End If
    ' "2,000" passed IsNumeric, but Val("2,000") stopped at the comma and the
    ' limit silently became 2. Strip thousands separators and spaces first.
    numericText = Replace(Replace(answer, ",", ""), " ", "")
    numericText = Replace(numericText, Chr(160), "")
    If IsNumeric(numericText) Then
        If CDbl(numericText) > 0 And CDbl(numericText) < 10000000 Then
            value = CLng(CDbl(numericText))
            QCAA_AskWordLimit = value
            Exit Function
        End If
    End If
    QCAA_Say "That is not a valid word limit, so " & QCAA_DEFAULT_WORD_LIMIT & " will be used.", vbExclamation, "QCAA Word Count Tool"
    QCAA_AskWordLimit = QCAA_DEFAULT_WORD_LIMIT
End Function

Public Sub QCAA_RibbonRun(ByVal control As Object)
    QCAA_Word_Count_Tool
End Sub

' ============================================================
' UPDATE CHECK
' ------------------------------------------------------------
' The "Check for updates" button reads version.json from the
' GitHub repository and compares it with QCAA_TOOL_VERSION.
' Nothing is downloaded or installed: if a newer version exists
' the teacher is offered the download page.
' ============================================================

Public Sub QCAA_RibbonCheckUpdates(ByVal control As Object)
    QCAA_CheckForUpdates
End Sub

Public Function QCAA_VersionFileUrl() As String
    QCAA_VersionFileUrl = "https://raw.githubusercontent.com/" & QCAA_UPDATE_OWNER & "/" & _
        QCAA_UPDATE_REPO & "/" & QCAA_UPDATE_BRANCH & "/version.json"
End Function

Public Function QCAA_ReleasesPageUrl() As String
    QCAA_ReleasesPageUrl = "https://github.com/" & QCAA_UPDATE_OWNER & "/" & _
        QCAA_UPDATE_REPO & "/releases/latest"
End Function

Public Function QCAA_VersionJsonApiUrl() As String
    ' The raw file is served with a five-minute cache; the contents API answers
    ' within about a minute, so a freshly published version is seen sooner.
    QCAA_VersionJsonApiUrl = "https://api.github.com/repos/" & QCAA_UPDATE_OWNER & "/" & _
        QCAA_UPDATE_REPO & "/contents/version.json?ref=" & QCAA_UPDATE_BRANCH
End Function

Public Function QCAA_LatestReleaseApiUrl() As String
    ' The latest published release is the trigger, not a separate file. One
    ' release carries both the number and the download, so they cannot drift
    ' apart the way a hand-edited version.json once did.
    QCAA_LatestReleaseApiUrl = "https://api.github.com/repos/" & QCAA_UPDATE_OWNER & "/" & _
        QCAA_UPDATE_REPO & "/releases/latest"
End Function

Public Sub QCAA_CheckForUpdates()
    Dim body As String
    Dim remoteVersion As String
    Dim downloadUrl As String
    Dim question As String
    Dim comparison As Long
    Dim errNumber As Long
    Dim errDescription As String

    If QCAA_UPDATE_OWNER = "REPLACE_OWNER" Or QCAA_UPDATE_REPO = "REPLACE_REPO" Then
        QCAA_Say "This copy of the QCAA Word Count Tool is not pointed at a download site yet, " & _
                 "so it cannot check for updates." & vbCrLf & vbCrLf & _
                 "Installed version: " & QCAA_TOOL_VERSION, vbExclamation, "Check for updates"
        Exit Sub
    End If
    If QCAA_OperationBusy("checking for updates") Then Exit Sub
    QCAA_Busy = True
    ' Without this, an unexpected error left QCAA_Busy True and every later
    ' count or update refused to run until Word was restarted.
    On Error GoTo UpdateError

    QCAA_SetBusy True
    ' Ask the latest release first. Its tag is the version and its asset is the
    ' download, created in the same action, so they always agree.
    Dim reached As Boolean
    reached = QCAA_HttpGet(QCAA_LatestReleaseApiUrl(), body, "application/vnd.github+json")
    If reached Then remoteVersion = QCAA_CleanVersion(QCAA_JsonString(body, "tag_name"))
    ' version.json is the fallback only: a tag that is not a plain number reads
    ' as empty above (older releases were named things like "Mythos6.7"), and a
    ' refused or rate-limited API still needs a way in.
    If remoteVersion = "" Then
        reached = QCAA_HttpGet(QCAA_VersionJsonApiUrl(), body, "application/vnd.github.raw")
        If Not reached Then
            reached = QCAA_HttpGet(QCAA_VersionFileUrl() & "?t=" & Format$(Now, "yyyymmddhhnnss"), body)
        End If
        If Not reached Then
            QCAA_Say "Could not reach the update server." & vbCrLf & vbCrLf & _
                     "Check the internet connection, or open the download page in a browser:" & vbCrLf & _
                     QCAA_ReleasesPageUrl() & vbCrLf & vbCrLf & _
                     "Installed version: " & QCAA_TOOL_VERSION, vbExclamation, "Check for updates"
            GoTo UpdateCleanExit
        End If
        remoteVersion = QCAA_CleanVersion(QCAA_JsonString(body, "version"))
    End If
    QCAA_SetBusy False

    If remoteVersion = "" Then
        QCAA_Say "The update server answered, but the published version number could not be read " & _
                 "from it." & vbCrLf & vbCrLf & _
                 "Installed version: " & QCAA_TOOL_VERSION & vbCrLf & _
                 "Download page: " & QCAA_ReleasesPageUrl(), vbExclamation, "Check for updates"
        GoTo UpdateCleanExit
    End If

    ' Always the releases page: it is the one address that is right whatever the
    ' release is called.
    downloadUrl = QCAA_ReleasesPageUrl()

    comparison = QCAA_CompareVersions(QCAA_TOOL_VERSION, remoteVersion)
    If comparison < 0 Then
        question = "A newer version of the QCAA Word Count Tool is available." & vbCrLf & vbCrLf & _
                   "Installed:  " & QCAA_TOOL_VERSION & vbCrLf & _
                   "Latest:     " & remoteVersion & vbCrLf & vbCrLf
        question = question & "Open the download page now?" & vbCrLf & vbCrLf & _
                   "Save your work and close Word before running the installer."
        If QCAA_Silent Then GoTo UpdateCleanExit
        If MsgBox(question, vbYesNo + vbQuestion, "Check for updates") = vbYes Then
            QCAA_OpenUrl downloadUrl
        End If
    ElseIf comparison = 0 Then
        QCAA_Say "This copy is up to date." & vbCrLf & vbCrLf & _
                 "Version " & QCAA_TOOL_VERSION, vbInformation, "Check for updates"
    Else
        QCAA_Say "This copy is newer than the published version." & vbCrLf & vbCrLf & _
                 "Installed:  " & QCAA_TOOL_VERSION & vbCrLf & _
                 "Published:  " & remoteVersion, vbInformation, "Check for updates"
    End If
UpdateCleanExit:
    QCAA_SetBusy False
    QCAA_Busy = False
    Exit Sub
UpdateError:
    ' QCAA_SetBusy clears Err, so capture the real error first.
    errNumber = Err.Number
    errDescription = Err.Description
    QCAA_SetBusy False
    QCAA_Busy = False
    QCAA_Say "The update check stopped unexpectedly." & vbCrLf & vbCrLf & _
             "Error " & errNumber & ": " & errDescription & vbCrLf & vbCrLf & _
             "Installed version: " & QCAA_TOOL_VERSION & vbCrLf & _
             "Download page: " & QCAA_ReleasesPageUrl(), _
             vbExclamation, "Check for updates"
End Sub

' Reads the first string value for a top-level-style key in a small JSON object.
' Requires "key" to sit in key position (preceded by { or ,) and honours
' backslash escapes inside the value.
Public Function QCAA_JsonString(ByVal body As String, ByVal key As String) As String
    Dim keyPos As Long
    Dim before As Long
    Dim colonPos As Long
    Dim openPos As Long
    Dim closePos As Long
    Dim ch As String
    QCAA_JsonString = ""
    keyPos = InStr(1, body, """" & key & """", vbTextCompare)
    Do While keyPos > 0
        before = keyPos - 1
        Do While before > 0
            ch = Mid$(body, before, 1)
            If ch = " " Or ch = vbTab Or ch = vbCr Or ch = vbLf Then
                before = before - 1
            Else
                Exit Do
            End If
        Loop
        If before > 0 Then
            If Mid$(body, before, 1) = "{" Or Mid$(body, before, 1) = "," Then Exit Do
        End If
        keyPos = InStr(keyPos + 1, body, """" & key & """", vbTextCompare)
    Loop
    If keyPos = 0 Then Exit Function
    colonPos = InStr(keyPos + Len(key) + 2, body, ":")
    If colonPos = 0 Then Exit Function
    openPos = InStr(colonPos + 1, body, """")
    If openPos = 0 Then Exit Function
    closePos = openPos + 1
    Do While closePos <= Len(body)
        ch = Mid$(body, closePos, 1)
        If ch = "\" Then
            closePos = closePos + 2
        ElseIf ch = """" Then
            Exit Do
        Else
            closePos = closePos + 1
        End If
    Loop
    If closePos > Len(body) Then Exit Function
    QCAA_JsonString = Mid$(body, openPos + 1, closePos - openPos - 1)
End Function

' Returns -1 when a is older than b, 0 when they match, 1 when a is newer.
Public Function QCAA_CompareVersions(ByVal a As String, ByVal b As String) As Long
    Dim partsA() As String
    Dim partsB() As String
    Dim i As Long
    Dim lastPart As Long
    Dim numberA As Long
    Dim numberB As Long

    partsA = Split(QCAA_CleanVersion(a), ".")
    partsB = Split(QCAA_CleanVersion(b), ".")
    lastPart = UBound(partsA)
    If UBound(partsB) > lastPart Then lastPart = UBound(partsB)
    For i = 0 To lastPart
        numberA = 0
        numberB = 0
        If i <= UBound(partsA) Then numberA = Val(partsA(i))
        If i <= UBound(partsB) Then numberB = Val(partsB(i))
        If numberA < numberB Then
            QCAA_CompareVersions = -1
            Exit Function
        ElseIf numberA > numberB Then
            QCAA_CompareVersions = 1
            Exit Function
        End If
    Next i
End Function

' Strips a leading v and any suffix such as "-beta" from a version string.
Public Function QCAA_CleanVersion(ByVal versionText As String) As String
    Dim i As Long
    Dim ch As String
    Dim cleaned As String
    versionText = Trim$(versionText)
    If Left$(versionText, 1) = "v" Or Left$(versionText, 1) = "V" Then
        versionText = Mid$(versionText, 2)
    End If
    For i = 1 To Len(versionText)
        ch = Mid$(versionText, i, 1)
        If (ch >= "0" And ch <= "9") Or ch = "." Then
            cleaned = cleaned & ch
        Else
            Exit For
        End If
    Next i
    QCAA_CleanVersion = cleaned
End Function

' Fetches an HTTPS URL on the project's own GitHub hosts. Only the server
' object is used because it is the one that supports setTimeouts; the WinINet
' object has no timeout and can freeze Word forever on a dead proxy.
Public Function QCAA_HttpGet(ByVal url As String, ByRef body As String, _
                             Optional ByVal acceptTypes As String = "") As Boolean
    Dim http As Object
    Dim attempt As Long
    Dim text As String
    Const MAX_BODY As Long = 262144

    body = ""
    If Not QCAA_IsUpdateUrl(url) Then Exit Function
    For attempt = 1 To 2
        Set http = Nothing
        On Error Resume Next
        If attempt = 1 Then
            Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
        Else
            Set http = CreateObject("MSXML2.ServerXMLHTTP.3.0")
        End If
        If Err.Number = 0 And Not http Is Nothing Then
            Err.Clear
            http.setTimeouts 3000, 3000, 3000, 5000
            ' No timeouts means a dead proxy can hang the call. Skip instead.
            If Err.Number = 0 Then
                http.Open "GET", url, False
                If Err.Number = 0 Then
                    http.setRequestHeader "Cache-Control", "no-cache"
                    http.setRequestHeader "Pragma", "no-cache"
                    http.setRequestHeader "User-Agent", "QCAA-Word-Count-Tool"
                    If Len(acceptTypes) > 0 Then http.setRequestHeader "Accept", acceptTypes
                    Err.Clear
                    http.Send
                    If Err.Number = 0 Then
                        If http.Status = 200 Then
                            text = http.responseText
                            If Err.Number = 0 And Len(text) <= MAX_BODY Then
                                body = text
                                On Error GoTo 0
                                QCAA_HttpGet = True
                                Exit Function
                            End If
                        End If
                    End If
                End If
            End If
        End If
        Err.Clear
        On Error GoTo 0
    Next attempt
End Function

' Allows only HTTPS requests to the three GitHub hosts used by the update
' check. Redirects to another host are still followed by MSXML, but the
' initial URL can never be pointed at local files or an arbitrary server.
Public Function QCAA_IsUpdateUrl(ByVal url As String) As Boolean
    Dim lower As String
    Dim rest As String
    Dim host As String
    Dim slash As Long
    lower = LCase$(Trim$(url))
    If Left$(lower, 8) <> "https://" Then Exit Function
    rest = Mid$(lower, 9)
    slash = InStr(rest, "/")
    If slash > 0 Then
        host = Left$(rest, slash - 1)
    Else
        host = rest
    End If
    Select Case host
        Case "api.github.com", "raw.githubusercontent.com", "github.com"
            QCAA_IsUpdateUrl = True
    End Select
End Function

Public Sub QCAA_SetBusy(ByVal busy As Boolean)
    On Error Resume Next
    If busy Then
        System.Cursor = wdCursorWait
    Else
        System.Cursor = wdCursorNormal
    End If
    Err.Clear
End Sub

' Opens the project's HTTPS download page in the default browser. Late-bound
' on purpose: an Application.FollowHyperlink call would only fail when this
' procedure is first reached, which is exactly when a teacher clicks "Yes".
' A raw Shell command is never used: a URL containing quotes or shell
' metacharacters would become command injection.
Public Sub QCAA_OpenUrl(ByVal url As String)
    Dim shellApp As Object
    Dim opened As Boolean
    Dim lower As String
    Dim rest As String
    Dim slash As Long
    Dim host As String
    lower = LCase$(Trim$(url))
    If Left$(lower, 8) = "https://" Then
        rest = Mid$(lower, 9)
        slash = InStr(rest, "/")
        If slash > 0 Then host = Left$(rest, slash - 1) Else host = rest
        If host = "github.com" And InStr(rest, """") = 0 And _
           InStr(rest, vbCr) = 0 And InStr(rest, vbLf) = 0 Then
            On Error Resume Next
            Set shellApp = CreateObject("Shell.Application")
            If Not shellApp Is Nothing Then
                shellApp.ShellExecute url, "", "", "open", 2
                opened = (Err.Number = 0)
            End If
            Err.Clear
            On Error GoTo 0
        End If
    End If
    If Not opened Then
        QCAA_Say "The browser could not be started from Word." & vbCrLf & vbCrLf & _
                 "Open this address in your browser:" & vbCrLf & QCAA_ReleasesPageUrl(), _
                 vbInformation, "Check for updates"
    End If
End Sub

