Attribute VB_Name = "QCAA_Word_Count_Rules"
Option Explicit
Public QCAA_WordPattern As String
' Share of a table's non-empty cells that must be numeric before the table
' counts as data. A cell is numeric when it holds at least as many numbers as
' words. Stated to the user in dist/README.txt and the results popup.
Public Const QCAA_TABLE_NUMBER_SHARE As Double = 0.5
' ============================================================
' QCAA Word Count Tool - exclusion rules, counting and text helpers
' Matched module: QCAA_Word_Count
' Made by Edward Carroll and DeepSeek AI
' ============================================================

Public QCAA_BodyWords As Long
Public QCAA_TableWords As Long
Public QCAA_NoteWordsCount As Long
Public QCAA_TextBoxWordsCount As Long
Public QCAA_ExclMajorWords As Long
Public QCAA_ExclNumberWords As Long
Public QCAA_ExclCitationWords As Long
Public QCAA_ExclHeaderWords As Long

Private QCAA_RegexCache As Collection
' Citation shapes depend on which words are capitalised, so they get their own
' case-sensitive cache: the shared one above runs with IgnoreCase on.
Private QCAA_RegexCaseCache As Collection

' Separate index of Major ranges only. The overlap test is called once per
' numeric match and once per symbol run, so scanning every exclusion range
' (thousands on a long document) made long documents crawl.
Private QCAA_MajorStarts() As Long
Private QCAA_MajorEnds() As Long
Private QCAA_MajorCount As Long
Private QCAA_MajorCapacity As Long

' Paragraph text/cache, declared here because module-level declarations must
' precede every procedure in a standard module. A Collection is built into VBA,
' so the cache does not add a Scripting.Runtime dependency on locked-down PCs.
Private QCAA_ParaCache As Collection
' Localised name of the built-in Caption style, read once per build so the
' caption pass does not compare every paragraph's Style object through COM.
Private QCAA_CaptionStyleName As String
Private QCAA_CaptionStyleKnown As Boolean
' Document-level field test: when the document has no fields at all, no
' paragraph can contain one, so the per-paragraph Range.Fields.Count call (the
' single most expensive check in the exclusion build) can be skipped entirely.
Private QCAA_DocFieldsKnown As Boolean
Private QCAA_DocHasFields As Boolean

' Localised names of the nine built-in TOC styles, read from the document once.
' Testing para.Range.Style against each wdStyleTOCn constant costs about four
' milliseconds per paragraph, on every paragraph, even when the document has no
' TOC at all - the single slowest step of a long count. Style names are unique,
' so testing the name against this list is equivalent.
Private QCAA_TocStyleNames As Collection

' Forward cursor over the sorted exclusion ranges, used by the count so each
' word does not need a binary search.
Private QCAA_ScanRangeIndex As Long
' Most accessors ask for the same paragraph's start over and over. Object
' identity is cheap compared with a COM property read, so remember the last one.
Private QCAA_LastPara As Paragraph
Private QCAA_LastParaStart As Long

Public Function QCAA_Regex(ByVal pattern As String) As Object
    ' One RegExp per pattern. Creating these inside paragraph loops was the
    ' main reason long documents took minutes.
    Dim rx As Object
    If Len(pattern) = 0 Then pattern = "."
    If QCAA_RegexCache Is Nothing Then Set QCAA_RegexCache = New Collection
    On Error Resume Next
    Set rx = QCAA_RegexCache(pattern)
    On Error GoTo 0
    If rx Is Nothing Then
        Set rx = CreateObject("VBScript.RegExp")
        rx.Global = True
        rx.IgnoreCase = True
        rx.pattern = pattern
        On Error Resume Next
        QCAA_RegexCache.Add rx, pattern
        Err.Clear
    End If
    Set QCAA_Regex = rx
End Function

' ============================================================
' WORD TOKENISER
' ------------------------------------------------------------
' VBScript.RegExp hands back a COM Match object per word, and reading
' FirstIndex/Length/Value from 100k of them dominated the count on a long
' document. This scanner reproduces QCAA_WordPattern exactly:
'   ([A-Za-z]\.){2,} | [letters][letters joiners]*
'                     ([-/'] [letters joiners]+)*
' so callers get plain Long arrays instead of COM objects.
' ============================================================
Private Function QCAA_CharCodeAt(ByVal text As String, ByVal posOneBased As Long) As Long
    Dim code As Long
    code = AscW(Mid$(text, posOneBased, 1))
    If code < 0 Then code = code + 65536
    QCAA_CharCodeAt = code
End Function

Private Sub QCAA_AddToken(ByRef starts() As Long, ByRef lens() As Long, _
                          ByRef tokenCount As Long, ByRef capacity As Long, _
                          ByVal startZeroBased As Long, ByVal length As Long)
    If tokenCount > capacity Then
        capacity = capacity * 2
        ReDim Preserve starts(0 To capacity)
        ReDim Preserve lens(0 To capacity)
    End If
    starts(tokenCount) = startZeroBased
    lens(tokenCount) = length
    tokenCount = tokenCount + 1
End Sub

Public Sub QCAA_TokenizeWords(ByVal text As String, _
                              ByRef starts() As Long, ByRef lens() As Long, _
                              ByRef tokenCount As Long, _
                              Optional ByVal countOnly As Boolean = False)
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim code As Long
    Dim code2 As Long
    Dim pairs As Long
    Dim capacity As Long
    Dim isLetter As Boolean
    Dim isWordChar As Boolean
    n = Len(text)
    tokenCount = 0
    capacity = n \ 3 + 8
    If Not countOnly Then
        ReDim starts(0 To capacity)
        ReDim lens(0 To capacity)
    End If
    i = 1
    Do While i <= n
        code = AscW(Mid$(text, i, 1))
        If code < 0 Then code = code + 65536
        If (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Then
            ' First alternative: two or more "letter." pairs (e.g. i.e. U.S.).
            j = i
            pairs = 0
            Do While j + 1 <= n
                code = AscW(Mid$(text, j, 1))
                If code < 0 Then code = code + 65536
                code2 = AscW(Mid$(text, j + 1, 1))
                If ((code >= 65 And code <= 90) Or (code >= 97 And code <= 122)) _
                   And code2 = 46 Then
                    pairs = pairs + 1
                    j = j + 2
                Else
                    Exit Do
                End If
            Loop
            If pairs >= 2 Then
                If countOnly Then
                    tokenCount = tokenCount + 1
                Else
                    QCAA_AddToken starts, lens, tokenCount, capacity, i - 1, j - i
                End If
                i = j
            End If
        End If
        If i <= n Then
            code = AscW(Mid$(text, i, 1))
            If code < 0 Then code = code + 65536
            isLetter = (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or _
                       (code >= 192 And code <= 214) Or (code >= 216 And code <= 246) Or _
                       (code >= 248 And code <= 255) Or (code >= 256 And code <= 383)
            If isLetter Then
                ' Second alternative: a letter, then letters/joiners, then any
                ' number of separator + letters/joiners groups.
                j = i + 1
                Do
                    Do While j <= n
                        code = AscW(Mid$(text, j, 1))
                        If code < 0 Then code = code + 65536
                        isWordChar = (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or _
                                     (code >= 192 And code <= 214) Or (code >= 216 And code <= 246) Or _
                                     (code >= 248 And code <= 255) Or (code >= 256 And code <= 383) Or _
                                     (code >= 48 And code <= 57) Or (code >= 8320 And code <= 8329) Or _
                                     (code >= 8308 And code <= 8313) Or code = 8304 Or _
                                     code = 185 Or code = 178 Or code = 179
                        If Not isWordChar Then Exit Do
                        j = j + 1
                    Loop
                    If j > n Then Exit Do
                    code = AscW(Mid$(text, j, 1))
                    If code < 0 Then code = code + 65536
                    If Not (code = 45 Or code = 47 Or code = 39 Or code = 8217) Then Exit Do
                    k = j + 1
                    If k > n Then Exit Do
                    code = AscW(Mid$(text, k, 1))
                    If code < 0 Then code = code + 65536
                    isWordChar = (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or _
                                 (code >= 192 And code <= 214) Or (code >= 216 And code <= 246) Or _
                                 (code >= 248 And code <= 255) Or (code >= 256 And code <= 383) Or _
                                 (code >= 48 And code <= 57) Or (code >= 8320 And code <= 8329) Or _
                                 (code >= 8308 And code <= 8313) Or code = 8304 Or _
                                 code = 185 Or code = 178 Or code = 179
                    If Not isWordChar Then Exit Do
                    j = k
                Loop
                If countOnly Then
                    tokenCount = tokenCount + 1
                Else
                    QCAA_AddToken starts, lens, tokenCount, capacity, i - 1, j - i
                End If
                i = j
            Else
                i = i + 1
            End If
        End If
    Loop
End Sub

' ============================================================
' EXCLUSION SCAN CURSOR
' ------------------------------------------------------------
' Counted words are visited in document order, so the sorted, merged range
' list can be walked with one forward cursor instead of a binary search for
' every token. Same answer as QCAA_ExcludedCategoryAt: the last range whose
' start is before the token end.
' ============================================================
Public Function QCAA_TextHasDigit(ByVal text As String) As Boolean
    Dim i As Long
    Dim code As Long
    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1))
        If code >= 48 And code <= 57 Then
            QCAA_TextHasDigit = True
            Exit Function
        End If
    Next i
End Function

' ============================================================
' PARAGRAPH CACHE
' ------------------------------------------------------------
' Exclusion building walks the same paragraphs about ten times. Reading
' para.Range.text and normalising it on every pass was the largest remaining
' COM cost. These accessors read each paragraph once per build and reuse the
' result. The cache is reset at the start of every QCAA_BuildExclusions call.
' ============================================================
Private Sub QCAA_ResetParagraphCache()
    Set QCAA_ParaCache = New Collection
    Set QCAA_TocStyleNames = Nothing
    QCAA_CaptionStyleName = ""
    QCAA_CaptionStyleKnown = False
    QCAA_DocFieldsKnown = False
    QCAA_DocHasFields = False
    Set QCAA_LastPara = Nothing
    QCAA_LastParaStart = 0
End Sub

Public Sub QCAA_InvalidateParagraphCache()
    ' Called after a document copy is made so cached text can never belong to
    ' the source document when the copy is processed.
    QCAA_ResetParagraphCache
End Sub

Private Function QCAA_ParaCacheGet(ByVal key As String, ByRef value As String) As Boolean
    If QCAA_ParaCache Is Nothing Then QCAA_ResetParagraphCache
    ' On hit, no error state is touched; millions of cache reads make
    ' On Error Resume Next / Err.Clear measurably expensive.
    On Error GoTo Miss
    value = QCAA_ParaCache(key)
    QCAA_ParaCacheGet = True
    Exit Function
Miss:
    value = ""
    Err.Clear
    On Error GoTo 0
End Function

Private Sub QCAA_ParaCachePut(ByVal key As String, ByVal value As String)
    If QCAA_ParaCache Is Nothing Then QCAA_ResetParagraphCache
    On Error Resume Next
    QCAA_ParaCache.Add value, key
    Err.Clear
    On Error GoTo 0
End Sub

Public Function QCAA_ParaRaw(ByVal para As Paragraph) As String
    Dim key As String
    Dim value As String
    key = "r" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaRaw = value
        Exit Function
    End If
    value = para.Range.text
    QCAA_ParaCachePut key, value
    QCAA_ParaRaw = value
End Function

Public Function QCAA_ParaStart(ByVal para As Paragraph) As Long
    If para Is QCAA_LastPara Then
        QCAA_ParaStart = QCAA_LastParaStart
        Exit Function
    End If
    Set QCAA_LastPara = para
    QCAA_LastParaStart = para.Range.Start
    QCAA_ParaStart = QCAA_LastParaStart
End Function

Public Function QCAA_ParaCountText(ByVal para As Paragraph) As String
    ' Curly-quote normalisation is needed by half the exclusion passes; cache
    ' the result per paragraph instead of running four Replace calls each time.
    Dim key As String
    Dim value As String
    key = "ct" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaCountText = value
        Exit Function
    End If
    value = QCAA_CountText(QCAA_ParaRaw(para))
    QCAA_ParaCachePut key, value
    QCAA_ParaCountText = value
End Function

Public Function QCAA_ParaClean(ByVal para As Paragraph) As String
    Dim key As String
    Dim value As String
    key = "c" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaClean = value
        Exit Function
    End If
    value = QCAA_CleanParagraphText(QCAA_ParaRaw(para))
    QCAA_ParaCachePut key, value
    QCAA_ParaClean = value
End Function

Public Function QCAA_ParaHeading(ByVal para As Paragraph) As String
    Dim key As String
    Dim value As String
    key = "h" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaHeading = value
        Exit Function
    End If
    value = QCAA_NormaliseHeadingClean(QCAA_ParaClean(para))
    QCAA_ParaCachePut key, value
    QCAA_ParaHeading = value
End Function

Public Function QCAA_ParaWordCount(ByVal para As Paragraph) As Long
    Dim key As String
    Dim value As String
    key = "w" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaWordCount = CLng(value)
        Exit Function
    End If
    QCAA_ParaWordCount = QCAA_TextWordCount(QCAA_ParaClean(para))
    QCAA_ParaCachePut key, CStr(QCAA_ParaWordCount)
End Function

Public Function QCAA_ParaInTable(ByVal para As Paragraph) As Boolean
    Dim key As String
    Dim value As String
    key = "t" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaInTable = (value = "1")
        Exit Function
    End If
    On Error Resume Next
    QCAA_ParaInTable = para.Range.Information(12)
    Err.Clear
    On Error GoTo 0
    QCAA_ParaCachePut key, IIf(QCAA_ParaInTable, "1", "0")
End Function

Public Function QCAA_ParaStyleName(ByVal para As Paragraph) As String
    Dim key As String
    Dim value As String
    key = "s" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaStyleName = value
        Exit Function
    End If
    On Error Resume Next
    value = LCase$(Trim$(CStr(para.Style.NameLocal)))
    Err.Clear
    On Error GoTo 0
    QCAA_ParaCachePut key, value
    QCAA_ParaStyleName = value
End Function

Public Function QCAA_ParaOutline(ByVal para As Paragraph) As Long
    Dim key As String
    Dim value As String
    key = "o" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaOutline = CLng(value)
        Exit Function
    End If
    On Error Resume Next
    QCAA_ParaOutline = para.OutlineLevel
    Err.Clear
    On Error GoTo 0
    QCAA_ParaCachePut key, CStr(QCAA_ParaOutline)
End Function

Public Function QCAA_ParaBold(ByVal para As Paragraph) As Boolean
    Dim key As String
    Dim value As String
    key = "b" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaBold = (value = "1")
        Exit Function
    End If
    On Error Resume Next
    QCAA_ParaBold = (para.Range.Font.Bold = True)
    Err.Clear
    On Error GoTo 0
    QCAA_ParaCachePut key, IIf(QCAA_ParaBold, "1", "0")
End Function

Public Function QCAA_ParaFontSize(ByVal para As Paragraph) As Single
    Dim key As String
    Dim value As String
    key = "z" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaFontSize = CSng(value)
        Exit Function
    End If
    On Error Resume Next
    QCAA_ParaFontSize = 0
    If para.Range.Font.Size < 1000 Then QCAA_ParaFontSize = para.Range.Font.Size
    Err.Clear
    On Error GoTo 0
    QCAA_ParaCachePut key, CStr(QCAA_ParaFontSize)
End Function

Public Function QCAA_ParaIsCaptionStyle(ByVal para As Paragraph) As Boolean
    Dim key As String
    Dim value As String
    key = "cap" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaIsCaptionStyle = (value = "1")
        Exit Function
    End If
    On Error Resume Next
    If Not QCAA_CaptionStyleKnown Then
        QCAA_CaptionStyleKnown = True
        QCAA_CaptionStyleName = LCase$(Trim$(CStr(para.Range.Document.Styles(wdStyleCaption).NameLocal)))
        Err.Clear
    End If
    If Len(QCAA_CaptionStyleName) > 0 Then
        ' Style names are unique, so comparing the localised name is equivalent
        ' to comparing the built-in style object and costs one COM read.
        QCAA_ParaIsCaptionStyle = (QCAA_ParaStyleName(para) = QCAA_CaptionStyleName)
    Else
        QCAA_ParaIsCaptionStyle = (para.Style = wdStyleCaption)
    End If
    Err.Clear
    On Error GoTo 0
    If Not QCAA_ParaIsCaptionStyle Then
        QCAA_ParaIsCaptionStyle = (Left$(QCAA_ParaStyleName(para), 7) = "caption")
    End If
    QCAA_ParaCachePut key, IIf(QCAA_ParaIsCaptionStyle, "1", "0")
End Function

Public Function QCAA_ParaIsTOCStyle(ByVal para As Paragraph) As Boolean
    Dim key As String
    Dim value As String
    Dim styleName As String
    key = "toc" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaIsTOCStyle = (value = "1")
        Exit Function
    End If
    styleName = QCAA_ParaStyleName(para)
    ' English Word names these "toc 1".."toc 9", so the prefix catches them
    ' without any style lookup. Other languages are covered by the name list.
    If Left$(styleName, 3) = "toc" Then
        QCAA_ParaIsTOCStyle = True
    ElseIf Len(styleName) = 0 Then
        ' Range.Style comes back as Nothing on a couple of paragraphs (seen on
        ' the first entry of a TOC field and the paragraph after the field).
        ' Comparing that Nothing to a wdStyleTOCn constant evaluated True, so
        ' those paragraphs were treated as contents. Kept so counts do not move.
        QCAA_ParaIsTOCStyle = QCAA_ParaStyleIsNothing(para)
    Else
        If QCAA_TocStyleNames Is Nothing Then QCAA_CacheTocStyleNames para
        On Error Resume Next
        value = QCAA_TocStyleNames(styleName)
        QCAA_ParaIsTOCStyle = (Err.Number = 0)
        Err.Clear
        On Error GoTo 0
    End If
    QCAA_ParaCachePut key, IIf(QCAA_ParaIsTOCStyle, "1", "0")
End Function

Private Sub QCAA_CacheTocStyleNames(ByVal para As Paragraph)
    ' The nine built-in constants are the only reliable way to find these
    ' styles in a non-English Word, so ask for each one once and keep the name.
    Dim constants As Variant
    Dim i As Long
    Dim styleObject As Style
    Set QCAA_TocStyleNames = New Collection
    constants = Array(wdStyleTOC1, wdStyleTOC2, wdStyleTOC3, wdStyleTOC4, wdStyleTOC5, _
                      wdStyleTOC6, wdStyleTOC7, wdStyleTOC8, wdStyleTOC9)
    On Error Resume Next
    For i = LBound(constants) To UBound(constants)
        Set styleObject = para.Range.Document.Styles(constants(i))
        If Err.Number = 0 Then
            QCAA_TocStyleNames.Add LCase$(styleObject.NameLocal), LCase$(styleObject.NameLocal)
        End If
        Err.Clear
    Next i
    Err.Clear
    On Error GoTo 0
End Sub

Private Function QCAA_ParaStyleIsNothing(ByVal para As Paragraph) As Boolean
    ' Only asked when the style name came back empty, so the extra property read
    ' costs nothing on the paragraphs that carry a readable style.
    Dim key As String
    Dim value As String
    key = "n" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaStyleIsNothing = (value = "1")
        Exit Function
    End If
    On Error Resume Next
    QCAA_ParaStyleIsNothing = (para.Style Is Nothing)
    Err.Clear
    On Error GoTo 0
    QCAA_ParaCachePut key, IIf(QCAA_ParaStyleIsNothing, "1", "0")
End Function

Public Function QCAA_ParaIsHeadingStyle(ByVal para As Paragraph) As Boolean
    Dim key As String
    Dim value As String
    Dim outline As Long
    key = "hs" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaIsHeadingStyle = (value = "1")
        Exit Function
    End If
    QCAA_ParaIsHeadingStyle = (Left$(QCAA_ParaStyleName(para), 7) = "heading")
    If Not QCAA_ParaIsHeadingStyle Then
        outline = QCAA_ParaOutline(para)
        QCAA_ParaIsHeadingStyle = (outline >= wdOutlineLevel1 And outline <= wdOutlineLevel9)
    End If
    QCAA_ParaCachePut key, IIf(QCAA_ParaIsHeadingStyle, "1", "0")
End Function

' ============================================================
' NOTE FORMAT SPANS
' ------------------------------------------------------------
' A note paragraph carries an unstruck reference mark, so testing the whole
' paragraph font is unreliable and testing every token creates a Range per
' word. Find the struck and hidden runs once per note story instead.
' ============================================================
Private Function QCAA_StoryMayHaveFormat(ByVal storyRng As Range, ByVal which As Long) As Boolean
    Dim value As Long
    QCAA_StoryMayHaveFormat = True
    On Error Resume Next
    If which = 0 Then
        value = storyRng.Font.StrikeThrough
    Else
        value = storyRng.Font.Hidden
    End If
    If Err.Number = 0 Then
        QCAA_StoryMayHaveFormat = (value <> False)
    End If
    Err.Clear
    On Error GoTo 0
End Function

Private Sub QCAA_MergeSpans(ByRef starts() As Long, ByRef ends() As Long, ByRef spanCount As Long)
    Dim readIndex As Long
    Dim writeIndex As Long
    If spanCount <= 1 Then Exit Sub
    writeIndex = 1
    For readIndex = 2 To spanCount
        If starts(readIndex) <= ends(writeIndex) Then
            If ends(readIndex) > ends(writeIndex) Then ends(writeIndex) = ends(readIndex)
        Else
            writeIndex = writeIndex + 1
            starts(writeIndex) = starts(readIndex)
            ends(writeIndex) = ends(readIndex)
        End If
    Next readIndex
    spanCount = writeIndex
End Sub

Public Sub QCAA_CollectFormatSpans(ByVal storyRng As Range, _
                                    ByRef strikeStarts() As Long, _
                                    ByRef strikeEnds() As Long, _
                                    ByRef strikeCount As Long, _
                                    ByRef hiddenStarts() As Long, _
                                    ByRef hiddenEnds() As Long, _
                                    ByRef hiddenCount As Long)
    Dim rng As Range
    Dim hit As Range
    Dim cap As Long
    strikeCount = 0
    hiddenCount = 0
    If storyRng Is Nothing Then Exit Sub
    On Error Resume Next
    If QCAA_StoryMayHaveFormat(storyRng, 0) Then
        cap = 16
        ReDim strikeStarts(1 To cap)
        ReDim strikeEnds(1 To cap)
        Set rng = storyRng.Duplicate
        With rng.Find
            .ClearFormatting
            .Text = ""
            .Replacement.Text = ""
            .Forward = True
            .Wrap = wdFindStop
            .MatchWildcards = False
            .Font.StrikeThrough = True
            Do While .Execute
                Set hit = rng.Duplicate
                strikeCount = strikeCount + 1
                If strikeCount > cap Then
                    cap = cap * 2
                    ReDim Preserve strikeStarts(1 To cap)
                    ReDim Preserve strikeEnds(1 To cap)
                End If
                strikeStarts(strikeCount) = hit.Start
                strikeEnds(strikeCount) = hit.End
                rng.Collapse 0
            Loop
        End With
        Err.Clear
        QCAA_MergeSpans strikeStarts, strikeEnds, strikeCount
    End If
    If QCAA_StoryMayHaveFormat(storyRng, 1) Then
        cap = 16
        ReDim hiddenStarts(1 To cap)
        ReDim hiddenEnds(1 To cap)
        Set rng = storyRng.Duplicate
        With rng.Find
            .ClearFormatting
            .Text = ""
            .Replacement.Text = ""
            .Forward = True
            .Wrap = wdFindStop
            .MatchWildcards = False
            .Font.Hidden = True
            Do While .Execute
                Set hit = rng.Duplicate
                hiddenCount = hiddenCount + 1
                If hiddenCount > cap Then
                    cap = cap * 2
                    ReDim Preserve hiddenStarts(1 To cap)
                    ReDim Preserve hiddenEnds(1 To cap)
                End If
                hiddenStarts(hiddenCount) = hit.Start
                hiddenEnds(hiddenCount) = hit.End
                rng.Collapse 0
            Loop
        End With
        Err.Clear
        QCAA_MergeSpans hiddenStarts, hiddenEnds, hiddenCount
    End If
    On Error GoTo 0
End Sub

Public Function QCAA_TokenCovered(ByVal tokenStart As Long, ByVal tokenEnd As Long, _
                                   ByRef starts() As Long, ByRef ends() As Long, _
                                   ByVal spanCount As Long) As Boolean
    Dim i As Long
    If spanCount <= 0 Then Exit Function
    For i = 1 To spanCount
        If tokenStart >= starts(i) And tokenEnd <= ends(i) Then
            QCAA_TokenCovered = True
            Exit Function
        End If
    Next i
End Function

Public Function QCAA_MatchOverlaps(ByVal firstIndex As Long, ByVal length As Long, _
                                    ByVal matches As Object) As Boolean
    Dim x As Object
    If matches Is Nothing Then Exit Function
    For Each x In matches
        If firstIndex < x.FirstIndex + x.Length And firstIndex + length > x.FirstIndex Then
            QCAA_MatchOverlaps = True
            Exit Function
        End If
    Next x
End Function

Public Function QCAA_NoteTokenIsCounted(ByVal firstIndexZeroBased As Long, _
                                        ByVal length As Long, _
                                        ByVal tokenStart As Long, _
                                        ByVal tokenEnd As Long, _
                                        ByVal citeMatches As Object, _
                                        ByVal linkMatches As Object, _
                                        ByRef strikeStarts() As Long, _
                                        ByRef strikeEnds() As Long, _
                                        ByVal strikeCount As Long, _
                                        ByRef hiddenStarts() As Long, _
                                        ByRef hiddenEnds() As Long, _
                                        ByVal hiddenCount As Long) As Boolean
    ' Citation text, links, struck text and hidden text are not counted inside a
    ' counted note. One implementation for the notes count and the excess-word
    ' copy, so the highlight cannot start at a different word from the count.
    QCAA_NoteTokenIsCounted = False
    If QCAA_MatchOverlaps(firstIndexZeroBased, length, citeMatches) Then Exit Function
    If QCAA_MatchOverlaps(firstIndexZeroBased, length, linkMatches) Then Exit Function
    If QCAA_TokenCovered(tokenStart, tokenEnd, strikeStarts, strikeEnds, strikeCount) Then Exit Function
    If QCAA_TokenCovered(tokenStart, tokenEnd, hiddenStarts, hiddenEnds, hiddenCount) Then Exit Function
    QCAA_NoteTokenIsCounted = True
End Function

Public Sub QCAA_BuildExclusions(ByVal doc As Document)
    QCAA_InitPattern
    QCAA_ResetParagraphCache
    QCAA_ResetRanges
    QCAA_JudgementWords = 0
    Application.StatusBar = "QCAA Word Count Tool: excluding live citation fields..."
    QCAA_AddSpecificFieldExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: excluding equations..."
    QCAA_AddEquationExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: excluding struck-through and hidden text..."
    QCAA_AddDeletedTextExclusions doc
    ' Section regions are found before captions and data tables so that a
    ' caption or table already inside a contents page, reference list or
    ' appendix is not also counted towards the worst-case figure.
    Application.StatusBar = "QCAA Word Count Tool: excluding table of contents paragraphs..."
    QCAA_AddContentsParagraphExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: excluding title pages..."
    QCAA_AddTitlePageExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: excluding named sections..."
    QCAA_AddNamedSectionExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: excluding trailing reference lists..."
    QCAA_AddTrailingReferenceExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: excluding table and figure captions..."
    QCAA_AddTableCaptionExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: excluding raw and processed data tables..."
    QCAA_AddDataTableExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: excluding typed citations..."
    QCAA_AddTypedCitationExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: excluding web links..."
    QCAA_AddUrlExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: excluding numbers..."
    QCAA_AddNumericExpressionExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: excluding symbols..."
    QCAA_AddSymbolExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: excluding equation variables..."
    QCAA_AddEquationVariableExclusions doc
    Application.StatusBar = "QCAA Word Count Tool: sorting exclusion ranges..."
    QCAA_SortRanges
    QCAA_MergeRanges
    ' Remember which document these offsets describe. Output copies may reuse the
    ' ranges only when their own Content.End matches this value.
    QCAA_RangesDocEnd = doc.Content.End
    ' The major-range index is only needed while exclusions are being added.
    ' Keeping it after the merge would retain a second copy of every section
    ' boundary for the rest of the run.
    QCAA_MajorCount = 0
    QCAA_MajorCapacity = 0
    Erase QCAA_MajorStarts
    Erase QCAA_MajorEnds
End Sub

Public Sub QCAA_ResetRanges()
    QCAARangeCount = 0
    QCAARangeCapacity = 0
    QCAA_RangesDocEnd = 0
    Erase QCAARanges
    QCAA_MajorCount = 0
    QCAA_MajorCapacity = 0
    Erase QCAA_MajorStarts
    Erase QCAA_MajorEnds
End Sub

Public Sub QCAA_ReleaseCaches()
    ' Drops the per-run paragraph text and TOC style caches. Called when the
    ' operation ends so a finished count leaves no document text behind.
    Set QCAA_ParaCache = Nothing
    Set QCAA_TocStyleNames = Nothing
    Set QCAA_LastPara = Nothing
End Sub

Public Sub QCAA_AddRange(ByVal startPos As Long, _
                          ByVal endPos As Long, _
                          ByVal reason As String, _
                          ByVal category As String)
    If endPos <= startPos Then Exit Sub
    QCAARangeCount = QCAARangeCount + 1
    If QCAARangeCount > QCAARangeCapacity Then
        If QCAARangeCapacity < 64 Then
            QCAARangeCapacity = 64
        Else
            QCAARangeCapacity = QCAARangeCapacity * 2
        End If
        If QCAARangeCapacity < QCAARangeCount Then QCAARangeCapacity = QCAARangeCount
        ReDim Preserve QCAARanges(1 To QCAARangeCapacity)
    End If
    QCAARanges(QCAARangeCount).startPos = startPos
    QCAARanges(QCAARangeCount).endPos = endPos
    QCAARanges(QCAARangeCount).reason = reason
    QCAARanges(QCAARangeCount).category = category
    If category = "Major" Then QCAA_AddMajorRange startPos, endPos
End Sub

Private Sub QCAA_AddMajorRange(ByVal startPos As Long, ByVal endPos As Long)
    Dim lo As Long
    Dim hi As Long
    Dim mid As Long
    Dim insertAt As Long
    Dim i As Long
    QCAA_MajorCount = QCAA_MajorCount + 1
    If QCAA_MajorCount > QCAA_MajorCapacity Then
        If QCAA_MajorCapacity < 32 Then
            QCAA_MajorCapacity = 32
        Else
            QCAA_MajorCapacity = QCAA_MajorCapacity * 2
        End If
        If QCAA_MajorCapacity < QCAA_MajorCount Then QCAA_MajorCapacity = QCAA_MajorCount
        ReDim Preserve QCAA_MajorStarts(1 To QCAA_MajorCapacity)
        ReDim Preserve QCAA_MajorEnds(1 To QCAA_MajorCapacity)
    End If
    ' Keep the index sorted by startPos so containment queries can binary
    ' search instead of scanning every major range on every citation match.
    If QCAA_MajorCount = 1 Then
        insertAt = 1
    ElseIf QCAA_MajorStarts(QCAA_MajorCount - 1) <= startPos Then
        insertAt = QCAA_MajorCount
    Else
        insertAt = 1
        lo = 1
        hi = QCAA_MajorCount - 1
        Do While lo <= hi
            mid = (lo + hi) \ 2
            If QCAA_MajorStarts(mid) <= startPos Then
                insertAt = mid + 1
                lo = mid + 1
            Else
                hi = mid - 1
            End If
        Loop
        For i = QCAA_MajorCount - 1 To insertAt Step -1
            QCAA_MajorStarts(i + 1) = QCAA_MajorStarts(i)
            QCAA_MajorEnds(i + 1) = QCAA_MajorEnds(i)
        Next i
    End If
    QCAA_MajorStarts(insertAt) = startPos
    QCAA_MajorEnds(insertAt) = endPos
End Sub

Public Sub QCAA_SortRanges()
    ' Shell sort: order of magnitude faster than the old selection sort
    ' once a document produces thousands of exclusion ranges.
    Dim i As Long
    Dim j As Long
    Dim gap As Long
    Dim temp As QCAAExclusionRange
    If QCAARangeCount <= 1 Then Exit Sub
    gap = 1
    Do While gap < QCAARangeCount
        gap = gap * 2 + 1
    Loop
    Do
        gap = gap \ 2
        For i = gap + 1 To QCAARangeCount
            temp = QCAARanges(i)
            j = i
            Do While j > gap
                If QCAARanges(j - gap).startPos <= temp.startPos Then Exit Do
                QCAARanges(j) = QCAARanges(j - gap)
                j = j - gap
            Loop
            QCAARanges(j) = temp
        Next i
    Loop While gap > 1
End Sub

Public Sub QCAA_MergeRanges()
    ' Compacts merged ranges in place. The source is sorted and the write
    ' position never overtakes the read position, so no second array is needed.
    Dim writeIndex As Long
    Dim i As Long
    If QCAARangeCount = 0 Then Exit Sub
    writeIndex = 1
    For i = 2 To QCAARangeCount
        ' Strict overlap only. Treating touching ranges as overlapping let a
        ' symbol range at the end of a caption stretch the merged Major range
        ' into the next paragraph.
        If QCAARanges(i).startPos < QCAARanges(writeIndex).endPos Then
            If QCAARanges(i).endPos > QCAARanges(writeIndex).endPos Then
                QCAARanges(writeIndex).endPos = QCAARanges(i).endPos
            End If
            QCAARanges(writeIndex).category = QCAA_CombineCategory(QCAARanges(writeIndex).category, QCAARanges(i).category)
            If InStr(1, QCAARanges(writeIndex).reason, QCAARanges(i).reason, vbTextCompare) = 0 Then
                QCAARanges(writeIndex).reason = QCAARanges(writeIndex).reason & "; " & QCAARanges(i).reason
            End If
        Else
            writeIndex = writeIndex + 1
            QCAARanges(writeIndex) = QCAARanges(i)
        End If
    Next i
    If writeIndex < QCAARangeCount Then
        ' Clear the abandoned tail before shrinking, so its strings can be freed.
        For i = writeIndex + 1 To QCAARangeCount
            QCAARanges(i).reason = ""
            QCAARanges(i).category = ""
        Next i
        ReDim Preserve QCAARanges(1 To writeIndex)
    End If
    QCAARangeCount = writeIndex
    QCAARangeCapacity = writeIndex
End Sub

Public Function QCAA_CombineCategory(ByVal a As String, ByVal b As String) As String
    If a = "Major" Or b = "Major" Then
        QCAA_CombineCategory = "Major"
    ElseIf a = "HeaderFooter" Or b = "HeaderFooter" Then
        QCAA_CombineCategory = "HeaderFooter"
    ElseIf a = "CitationField" Or b = "CitationField" Then
        QCAA_CombineCategory = "CitationField"
    Else
        QCAA_CombineCategory = "NumberSymbol"
    End If
End Function

Public Function QCAA_IsRangeOverlappingExcluded(ByVal startPos As Long, ByVal endPos As Long) As Boolean
    Dim lo As Long
    Dim hi As Long
    Dim mid As Long
    Dim candidate As Long
    If QCAARangeCount = 0 Then
        QCAA_IsRangeOverlappingExcluded = False
        Exit Function
    End If
    lo = 1
    hi = QCAARangeCount
    candidate = 0
    Do While lo <= hi
        mid = (lo + hi) \ 2
        If QCAARanges(mid).startPos < endPos Then
            candidate = mid
            lo = mid + 1
        Else
            hi = mid - 1
        End If
    Loop
    If candidate > 0 Then
        If QCAARanges(candidate).endPos > startPos Then
            ' Number/symbol ranges must not remove whole words: H2O, COVID-19
            ' and similar letter-number words are still words for QCAA counting.
            If QCAARanges(candidate).category <> "NumberSymbol" Then
                QCAA_IsRangeOverlappingExcluded = True
                Exit Function
            End If
        End If
    End If
    QCAA_IsRangeOverlappingExcluded = False
End Function

Public Function QCAA_IsInsideExistingMajorRange(ByVal startPos As Long, ByVal endPos As Long) As Boolean
    ' Binary-searches the sorted Major index, then checks candidate ranges
    ' backwards (an outer section can contain an inner one).
    Dim lo As Long
    Dim hi As Long
    Dim mid As Long
    Dim candidate As Long
    Dim i As Long
    lo = 1
    hi = QCAA_MajorCount
    Do While lo <= hi
        mid = (lo + hi) \ 2
        If QCAA_MajorStarts(mid) <= startPos Then
            candidate = mid
            lo = mid + 1
        Else
            hi = mid - 1
        End If
    Loop
    For i = candidate To 1 Step -1
        If QCAA_MajorEnds(i) >= endPos And QCAA_MajorStarts(i) <= startPos Then
            QCAA_IsInsideExistingMajorRange = True
            Exit Function
        End If
    Next i
End Function

Public Function QCAA_ExcludedCategoryAt(ByVal startPos As Long, ByVal endPos As Long) As String
    ' Category of the exclusion range covering these characters, used for the
    ' breakdown line so the count can be audited.
    Dim lo As Long
    Dim hi As Long
    Dim mid As Long
    Dim candidate As Long
    If QCAARangeCount = 0 Then Exit Function
    lo = 1
    hi = QCAARangeCount
    candidate = 0
    Do While lo <= hi
        mid = (lo + hi) \ 2
        If QCAARanges(mid).startPos < endPos Then
            candidate = mid
            lo = mid + 1
        Else
            hi = mid - 1
        End If
    Loop
    If candidate > 0 Then
        If QCAARanges(candidate).endPos > startPos Then
            QCAA_ExcludedCategoryAt = QCAARanges(candidate).category
        End If
    End If
End Function

Public Sub QCAA_CountExcludedToken(ByVal startPos As Long, ByVal endPos As Long)
    Select Case QCAA_ExcludedCategoryAt(startPos, endPos)
        Case "NumberSymbol"
            QCAA_ExclNumberWords = QCAA_ExclNumberWords + 1
        Case "CitationField"
            QCAA_ExclCitationWords = QCAA_ExclCitationWords + 1
        Case "HeaderFooter"
            QCAA_ExclHeaderWords = QCAA_ExclHeaderWords + 1
        Case Else
            QCAA_ExclMajorWords = QCAA_ExclMajorWords + 1
    End Select
End Sub

Public Function QCAA_CountIncludedWords(ByVal doc As Document) As Long
    Dim mainStory As Range
    Dim para As Paragraph
    Dim paraText As String
    Dim tokenStarts() As Long
    Dim tokenLens() As Long
    Dim tokenTotal As Long
    Dim ti As Long
    Dim tokenStart As Long
    Dim tokenEnd As Long
    Dim count As Long
    Dim paraCounter As Long
    Dim inTable As Boolean
    Dim i As Long
    Dim equationHeavy As Boolean
    Dim paraStart As Long
    Dim category As String
    Dim paraEnd As Long
    Dim pIdx As Long
    Dim hasExcl As Boolean
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    QCAA_BodyWords = 0
    QCAA_TableWords = 0
    QCAA_ExclMajorWords = 0
    QCAA_ExclNumberWords = 0
    QCAA_ExclCitationWords = 0
    QCAA_ExclHeaderWords = 0
    QCAA_ScanRangeIndex = 1
    pIdx = 1
    count = 0
    paraCounter = 0
    For Each para In mainStory.Paragraphs
        paraCounter = paraCounter + 1
        If paraCounter Mod 500 = 0 Then
            Application.StatusBar = "QCAA Word Count Tool: counting paragraph " & paraCounter & "..."
            DoEvents
        End If
        inTable = QCAA_ParaInTable(para)
        paraText = QCAA_ParaCountText(para)
        paraStart = QCAA_ParaStart(para)
        paraEnd = paraStart + Len(paraText)
        ' Paragraph-level check: advance the sorted range cursor until the
        ' next range could reach this paragraph.
        Do While pIdx <= QCAARangeCount
            If QCAARanges(pIdx).endPos <= paraStart Then
                pIdx = pIdx + 1
            Else
                Exit Do
            End If
        Loop
        hasExcl = False
        If pIdx <= QCAARangeCount Then
            If QCAARanges(pIdx).startPos < paraEnd Then hasExcl = True
        End If
        If QCAA_ScanRangeIndex < pIdx Then QCAA_ScanRangeIndex = pIdx

        If (Not hasExcl) And (Not QCAA_ParaMayHaveSkippedToken(para, paraText)) Then
            ' Fastest path: no exclusion range reaches this paragraph and no
            ' token can be an equation/ordinal exclusion, so every word counts.
            QCAA_TokenizeWords paraText, tokenStarts, tokenLens, tokenTotal, True
            If tokenTotal > 0 Then
                count = count + tokenTotal
                If inTable Then
                    QCAA_TableWords = QCAA_TableWords + tokenTotal
                Else
                    QCAA_BodyWords = QCAA_BodyWords + tokenTotal
                End If
            End If
        Else
            QCAA_TokenizeWords paraText, tokenStarts, tokenLens, tokenTotal
            If tokenTotal > 0 Then
                ' A paragraph made mostly of digits and operators is a
                ' calculation. QCAA excludes calculations, so the single-letter
                ' variables in it ("V" in "V = 4.5 x 3") are not words.
                equationHeavy = QCAA_ParagraphIsEquationHeavy(paraText)
                For ti = 0 To tokenTotal - 1
                    tokenStart = paraStart + tokenStarts(ti)
                    tokenEnd = tokenStart + tokenLens(ti)
                    ' Inline cursor over the sorted ranges: tokens arrive in
                    ' document order, so one forward cursor replaces a call
                    ' (and a binary search) per word.
                    category = ""
                    If hasExcl Then
                        Do While QCAA_ScanRangeIndex <= QCAARangeCount
                            If QCAARanges(QCAA_ScanRangeIndex).startPos < tokenEnd Then
                                QCAA_ScanRangeIndex = QCAA_ScanRangeIndex + 1
                            Else
                                Exit Do
                            End If
                        Loop
                        If QCAA_ScanRangeIndex > 1 Then
                            If QCAARanges(QCAA_ScanRangeIndex - 1).endPos > tokenStart Then
                                category = QCAARanges(QCAA_ScanRangeIndex - 1).category
                            End If
                        End If
                    End If
                    If Len(category) > 0 And category <> "NumberSymbol" Then
                        Select Case category
                            Case "CitationField"
                                QCAA_ExclCitationWords = QCAA_ExclCitationWords + 1
                            Case "HeaderFooter"
                                QCAA_ExclHeaderWords = QCAA_ExclHeaderWords + 1
                            Case Else
                                QCAA_ExclMajorWords = QCAA_ExclMajorWords + 1
                        End Select
                    Else
                        ' Only a 1- or 2-character token, or one whose second
                        ' character is a superscript digit, can be skipped by the
                        ' equation/ordinal rules.
                        i = tokenLens(ti)
                        If i < 3 Then
                            If QCAA_TokenIsCountedFast(paraText, tokenStarts(ti), i, equationHeavy) Then
                                count = count + 1
                                If inTable Then
                                    QCAA_TableWords = QCAA_TableWords + 1
                                Else
                                    QCAA_BodyWords = QCAA_BodyWords + 1
                                End If
                            Else
                                QCAA_ExclNumberWords = QCAA_ExclNumberWords + 1
                            End If
                        Else
                            Select Case QCAA_CharCodeAt(paraText, tokenStarts(ti) + 2)
                                Case 185, 178, 179, 8304, 8308, 8309, 8310, 8311, 8312, 8313
                                    If QCAA_TokenIsCountedFast(paraText, tokenStarts(ti), i, equationHeavy) Then
                                        count = count + 1
                                        If inTable Then
                                            QCAA_TableWords = QCAA_TableWords + 1
                                        Else
                                            QCAA_BodyWords = QCAA_BodyWords + 1
                                        End If
                                    Else
                                        QCAA_ExclNumberWords = QCAA_ExclNumberWords + 1
                                    End If
                                Case Else
                                    count = count + 1
                                    If inTable Then
                                        QCAA_TableWords = QCAA_TableWords + 1
                                    Else
                                        QCAA_BodyWords = QCAA_BodyWords + 1
                                    End If
                            End Select
                        End If
                    End If
                Next ti
            End If
        End If
    Next para
    QCAA_TextBoxWordsCount = QCAA_CountTextBoxWords(doc)
    QCAA_NoteWordsCount = QCAA_CountNoteWords(doc)
    QCAA_CountIncludedWords = count + QCAA_TextBoxWordsCount + QCAA_NoteWordsCount
End Function

Public Function QCAA_ParagraphIsEquationHeavy(ByVal paraText As String) As Boolean
    ' True when a paragraph containing "=" or an operator is made mostly of
    ' non-letter characters. Shared so every counting path agrees.
    Dim i As Long
    Dim code As Long
    Dim letterChars As Long
    Dim otherChars As Long
    QCAA_ParagraphIsEquationHeavy = False
    If InStr(1, paraText, "=", vbBinaryCompare) = 0 Then
        If InStr(1, paraText, "+", vbBinaryCompare) = 0 Then
            If InStr(1, paraText, ChrW(215), vbBinaryCompare) = 0 Then
                If InStr(1, paraText, ChrW(247), vbBinaryCompare) = 0 Then
                    If InStr(1, paraText, ChrW(8594), vbBinaryCompare) = 0 Then Exit Function
                End If
            End If
        End If
    End If
    For i = 1 To Len(paraText)
        code = QCAA_CharCodeAt(paraText, i)
        If (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or _
           (code >= 192 And code <= 246) Or (code >= 248 And code <= 255) Or _
           (code >= 256 And code <= 383) Then
            letterChars = letterChars + 1
        ElseIf code <> 32 Then
            otherChars = otherChars + 1
        End If
    Next i
    If otherChars >= letterChars Then QCAA_ParagraphIsEquationHeavy = True
End Function

Public Function QCAA_TokenSkipReason(ByVal paraText As String, _
                                     ByVal firstIndexZeroBased As Long, _
                                     ByVal tok As String, _
                                     ByVal equationHeavy As Boolean) As String
    ' The one place that decides a word token is not a word: a single-letter
    ' variable inside a calculation, an equation variable (x2, R^2), or an
    ' ordinal suffix ("1st"). The count and the exclusion ranges both read this,
    ' so a verification copy cannot drop a token the count kept, or the reverse.
    QCAA_TokenSkipReason = QCAA_TokenSkipReasonAt(paraText, firstIndexZeroBased, Len(tok), equationHeavy)
End Function

Private Function QCAA_TokenSkipReasonAt(ByVal paraText As String, _
                                        ByVal startZeroBased As Long, _
                                        ByVal length As Long, _
                                        ByVal equationHeavy As Boolean) As String
    ' Character-based form of QCAA_TokenSkipReason. Callers that already know
    ' the token's start and length use this so no token substring is created.
    Dim code As Long
    Dim c As Long
    Dim i As Long
    Dim isSuperscriptRun As Boolean
    QCAA_TokenSkipReasonAt = ""
    If length <= 0 Then Exit Function
    ' 1. Single-letter variable in a calculation.
    If equationHeavy And length = 1 Then
        code = QCAA_CharCodeAt(paraText, startZeroBased + 1)
        If (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Or _
           (code >= 192 And code <= 246) Or (code >= 248 And code <= 255) Or _
           (code >= 256 And code <= 383) Then
            If Not (code = 65 Or code = 97 Or code = 73 Or code = 105) Then
                QCAA_TokenSkipReasonAt = "Variable in a calculation"
                Exit Function
            End If
        End If
    End If
    ' 2. Equation variable.
    code = QCAA_CharCodeAt(paraText, startZeroBased + 1)
    If Not (code >= 48 And code <= 57) Then
        If length > 1 Then
            ' Every character after the first must be a superscript digit.
            ' Checking the second character first skips the loop for words.
            code = QCAA_CharCodeAt(paraText, startZeroBased + 2)
            Select Case code
                Case 185, 178, 179, 8304, 8308, 8309, 8310, 8311, 8312, 8313
                    isSuperscriptRun = True
                    For i = 3 To length
                        Select Case QCAA_CharCodeAt(paraText, startZeroBased + i)
                            Case 185, 178, 179, 8304, 8308, 8309, 8310, 8311, 8312, 8313
                            Case Else
                                isSuperscriptRun = False
                                Exit For
                        End Select
                    Next i
                    If isSuperscriptRun Then
                        QCAA_TokenSkipReasonAt = "Equation variable"
                        Exit Function
                    End If
            End Select
        Else
            If startZeroBased + 2 <= Len(paraText) Then
                If QCAA_CharCodeAt(paraText, startZeroBased + 2) = 94 Then
                    QCAA_TokenSkipReasonAt = "Equation variable"
                    Exit Function
                End If
            End If
            If startZeroBased >= 1 Then
                code = QCAA_CharCodeAt(paraText, startZeroBased)
                If (code >= 945 And code <= 969) Or (code >= 913 And code <= 937) Then
                    QCAA_TokenSkipReasonAt = "Equation variable"
                    Exit Function
                End If
            End If
        End If
    End If
    ' 3. Ordinal suffix ("1st" token "st").
    If length = 2 Then
        If startZeroBased >= 1 Then
            code = QCAA_CharCodeAt(paraText, startZeroBased)
            If code >= 48 And code <= 57 Then
                c = QCAA_CharCodeAt(paraText, startZeroBased + 1)
                If c = 83 Or c = 115 Then
                    c = QCAA_CharCodeAt(paraText, startZeroBased + 2)
                    If c = 84 Or c = 116 Then QCAA_TokenSkipReasonAt = "Ordinal suffix"
                ElseIf c = 78 Or c = 110 Then
                    c = QCAA_CharCodeAt(paraText, startZeroBased + 2)
                    If c = 68 Or c = 100 Then QCAA_TokenSkipReasonAt = "Ordinal suffix"
                ElseIf c = 82 Or c = 114 Then
                    c = QCAA_CharCodeAt(paraText, startZeroBased + 2)
                    If c = 68 Or c = 100 Then QCAA_TokenSkipReasonAt = "Ordinal suffix"
                ElseIf c = 84 Or c = 116 Then
                    c = QCAA_CharCodeAt(paraText, startZeroBased + 2)
                    If c = 72 Or c = 104 Then QCAA_TokenSkipReasonAt = "Ordinal suffix"
                End If
            End If
        End If
    End If
End Function

Private Function QCAA_TokenIsCountedFast(ByVal paraText As String, _
                                         ByVal startZeroBased As Long, _
                                         ByVal length As Long, _
                                         ByVal equationHeavy As Boolean) As Boolean
    ' Fast path for the count. QCAA_TokenSkipReasonAt can only return a reason
    ' for a 1- or 2-character token, or for a token whose second character is a
    ' superscript digit; anything else is definitively a counted word.
    QCAA_TokenIsCountedFast = True
    If length >= 3 Then
        Select Case QCAA_CharCodeAt(paraText, startZeroBased + 2)
            Case 185, 178, 179, 8304, 8308, 8309, 8310, 8311, 8312, 8313
            Case Else
                Exit Function
        End Select
    End If
    QCAA_TokenIsCountedFast = (QCAA_TokenSkipReasonAt(paraText, startZeroBased, length, equationHeavy) = "")
End Function

Public Function QCAA_TokenIsCounted(ByVal paraText As String, _
                                    ByVal firstIndexZeroBased As Long, _
                                    ByVal tok As String, _
                                    ByVal equationHeavy As Boolean) As Boolean
    ' The three per-token rules that turn a regex word token into a counted
    ' word. One implementation so the count and every verification copy stay
    ' in step.
    QCAA_TokenIsCounted = (QCAA_TokenSkipReason(paraText, firstIndexZeroBased, tok, equationHeavy) = "")
End Function


Public Function QCAA_ParaMayHaveSkippedToken(ByVal para As Paragraph, ByVal paraText As String) As Boolean
    ' The exclusion build already asks this of every paragraph; caching the
    ' answer lets the count reuse it instead of scanning the text again.
    Dim key As String
    Dim value As String
    key = "ms" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParaMayHaveSkippedToken = (value = "1")
        Exit Function
    End If
    QCAA_ParaMayHaveSkippedToken = QCAA_ParagraphMayHaveSkippedToken(paraText)
    QCAA_ParaCachePut key, IIf(QCAA_ParaMayHaveSkippedToken, "1", "0")
End Function

Public Function QCAA_ParagraphMayHaveSkippedToken(ByVal paraText As String) As Boolean
    ' Cheap prefilter for QCAA_AddEquationVariableExclusions. A token can only
    ' be skipped there when it is a calculation variable (the paragraph holds an
    ' operator), an equation variable (superscript, "^" or a Greek prefix) or an
    ' ordinal suffix (digit + st/nd/rd/th). Ordinary prose fails every test, so
    ' most paragraphs never reach the tokeniser.
    Dim i As Long
    Dim n As Long
    Dim code As Long
    Dim c2 As Long
    Dim c3 As Long
    QCAA_ParagraphMayHaveSkippedToken = False
    n = Len(paraText)
    For i = 1 To n
        code = AscW(Mid$(paraText, i, 1))
        If code < 0 Then code = code + 65536
        Select Case code
            Case 43, 61, 94, 215, 247, 8594
                QCAA_ParagraphMayHaveSkippedToken = True
                Exit Function
            Case 185, 178, 179, 8304, 8308, 8309, 8310, 8311, 8312, 8313
                QCAA_ParagraphMayHaveSkippedToken = True
                Exit Function
        End Select
        If (code >= 913 And code <= 937) Or (code >= 945 And code <= 969) Then
            QCAA_ParagraphMayHaveSkippedToken = True
            Exit Function
        End If
        If code >= 48 And code <= 57 Then
            If i + 2 <= n Then
                c2 = AscW(Mid$(paraText, i + 1, 1))
                c3 = AscW(Mid$(paraText, i + 2, 1))
                If (c2 = 115 Or c2 = 83) And (c3 = 116 Or c3 = 84) Then
                    QCAA_ParagraphMayHaveSkippedToken = True
                    Exit Function
                End If
                If (c2 = 110 Or c2 = 78) And (c3 = 100 Or c3 = 68) Then
                    QCAA_ParagraphMayHaveSkippedToken = True
                    Exit Function
                End If
                If (c2 = 114 Or c2 = 82) And (c3 = 100 Or c3 = 68) Then
                    QCAA_ParagraphMayHaveSkippedToken = True
                    Exit Function
                End If
                If (c2 = 116 Or c2 = 84) And (c3 = 104 Or c3 = 72) Then
                    QCAA_ParagraphMayHaveSkippedToken = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Public Sub QCAA_AddEquationVariableExclusions(ByVal doc As Document)
    ' The counter skips calculation variables, equation variables (x², πr²,
    ' R^2) and ordinal suffixes as it runs, which used to leave them invisible
    ' in the verification copies: the number dropped but nothing was marked.
    ' Building them as exclusion ranges instead means the count and the copies
    ' come from the same list, so anything excluded can be pointed at.
    Dim mainStory As Range
    Dim para As Paragraph
    Dim paraText As String
    Dim tokenStarts() As Long
    Dim tokenLens() As Long
    Dim tokenTotal As Long
    Dim ti As Long
    Dim tokenStart As Long
    Dim tokenEnd As Long
    Dim paraStart As Long
    Dim equationHeavy As Boolean
    Dim paraCounter As Long
    Dim skipReason As String

    Set mainStory = doc.StoryRanges(wdMainTextStory)
    On Error Resume Next
    For Each para In mainStory.Paragraphs
        paraCounter = paraCounter + 1
        If paraCounter Mod 250 = 0 Then DoEvents
        Err.Clear
        paraText = QCAA_ParaCountText(para)
        If Err.Number = 0 And Len(paraText) > 0 Then
            If QCAA_ParaMayHaveSkippedToken(para, paraText) Then
                paraStart = QCAA_ParaStart(para)
                QCAA_TokenizeWords paraText, tokenStarts, tokenLens, tokenTotal
                If tokenTotal > 0 Then
                    equationHeavy = QCAA_ParagraphIsEquationHeavy(paraText)
                    For ti = 0 To tokenTotal - 1
                        tokenStart = paraStart + tokenStarts(ti)
                        tokenEnd = tokenStart + tokenLens(ti)
                        skipReason = QCAA_TokenSkipReasonAt(paraText, tokenStarts(ti), tokenLens(ti), equationHeavy)
                        If Len(skipReason) > 0 Then
                            QCAA_AddRange tokenStart, tokenEnd, skipReason, "NumberSymbol"
                        End If
                    Next ti
                End If
            End If
        End If
        Err.Clear
    Next para
    On Error GoTo 0
End Sub

Public Function QCAA_IsSingleLetterVariable(ByVal tok As String) As Boolean
    If Len(tok) <> 1 Then Exit Function
    If Not QCAA_IsLetterChar(tok) Then Exit Function
    Select Case LCase$(tok)
        Case "a", "i"
            ' English words, not variables.
            QCAA_IsSingleLetterVariable = False
        Case Else
            QCAA_IsSingleLetterVariable = True
    End Select
End Function

Public Function QCAA_TokenIsOrdinalSuffix(ByVal paraText As String, _
                                          ByVal firstIndexZeroBased As Long, _
                                          ByVal tok As String) As Boolean
    QCAA_TokenIsOrdinalSuffix = False
    If Len(tok) <> 2 Then Exit Function
    Select Case LCase$(tok)
        Case "st", "nd", "rd", "th"
        Case Else
            Exit Function
    End Select
    If firstIndexZeroBased < 1 Then Exit Function
    If QCAA_IsDigit(Mid$(paraText, firstIndexZeroBased, 1)) Then QCAA_TokenIsOrdinalSuffix = True
End Function

Public Function QCAA_IsMathVariableToken(ByVal paraText As String, _
                                          ByVal posOneBased As Long, _
                                          ByVal tok As String) As Boolean
    ' "x²", "y²" and the "r²" of "πr²" are variables in an equation, not
    ' words. Superscript digits are word joiners, so the token arrives here as
    ' two characters ("x" plus "²"), which is what makes it recognisable.
    ' A unit with a power ("m²") is excluded as well, which matches the rule
    ' that a measurement is a number, not a word.
    Dim i As Long
    Dim code As Long
    Dim before As String
    Dim after As String
    QCAA_IsMathVariableToken = False
    If Len(tok) = 0 Then Exit Function
    code = AscW(Left$(tok, 1))
    If code < 0 Then code = code + 65536
    If code >= 48 And code <= 57 Then Exit Function
    If Len(tok) > 1 Then
        ' Every character after the first must be a superscript digit. Checking
        ' the second character first exits immediately for ordinary words.
        code = QCAA_CharCodeAt(tok, 2)
        Select Case code
            Case 185, 178, 179, 8304, 8308, 8309, 8310, 8311, 8312, 8313
            Case Else
                Exit Function
        End Select
        For i = 3 To Len(tok)
            code = QCAA_CharCodeAt(tok, i)
            Select Case code
                Case 185, 178, 179, 8304, 8308, 8309, 8310, 8311, 8312, 8313
                Case Else
                    Exit Function
            End Select
        Next i
        QCAA_IsMathVariableToken = True
        Exit Function
    End If
    If posOneBased > 1 Then before = Mid$(paraText, posOneBased - 1, 1)
    after = Mid$(paraText, posOneBased + 1, 1)
    If after = "^" Then
        QCAA_IsMathVariableToken = True
        Exit Function
    End If
    If Len(before) > 0 Then
        code = AscW(before)
        If code < 0 Then code = code + 65536
        ' Greek letters sitting in front of a variable ("πr").
        If (code >= 945 And code <= 969) Or (code >= 913 And code <= 937) Then
            QCAA_IsMathVariableToken = True
        End If
    End If
End Function

Public Function QCAA_CountIncludedWordsBeforePosition(ByVal doc As Document, ByVal stopPos As Long) As Long
    Dim mainStory As Range
    Dim para As Paragraph
    Dim paraText As String
    Dim regex As Object
    Dim matches As Object
    Dim m As Object
    Dim tokenStart As Long
    Dim tokenEnd As Long
    Dim count As Long
    Dim equationHeavy As Boolean
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    Set regex = QCAA_Regex(QCAA_WordPattern)
    count = 0
    For Each para In mainStory.Paragraphs
        If QCAA_ParaStart(para) >= stopPos Then Exit For
        paraText = QCAA_ParaCountText(para)
        ' The same per-token rules as QCAA_CountIncludedWords, through the
        ' shared helpers, so this count cannot drift from the headline count.
        equationHeavy = QCAA_ParagraphIsEquationHeavy(paraText)
        Set matches = regex.Execute(paraText)
        If matches.count > 0 Then
            For Each m In matches
                tokenStart = QCAA_ParaStart(para) + m.FirstIndex
                tokenEnd = tokenStart + m.Length
                If tokenStart >= stopPos Then Exit For
                If Not QCAA_IsRangeOverlappingExcluded(tokenStart, tokenEnd) Then
                    If QCAA_TokenIsCounted(paraText, m.FirstIndex, m.Value, equationHeavy) Then
                        count = count + 1
                    End If
                End If
            Next m
        End If
    Next para
    QCAA_CountIncludedWordsBeforePosition = count + QCAA_CountTextBoxWords(doc) + QCAA_CountNoteWords(doc)
End Function

Public Function QCAA_CountTextBoxWords(ByVal doc As Document) As Long
    ' Counts text boxes anchored in the main story only, so banners and other
    ' page furniture sitting in headers and footers are not counted.
    Dim shp As Shape
    Dim i As Long
    Dim count As Long
    Dim anchorPos As Long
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
            ' A text box or call-out anchored inside an excluded section
            ' (title page, contents, captions, reference list, appendixes,
            ' data tables) is excluded with that section.
            anchorPos = 0
            anchorPos = shp.Anchor.Start
            If Err.Number <> 0 Then
                anchorPos = 0
                Err.Clear
            End If
            If QCAARangeCount > 0 Then
                If QCAA_IsRangeOverlappingExcluded(anchorPos, anchorPos + 1) Then
                    anchorPos = -1
                End If
            End If
            If anchorPos >= 0 Then
                If shp.TextFrame.HasText Then
                    count = count + QCAA_WordCountInText(shp.TextFrame.TextRange.text)
                End If
                If shp.Type = msoGroup Then
                    count = count + QCAA_CountGroupText(shp)
                End If
            End If
        Else
            Err.Clear
        End If
    Next i
    On Error GoTo 0
    QCAA_CountTextBoxWords = count
End Function

Public Function QCAA_CountGroupText(ByVal shp As Shape) As Long
    Dim child As Shape
    Dim i As Long
    Dim count As Long
    On Error Resume Next
    For i = 1 To shp.GroupItems.Count
        Set child = shp.GroupItems(i)
        If Err.Number = 0 Then
            If child.TextFrame.HasText Then count = count + QCAA_WordCountInText(child.TextFrame.TextRange.text)
            If child.Type = msoGroup Then count = count + QCAA_CountGroupText(child)
        Else
            Err.Clear
        End If
    Next i
    On Error GoTo 0
    QCAA_CountGroupText = count
End Function

Public Function QCAA_WordCountInText(ByVal txt As String) As Long
    ' Pattern word count that skips web links and citation-only paragraphs.
    Dim words As Object
    Dim urls As Object
    Dim wordMatches As Object
    Dim urlMatches As Object
    Dim m As Object
    Dim count As Long
    If Len(txt) = 0 Then Exit Function
    If QCAA_TextLooksLikeCitation(txt) Then Exit Function
    QCAA_InitPattern
    Set words = QCAA_Regex(QCAA_WordPattern)
    Set urls = QCAA_Regex("(https?://|www\.)[^\s<>]+")
    Set wordMatches = words.Execute(txt)
    If wordMatches.count = 0 Then Exit Function
    Set urlMatches = urls.Execute(txt)
    For Each m In wordMatches
        If Not QCAA_MatchOverlaps(m.FirstIndex, m.Length, urlMatches) Then count = count + 1
    Next m
    QCAA_WordCountInText = count
End Function

Public Sub QCAA_AddSpecificFieldExclusions(ByVal doc As Document)
    Dim fld As Field
    Dim cc As ContentControl
    Dim startPos As Long
    Dim endPos As Long
    Dim codeText As String
    On Error Resume Next
    If doc.Fields.Count = 0 And doc.ContentControls.Count = 0 Then
        If Err.Number = 0 Then
            On Error GoTo 0
            Exit Sub
        End If
    End If
    Err.Clear
    On Error Resume Next
    For Each fld In doc.Fields
        Err.Clear
        codeText = ""
        codeText = UCase$(fld.code.text)
        If QCAA_IsBibliographyFieldCode(codeText) Then
            ' Inserted automatically by EndNote, Zotero or Word, often with no
            ' "References" heading above it, so the field itself is excluded.
            startPos = fld.Result.Start
            endPos = fld.Result.End
            If endPos > startPos Then
                QCAA_AddRange startPos, endPos, "Bibliography field", "Major"
            End If
        ElseIf QCAA_IsCitationFieldObject(fld) Then
            startPos = fld.Result.Start
            endPos = fld.Result.End
            If endPos > startPos Then
                QCAA_AddRange startPos, endPos, "Live Word citation field", "CitationField"
            End If
        End If
        Err.Clear
    Next fld
    For Each cc In doc.ContentControls
        If QCAA_TextLooksLikeCitation(cc.Range.text) Then
            startPos = cc.Range.Start
            endPos = cc.Range.End
            If endPos > startPos Then
                QCAA_AddRange startPos, endPos, "Live citation content control", "CitationField"
            End If
        End If
        Err.Clear
    Next cc
    On Error GoTo 0
End Sub

Public Function QCAA_IsBibliographyFieldCode(ByVal codeText As String) As Boolean
    codeText = UCase$(codeText)
    If InStr(1, codeText, "REFLIST", vbTextCompare) > 0 Then
        QCAA_IsBibliographyFieldCode = True
        Exit Function
    End If
    If InStr(1, codeText, "ZOTERO_BIBL", vbTextCompare) > 0 Then
        QCAA_IsBibliographyFieldCode = True
        Exit Function
    End If
    If InStr(1, codeText, "BIBLIOGRAPHY", vbTextCompare) > 0 Then
        QCAA_IsBibliographyFieldCode = True
        Exit Function
    End If
    If InStr(1, codeText, "EN.BIBL", vbTextCompare) > 0 Then
        QCAA_IsBibliographyFieldCode = True
        Exit Function
    End If
    QCAA_IsBibliographyFieldCode = False
End Function

Public Function QCAA_IsCitationFieldObject(ByVal fld As Field) As Boolean
    Dim codeText As String
    Dim resultText As String
    On Error GoTo SafeExit
    codeText = UCase$(fld.code.text)
    resultText = fld.Result.text
    If QCAA_IsCitationFieldCode(codeText) Then
        QCAA_IsCitationFieldObject = True
        Exit Function
    End If
    If InStr(1, codeText, "ADDIN", vbTextCompare) > 0 Then
        If QCAA_TextLooksLikeCitation(resultText) Then
            QCAA_IsCitationFieldObject = True
            Exit Function
        End If
    End If
    QCAA_IsCitationFieldObject = False
    Exit Function
SafeExit:
    QCAA_IsCitationFieldObject = False
End Function

Public Function QCAA_IsCitationFieldCode(ByVal codeText As String) As Boolean
    codeText = UCase$(codeText)
    If InStr(1, codeText, "CITATION", vbTextCompare) > 0 Then
        QCAA_IsCitationFieldCode = True
        Exit Function
    End If
    If InStr(1, codeText, "CSL_CITATION", vbTextCompare) > 0 Then
        QCAA_IsCitationFieldCode = True
        Exit Function
    End If
    If InStr(1, codeText, "ZOTERO_ITEM", vbTextCompare) > 0 Then
        QCAA_IsCitationFieldCode = True
        Exit Function
    End If
    If InStr(1, codeText, "ZOTERO", vbTextCompare) > 0 Then
        QCAA_IsCitationFieldCode = True
        Exit Function
    End If
    If InStr(1, codeText, "MENDELEY", vbTextCompare) > 0 Then
        QCAA_IsCitationFieldCode = True
        Exit Function
    End If
    If InStr(1, codeText, "EN.CITE", vbTextCompare) > 0 Then
        QCAA_IsCitationFieldCode = True
        Exit Function
    End If
    If InStr(1, codeText, "ENDNOTE", vbTextCompare) > 0 Then
        QCAA_IsCitationFieldCode = True
        Exit Function
    End If
    QCAA_IsCitationFieldCode = False
End Function

Public Function QCAA_TextLooksLikeCitation(ByVal txt As String) As Boolean
    Dim cleanText As String
    cleanText = QCAA_CleanParagraphText(txt)
    cleanText = Trim$(cleanText)
    If Len(cleanText) < 6 Then
        QCAA_TextLooksLikeCitation = False
        Exit Function
    End If
    If Len(cleanText) > 260 Then
        QCAA_TextLooksLikeCitation = False
        Exit Function
    End If
    If Left$(cleanText, 1) <> "(" Or Right$(cleanText, 1) <> ")" Then
        QCAA_TextLooksLikeCitation = False
        Exit Function
    End If
    QCAA_TextLooksLikeCitation = QCAA_Regex("\b((19|20)\d{2}|n\.d\.)\b").Test(cleanText)
End Function

Public Function QCAA_ParagraphContainsFields(ByVal para As Paragraph) As Boolean
    ' Counted once per paragraph per build: four separate exclusion passes ask
    ' this question, and each para.Range.Fields.count costs about 0.8 ms.
    Dim key As String
    Dim value As String
    If Not QCAA_DocFieldsKnown Then
        QCAA_DocFieldsKnown = True
        On Error Resume Next
        QCAA_DocHasFields = (para.Range.Document.Fields.count > 0)
        Err.Clear
        On Error GoTo 0
    End If
    If Not QCAA_DocHasFields Then Exit Function
    key = "f" & CStr(QCAA_ParaStart(para))
    If QCAA_ParaCacheGet(key, value) Then
        QCAA_ParagraphContainsFields = (value = "1")
        Exit Function
    End If
    On Error GoTo SafeExit
    QCAA_ParagraphContainsFields = (para.Range.Fields.count > 0)
    QCAA_ParaCachePut key, IIf(QCAA_ParagraphContainsFields, "1", "0")
    Exit Function
SafeExit:
    QCAA_ParagraphContainsFields = False
End Function

Public Function QCAA_HighlightCitationFieldsDirectly(ByVal doc As Document) As Long
    Dim fld As Field
    Dim cc As ContentControl
    Dim count As Long
    Dim oldDoc As Document
    Dim oldShowFieldCodes As Boolean
    On Error Resume Next
    If doc.Fields.Count = 0 And doc.ContentControls.Count = 0 Then
        If Err.Number = 0 Then
            On Error GoTo 0
            Exit Function
        End If
    End If
    Err.Clear
    Set oldDoc = ActiveDocument
    oldShowFieldCodes = False
    oldShowFieldCodes = ActiveWindow.View.ShowFieldCodes
    Err.Clear
    doc.Activate
    ActiveWindow.View.ShowFieldCodes = False
    count = 0
    For Each fld In doc.Fields
        If QCAA_IsCitationFieldObject(fld) Then
            fld.Result.HighlightColorIndex = wdYellow
            fld.Result.Shading.BackgroundPatternColor = wdColorYellow
            count = count + 1
        End If
        Err.Clear
    Next fld
    For Each cc In doc.ContentControls
        If QCAA_TextLooksLikeCitation(cc.Range.text) Then
            cc.Range.HighlightColorIndex = wdYellow
            cc.Range.Shading.BackgroundPatternColor = wdColorYellow
            count = count + 1
        End If
        Err.Clear
    Next cc
    If Not oldDoc Is Nothing Then oldDoc.Activate
    ' Restore the user's field-code setting instead of leaving it changed.
    ActiveWindow.View.ShowFieldCodes = oldShowFieldCodes
    On Error GoTo 0
    QCAA_HighlightCitationFieldsDirectly = count
End Function

Public Sub QCAA_AddEquationExclusions(ByVal doc As Document)
    Dim eq As oMath
    Dim ils As InlineShape
    Dim progID As String
    On Error Resume Next
    For Each eq In doc.OMaths
        QCAA_AddRange eq.Range.Start, eq.Range.End, "Equation", "Major"
        Err.Clear
    Next eq
    For Each ils In doc.InlineShapes
        progID = ""
        progID = ils.OLEFormat.progID
        If InStr(1, progID, "Equation", vbTextCompare) > 0 Then
            QCAA_AddRange ils.Range.Start, ils.Range.End, "Equation", "Major"
        End If
        Err.Clear
    Next ils
    On Error GoTo 0
End Sub

Public Sub QCAA_AddDeletedTextExclusions(ByVal doc As Document)
    ' Struck-through (rejected) and hidden text is not part of the response
    ' that is marked, so it is excluded before counting.
    Dim rng As Range
    Dim hit As Range
    Dim searchRng As Range
    Dim finder As Object
    Dim hits As Long
    On Error Resume Next
    ' Main story only. Exclusion ranges are stored in main-story coordinates,
    ' so walking NextStoryRange used to add footnote, header and text-frame
    ' offsets into the same list and could exclude or delete unrelated body
    ' text at the same offset. Note text is handled separately by
    ' QCAA_CountStoryWords, which already skips struck and hidden paragraphs.
    Set searchRng = doc.StoryRanges(wdMainTextStory)
    hits = 0
    ' Most documents have neither struck nor hidden text. One font property
    ' check avoids two full-document Find passes on every run.
    If QCAA_StoryMayHaveFormat(searchRng, 0) Then
        Set rng = searchRng.Duplicate
        With rng.Find
            .ClearFormatting
            .Text = ""
            .Replacement.Text = ""
            .Forward = True
            .Wrap = wdFindStop
            .MatchWildcards = False
            .Font.StrikeThrough = True
            Do While .Execute
                Set hit = rng.Duplicate
                QCAA_AddRange hit.Start, hit.End, "Struck-through text", "Major"
                QCAA_JudgementWords = QCAA_JudgementWords + QCAA_PatternWordCount(hit.Text)
                hits = hits + 1
                If hits > 50000 Then Exit Do
                rng.Collapse 0
            Loop
        End With
        Err.Clear
    End If
    If QCAA_StoryMayHaveFormat(searchRng, 1) Then
        Set rng = searchRng.Duplicate
        With rng.Find
            .ClearFormatting
            .Text = ""
            .Replacement.Text = ""
            .Forward = True
            .Wrap = wdFindStop
            .MatchWildcards = False
            .Font.Hidden = True
            Do While .Execute
                Set hit = rng.Duplicate
                QCAA_AddRange hit.Start, hit.End, "Hidden text", "Major"
                QCAA_JudgementWords = QCAA_JudgementWords + QCAA_PatternWordCount(hit.Text)
                hits = hits + 1
                If hits > 50000 Then Exit Do
                rng.Collapse 0
            Loop
        End With
    End If
    On Error GoTo 0
End Sub

Public Sub QCAA_AddTableCaptionExclusions(ByVal doc As Document)
    ' Captions are visual elements under the QCAA rules, whether they sit
    ' above a table, under a figure, or anywhere else in the response.
    Dim mainStory As Range
    Dim para As Paragraph
    Dim cleanText As String
    Dim rawText As String
    Dim endsWithStop As Boolean
    Dim isCaption As Boolean
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    For Each para In mainStory.Paragraphs
        rawText = QCAA_ParaClean(para)
        isCaption = False
        If QCAA_IsCaptionStyleParagraph(para) Then
            isCaption = True
        ElseIf QCAA_TextCouldBeCaptionOrSource(rawText) Then
            ' A cheap superset test: only paragraphs that could be a caption or
            ' source line reach the style checks and the caption regex.
            If Not QCAA_IsHeadingStyleParagraph(para) Then
                cleanText = QCAA_ParaHeading(para)
                endsWithStop = (Right$(Trim$(rawText), 1) = ".")
                ' A line in a heading style is a heading, not a caption, even
                ' when its wording looks like one ("Table of results by site").
                If QCAA_IsSourceOrBylineText(rawText) Or _
                   QCAA_IsTableOrFigureCaption(cleanText, endsWithStop) Then
                    isCaption = True
                End If
            End If
        End If
        If isCaption Then
            ' Test containment before adding the range: after adding, the
            ' range always contains itself and every caption would be skipped.
            ' Only count it towards the worst case when it is not already
            ' inside an excluded section, or the contents heading and reference
            ' list would inflate the worst-case figure.
            If Not QCAA_IsInsideExistingMajorRange(QCAA_ParaStart(para), para.Range.End) Then
                QCAA_JudgementWords = QCAA_JudgementWords + QCAA_PatternWordCount(cleanText)
            End If
            QCAA_AddRange QCAA_ParaStart(para), para.Range.End, "Table/Figure caption", "Major"
        End If
    Next para
End Sub

Public Function QCAA_IsCaptionStyleParagraph(ByVal para As Paragraph) As Boolean
    ' Word's own Caption style is used only for captions, so it is definitive.
    ' Compare against the built-in style object as well as the localised name:
    ' "Beschriftung" or "Légende" does not start with "caption". Comparing with
    ' the wdStyleCaption constant works in every UI language.
    QCAA_IsCaptionStyleParagraph = QCAA_ParaIsCaptionStyle(para)
End Function

Public Function QCAA_IsHeadingStyleParagraph(ByVal para As Paragraph) As Boolean
    ' Only the style is inspected: a bold, short, full-stop-less caption reads
    ' like a heading under the layout tests, so those must not veto captions.
    ' OutlineLevel catches localised heading styles ("Überschrift 1").
    QCAA_IsHeadingStyleParagraph = QCAA_ParaIsHeadingStyle(para)
End Function

Public Function QCAA_TextCouldBeCaptionOrSource(ByVal rawText As String) As Boolean
    ' Superset test for every caption label and source/byline opener. A False
    ' result is definitive, so the caller can skip the expensive style and
    ' regex checks for ordinary body paragraphs.
    Dim probe As String
    probe = LCase$(Left$(Trim$(rawText), 60))
    If Len(probe) = 0 Then Exit Function
    If InStr(probe, "table") > 0 Or InStr(probe, "figure") > 0 Or _
       InStr(probe, "fig") > 0 Or InStr(probe, "map") > 0 Or _
       InStr(probe, "diagram") > 0 Or InStr(probe, "chart") > 0 Or _
       InStr(probe, "plate") > 0 Or InStr(probe, "graph") > 0 Or _
       InStr(probe, "photo") > 0 Or InStr(probe, "image") > 0 Or _
       InStr(probe, "source") > 0 Or InStr(probe, "adapted") > 0 Or _
       InStr(probe, "reproduced") > 0 Or InStr(probe, "data from") > 0 Or _
       InStr(probe, "by") > 0 Then
        QCAA_TextCouldBeCaptionOrSource = True
    End If
End Function

Public Function QCAA_IsSourceOrBylineText(ByVal rawText As String) As Boolean
    ' "Source: raw data from trial 2" and "Photo by E. Carroll" are visual
    ' elements. A prose sentence that happens to start with "By" is not, so
    ' the name after "by" must be capitalised and the line must be short.
    Dim clean As String
    QCAA_IsSourceOrBylineText = False
    clean = Trim$(rawText)
    If Len(clean) = 0 Then Exit Function
    If QCAA_TextWordCount(clean) > 14 Then Exit Function
    If QCAA_Regex("^(source|adapted from|reproduced from|data from)\s*[:\-" & ChrW(8211) & ChrW(8212) & "]\s*\S").Test(LCase$(clean)) Then
        QCAA_IsSourceOrBylineText = True
        Exit Function
    End If
    If QCAA_Regex("^((words|written|illustration|illustrated|photo|photos|image|images|drawing|diagram)\s+by|by)\s+[A-Z]").Test(clean) Then
        QCAA_IsSourceOrBylineText = True
    End If
End Function

Public Function QCAA_CaptionLabelPattern() As String
    ' The single-letter branch is for labels such as "Figure A" or "Table b".
    ' It must not match the first letter of the next word: a heading like
    ' "Table with citations inside" used to be read as the caption "Table w".
    QCAA_CaptionLabelPattern = "^(table|figure|fig|map|diagram|chart|plate|graph|photo|image)\s*" & _
                               "(\d+([.\-]\d+)*|[ivxlc]+|[a-z](?![a-z]))"
End Function

Public Function QCAA_IsTableOrFigureCaption(ByVal cleanText As String, _
                                            Optional ByVal endsWithFullStop As Boolean = False) As Boolean
    ' A caption is a short label: keyword, number or letter, then the caption
    ' text ("Table 1, Raw and processed results."). A body sentence that
    ' merely starts with "Table 2" ("Table 2 shows the mean rate.") is not a
    ' caption.
    Dim clean As String
    Dim wordCount As Long
    clean = Trim$(LCase$(cleanText))
    If Len(clean) = 0 Then Exit Function
    wordCount = QCAA_TextWordCount(clean)
    If wordCount > 25 Then Exit Function
    ' Two or more sentence stops means prose, not a caption.
    If QCAA_Regex("[.!?]\s+[a-z0-9]").Test(clean) Then Exit Function
    If Not QCAA_Regex(QCAA_CaptionLabelPattern()).Test(clean) Then Exit Function
    ' A separator after the label makes it a caption beyond doubt.
    If QCAA_Regex(QCAA_CaptionLabelPattern() & "\s*[,.:;\-" & Chr(150) & Chr(151) & "]\s*\S").Test(clean) Then
        QCAA_IsTableOrFigureCaption = True
        Exit Function
    End If
    ' No separator: accept only a short label line that does not read on as a
    ' sentence ("Table 1 Raw and processed results").
    If endsWithFullStop Then Exit Function
    If wordCount > 14 Then Exit Function
    If QCAA_Regex("(shows|illustrates|indicates|demonstrates|depicts|compares|" & _
                  "summarises|summarizes|presents|outlines|explains|details|" & _
                  "gives|lists|contains|charts)\b").Test(clean) Then Exit Function
    QCAA_IsTableOrFigureCaption = True
End Function

Public Sub QCAA_AddContentsParagraphExclusions(ByVal doc As Document)
    Dim ranges As Collection
    Dim item As Variant
    Dim rng As Range
    Set ranges = QCAA_GetContentsParagraphRanges(doc)
    For Each item In ranges
        Set rng = item
        QCAA_AddRange rng.Start, rng.End, "Contents / Table of Contents", "Major"
    Next item
End Sub

Public Function QCAA_GetContentsParagraphRanges(ByVal doc As Document) As Collection
    ' More than one block is possible: a Contents page is often followed by a
    ' separate List of Figures / List of Tables. The old version stopped at
    ' the first non-contents paragraph and counted those later blocks. A block
    ' ends at an unrelated paragraph and the scan then looks for the next
    ' contents heading, with per-block limits so body text cannot be swallowed.
    Dim ranges As Collection
    Dim mainStory As Range
    Dim para As Paragraph
    Dim cleanText As String
    Dim inBlock As Boolean
    Dim blockStart As Long
    Dim checkedInBlock As Long
    Set ranges = New Collection
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    inBlock = False
    For Each para In mainStory.Paragraphs
        If inBlock Then
            checkedInBlock = checkedInBlock + 1
            If checkedInBlock > 80 Or QCAA_ParaStart(para) > blockStart + 25000 Then
                inBlock = False
            ElseIf QCAA_IsLikelyContentsParagraph(para) Or QCAA_IsBlankOrPageBreakParagraph(para) Then
                ranges.Add doc.Range(QCAA_ParaStart(para), para.Range.End)
            Else
                inBlock = False
            End If
        End If
        If Not inBlock Then
            If QCAA_IsTOCStyleParagraph(para) Then
                inBlock = True
                blockStart = QCAA_ParaStart(para)
                checkedInBlock = 0
                ranges.Add doc.Range(QCAA_ParaStart(para), para.Range.End)
            ElseIf QCAA_MayBeContentsHeading(para) Then
                ' Contents headings are short; a long body paragraph cannot be
                ' one, so skip the normalisation and regex work for it.
                cleanText = QCAA_ParaHeading(para)
                If QCAA_IsContentsHeading(cleanText) Then
                    inBlock = True
                    blockStart = QCAA_ParaStart(para)
                    checkedInBlock = 0
                    ranges.Add doc.Range(QCAA_ParaStart(para), para.Range.End)
                End If
            End If
        End If
    Next para
    Set QCAA_GetContentsParagraphRanges = ranges
End Function

Public Function QCAA_IsContentsHeading(ByVal cleanText As String) As Boolean
    cleanText = Trim$(LCase$(cleanText))
    Select Case cleanText
        Case "contents", "table of contents", "contents page", _
             "list of figures", "list of tables", "figures", "tables"
            QCAA_IsContentsHeading = True
            Exit Function
    End Select
    QCAA_IsContentsHeading = False
End Function

Private Function QCAA_MayBeContentsHeading(ByVal para As Paragraph) As Boolean
    ' Every heading QCAA_IsContentsHeading accepts contains one of these words,
    ' and normalising a heading cannot invent letters, so this is a safe filter.
    ' It avoids three regex calls per paragraph on the whole document.
    Dim rawText As String
    rawText = QCAA_ParaRaw(para)
    If Len(rawText) > 300 Then Exit Function
    QCAA_MayBeContentsHeading = (InStr(1, rawText, "content", vbTextCompare) > 0) Or _
                                (InStr(1, rawText, "figure", vbTextCompare) > 0) Or _
                                (InStr(1, rawText, "table", vbTextCompare) > 0)
End Function

Public Function QCAA_IsTOCStyleParagraph(ByVal para As Paragraph) As Boolean
    ' The localised name is checked first; the built-in style comparisons are
    ' the fallback for languages where the name does not start with "toc".
    QCAA_IsTOCStyleParagraph = QCAA_ParaIsTOCStyle(para)
End Function

Public Function QCAA_IsBlankOrPageBreakParagraph(ByVal para As Paragraph) As Boolean
    Dim txt As String
    txt = QCAA_ParaCountText(para)
    txt = Replace(txt, Chr(13), "")
    txt = Replace(txt, Chr(7), "")
    txt = Replace(txt, Chr(11), "")
    txt = Replace(txt, Chr(12), "")
    txt = Replace(txt, vbTab, "")
    txt = Replace(txt, Chr(160), "")
    txt = Trim$(txt)
    QCAA_IsBlankOrPageBreakParagraph = (Len(txt) = 0)
End Function

Public Function QCAA_IsLikelyContentsParagraph(ByVal para As Paragraph) As Boolean
    Dim rawText As String
    Dim cleanText As String
    Dim wordCount As Long
    Dim endsWithPage As Boolean
    rawText = QCAA_ParaCountText(para)
    cleanText = QCAA_ParaClean(para)
    If Len(cleanText) = 0 Then
        QCAA_IsLikelyContentsParagraph = True
        Exit Function
    End If
    If QCAA_IsTOCStyleParagraph(para) Then
        QCAA_IsLikelyContentsParagraph = True
        Exit Function
    End If
    ' Every remaining branch needs a trailing page number. Compute it once and
    ' leave body paragraphs immediately instead of word-counting every one.
    endsWithPage = QCAA_EndsWithPageNumber(cleanText)
    If Not endsWithPage Then Exit Function
    If InStr(1, cleanText, "..", vbTextCompare) > 0 Then
        QCAA_IsLikelyContentsParagraph = True
        Exit Function
    End If
    If InStr(rawText, vbTab) > 0 Then
        QCAA_IsLikelyContentsParagraph = True
        Exit Function
    End If
    wordCount = QCAA_TextWordCount(cleanText)
    If wordCount <= 12 Then QCAA_IsLikelyContentsParagraph = True
End Function

Public Function QCAA_EndsWithPageNumber(ByVal txt As String) As Boolean
    ' Reads back from the end of the text to the last run of digits. No
    ' Replace/Split loops, so it cannot stall on odd whitespace.
    Dim i As Long
    Dim ch As String
    Dim digits As String
    txt = Trim$(txt)
    If Len(txt) = 0 Then Exit Function
    For i = Len(txt) To 1 Step -1
        ch = Mid$(txt, i, 1)
        If QCAA_IsDigit(ch) Then
            digits = ch & digits
        ElseIf ch = "." Or ch = "-" Or ch = " " Or ch = Chr(160) Then
            If Len(digits) > 0 Then Exit For
        Else
            Exit Function
        End If
    Next i
    QCAA_EndsWithPageNumber = (Len(digits) > 0)
End Function

Public Sub QCAA_AddNamedSectionExclusions(ByVal doc As Document)
    ' Single pass over the paragraphs: opening a second paragraph enumerator
    ' inside the first (the old FindSectionEnd helper) makes Word hang.
    '
    ' Section heads are only trusted when they look like a heading, sit in the
    ' last part of the document and are short. Without that guard a body
    ' sentence such as "References made to the data..." removed the rest of
    ' the response from the count.
    Dim mainStory As Range
    Dim para As Paragraph
    Dim cleanText As String
    Dim abstractStart As Long
    Dim abstractActive As Boolean
    Dim abstractWords As Long
    Dim previousBlank As Boolean
    Dim paraWords As Long
    Dim paraIndex As Long
    Dim refEnd As Long
    Dim rawText As String
    Dim skipHeading As Boolean
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    abstractActive = False
    abstractStart = 0
    For Each para In mainStory.Paragraphs
        paraIndex = paraIndex + 1
        If paraIndex Mod 100 = 0 Then DoEvents
        rawText = QCAA_ParaRaw(para)
        ' A reference, appendix or abstract heading is short. Skipping long
        ' body paragraphs here avoids normalising and word-counting all of them.
        skipHeading = (Not abstractActive And Len(rawText) > 300)
        If Not skipHeading Then
            cleanText = QCAA_ParaHeading(para)
            paraWords = QCAA_ParaWordCount(para)
            If abstractActive Then
                ' The abstract ends at the next heading, at a long paragraph or at
                ' a blank line once enough abstract text has been read. The old
                ' 20000-character cap could swallow the whole response when the
                ' abstract was followed by plain body text.
                If QCAA_IsHeadingParagraph(para) Or QCAA_IsReferenceHeading(cleanText) Or _
                   QCAA_IsAppendixHeading(cleanText) Or paraWords > 60 Or _
                   (QCAA_ParaStart(para) - abstractStart) > 3000 Or _
                   (previousBlank And abstractWords >= 40) Then
                    QCAA_AddRange abstractStart, QCAA_ParaStart(para), "Abstract", "Major"
                    abstractActive = False
                Else
                    abstractWords = abstractWords + paraWords
                End If
            End If
            If Not abstractActive Then
                If Not QCAA_IsLikelyContentsParagraph(para) And Not QCAA_IsTOCStyleParagraph(para) Then
                    If QCAA_IsAbstractHeading(cleanText) Then
                        abstractStart = QCAA_ParaStart(para)
                        abstractWords = 0
                        abstractActive = True
                    ElseIf QCAA_IsReferenceHeading(cleanText) Then
                        If QCAA_IsTerminalSectionHeading(para, cleanText, mainStory) Then
                            If QCAA_FollowingLooksBibliographic(doc, para.Range.End, mainStory.End) Then
                                ' 60 rather than 120 characters: a short response
                                ' with two reference entries ends inside 120 and
                                ' used to keep its whole reference list.
                                If mainStory.End - QCAA_ParaStart(para) > 60 Then
                                    ' An appendix placed after the reference list
                                    ' is a separate section: the reference range
                                    ' must stop where the appendix starts.
                                    refEnd = QCAA_FindAppendixStart(doc, para.Range.End, mainStory.End)
                                    QCAA_AddRange QCAA_ParaStart(para), refEnd, "Reference list / bibliography", "Major"
                                    If refEnd < mainStory.End Then
                                        QCAA_AddRange refEnd, mainStory.End, "Appendix / appendices", "Major"
                                    End If
                                    Exit For
                                End If
                            End If
                        End If
                    ElseIf QCAA_IsAppendixHeading(cleanText) Then
                        If QCAA_IsTerminalSectionHeading(para, cleanText, mainStory) Then
                            If mainStory.End - QCAA_ParaStart(para) > 60 Then
                                QCAA_AddRange QCAA_ParaStart(para), mainStory.End, "Appendix / appendices", "Major"
                                Exit For
                            End If
                        End If
                    End If
                End If
            End If
        End If
        previousBlank = (Len(Trim$(QCAA_ParaClean(para))) = 0)
    Next para
    If abstractActive Then
        QCAA_AddRange abstractStart, mainStory.End, "Abstract", "Major"
    End If
End Sub

Public Sub QCAA_AddTrailingReferenceExclusions(ByVal doc As Document)
    ' A reference list with no heading above it used to be counted in full.
    ' Keeping only the last unbroken run of reference-like paragraphs at the
    ' end of the response marks it without needing a heading. Two entries are
    ' required and at least one must be unmistakable, so two body paragraphs
    ' that happen to quote a link are not removed.
    Dim mainStory As Range
    Dim para As Paragraph
    Dim cleanText As String
    Dim runStart As Long
    Dim runEnd As Long
    Dim runCount As Long
    Dim runStrong As Long
    Dim paraIndex As Long
    Dim totalParas As Long
    Dim i As Long
    Dim started As Boolean
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    runStart = 0
    runEnd = 0
    runCount = 0
    runStrong = 0
    started = False
    ' The run must end at the document end. Walking backwards finds it without
    ' reading and regex-testing every paragraph in the response.
    totalParas = mainStory.Paragraphs.Count
    For i = totalParas To 1 Step -1
        paraIndex = paraIndex + 1
        If paraIndex Mod 100 = 0 Then DoEvents
        Set para = mainStory.Paragraphs(i)
        cleanText = QCAA_ParaClean(para)
        If Len(cleanText) = 0 Then
            ' Blank lines between entries are allowed; trailing blanks are
            ' ignored until the last reference entry is found.
        ElseIf QCAA_LooksLikeReferenceEntry(cleanText) And Not QCAA_IsHeadingParagraph(para) Then
            If Not started Then
                runEnd = para.Range.End
                started = True
            End If
            runStart = QCAA_ParaStart(para)
            runCount = runCount + 1
            If QCAA_IsStrongReferenceEntry(cleanText) Then runStrong = runStrong + 1
        Else
            Exit For
        End If
    Next i
    If runCount >= 2 And runStrong >= 1 Then
        If runEnd - runStart > 40 Then
            QCAA_AddRange runStart, runEnd, "Trailing reference list", "Major"
        End If
    End If
End Sub

Public Function QCAA_FindAppendixStart(ByVal doc As Document, _
                                       ByVal fromPos As Long, _
                                       ByVal defaultEnd As Long) As Long
    ' Returns the start of the first appendix heading after fromPos, or
    ' defaultEnd when the reference list really does run to the end.
    Dim para As Paragraph
    Dim cleanText As String
    QCAA_FindAppendixStart = defaultEnd
    For Each para In doc.StoryRanges(wdMainTextStory).Paragraphs
        If QCAA_ParaStart(para) >= fromPos Then
            cleanText = QCAA_ParaHeading(para)
            If QCAA_IsAppendixHeading(cleanText) Then
                If QCAA_TextWordCount(cleanText) <= 6 Then
                    QCAA_FindAppendixStart = QCAA_ParaStart(para)
                    Exit Function
                End If
            End If
        End If
    Next para
End Function

Public Function QCAA_LooksLikeReferenceEntry(ByVal txt As String) As Boolean
    ' Deliberately biased towards "is a reference": a missed entry costs 30 to
    ' 80 words, a wrongly excluded prose paragraph costs about 20.
    Dim clean As String
    QCAA_LooksLikeReferenceEntry = False
    clean = Trim$(txt)
    If Len(clean) < 8 Then Exit Function
    If Len(clean) > 400 Then Exit Function
    If QCAA_Regex("(https?://|www\.|doi\.org/|doi:\s*10\.)").Test(clean) Then
        ' A short line carrying a link is an entry; running prose that quotes
        ' a link runs to several sentences.
        If QCAA_SentenceEndCount(clean) <= 3 Then QCAA_LooksLikeReferenceEntry = True
        Exit Function
    End If
    If QCAA_APAReferenceStart(clean) Then
        QCAA_LooksLikeReferenceEntry = True
        Exit Function
    End If
    If QCAA_Regex("\((19|20)\d{2}[a-z]?\)").Test(clean) Then
        If QCAA_Regex("(Retrieved|Accessed|Available\s+(at|from)|ISBN|ISSN|Press|Journal|Vols?\.|Eds?\.|Trans\.)").Test(clean) Then
            If QCAA_SentenceEndCount(clean) <= 4 Then QCAA_LooksLikeReferenceEntry = True
        End If
    End If
End Function

Public Function QCAA_IsStrongReferenceEntry(ByVal txt As String) As Boolean
    Dim clean As String
    QCAA_IsStrongReferenceEntry = False
    clean = Trim$(txt)
    If Len(clean) = 0 Then Exit Function
    If QCAA_APAReferenceStart(clean) Then
        QCAA_IsStrongReferenceEntry = True
        Exit Function
    End If
    If QCAA_Regex("(retrieved|accessed|available\s+(at|from)|doi|isbn|issn|reprinted|revised)").Test(clean) Then
        QCAA_IsStrongReferenceEntry = True
        Exit Function
    End If
    If QCAA_Regex("(https?://|www\.)").Test(clean) Then
        If QCAA_TextWordCount(clean) <= 8 Then
            If Not QCAA_Regex("^(I|We|My|Our|It|This|That|They) ").Test(clean) Then
                QCAA_IsStrongReferenceEntry = True
            End If
        End If
    End If
End Function

Public Function QCAA_APAReferenceStart(ByVal txt As String) As Boolean
    ' "Smith, J. (2020)." and "Australian Bureau of Statistics (2026)."
    Dim capitalised As String
    capitalised = "(\s+([A-Z][A-Za-z" & Chr(39) & "\-]+|of|the|and|for|in|on|at|to)){0,6}"
    QCAA_APAReferenceStart = QCAA_Regex("^[A-Z][A-Za-z" & Chr(39) & "\-]+" & _
                                        "((\s*,)?\s*[A-Z]\.)*" & capitalised & _
                                        "\s*\((19|20)\d{2}[a-z]?\)").Test(txt)
End Function

Public Function QCAA_SentenceEndCount(ByVal txt As String) As Long
    QCAA_SentenceEndCount = QCAA_Regex("[.!?](\s|$)").Execute(txt).count
End Function

Public Function QCAA_FollowingLooksBibliographic(ByVal doc As Document, _
                                                 ByVal fromPos As Long, _
                                                 ByVal storyEnd As Long) As Boolean
    ' A reference heading is only believed when the text under it actually
    ' looks like a reference list. Two lines carrying a year or a web address
    ' is enough. Without this, a bold body line such as "References made to
    ' the data" deleted the rest of the response from the count.
    Dim span As Long
    Dim region As String
    Dim entries() As String
    Dim i As Long
    Dim hits As Long
    Dim entry As String
    Dim yearRegex As Object
    QCAA_FollowingLooksBibliographic = False
    span = storyEnd - fromPos
    If span <= 0 Then Exit Function
    If span > 4000 Then span = 4000
    On Error Resume Next
    region = doc.Range(fromPos, fromPos + span).text
    On Error GoTo 0
    If Len(region) = 0 Then Exit Function
    Set yearRegex = QCAA_Regex("(19|20)\d{2}")
    entries = Split(region, Chr(13))
    For i = LBound(entries) To UBound(entries)
        entry = Trim$(entries(i))
        If Len(entry) > 8 Then
            If yearRegex.Test(entry) Then
                hits = hits + 1
            ElseIf InStr(1, entry, "http", vbTextCompare) > 0 Then
                hits = hits + 1
            End If
            If hits >= 2 Then
                QCAA_FollowingLooksBibliographic = True
                Exit Function
            End If
        End If
    Next i
End Function

Public Function QCAA_IsTerminalSectionHeading(ByVal para As Paragraph, _
                                              ByVal cleanText As String, _
                                              ByVal mainStory As Range) As Boolean
    ' A reference list or appendix only ever appears at the end of a response.
    ' Requiring a late position, a short heading-shaped line and no closing
    ' full stop stops a body sentence such as "Appendix A contains the data."
    ' from deleting the rest of the document.
    Dim span As Long
    Dim wordCount As Long
    Dim lastChar As String
    QCAA_IsTerminalSectionHeading = False
    span = mainStory.End - mainStory.Start
    If span <= 0 Then Exit Function
    ' 15% rather than 45%: in a short response the reference list can start a
    ' quarter of the way down, and it was then counted in full. The heading
    ' test and the "two reference-shaped lines follow" test still guard the
    ' mid-document case.
    If (QCAA_ParaStart(para) - mainStory.Start) < span * 0.15 Then Exit Function
    wordCount = QCAA_TextWordCount(cleanText)
    If wordCount = 0 Then Exit Function
    If wordCount > 6 Then Exit Function
    If Len(cleanText) > 90 Then Exit Function
    lastChar = Right$(Trim$(cleanText), 1)
    If lastChar = "." Or lastChar = "?" Or lastChar = "!" Then Exit Function
    If QCAA_IsHeadingParagraph(para) Then
        QCAA_IsTerminalSectionHeading = True
        Exit Function
    End If
    ' A one or two word line at the end of the document is a heading even when
    ' it carries no heading formatting.
    If wordCount <= 2 Then QCAA_IsTerminalSectionHeading = True
End Function
Public Function QCAA_IsAbstractHeading(ByVal cleanText As String) As Boolean
    cleanText = Trim$(LCase$(cleanText))
    If cleanText = "abstract" Then
        QCAA_IsAbstractHeading = True
    ElseIf Left$(cleanText, 9) = "abstract " Then
        ' "Abstract (continued)" and "Abstract - extended" are still the
        ' abstract heading; the old exact match counted them as body text.
        QCAA_IsAbstractHeading = (QCAA_TextWordCount(cleanText) <= 4)
    Else
        QCAA_IsAbstractHeading = False
    End If
End Function

Public Function QCAA_IsReferenceHeading(ByVal cleanText As String) As Boolean
    cleanText = Trim$(LCase$(cleanText))
    Select Case cleanText
        Case "reference", "references", "reference list", "list of references", _
             "bibliography", "works cited", "references cited", "literature cited", _
             "works consulted", "sources", "source list"
            QCAA_IsReferenceHeading = True
            Exit Function
    End Select
    If QCAA_TextWordCount(cleanText) <= 3 Then
        If Left$(cleanText, 10) = "references" Then
            QCAA_IsReferenceHeading = True
            Exit Function
        End If
        If Left$(cleanText, 14) = "reference list" Then
            QCAA_IsReferenceHeading = True
            Exit Function
        End If
        If Left$(cleanText, 12) = "bibliography" Then
            QCAA_IsReferenceHeading = True
            Exit Function
        End If
    End If
    QCAA_IsReferenceHeading = False
End Function

Public Function QCAA_IsAppendixHeading(ByVal cleanText As String) As Boolean
    cleanText = Trim$(LCase$(cleanText))
    Select Case cleanText
        Case "appendix", "appendixes", "appendices", "annex", "annexes", _
             "annexure", "annexures", "attachment", "attachments"
            QCAA_IsAppendixHeading = True
            Exit Function
    End Select
    If QCAA_TextWordCount(cleanText) <= 8 Then
        Dim prefixes As Variant
        Dim prefix As Variant
        prefixes = Array("appendix ", "appendixes ", "appendices ", "annex ", _
                         "annexes ", "annexure ", "annexures ", "attachment ", "attachments ")
        For Each prefix In prefixes
            If Left$(cleanText, Len(CStr(prefix))) = CStr(prefix) Then
                QCAA_IsAppendixHeading = True
                Exit Function
            End If
        Next prefix
    End If
    QCAA_IsAppendixHeading = False
End Function

Public Function QCAA_IsHeadingParagraph(ByVal para As Paragraph) As Boolean
    Dim styleName As String
    Dim txt As String
    Dim wordCount As Long
    Dim isBold As Boolean
    Dim fontSize As Single
    Dim outline As Long
    styleName = QCAA_ParaStyleName(para)
    outline = QCAA_ParaOutline(para)
    ' Word returns wdUndefined (9999999) for mixed formatting. Comparing
    ' "Bold <> 0" treated that as bold, so a body paragraph with one bold word
    ' could be read as a heading. Require the whole paragraph to be bold.
    isBold = QCAA_ParaBold(para)
    fontSize = QCAA_ParaFontSize(para)
    txt = QCAA_ParaClean(para)
    If Len(txt) = 0 Then
        QCAA_IsHeadingParagraph = False
        Exit Function
    End If
    If QCAA_IsTOCStyleParagraph(para) Or QCAA_IsLikelyContentsParagraph(para) Then
        QCAA_IsHeadingParagraph = False
        Exit Function
    End If
    If Left$(styleName, 7) = "heading" Then
        QCAA_IsHeadingParagraph = True
        Exit Function
    End If
    If outline >= wdOutlineLevel1 And outline <= wdOutlineLevel9 Then
        QCAA_IsHeadingParagraph = True
        Exit Function
    End If
    wordCount = QCAA_TextWordCount(txt)
    If wordCount <= 10 And Len(txt) <= 120 Then
        If Right$(txt, 1) <> "." Then
            If isBold Or fontSize >= 13 Then
                QCAA_IsHeadingParagraph = True
                Exit Function
            End If
        End If
    End If
    QCAA_IsHeadingParagraph = False
End Function

Public Function QCAA_YearTokenPattern() As String
    ' 2021, 2021a, n.d. and its spacing variants.
    QCAA_YearTokenPattern = "(?:(?:19|20)\d{2}[a-z]?|n\.?\s*d\.?)"
End Function

Public Function QCAA_CitationNamePattern() As String
    ' One name word: Smith, O'Brien, Queensland.
    QCAA_CitationNamePattern = "[A-Z][A-Za-z" & Chr(39) & ChrW(8217) & "\-]+"
End Function

Public Function QCAA_CitationPagePattern() As String
    ' APA uses a comma before a locator ("p. 4"); Harvard often omits it and
    ' may cite a paragraph, chapter or figure instead of a page. The comma is
    ' optional and the locator vocabulary is wider, so both styles match.
    Dim loc As String
    loc = "(?:pp?|para|paras|ch|chap|sec|sect|fig|tbl|table)\.?\s*" & _
          "(?:\d+|[ivxlc]+)(?:\s*[-\" & ChrW(8211) & ChrW(8212) & "]\s*(?:\d+|[ivxlc]+))?"
    QCAA_CitationPagePattern = "(?:\s*,?\s*" & loc & ")?"
End Function

Public Function QCAA_CitationPatterns() As Variant
    ' Ordered cascade, ported from the Python version of this tool. The first
    ' pattern to claim a stretch of text wins, so the specific shapes come
    ' before the loose "capitalised text followed by a year" shapes.
    '
    ' Why so many: an APA in-text citation can be
    '   (Smith, 2020)                              simple
    '   (Smith & Jones, 2020, p. 4)                two authors with a page
    '   (Smith et al., 2020)                       three or more authors
    '   (Smith, 2019, 2020)                        same author, two years
    '   (Smith, 2020; Jones, 2021)                 two sources at once
    '   (Exposure Draft, n.d.)                     multi-word author, no date
    '   (A Guide to All Schools in Brisbane, Queensland - Australian
    '    Schools Directory, 2021)                  web page title as author
    '   According to the AKG First Job to Future Career Report Australia
    '    (n.d.), ...                               narrative form
    ' and every one of these was previously counted as body text.
    Dim nameP As String
    Dim yr As String
    Dim pageP As String
    Dim pats(0 To 14) As String
    nameP = QCAA_CitationNamePattern()
    yr = QCAA_YearTokenPattern()
    pageP = QCAA_CitationPagePattern()

    ' Author-year separator is "\s*,?\s*" throughout: APA uses a comma
    ' ("Smith, 2020") and Harvard usually omits it ("Smith 2020"). QCAA does
    ' not prescribe a style, so both are excluded from the count.
    '
    ' 1. Author, year, page.
    pats(0) = "\(\s*" & nameP & "(?:\s*,\s*" & nameP & ")*" & _
              "(?:\s*,?\s*(?:&|and)\s+" & nameP & ")?" & _
              "(?:\s+et\s+al\.?)?" & _
              "\s*,?\s*" & yr & pageP & "\s*\)"
    ' 2. Same author, several years.
    pats(1) = "\(\s*" & nameP & "\s*,?\s*" & yr & _
              "(?:\s*(?:,|\s)\s*" & yr & ")+\s*\)"
    ' 3. Several sources separated by semicolons.
    pats(2) = "\(\s*" & nameP & "(?:\s+(?:&|and)\s+" & nameP & ")?" & _
              "(?:\s+et\s+al\.?)?" & "\s*,?\s*" & yr & pageP & _
              "(?:\s*;\s*" & nameP & "(?:\s+(?:&|and)\s+" & nameP & ")?" & _
              "(?:\s+et\s+al\.?)?" & "\s*,?\s*" & yr & pageP & ")+\s*\)"
    ' 4. Secondary source: (Smith, 2020, as cited in Jones, 2021).
    pats(3) = "\(\s*" & nameP & "(?:\s*,?\s*(?:&|and)\s+" & nameP & ")?" & _
              "\s*,?\s*" & yr & "\s*,?\s+as\s+cited\s+in\s+" & nameP & _
              "(?:\s*,?\s*(?:&|and)\s+" & nameP & ")?" & "\s*,?\s*" & yr & "\s*\)"
    ' 5. Three or more authors listed in full.
    pats(4) = "\(\s*" & nameP & "(?:\s*(?:,|&|and)\s*" & nameP & ")+" & _
              "(?:\s*,?\s*&?\s*" & nameP & ")?" & _
              "\s*,?\s*" & yr & pageP & "\s*\)"
    ' 6. Et al.
    pats(5) = "\(\s*" & nameP & "\s+et\s+al\.?\s*,?\s*" & yr & pageP & "\s*\)"
    ' 7. Single-word author, no date.
    pats(6) = "\(\s*" & nameP & "(?:\s+(?:&|and)\s+" & nameP & ")?" & _
              "(?:\s+et\s+al\.?)?" & "\s*,?\s*" & yr & pageP & "\s*\)"
    ' 8. Multi-word author, no date: (Exposure Draft, n.d.).
    pats(7) = "\(\s*" & nameP & "(?:\s+[A-Za-z][A-Za-z" & Chr(39) & ChrW(8217) & "\-]+){1,8}" & _
              "\s*\.?\s*,?\s*n\.?\s*d\.?" & pageP & "\s*\)"
    ' 9. Plain (Author, year) and (Author year).
    pats(8) = "\(\s*" & nameP & "\s*,?\s*" & yr & pageP & "\s*\)"
    ' 10. A few capitalised words then a year (Harvard corporate author).
    pats(9) = "\(\s*" & nameP & "(?:\s+" & nameP & "){0,5}\s*\.?\s*,?\s*" & yr & pageP & "\s*\)"
    ' 11. A web page title used as the author, anything up to a year. The comma
    ' stays required here: with the comma optional this broad pattern also
    ' matches ordinary prose such as "(the campaign began 2020)".
    pats(10) = "\(\s*[A-Z][^()]{0,120}?,\s*" & yr & pageP & "\s*\)"
    ' 12. Organisation name as author.
    pats(11) = "\(\s*" & nameP & "(?:\s+" & nameP & "){1,6}\s*,?\s*" & yr & pageP & "\s*\)"
    ' 13. Narrative form with a title: "According to the AKG Report (n.d.)".
    pats(12) = "\b(?!(?:According|As|However|Therefore|Thus|Moreover|Furthermore|Additionally|Although|While|When|Where|Since|Because|Despite|Besides|Also|In|Of|On|At|By|For|From|With|This|These|That|Those|It)\b)" & _
               nameP & "(?:\s+(?:" & nameP & "|[A-Z]\.|of|the|to|in|on|at|for|and|by|with|from|a|an)){1,12}" & _
               "\s+\((?:n\.?\s*d\.?|" & yr & ")" & pageP & "\)"
    ' 14. Narrative form: "Smith (2020)".
    pats(13) = "\b" & nameP & "(?:\s+(?:and|&)\s+" & nameP & "|\s+et\s+al\.?)?" & _
               "\s+\(" & yr & pageP & "\)"
    ' 15. Narrative form with no date: "Smith (n.d.)".
    pats(14) = "\b" & nameP & "(?:\s+(?:and|&)\s+" & nameP & "|\s+et\s+al\.?)?" & _
               "\s+\(n\.?\s*d\.?" & pageP & "\)"
    QCAA_CitationPatterns = pats
End Function

Public Function QCAA_CitationPatternCombined() As String
    ' One alternation for the highlighter and the notes counter, which only
    ' need "is this word inside a citation" and not the ordered cascade.
    Dim pats As Variant
    Dim i As Long
    Dim combined As String
    pats = QCAA_CitationPatterns()
    For i = LBound(pats) To UBound(pats)
        If Len(combined) > 0 Then combined = combined & "|"
        combined = combined & "(?:" & CStr(pats(i)) & ")"
    Next i
    QCAA_CitationPatternCombined = combined
End Function

Public Function QCAA_RegexCase(ByVal pattern As String) As Object
    ' Cached case-sensitive RegExp. QCAA_Regex runs with IgnoreCase on, which
    ' would make "[A-Z]" match ordinary words and turn every sentence with a
    ' year in brackets into a "citation".
    Dim rx As Object
    If Len(pattern) = 0 Then pattern = "."
    If QCAA_RegexCaseCache Is Nothing Then Set QCAA_RegexCaseCache = New Collection
    On Error Resume Next
    Set rx = QCAA_RegexCaseCache(pattern)
    On Error GoTo 0
    If rx Is Nothing Then
        Set rx = CreateObject("VBScript.RegExp")
        rx.Global = True
        rx.IgnoreCase = False
        rx.pattern = pattern
        On Error Resume Next
        QCAA_RegexCaseCache.Add rx, pattern
        Err.Clear
    End If
    Set QCAA_RegexCase = rx
End Function

Public Function QCAA_CitationSpanClaimed(ByVal claimed As Collection, _
                                        ByVal startPos As Long, _
                                        ByVal endPos As Long) As Boolean
    Dim i As Long
    Dim item As String
    Dim sep As Long
    Dim s As Long
    Dim e As Long
    For i = 1 To claimed.count
        item = claimed(i)
        sep = InStr(item, ":")
        s = CLng(Left$(item, sep - 1))
        e = CLng(Mid$(item, sep + 1))
        If s < endPos And startPos < e Then
            QCAA_CitationSpanClaimed = True
            Exit Function
        End If
    Next i
End Function

Public Function QCAA_CitationAuthorIsPlausible(ByVal matched As String) As Boolean
    ' Rejects "(Figure 2, 2021)" and "(Refer to appendix, 2020)": the first
    ' word of the parenthetical is not an author name, and the second word
    ' does not rescue it.
    Dim m As Object
    Dim first As String
    Dim rest As String
    Dim m2 As Object
    Dim c As Long
    Set m = QCAA_RegexCase("^[\(\s]*([A-Za-z" & Chr(39) & ChrW(8217) & "\-]+)").Execute(matched)
    If m.count = 0 Then
        QCAA_CitationAuthorIsPlausible = True
        Exit Function
    End If
    first = LCase$(m(0).SubMatches(0))
    If QCAA_IsProductWord(first) Then Exit Function
    If Not QCAA_IsNonAuthorWord(first) Then
        QCAA_CitationAuthorIsPlausible = True
        Exit Function
    End If
    ' Step past the opening "(" and any spaces first, so "rest" really starts
    ' at the second word. Without this, "(A Guide ... 2021)" was read as
    ' author "A", second word "A"... and rejected as a non-author.
    rest = matched
    Do While Len(rest) > 0
        If InStr(" (" & Chr(9), Left$(rest, 1)) = 0 Then Exit Do
        rest = Mid$(rest, 2)
    Loop
    rest = Mid$(rest, Len(m(0).SubMatches(0)) + 1)
    Do While Len(rest) > 0
        c = InStr(" (" & Chr(9) & ".,;:-" & ChrW(8211) & ChrW(8212), Left$(rest, 1))
        If c = 0 Then Exit Do
        rest = Mid$(rest, 2)
    Loop
    Set m2 = QCAA_RegexCase("^([A-Za-z" & Chr(39) & ChrW(8217) & "\-]+)").Execute(rest)
    If m2.count = 0 Then Exit Function
    If QCAA_IsNonAuthorWord(LCase$(m2(0).SubMatches(0))) Then Exit Function
    If AscW(Left$(m2(0).SubMatches(0), 1)) < 65 Or AscW(Left$(m2(0).SubMatches(0), 1)) > 90 Then Exit Function
    QCAA_CitationAuthorIsPlausible = True
End Function

Public Function QCAA_IsNonAuthorWord(ByVal word As String) As Boolean
    Select Case word
        Case "figure", "fig", "figs", "table", "tbl", "tables", "section", "sect"
            QCAA_IsNonAuthorWord = True
        Case "chapter", "ch", "part", "appendix", "app", "page", "pages", "p", "pp"
            QCAA_IsNonAuthorWord = True
        Case "vol", "volume", "vols", "issue", "no", "number", "note", "notes", "see", "cf"
            QCAA_IsNonAuthorWord = True
        Case "exhibit", "graph", "chart", "diagram", "image", "photo", "map", "plate"
            QCAA_IsNonAuthorWord = True
        Case "equation", "eq", "eqs", "formula", "example", "ex", "source", "case", "step", "phase"
            QCAA_IsNonAuthorWord = True
        Case "in", "of", "the", "a", "an", "and", "or", "by"
            QCAA_IsNonAuthorWord = True
        Case "after", "before", "during", "since", "until", "between", "around", "about"
            QCAA_IsNonAuthorWord = True
        Case "because", "although", "while", "when", "where", "here", "there"
            QCAA_IsNonAuthorWord = True
        Case "this", "that", "these", "those", "however", "moreover", "furthermore", "therefore", "thus"
            QCAA_IsNonAuthorWord = True
        Case "according", "stated", "noted", "reported", "says", "said", "argued", "argues"
            QCAA_IsNonAuthorWord = True
        Case "noting", "stating", "arguing", "mentioned", "mentions", "discussed", "discusses"
            QCAA_IsNonAuthorWord = True
        Case "refer", "note", "compare", "compared", "shown", "showing", "based", "used", "using"
            QCAA_IsNonAuthorWord = True
        Case "data", "results", "result", "group", "groups", "trial", "trials"
            QCAA_IsNonAuthorWord = True
        Case "students", "student", "year", "years", "week", "weeks", "day", "days"
            QCAA_IsNonAuthorWord = True
        Case "month", "months", "term", "terms", "aim", "hypothesis", "method", "methods"
            QCAA_IsNonAuthorWord = True
        Case Else
            QCAA_IsNonAuthorWord = False
    End Select
End Function

Public Function QCAA_IsProductWord(ByVal word As String) As Boolean
    ' "Excel (2016)" is a version number, not a citation.
    Select Case word
        Case "excel", "word", "powerpoint", "python", "micropython", "fusion", "autodesk"
            QCAA_IsProductWord = True
        Case "simflow", "paraview", "cura", "windows", "macos", "ios", "google", "microsoft"
            QCAA_IsProductWord = True
        Case "github", "arduino", "esp32", "matlab", "origin", "thingiverse", "youtube"
            QCAA_IsProductWord = True
        Case "onedrive", "bambu", "opencv", "canva", "chatgpt", "claude", "gemini"
            QCAA_IsProductWord = True
        Case Else
            QCAA_IsProductWord = False
    End Select
End Function

Public Function QCAA_TextHasCitationCue(ByVal txt As String) As Boolean
    ' Four consecutive digits, or n / optional dot / optional spaces / d / dot.
    ' One cached RegExp.Test beats two per-character Mid$/AscW scans over
    ' every paragraph in the document.
    If Len(txt) < 4 Then Exit Function
    QCAA_TextHasCitationCue = QCAA_Regex("\d{4}|n\.?\s*d\.").Test(txt)
End Function

Public Sub QCAA_AddTypedCitationExclusions(ByVal doc As Document)
    ' Walks every main-story paragraph, table cells included, and applies the
    ' citation cascade. Paragraphs that contain fields are no longer skipped:
    ' a hyperlinked citation sits in a field, and skipping those paragraphs
    ' was losing the whole citation from the exclusion list.
    Dim mainStory As Range
    Dim para As Paragraph
    Dim paraText As String
    Dim patterns As Variant
    Dim pats As Long
    Dim pi As Long
    Dim rx As Object
    Dim matches As Object
    Dim m As Object
    Dim claimed As Collection
    Dim startPos As Long
    Dim endPos As Long
    Dim paraCounter As Long
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    patterns = QCAA_CitationPatterns()
    pats = UBound(patterns)
    paraCounter = 0
    For Each para In mainStory.Paragraphs
        paraCounter = paraCounter + 1
        If paraCounter Mod 500 = 0 Then
            Application.StatusBar = "QCAA Word Count Tool: checking typed citations in paragraph " & paraCounter & "..."
            DoEvents
        End If
        paraText = QCAA_ParaCountText(para)
        If Len(paraText) > 0 Then
            If QCAA_TextHasCitationCue(paraText) Then
                Set claimed = New Collection
                For pi = 0 To pats
                    Set rx = QCAA_RegexCase(CStr(patterns(pi)))
                    Set matches = rx.Execute(paraText)
                    If matches.count > 0 Then
                        For Each m In matches
                            startPos = QCAA_ParaStart(para) + m.FirstIndex
                            endPos = startPos + m.Length
                            If Not QCAA_CitationSpanClaimed(claimed, startPos, endPos) Then
                                If QCAA_CitationAuthorIsPlausible(m.value) Then
                                    claimed.Add startPos & ":" & endPos
                                    If Not QCAA_IsInsideExistingMajorRange(startPos, endPos) Then
                                        QCAA_AddRange startPos, endPos, "In-text citation", "Major"
                                    End If
                                End If
                            End If
                        Next m
                    End If
                Next pi
            End If
        End If
    Next para
End Sub

Public Sub QCAA_AddUrlExclusions(ByVal doc As Document)
    ' Web links and email addresses are not words of the response. They are
    ' excluded whole, and their words are added to the worst-case total.
    Dim mainStory As Range
    Dim para As Paragraph
    Dim paraText As String
    Dim regex As Object
    Dim matches As Object
    Dim m As Object
    Dim startPos As Long
    Dim endPos As Long
    Dim linkText As String
    Dim lastChar As String
    Dim paraCounter As Long
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    Set regex = QCAA_Regex("(https?://|www\.)[^\s<>]+|[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
    paraCounter = 0
    For Each para In mainStory.Paragraphs
        paraCounter = paraCounter + 1
        If paraCounter Mod 500 = 0 Then
            Application.StatusBar = "QCAA Word Count Tool: checking links in paragraph " & paraCounter & "..."
            DoEvents
        End If
        paraText = QCAA_ParaCountText(para)
        ' The pattern can only match when one of these openers is present.
        If InStr(1, paraText, "://", vbBinaryCompare) > 0 Or _
           InStr(1, paraText, "www.", vbTextCompare) > 0 Or _
           InStr(1, paraText, "@", vbBinaryCompare) > 0 Then
            Set matches = regex.Execute(paraText)
            If matches.count > 0 Then
                For Each m In matches
                    linkText = m.Value
                    Do While Len(linkText) > 0
                        lastChar = Right$(linkText, 1)
                        If InStr(1, ".,;:)]}>" & Chr(39), lastChar, vbBinaryCompare) = 0 Then Exit Do
                        linkText = Left$(linkText, Len(linkText) - 1)
                    Loop
                    If Len(linkText) > 0 Then
                        startPos = QCAA_ParaStart(para) + m.FirstIndex
                        endPos = startPos + Len(linkText)
                        If Not QCAA_IsInsideExistingMajorRange(startPos, endPos) Then
                            QCAA_AddRange startPos, endPos, "Web link", "Major"
                            QCAA_JudgementWords = QCAA_JudgementWords + _
                                QCAA_PatternWordCount(linkText)
                        End If
                    End If
                Next m
            End If
        End If
    Next para
End Sub

Public Sub QCAA_AddNumericExpressionExclusions(ByVal doc As Document)
    Dim mainStory As Range
    Dim para As Paragraph
    Dim paraText As String
    Dim regex As Object
    Dim matches As Object
    Dim m As Object
    Dim startPos As Long
    Dim endPos As Long
    Dim paraCounter As Long
    Dim off As Long
    Dim ch As String
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    Set regex = QCAA_Regex("([<>=+\-]?\s*\d+(,\d{3})*(\.\d+)?)(\s*[xX]\s*10\s*[+\-]?\s*\d+)?%?")
    paraCounter = 0
    For Each para In mainStory.Paragraphs
        paraCounter = paraCounter + 1
        If paraCounter Mod 500 = 0 Then
            Application.StatusBar = "QCAA Word Count Tool: excluding numbers in paragraph " & paraCounter & "..."
            DoEvents
        End If
        If Not QCAA_ParagraphContainsFields(para) Then
            paraText = QCAA_ParaCountText(para)
            If QCAA_TextHasDigit(paraText) Then
            Set matches = regex.Execute(paraText)
            If matches.count > 0 Then
                For Each m In matches
                    ' The pattern may begin at the space before the digits; a
                    ' range that starts on whitespace looks like it belongs to
                    ' the word in front of it, so numbers were skipped by the
                    ' highlighter and the deleted-copy log.
                    off = 0
                    Do While off < m.Length - 1
                        ch = Mid$(paraText, m.FirstIndex + off + 1, 1)
                        If QCAA_IsWhitespaceChar(ch) Then
                            off = off + 1
                        Else
                            Exit Do
                        End If
                    Loop
                    startPos = QCAA_ParaStart(para) + m.FirstIndex + off
                    endPos = startPos + (m.Length - off)
                    ' No containment test: a number range inside an excluded
                    ' section is merged into it later anyway, and testing every
                    ' number against every exclusion range was the slowest part
                    ' of a long document.
                    QCAA_AddRange startPos, endPos, "Number/math expression", "NumberSymbol"
                Next m
            End If
            End If
        End If
    Next para
End Sub

Public Sub QCAA_AddSymbolExclusions(ByVal doc As Document)
    Dim mainStory As Range
    Dim para As Paragraph
    Dim txt As String
    Dim i As Long
    Dim runStart As Long
    Dim runEnd As Long
    Dim inRun As Boolean
    Dim absStart As Long
    Dim absEnd As Long
    Dim paraCounter As Long
    Dim probe As Object
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    Set probe = QCAA_Regex(QCAA_SymbolProbePattern())
    paraCounter = 0
    For Each para In mainStory.Paragraphs
        paraCounter = paraCounter + 1
        If paraCounter Mod 500 = 0 Then
            Application.StatusBar = "QCAA Word Count Tool: excluding symbols in paragraph " & paraCounter & "..."
            DoEvents
        End If
        If Not QCAA_ParagraphContainsFields(para) Then
            txt = QCAA_ParaCountText(para)
            ' Most paragraphs contain no symbol at all; skipping them here
            ' avoids a character-by-character scan of the whole document.
            If probe.Test(txt) Then
                inRun = False
                For i = 1 To Len(txt)
                    If QCAA_ShouldExcludeSymbolChar(txt, i) Then
                        If Not inRun Then
                            runStart = i
                            runEnd = i
                            inRun = True
                        Else
                            runEnd = i
                        End If
                    Else
                        If inRun Then
                            absStart = QCAA_ParaStart(para) + runStart - 1
                            absEnd = QCAA_ParaStart(para) + runEnd
                            QCAA_AddRange absStart, absEnd, "Symbol-only/math character", "NumberSymbol"
                            inRun = False
                        End If
                    End If
                Next i
                If inRun Then
                    absStart = QCAA_ParaStart(para) + runStart - 1
                    absEnd = QCAA_ParaStart(para) + runEnd
                    QCAA_AddRange absStart, absEnd, "Symbol-only/math character", "NumberSymbol"
                End If
            End If
        End If
    Next para
End Sub

Public Function QCAA_SymbolProbePattern() As String
    ' Every character QCAA_ShouldExcludeSymbolChar can return True for, plus
    ' digit-adjacent commas, points, signs and dashes. Over-matching is safe;
    ' the character test still decides.
    Dim always As String
    Dim dash As String
    always = "[<>=+*/\\|_~@&$%#^" & ChrW(176) & ChrW(177) & ChrW(215) & ChrW(247) & _
             ChrW(8804) & ChrW(8805) & ChrW(8776) & ChrW(181) & _
             ChrW(945) & "-" & ChrW(969) & ChrW(913) & "-" & ChrW(937) & "]"
    dash = "[" & ChrW(8211) & ChrW(8212) & ChrW(8722) & "+-]"
    QCAA_SymbolProbePattern = always & "|[0-9][.,+\-" & ChrW(8211) & ChrW(8212) & ChrW(8722) & "]" & _
                              "|" & dash & "[0-9]"
End Function

Public Function QCAA_ShouldExcludeSymbolChar(ByVal txt As String, ByVal indexOneBased As Long) As Boolean
    Dim ch As String
    Dim code As Long
    ch = mid$(txt, indexOneBased, 1)
    code = AscW(ch)
    If QCAA_IsDigit(ch) Then
        QCAA_ShouldExcludeSymbolChar = False
        Exit Function
    End If
    If QCAA_IsAlwaysMathSymbol(ch) Then
        QCAA_ShouldExcludeSymbolChar = True
        Exit Function
    End If
    If ch = "." Or ch = "," Then
        If QCAA_DigitBeforeAndAfterInText(txt, indexOneBased) Then
            QCAA_ShouldExcludeSymbolChar = True
            Exit Function
        End If
    End If
    If ch = "-" Or ch = "+" Or code = 8211 Or code = 8212 Or code = 8722 Then
        If QCAA_AdjacentToDigitInText(txt, indexOneBased) Then
            QCAA_ShouldExcludeSymbolChar = True
            Exit Function
        End If
    End If
    QCAA_ShouldExcludeSymbolChar = False
End Function

Public Function QCAA_IsAlwaysMathSymbol(ByVal ch As String) As Boolean
    Dim code As Long
    If Len(ch) = 0 Then
        QCAA_IsAlwaysMathSymbol = False
        Exit Function
    End If
    code = AscW(ch)
    Select Case ch
        Case "<", ">", "=", "+", "*", "/", "\", "|", "_", "~", "@", "&", "$", "%", "#", "^"
            QCAA_IsAlwaysMathSymbol = True
            Exit Function
    End Select
    Select Case code
        Case 176, 177, 215, 247, 8804, 8805, 8776
            QCAA_IsAlwaysMathSymbol = True
            Exit Function
    End Select
    If (code >= 913 And code <= 937) Or _
       (code >= 945 And code <= 969) Or _
       code = 181 Then
        QCAA_IsAlwaysMathSymbol = True
        Exit Function
    End If
    QCAA_IsAlwaysMathSymbol = False
End Function

Public Function QCAA_AdjacentToDigitInText(ByVal txt As String, ByVal indexOneBased As Long) As Boolean
    Dim beforeChar As String
    Dim afterChar As String
    beforeChar = ""
    afterChar = ""
    If indexOneBased > 1 Then
        beforeChar = mid$(txt, indexOneBased - 1, 1)
    End If
    If indexOneBased < Len(txt) Then
        afterChar = mid$(txt, indexOneBased + 1, 1)
    End If
    QCAA_AdjacentToDigitInText = (QCAA_IsDigit(beforeChar) Or QCAA_IsDigit(afterChar))
End Function

Public Function QCAA_DigitBeforeAndAfterInText(ByVal txt As String, ByVal indexOneBased As Long) As Boolean
    Dim beforeChar As String
    Dim afterChar As String
    beforeChar = ""
    afterChar = ""
    If indexOneBased > 1 Then
        beforeChar = mid$(txt, indexOneBased - 1, 1)
    End If
    If indexOneBased < Len(txt) Then
        afterChar = mid$(txt, indexOneBased + 1, 1)
    End If
    QCAA_DigitBeforeAndAfterInText = (QCAA_IsDigit(beforeChar) And QCAA_IsDigit(afterChar))
End Function

Public Function QCAA_IsDigit(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then
        QCAA_IsDigit = False
    Else
        QCAA_IsDigit = (ch >= "0" And ch <= "9")
    End If
End Function

Public Function QCAA_CleanParagraphText(ByVal txt As String) As String
    txt = Replace(txt, Chr(13), " ")
    txt = Replace(txt, Chr(7), " ")
    txt = Replace(txt, Chr(11), " ")
    txt = Replace(txt, Chr(12), " ")
    txt = Replace(txt, vbTab, " ")
    txt = Replace(txt, Chr(160), " ")
    txt = Trim$(txt)
    ' One regex collapse instead of a Replace loop that could run thousands
    ' of times on a long paragraph.
    txt = QCAA_Regex("\s{2,}").Replace(txt, " ")
    QCAA_CleanParagraphText = Trim$(txt)
End Function

Public Function QCAA_NormaliseHeadingText(ByVal txt As String) As String
    QCAA_NormaliseHeadingText = QCAA_NormaliseHeadingClean(QCAA_CleanParagraphText(txt))
End Function

Private Function QCAA_NormaliseHeadingClean(ByVal txt As String) As String
    Dim regex As Object
    txt = LCase$(txt)
    Set regex = QCAA_Regex("^\s*(section\s*)?\d+(\.\d+)*[\.\):\-\s]+")
    If regex.Test(txt) Then
        txt = regex.Replace(txt, "")
    End If
    txt = Trim$(txt)
    txt = QCAA_Regex("\s{2,}").Replace(txt, " ")
    Do While Len(txt) > 0 And _
        (Right$(txt, 1) = ":" Or Right$(txt, 1) = "." Or Right$(txt, 1) = "-")
        txt = Left$(txt, Len(txt) - 1)
        txt = Trim$(txt)
    Loop
    QCAA_NormaliseHeadingClean = txt
End Function

Public Function QCAA_PatternWordCount(ByVal txt As String) As Long
    ' Counts with the same pattern the main counter uses, so a link such as
    ' https://www.thingiverse.com/thing:30139 counts as its real word count
    ' rather than as one whitespace-separated token.
    Dim regex As Object
    If Len(txt) = 0 Then Exit Function
    QCAA_InitPattern
    Set regex = QCAA_Regex(QCAA_WordPattern)
    QCAA_PatternWordCount = regex.Execute(txt).count
End Function

Public Function QCAA_TextWordCount(ByVal txt As String) As Long
    ' Character scan: counts runs of non-space characters. No Replace/Split
    ' loops, so it cannot stall on unusual whitespace.
    Dim i As Long
    Dim ch As String
    Dim count As Long
    Dim inWord As Boolean
    For i = 1 To Len(txt)
        ch = Mid$(txt, i, 1)
        If ch = " " Or ch = vbTab Or ch = Chr(13) Or ch = Chr(10) Or ch = Chr(160) Then
            inWord = False
        ElseIf Not inWord Then
            count = count + 1
            inWord = True
        End If
    Next i
    QCAA_TextWordCount = count
End Function


Public Function QCAA_CountText(ByVal raw As String) As String
    ' Normalises curly quotes and dashes without changing string length, so
    ' character offsets into the Word document stay valid.
    Dim s As String
    s = Replace(raw, ChrW(8216), "'")
    s = Replace(s, ChrW(8217), "'")
    s = Replace(s, ChrW(8211), "-")
    s = Replace(s, ChrW(8212), "-")
    QCAA_CountText = s
End Function


Public Sub QCAA_InitPattern()
    ' Built at run time so accented Latin letters and curly apostrophes can be
    ' included without putting them in the source file.
    If Len(QCAA_WordPattern) > 0 Then Exit Sub
    Dim letters As String
    Dim joiners As String
    letters = "A-Za-z" & ChrW(192) & "-" & ChrW(214) & ChrW(216) & "-" & ChrW(246) & ChrW(248) & "-" & ChrW(255) & ChrW(256) & "-" & ChrW(383)
    ' Digits plus subscript and superscript digits, so chemical formulas and
    ' units count as one token: H2O, CO2, m3, 10-3.
    ' The slash joins words too ("little/no experience", "km/h", "and/or"),
    ' which is how Word's own word count reads them.
    joiners = "0-9" & ChrW(8320) & "-" & ChrW(8329) & ChrW(8304) & ChrW(8308) & "-" & ChrW(8313) & ChrW(185) & ChrW(178) & ChrW(179)
    QCAA_WordPattern = "([A-Za-z]\.){2,}|[" & letters & "][" & letters & joiners & "]*([-/" & Chr(39) & ChrW(8217) & "][" & letters & joiners & "]+)*"
End Sub

Public Function QCAA_IsLetterChar(ByVal ch As String) As Boolean
    Dim code As Long
    If Len(ch) = 0 Then Exit Function
    code = AscW(ch)
    If (code >= 65 And code <= 90) Or (code >= 97 And code <= 122) Then
        QCAA_IsLetterChar = True
    ElseIf (code >= 192 And code <= 246) Or (code >= 248 And code <= 255) Or (code >= 256 And code <= 383) Then
        QCAA_IsLetterChar = True
    End If
End Function

Public Function QCAA_RangeIsInsideWord(ByVal doc As Document, ByVal startPos As Long, ByVal endPos As Long) As Boolean
    ' True when the excluded characters are letters on both sides, e.g. the
    ' "2" in H2O or the "19" in COVID-19, so deleting them would corrupt a
    ' word. The test looks only at the characters immediately either side: a
    ' space separates, it does not join. (Numeric ranges are trimmed of any
    ' leading space before they are added, so they always start on a digit.)
    Dim beforeChar As String
    Dim afterChar As String
    On Error Resume Next
    If startPos > doc.Content.Start Then
        beforeChar = doc.Range(startPos - 1, startPos).text
    End If
    If endPos < doc.Content.End Then
        afterChar = doc.Range(endPos, endPos + 1).text
    End If
    On Error GoTo 0
    QCAA_RangeIsInsideWord = QCAA_IsLetterChar(beforeChar) Or QCAA_IsLetterChar(afterChar)
End Function

Public Function QCAA_IsWhitespaceChar(ByVal ch As String) As Boolean
    If Len(ch) <> 1 Then
        QCAA_IsWhitespaceChar = False
    ElseIf ch = " " Or ch = Chr(9) Or ch = Chr(10) Or ch = Chr(13) Or ch = Chr(12) Then
        QCAA_IsWhitespaceChar = True
    Else
        QCAA_IsWhitespaceChar = False
    End If
End Function

Public Function QCAA_FindStatedWordCount(ByVal doc As Document, ByRef statedText As String) As Long
    ' Finds a word count the student wrote into the document itself, such as
    ' "Word count: 796" on the title page or a header, so the popup can say how
    ' far the detected count is from it. Returns -1 when there is none.
    Dim probe As String
    Dim sec As Section
    Dim hf As HeaderFooter
    Dim patterns As Variant
    Dim pi As Long
    Dim rx As Object
    Dim matches As Object
    Dim m As Object
    Dim digits As String
    Dim value As Long
    Dim probeEnd As Long
    On Error Resume Next
    QCAA_FindStatedWordCount = -1
    statedText = ""
    ' The stated count sits on the title page or in a header. Reading the whole
    ' response into a string was a large transfer on long documents.
    probeEnd = doc.Content.Start + 10000
    If probeEnd > doc.Content.End Then probeEnd = doc.Content.End
    probe = doc.Range(doc.Content.Start, probeEnd).text
    Err.Clear
    For Each sec In doc.Sections
        For Each hf In sec.Headers
            If hf.Exists Then probe = probe & vbCrLf & hf.Range.text
            Err.Clear
        Next hf
        For Each hf In sec.Footers
            If hf.Exists Then probe = probe & vbCrLf & hf.Range.text
            Err.Clear
        Next hf
    Next sec
    If Len(probe) = 0 Then Exit Function
    probe = QCAA_CountText(probe)
    patterns = Array( _
        "word[\s\-]*count\s*[:\-=]?\s*(\d[\d,]{0,7})", _
        "(?:words?|wc)\s*[:\-=]\s*(\d[\d,]{0,7})", _
        "\(\s*(\d[\d,]{0,7})\s*words?\s*\)")
    For pi = LBound(patterns) To UBound(patterns)
        Set rx = QCAA_Regex(CStr(patterns(pi)))
        Set matches = rx.Execute(probe)
        If matches.count > 0 Then
            Set m = matches(0)
            digits = Replace(m.SubMatches(0), ",", "")
            If Len(digits) > 0 Then
                value = CLng(digits)
                If value > 0 And value < 200000 Then
                    statedText = QCAA_ClampText(m.value, 40)
                    QCAA_FindStatedWordCount = value
                    Exit Function
                End If
            End If
        End If
        Err.Clear
    Next pi
End Function

Public Function QCAA_ClampText(ByVal text As String, ByVal maxLen As Long) As String
    Dim s As String
    s = Trim$(text)
    If Len(s) > maxLen Then s = Left$(s, maxLen) & "..."
    QCAA_ClampText = s
End Function

Public Function QCAA_HighlightNoteStruckText(ByVal para As Paragraph) As Long
    ' A note paragraph normally carries an unstruck reference mark, so the
    ' paragraph-level font is wdUndefined even when the note text is struck.
    ' Find the struck and hidden runs and mark those, matching the body copy.
    Dim passes As Variant
    Dim p As Long
    Dim rng As Range
    Dim hit As Range
    Dim marked As Long
    passes = Array(0, 1)
    On Error Resume Next
    For p = LBound(passes) To UBound(passes)
        Set rng = para.Range.Duplicate
        With rng.Find
            .ClearFormatting
            .Text = ""
            .Replacement.Text = ""
            .Forward = True
            .Wrap = wdFindStop
            .MatchWildcards = False
            If p = 0 Then
                .Font.StrikeThrough = True
            Else
                .Font.Hidden = True
            End If
            Do While .Execute
                Set hit = rng.Duplicate
                hit.HighlightColorIndex = wdYellow
                marked = marked + 1
                rng.Collapse 0
            Loop
        End With
        Err.Clear
    Next p
    On Error GoTo 0
    QCAA_HighlightNoteStruckText = marked
End Function

Public Function QCAA_HighlightNoteExclusions(ByVal doc As Document) As Long
    ' The notes count skips bibliographic notes, and citation or link text
    ' inside the notes it does count. The verification copies used to leave
    ' notes untouched, so a footnote worth nothing to the total showed no
    ' reason. This marks the same material in yellow. Deleting inside notes is
    ' deliberately not attempted: removing note text can remove the reference
    ' mark as well.
    Dim storyTypes As Variant
    Dim s As Long
    Dim storyRng As Range
    Dim textRng As Range
    Dim para As Paragraph
    Dim paraText As String
    Dim cites As Object
    Dim links As Object
    Dim citeMatches As Object
    Dim linkMatches As Object
    Dim c As Object
    Dim l As Object
    Dim lead As Long
    Dim marked As Long
    Dim snippet As String
    Dim highlightRng As Range
    Dim k As Long
    Dim strikeStarts() As Long
    Dim strikeEnds() As Long
    Dim strikeCount As Long
    Dim hiddenStarts() As Long
    Dim hiddenEnds() As Long
    Dim hiddenCount As Long
    Dim hasNotes As Boolean

    hasNotes = True
    On Error Resume Next
    If doc.Footnotes.Count = 0 And doc.Endnotes.Count = 0 Then hasNotes = False
    If Err.Number <> 0 Then hasNotes = True
    Err.Clear
    On Error GoTo 0
    If Not hasNotes Then Exit Function
    QCAA_InitPattern
    Set cites = QCAA_RegexCase(QCAA_CitationPatternCombined())
    Set links = QCAA_Regex("(https?://|www\.)[^\s<>]+")
    ' Only walk stories that actually hold notes. StoryRanges can return a
    ' phantom endnote story when the document has footnotes only.
    If doc.Footnotes.Count > 0 And doc.Endnotes.Count > 0 Then
        storyTypes = Array(wdFootnotesStory, wdEndnotesStory)
    ElseIf doc.Footnotes.Count > 0 Then
        storyTypes = Array(wdFootnotesStory)
    Else
        storyTypes = Array(wdEndnotesStory)
    End If
    On Error Resume Next
    For s = LBound(storyTypes) To UBound(storyTypes)
        Set storyRng = Nothing
        Set storyRng = doc.StoryRanges(storyTypes(s))
        If Not storyRng Is Nothing Then
            Set textRng = storyRng
            Do While Not textRng Is Nothing
                For Each para In textRng.Paragraphs
                    Err.Clear
                    paraText = QCAA_CountText(para.Range.text)
                    If Err.Number = 0 And Len(paraText) > 0 Then
                        ' Find the runs inside the paragraph. A story-level Find
                        ' does not always see footnote text, so keep the proven
                        ' paragraph range and collect spans once per paragraph.
                        QCAA_CollectFormatSpans para.Range, strikeStarts, strikeEnds, strikeCount, _
                                                hiddenStarts, hiddenEnds, hiddenCount
                        For k = 1 To strikeCount
                            Set highlightRng = para.Range.Duplicate
                            highlightRng.SetRange strikeStarts(k), strikeEnds(k)
                            highlightRng.HighlightColorIndex = wdYellow
                            marked = marked + 1
                        Next k
                        For k = 1 To hiddenCount
                            Set highlightRng = para.Range.Duplicate
                            highlightRng.SetRange hiddenStarts(k), hiddenEnds(k)
                            highlightRng.HighlightColorIndex = wdYellow
                            marked = marked + 1
                        Next k
                        lead = -1
                        snippet = Left$(paraText, 12)
                        If Len(snippet) > 0 Then
                            lead = InStr(1, para.Range.text, snippet, vbTextCompare) - 1
                        End If
                        If QCAA_NoteLooksBibliographic(paraText) Then
                            para.Range.HighlightColorIndex = wdYellow
                            marked = marked + 1
                        ElseIf lead >= 0 Then
                            Set citeMatches = cites.Execute(paraText)
                            If citeMatches.count > 0 Then
                                For Each c In citeMatches
                                    ' Note paragraphs live in the footnote/endnote
                                    ' story: doc.Range addresses the main story,
                                    ' so use the paragraph's own range as the
                                    ' coordinate space.
                                    Set highlightRng = para.Range.Duplicate
                                    highlightRng.SetRange QCAA_ParaStart(para) + lead + c.FirstIndex, _
                                                          QCAA_ParaStart(para) + lead + c.FirstIndex + c.Length
                                    highlightRng.HighlightColorIndex = wdYellow
                                    marked = marked + 1
                                Next c
                            End If
                            Set linkMatches = links.Execute(paraText)
                            If linkMatches.count > 0 Then
                                For Each l In linkMatches
                                    Set highlightRng = para.Range.Duplicate
                                    highlightRng.SetRange QCAA_ParaStart(para) + lead + l.FirstIndex, _
                                                          QCAA_ParaStart(para) + lead + l.FirstIndex + l.Length
                                    highlightRng.HighlightColorIndex = wdYellow
                                    marked = marked + 1
                                Next l
                            End If
                        End If
                    End If
                    Err.Clear
                Next para
                Set textRng = textRng.NextStoryRange
            Loop
        End If
    Next s
    On Error GoTo 0
    QCAA_HighlightNoteExclusions = marked
End Function

Public Function QCAA_CountNoteWords(ByVal doc As Document) As Long
    ' QCAA counts footnote and endnote text unless it is bibliographic.
    Dim hasNotes As Boolean
    hasNotes = True
    On Error Resume Next
    If doc.Footnotes.Count = 0 And doc.Endnotes.Count = 0 Then hasNotes = False
    If Err.Number <> 0 Then hasNotes = True
    Err.Clear
    On Error GoTo 0
    If Not hasNotes Then Exit Function
    If doc.Footnotes.Count > 0 Then
        QCAA_CountNoteWords = QCAA_CountNoteWords + QCAA_CountStoryWords(doc, wdFootnotesStory)
    End If
    If doc.Endnotes.Count > 0 Then
        QCAA_CountNoteWords = QCAA_CountNoteWords + QCAA_CountStoryWords(doc, wdEndnotesStory)
    End If
End Function

Public Function QCAA_CountStoryWords(ByVal doc As Document, ByVal storyType As Long) As Long
    ' Used for footnotes and endnotes. Bibliographic notes are excluded (QCAA
    ' counts notes "unless used for bibliographical purposes"); in the notes
    ' that are counted, citation text and links are skipped.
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
    Dim count As Long
    Dim skipped As Boolean
    Dim tokenStart As Long
    Dim tokenEnd As Long
    Dim strikeStarts() As Long
    Dim strikeEnds() As Long
    Dim strikeCount As Long
    Dim hiddenStarts() As Long
    Dim hiddenEnds() As Long
    Dim hiddenCount As Long
    On Error Resume Next
    If storyType = wdFootnotesStory And doc.Footnotes.Count = 0 Then
        On Error GoTo 0
        Exit Function
    End If
    If storyType = wdEndnotesStory And doc.Endnotes.Count = 0 Then
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear
    On Error GoTo 0
    QCAA_InitPattern
    Set words = QCAA_Regex(QCAA_WordPattern)
    Set cites = QCAA_RegexCase(QCAA_CitationPatternCombined())
    Set links = QCAA_Regex("(https?://|www\.)[^\s<>]+")
    ' Resume Next, not GoTo SafeExit: one unreadable note paragraph used to
    ' abort the whole notes count and silently lose every later footnote.
    On Error Resume Next
    Set storyRng = doc.StoryRanges(storyType)
    If storyRng Is Nothing Then GoTo SafeExit
    Set textRng = storyRng
    Do While Not textRng Is Nothing
        For Each para In textRng.Paragraphs
            skipped = False
            Err.Clear
            ' Struck-through (rejected) and hidden note text is not part of the
            ' marked response, matching how body text is treated.
            skipped = (para.Range.Font.StrikeThrough = True) Or (para.Range.Font.Hidden = True)
            Err.Clear
            paraText = QCAA_CountText(para.Range.text)
            If Len(paraText) > 0 And Not skipped Then
                ' Collect the paragraph's struck and hidden runs once. A
                ' story-level Find does not always reach footnote text.
                QCAA_CollectFormatSpans para.Range, strikeStarts, strikeEnds, strikeCount, _
                                        hiddenStarts, hiddenEnds, hiddenCount
                If Not QCAA_NoteLooksBibliographic(paraText) Then
                    Set wordMatches = words.Execute(paraText)
                    If wordMatches.count > 0 Then
                        ' Execute each span regex once per paragraph, not once
                        ' per word.
                        Set citeMatches = cites.Execute(paraText)
                        Set linkMatches = links.Execute(paraText)
                        For Each m In wordMatches
                            tokenStart = QCAA_ParaStart(para) + m.FirstIndex
                            tokenEnd = tokenStart + m.Length
                            If QCAA_NoteTokenIsCounted(m.FirstIndex, m.Length, tokenStart, tokenEnd, _
                                                       citeMatches, linkMatches, _
                                                       strikeStarts, strikeEnds, strikeCount, _
                                                       hiddenStarts, hiddenEnds, hiddenCount) Then
                                count = count + 1
                            End If
                        Next m
                    End If
                End If
            End If
        Next para
        Set textRng = textRng.NextStoryRange
    Loop
SafeExit:
    QCAA_CountStoryWords = count
End Function

Public Function QCAA_NoteTokenIsHiddenOrStruck(ByVal para As Paragraph, _
                                               ByVal firstIndex As Long, _
                                               ByVal length As Long) As Boolean
    ' A note paragraph usually contains an unstruck reference mark, so
    ' para.Range.Font.StrikeThrough returns wdUndefined for a struck note and
    ' the paragraph-level test misses it. Test the token's own range instead.
    Dim rng As Range
    On Error Resume Next
    Set rng = para.Range.Duplicate
    rng.SetRange QCAA_ParaStart(para) + firstIndex, QCAA_ParaStart(para) + firstIndex + length
    QCAA_NoteTokenIsHiddenOrStruck = (rng.Font.StrikeThrough = True) Or (rng.Font.Hidden = True)
    On Error GoTo 0
End Function

Public Function QCAA_NoteLooksBibliographic(ByVal txt As String) As Boolean
    ' A full reference in a footnote: author-initials opener, a URL or DOI, or
    ' a parenthesised year inside a reference-shaped line.
    Dim clean As String
    Dim regex As Object
    clean = Trim$(QCAA_CleanParagraphText(txt))
    If Len(clean) < 8 Then Exit Function
    If Len(clean) > 320 Then Exit Function
    ' A URL/DOI alone is not a bibliography: an evidence footnote such as
    ' "Raw data: https://..." is still part of the response. It only becomes
    ' bibliographic when it also carries a reference shape (year, Retrieved,
    ' or author-initial style).
    Set regex = QCAA_Regex("^[A-Z][A-Za-z'" & Chr(39) & "]{1,40},\s*([A-Z]\.\s*)+")
    If regex.Test(clean) Then
        QCAA_NoteLooksBibliographic = True
        Exit Function
    End If
    Set regex = QCAA_Regex("\((19|20)\d{2}[a-z]?\)")
    If regex.Test(clean) Then
        If InStr(1, clean, "http", vbTextCompare) > 0 Or _
           InStr(1, clean, "doi:", vbTextCompare) > 0 Or _
           InStr(1, clean, "Retrieved", vbTextCompare) > 0 Or _
           InStr(1, clean, " pp. ", vbTextCompare) > 0 Or _
           InStr(1, clean, " p. ", vbTextCompare) > 0 Then
            QCAA_NoteLooksBibliographic = True
            Exit Function
        End If
    End If
    If InStr(1, clean, "Retrieved", vbTextCompare) > 0 Then
        If InStr(1, clean, "http", vbTextCompare) > 0 Or InStr(1, clean, "doi:", vbTextCompare) > 0 Then
            QCAA_NoteLooksBibliographic = True
        End If
    End If
End Function

Public Sub QCAA_AddTitlePageExclusions(ByVal doc As Document)
    ' Title pages are excluded. A title page is recognised conservatively: the
    ' first page ends with a manual page break, has at most 60 words, at most
    ' 8 paragraphs and no paragraph longer than 30 words. Anything else is
    ' treated as content and left in the count.
    Dim mainStory As Range
    Dim storyText As String
    Dim breakPos As Long
    Dim rngBefore As Range
    Dim para As Paragraph
    Dim cleanText As String
    Dim words As Long
    Dim paraCount As Long
    Dim longestPara As Long
    Dim paraWords As Long
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    On Error Resume Next
    ' Only the first 1,500 characters can hold a title page. Reading the whole
    ' story just to find that break was a full-document string transfer.
    breakPos = mainStory.Start + 2000
    If breakPos > mainStory.End Then breakPos = mainStory.End
    storyText = doc.Range(mainStory.Start, breakPos).text
    On Error GoTo 0
    If Len(storyText) = 0 Then Exit Sub
    breakPos = InStr(1, storyText, Chr(12), vbBinaryCompare)
    If breakPos = 0 Or breakPos > 1500 Then
        ' Plenty of saved documents have no manual page break, so the first
        ' page runs straight into the body. Fall back to the metadata block.
        QCAA_AddTitlePageByMetadata doc
        Exit Sub
    End If
    Set rngBefore = doc.Range(mainStory.Start, mainStory.Start + breakPos - 1)
    words = QCAA_TextWordCount(QCAA_CleanParagraphText(rngBefore.text))
    If words > 60 Then Exit Sub
    For Each para In rngBefore.Paragraphs
        paraCount = paraCount + 1
        cleanText = QCAA_CleanParagraphText(para.Range.text)
        paraWords = QCAA_TextWordCount(cleanText)
        If paraWords > longestPara Then longestPara = paraWords
    Next para
    If paraCount > 8 Then Exit Sub
    If longestPara > 30 Then Exit Sub
    QCAA_AddRange mainStory.Start, mainStory.Start + breakPos, "Title page", "Major"
End Sub

Public Sub QCAA_AddTitlePageByMetadata(ByVal doc As Document)
    ' A title page with no page break still gives itself away: a short run of
    ' lines at the very top that carry title-page metadata ("Word Count: 900",
    ' "Date: 1 November 2026", "Prepared by ..."), followed by the first real
    ' paragraph. The metadata line is required, so a document that opens with
    ' a short bold subtitle is left alone.
    Dim mainStory As Range
    Dim para As Paragraph
    Dim cleanText As String
    Dim paraWords As Long
    Dim blockWords As Long
    Dim blockCount As Long
    Dim bodyStart As Long
    Dim hasMetadata As Boolean
    Dim inBlock As Boolean
    Dim rx As Object
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    inBlock = True
    For Each para In mainStory.Paragraphs
        cleanText = QCAA_ParaClean(para)
        paraWords = QCAA_ParaWordCount(para)
        If Len(cleanText) = 0 Then
            ' Blank lines inside the block are tolerated; blank lines end it
            ' only once some metadata has been seen.
            If hasMetadata Then Exit For
        ElseIf paraWords > 15 Then
            Exit For
        ElseIf QCAA_IsHeadingStyleParagraph(para) Then
            ' A styled heading at the top means the response starts here.
            inBlock = False
            Exit For
        Else
            blockCount = blockCount + 1
            blockWords = blockWords + paraWords
            If blockCount > 8 Or blockWords > 60 Then
                inBlock = False
                Exit For
            End If
            Set rx = QCAA_Regex(QCAA_TitlePageMetadataPattern())
            If rx.Test(LCase$(cleanText)) Then hasMetadata = True
        End If
        bodyStart = para.Range.End
    Next para
    If Not inBlock Then Exit Sub
    If Not hasMetadata Then Exit Sub
    If blockCount < 2 Then Exit Sub
    If bodyStart <= mainStory.Start Then Exit Sub
    If bodyStart >= mainStory.End Then Exit Sub
    QCAA_AddRange mainStory.Start, bodyStart, "Title page", "Major"
End Sub

Public Function QCAA_TitlePageMetadataPattern() As String
    ' Lines that only ever appear on a title or cover page.
    QCAA_TitlePageMetadataPattern = "^\s*(word[\s\-]*count|date|prepared\s+by|" & _
        "author|student|name|subject|class|teacher|due\s+date|assignment|unit|" & _
        "course|school|student\s+name|student\s+number)\b"
End Function

' ============================================================
' DATA AND CALCULATION TABLES
' ============================================================
Public Sub QCAA_AddDataTableExclusions(ByVal doc As Document)
    ' QCAA excludes raw or processed data held in tables, and calculations,
    ' while tables that carry information are counted. A table counts as data
    ' when at least QCAA_TABLE_NUMBER_SHARE of its non-empty cells are numeric;
    ' the share is published in dist/README.txt. Its words are added to
    ' QCAA_JudgementWords so the worst-case count can put them back.
    Dim tbl As Table
    Dim i As Long
    On Error Resume Next
    For i = 1 To doc.Tables.Count
        Err.Clear
        Set tbl = doc.Tables(i)
        If Err.Number = 0 Then
            If Not tbl Is Nothing Then
                QCAA_ExcludeDataTable tbl, True
                QCAA_ExcludeNestedDataTables tbl
            End If
        End If
        Err.Clear
    Next i
    On Error GoTo 0
End Sub

Private Sub QCAA_ExcludeNestedDataTables(ByVal parent As Table)
    Dim tbl As Table
    Dim i As Long
    On Error Resume Next
    For i = 1 To parent.Tables.Count
        Err.Clear
        Set tbl = parent.Tables(i)
        If Err.Number = 0 Then
            If Not tbl Is Nothing Then
                QCAA_ExcludeDataTable tbl, False
                QCAA_ExcludeNestedDataTables tbl
            End If
        End If
        Err.Clear
    Next i
    On Error GoTo 0
End Sub

Private Sub QCAA_ExcludeDataTable(ByVal tbl As Table, ByVal countJudgement As Boolean)
    Dim covered As Boolean
    On Error Resume Next
    If Not QCAA_IsRawDataTable(tbl) Then GoTo Done
    covered = QCAA_IsInsideExistingMajorRange(tbl.Range.Start, tbl.Range.End)
    If Not covered And countJudgement Then
        QCAA_JudgementWords = QCAA_JudgementWords + _
            QCAA_PatternWordCount(Replace(tbl.Range.text, Chr(7), " "))
    End If
    QCAA_AddRange tbl.Range.Start, tbl.Range.End, "Data or calculation table", "Major"
Done:
    Err.Clear
    On Error GoTo 0
End Sub

Public Function QCAA_IsRawDataTable(ByVal tbl As Table) As Boolean
    ' A table is data (raw, processed, or a set of calculations) when at least
    ' QCAA_TABLE_NUMBER_SHARE of its non-empty cells are numeric. A numeric cell
    ' holds at least as many numbers as words, so "0.5 kg" and "31/8/26" count
    ' while "4, used extensively in school" stays prose. A table of words is
    ' counted. The share is published in dist/README.txt and in the results
    ' popup, so a teacher can see why a table was left out.
    '
    ' Counting cells that merely contain a digit failed on word-heavy tables:
    ' one rating or date in a prose cell made the whole cell look numeric.
    Dim cell As Cell
    Dim cellText As String
    Dim nonEmpty As Long
    Dim numericCells As Long
    Dim totalCells As Long
    Dim tableText As String
    Dim numberRegex As Object
    Dim matches As Object
    Dim cellNumbers As Long
    Dim cellWords As Long
    Dim tokenStarts() As Long
    Dim tokenLens() As Long
    Dim tokenCount As Long
    On Error Resume Next
    Set numberRegex = QCAA_Regex("([<>=+\-]?\s*\d+(,\d{3})*(\.\d+)?)(\s*[xX]\s*10\s*[+\-]?\s*\d+)?%?")
    ' Two cells are enough for a small raw-data table (e.g. a 1x2 measurement
    ' row); word-only tables still fail the numeric-share test below.
    totalCells = tbl.Range.Cells.Count
    If Err.Number = 0 Then
        If totalCells < 2 Then
            On Error GoTo 0
            Exit Function
        End If
    End If
    Err.Clear
    ' A table without any digit cannot be data. One text read avoids a
    ' cell-by-cell walk for text-only tables.
    tableText = tbl.Range.text
    If Err.Number = 0 Then
        If Not numberRegex.Test(tableText) Then
            On Error GoTo 0
            Exit Function
        End If
    End If
    Err.Clear
    On Error Resume Next
    For Each cell In tbl.Range.Cells
        Err.Clear
        cellText = Replace(Replace(cell.Range.text, Chr(7), ""), Chr(13), "")
        If Err.Number = 0 Then
            If Len(Trim$(cellText)) > 0 Then
                nonEmpty = nonEmpty + 1
                Set matches = numberRegex.Execute(cellText)
                cellNumbers = matches.Count
                QCAA_TokenizeWords cellText, tokenStarts, tokenLens, tokenCount, True
                cellWords = tokenCount
                If cellNumbers > 0 And cellNumbers >= cellWords Then
                    numericCells = numericCells + 1
                End If
            End If
        Else
            Err.Clear
        End If
    Next cell
    On Error GoTo 0
    If nonEmpty < 2 Then Exit Function
    If numericCells < 2 And nonEmpty < 6 Then Exit Function
    If numericCells / nonEmpty >= QCAA_TABLE_NUMBER_SHARE Then QCAA_IsRawDataTable = True
End Function

' ============================================================
' QCAA PAGE COUNT
' ------------------------------------------------------------
' Word's page total includes front/back matter and blanks. QCAA counts only
' pages used as evidence: a page qualifies when it contains at least one
' counted word, so title/contents/abstract/reference/appendix-only pages and
' blank pages drop out while a page mixing abstract and body still counts.
' ============================================================
Public Function QCAA_EvidencePageCount(ByVal doc As Document, ByVal wordPageCount As Long) As Long
    Dim hasEvidence() As Boolean
    Dim para As Paragraph
    Dim paraText As String
    Dim paraStart As Long
    Dim tokenStarts() As Long
    Dim tokenLens() As Long
    Dim tokenTotal As Long
    Dim rangeIdx As Long
    Dim ti As Long
    Dim tokenStart As Long
    Dim tokenEnd As Long
    Dim excludedToken As Boolean
    Dim checkSkipped As Boolean
    Dim equationHeavy As Boolean
    Dim p As Long
    Dim evidence As Long
    If wordPageCount <= 0 Then
        QCAA_EvidencePageCount = -1
        Exit Function
    End If
    ReDim hasEvidence(1 To wordPageCount)
    rangeIdx = 1
    On Error Resume Next
    For Each para In doc.StoryRanges(wdMainTextStory).Paragraphs
        paraStart = QCAA_ParaStart(para)
        Do While rangeIdx <= QCAARangeCount
            If QCAARanges(rangeIdx).endPos <= paraStart Then
                rangeIdx = rangeIdx + 1
            Else
                Exit Do
            End If
        Loop
        paraText = QCAA_ParaCountText(para)
        QCAA_TokenizeWords paraText, tokenStarts, tokenLens, tokenTotal
        checkSkipped = QCAA_ParaMayHaveSkippedToken(para, paraText)
        If checkSkipped Then equationHeavy = QCAA_ParagraphIsEquationHeavy(paraText)
        For ti = 0 To tokenTotal - 1
            tokenStart = paraStart + tokenStarts(ti)
            tokenEnd = tokenStart + tokenLens(ti)
            Do While rangeIdx <= QCAARangeCount
                If QCAARanges(rangeIdx).startPos < tokenEnd Then
                    rangeIdx = rangeIdx + 1
                Else
                    Exit Do
                End If
            Loop
            excludedToken = False
            If rangeIdx > 1 Then
                If QCAARanges(rangeIdx - 1).endPos > tokenStart Then
                    If QCAARanges(rangeIdx - 1).category <> "NumberSymbol" Then
                        excludedToken = True
                    ElseIf tokenStart >= QCAARanges(rangeIdx - 1).startPos And _
                           tokenEnd <= QCAARanges(rangeIdx - 1).endPos Then
                        excludedToken = True
                    End If
                End If
            End If
            If Not excludedToken And checkSkipped Then
                If Not QCAA_TokenIsCounted(paraText, tokenStarts(ti), _
                                           Mid$(paraText, tokenStarts(ti) + 1, tokenLens(ti)), _
                                           equationHeavy) Then excludedToken = True
            End If
            If Not excludedToken Then
                p = para.Range.Information(wdActiveEndPageNumber)
                If Err.Number = 0 And p >= 1 And p <= wordPageCount Then
                    hasEvidence(p) = True
                End If
                Err.Clear
                Exit For
            End If
        Next ti
    Next para
    On Error GoTo 0
    For p = 1 To wordPageCount
        If hasEvidence(p) Then evidence = evidence + 1
    Next p
    QCAA_EvidencePageCount = evidence
End Function
