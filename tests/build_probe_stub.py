"""Build a diagnostic variant of the module: log every step of the
named-section scan so a hang can be pinpointed."""
import pathlib, re, sys

src = pathlib.Path("qcqa-word-count/QCAA_Word_Count_Tool.bas").read_text(encoding="ascii")
src = src.replace("MsgBox ", "QCT_Note ").replace("InputBox(", "QCT_Input(")
src = src.replace('Application.StatusBar = "', 'QCT_Note "')

start = src.index("Private Sub QCAA_AddNamedSectionExclusions")
end = src.index("End Sub", start) + len("End Sub")
probe = '''Private Sub QCAA_AddNamedSectionExclusions(ByVal doc As Document)
    Dim mainStory As Range
    Dim para As Paragraph
    Dim text As String
    Dim cleanText As String
    Dim paraIndex As Long
    QCT_Note "NS enter"
    Set mainStory = doc.StoryRanges(wdMainTextStory)
    QCT_Note "NS story count=" & mainStory.Paragraphs.count
    For Each para In mainStory.Paragraphs
        paraIndex = paraIndex + 1
        QCT_Note "NS p" & paraIndex & " start=" & para.Range.Start
        text = para.Range.text
        QCT_Note "NS p" & paraIndex & " text len=" & Len(text) & " [" & Left$(text, 25) & "]"
        cleanText = QCAA_NormaliseHeadingText(text)
        QCT_Note "NS p" & paraIndex & " normalised [" & Left$(cleanText, 25) & "]"
        QCT_Note "NS p" & paraIndex & " tocstyle=" & QCAA_IsTOCStyleParagraph(para)
        QCT_Note "NS p" & paraIndex & " contentslike=" & QCAA_IsLikelyContentsParagraph(para)
        If QCAA_IsHeadingParagraph(para) Then QCT_Note "NS p" & paraIndex & " heading=yes"
    Next para
    QCT_Note "NS done"
End Sub'''
src = src[:start] + probe + src[end:]

fstart = src.index("Private Function QCAA_IsLikelyContentsParagraph")
fend = src.index("End Function", fstart) + len("End Function")
fprobe = '''Private Function QCAA_IsLikelyContentsParagraph(ByVal para As Paragraph) As Boolean
    Dim rawText As String
    Dim cleanText As String
    Dim wordCount As Long
    QCT_Note "  ILCP enter"
    rawText = para.Range.text
    cleanText = QCAA_CleanParagraphText(rawText)
    QCT_Note "  ILCP cleaned len=" & Len(cleanText)
    cleanText = Trim$(cleanText)
    QCT_Note "  ILCP trimmed len=" & Len(cleanText)
    QCT_Note "  ILCP toc=" & CStr(QCAA_IsTOCStyleParagraph(para))
    QCT_Note "  ILCP dots=" & CStr(InStr(1, cleanText, "..", vbTextCompare) > 0)
    QCT_Note "  ILCP endspn=" & CStr(QCAA_EndsWithPageNumber(cleanText))
    wordCount = QCAA_TextWordCount(cleanText)
    QCT_Note "  ILCP wc=" & CStr(wordCount)
    QCAA_IsLikelyContentsParagraph = False
End Function'''
src = src[:fstart] + fprobe + src[fend:]

src += """

' ---- test stubs (test build only) ----
Private QCT_InputCalls As Long
Private Sub QCT_Note(ParamArray args() As Variant)
    Dim i As Long
    Dim text As String
    For i = LBound(args) To UBound(args)
        If VarType(args(i)) = vbString Then text = text & args(i)
        If IsNumeric(args(i)) Then text = text & CStr(args(i))
    Next i
    Dim fnum As Integer
    fnum = FreeFile
    Open Environ$("QCAA_TEST_LOG") For Append As #fnum
    Print #fnum, text
    Close #fnum
End Sub
Public Sub QCT_Smoke()
    QCT_Note "smoke test"
End Sub
Private Function QCT_Input(ParamArray args() As Variant) As String
    QCT_InputCalls = QCT_InputCalls + 1
    If QCT_InputCalls = 1 Then
        QCT_Input = Environ$("QCAA_CHOICE")
    Else
        QCT_Input = Environ$("QCAA_LIMIT")
    End If
End Function
"""
target = pathlib.Path("qcqa-word-count/tests/build/qcaa_stub.bas")
target.parent.mkdir(parents=True, exist_ok=True)
target.write_text(src, encoding="ascii")
print("diagnostic stub written")

