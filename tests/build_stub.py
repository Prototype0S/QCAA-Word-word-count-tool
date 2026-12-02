"""Build stubbed test modules (dialogs + status updates routed to a log)."""
import pathlib, sys

SRC = pathlib.Path("qcqa-word-count/src")
OUT = pathlib.Path("qcqa-word-count/tests/build")
OUT.mkdir(parents=True, exist_ok=True)

STUBS = """

' ---- test stubs (test build only) ----
Public QCT_InputCalls As Long
Public Sub QCT_Note(ParamArray args() As Variant)
    Dim i As Long
    Dim text As String
    For i = LBound(args) To UBound(args)
        If VarType(args(i)) = vbString Then text = text & args(i)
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
Public Function QCT_Input(ParamArray args() As Variant) As String
    QCT_InputCalls = QCT_InputCalls + 1
    If QCT_InputCalls = 1 Then
        QCT_Input = Environ$("QCAA_CHOICE")
    Else
        QCT_Input = Environ$("QCAA_LIMIT")
    End If
End Function
"""

for name in ("QCAA_Word_Count", "QCAA_Word_Count_Rules"):
    text = (SRC / f"{name}.bas").read_text(encoding="ascii")
    text = text.replace("MsgBox ", "QCT_Note ").replace("InputBox(", "QCT_Input(")
    text = text.replace('Application.StatusBar = "', 'QCT_Note "')
    if "MsgBox" in text:
        sys.exit(f"unconverted MsgBox in {name}")
    if name == "QCAA_Word_Count":
        text += STUBS
    (OUT / f"{name}_stub.bas").write_text(text, encoding="ascii")
    print("stub:", name)
