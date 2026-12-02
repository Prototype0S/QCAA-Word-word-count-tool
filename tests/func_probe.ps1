$ErrorActionPreference = 'Continue'
$log = Join-Path $env:TEMP 'qcqa-test\out\tw.log'
Remove-Item $log -ErrorAction SilentlyContinue
$app = New-Object -ComObject Word.Application
$app.Visible = $true
$app.DisplayAlerts = 0
$doc = $app.Documents.Add()
$vba = @'
Public Sub TW()
    Dim t As String
    Dim n As Long
    Log "before"
    t = "who is to blame for the fall of romeo?"
    n = CountWords(t)
    Log "after n=" & n
End Sub
Public Sub Log(ByVal s As String)
    Dim f As Integer
    f = FreeFile
    Open "LOGPATH" For Append As #f
    Print #f, s
    Close #f
End Sub
Public Function CountWords(ByVal txt As String) As Long
    Dim i As Long
    Dim ch As String
    Dim count As Long
    Dim inWord As Boolean
    For i = 1 To Len(txt)
        ch = Mid$(txt, i, 1)
        If ch = " " Or ch = vbTab Then
            inWord = False
        ElseIf Not inWord Then
            count = count + 1
            inWord = True
        End If
    Next i
    CountWords = count
End Function
'@
$vba = $vba.Replace('LOGPATH', $log)
$m = $doc.VBProject.VBComponents.Add(1)
$m.Name = 'TWTest'
$m.CodeModule.AddFromString($vba)
$app.Run('TWTest.TW')
'run returned'
Start-Sleep -Seconds 1
if (Test-Path $log) { Get-Content $log } else { 'NO LOG' }
$doc.Close(0)
$app.Quit()
