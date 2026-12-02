$ErrorActionPreference = 'Continue'
$app = New-Object -ComObject Word.Application
$app.Visible = $true
$app.DisplayAlerts = 0
$doc = $app.Documents.Add()
$vba = @'
Public Function A(ByVal t As String) As Long
    A = Len(t)
End Function

Public Const P As String = "([A-Za-z]\.){2,}|[A-Za-z][A-Za-z0-9]*([-'][A-Za-z0-9]+)*"

Public Function B(ByVal t As String) As Long
    B = Len(t)
End Function

Public Sub Go()
    MsgBox "sum=" & (A("ab") + B("cd")) & " pattern=" & P
End Sub
'@
$m = $doc.VBProject.VBComponents.Add(1)
$m.Name = 'ConstTest'
$m.CodeModule.AddFromString($vba)
'added'
$app.Run('ConstTest.Go')
'run returned'
Start-Sleep -Seconds 1
Get-Process WINWORD -ErrorAction SilentlyContinue | Select-Object Id, MainWindowTitle
$doc.Close(0)
$app.Quit()
