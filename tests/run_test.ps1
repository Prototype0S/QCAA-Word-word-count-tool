param(
    [string]$Choice = "",
    [string]$Limit = "30",
    [string]$Tag = "countonly"
)

$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$build = Join-Path $env:TEMP 'qcqa-test\build'
$out = Join-Path $env:TEMP 'qcqa-test\out'
New-Item -ItemType Directory -Force $build, $out | Out-Null

$log = Join-Path $out "run_$Tag.log"
if (Test-Path $log) { Remove-Item $log -Force }
$env:QCAA_TEST_LOG = $log
$env:QCAA_CHOICE = $Choice
$env:QCAA_LIMIT = $Limit

$app = New-Object -ComObject Word.Application
$app.Visible = $true
$app.DisplayAlerts = 0
$app.AutomationSecurity = 1
try {
    $doc = $app.Documents.Add()
    Write-Host "step: document created"
    $sel = $app.Selection

    function Type-Para([string]$text, [int]$style = -1) {
        $script:sel.Style = $style
        $script:sel.TypeText($text)
        $script:sel.TypeParagraph()
    }

    # Title page (short, ends with page break)
    Type-Para "QCAA Practice Response"
    $sel.Style = -1
    $sel.TypeText("Student sample")
    $sel.TypeParagraph()
    $sel.InsertBreak(7)   # wdPageBreak

    # Contents page
    Type-Para "Contents"
    Type-Para "Introduction 1"
    Type-Para "Discussion 2"
    Type-Para "References 3"

    # Abstract
    Type-Para "Abstract"
    Type-Para "This abstract summarises the response."

    # Body
    Type-Para "Introduction" -style -2
    Type-Para "Plastic pollution affects marine ecosystems in many ways (Smith, 2020)."
    Type-Para "Research shows that 45% of waste is plastic."
    $last = $doc.Paragraphs.Item($doc.Paragraphs.Count)
    $doc.Footnotes.Add($last.Range, "", "See also Jones (2019).")

    Write-Host "step: footnote added"
    Type-Para "Discussion" -style -2

    # Table with caption
    Type-Para "Table 1: Plastic waste by region"
    $rng = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    $tbl = $doc.Tables.Add($rng, 2, 2)
    $tbl.Cell(1, 1).Range.Text = "Region"
    $tbl.Cell(1, 2).Range.Text = "Waste"
    $tbl.Cell(2, 1).Range.Text = "Asia"
    $tbl.Cell(2, 2).Range.Text = "45"

    Type-Para "Figure 1: Trend in plastic waste"
    Type-Para "The trend is increasing (Jones, 2019) and 3 studies agree."
    Type-Para "Students don’t ignore well-being."

    # Text box in the body
    $shape = $doc.Shapes.AddTextbox(1, 380, 500, 200, 50)
    $shape.TextFrame.TextRange.Text = "Boxed text example"

    # References and appendix
    Type-Para "References" -style -2
    Type-Para "Smith, J. (2020). Plastic oceans. Journal of Waste, 12(3), 45-67."
    Type-Para "Appendix A" -style -2
    Type-Para "Supplementary material not used as evidence."

    # Header and footer with a page number field
    $doc.Sections.Item(1).Headers.Item(1).Range.Text = "QCAA test header"
    $footer = $doc.Sections.Item(1).Footers.Item(1).Range
    $doc.Sections.Item(1).Footers.Item(1).Range.Fields.Add($footer, 33) | Out-Null

    Write-Host "step: body typed"
    $scratch = Join-Path $build "scratch_$Tag.docm"
    if (Test-Path $scratch) { Remove-Item $scratch -Force }
    [string]$scratchPath = $scratch
    $doc.SaveAs([ref]$scratchPath, [ref]13)

    # Import the stubbed macro into the scratch document project
    Write-Host "step: saved scratch"
    $module = $doc.VBProject.VBComponents.Import((Join-Path $build 'qcaa_stub.bas'))
    $module.Name = "QCAA_Test_Module"

    $before = @($app.Documents | ForEach-Object { $_.FullName })

    Write-Host "step: macro imported"
    $app.Run("QCAA_Test_Module.QCAA_Word_Count_Tool") | Out-Null

    # Save generated output documents
    $i = 0
    foreach ($d in @($app.Documents)) {
        if ($d.FullName -and ($before -contains $d.FullName)) { continue }
        if ($d.FullName -eq $scratch) { continue }
        $i++
        $target = Join-Path $out ("{0}_doc{1}.docx" -f $Tag, $i)
        if (Test-Path $target) { Remove-Item $target -Force }
        [string]$targetPath = $target
        $d.SaveAs([ref]$targetPath, [ref]16)
    }
    "saved $i output document(s)"
    $doc.Close(0)
}
finally {
    $app.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
}





