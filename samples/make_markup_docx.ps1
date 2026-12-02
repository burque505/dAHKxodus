# The sample for Export to PDF showing markup (markup-test.docx: tests\pdf-markup-check.ps1): comments (one long,
# -LongLines sentences), a tracked insertion, deletion and formatting change, made by Word; plus Word's own
# "Document showing markup" PDF beside it, for comparison. Every author and the document's properties are then
# "Sample Reviewer": Word stamps the signed-in Office account's name, whatever UserName says.
#   .\samples\make_markup_docx.ps1 -Out .\samples\markup-test.docx -LongLines 70
param([string]$Out = "$PSScriptRoot\markup-sample.docx", [int]$LongLines = 14)
$ErrorActionPreference = "Stop"
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$oldUser = $word.UserName; $oldInit = $word.UserInitials
$word.UserName = "Spike Reviewer"; $word.UserInitials = "SR"
try {
    $doc = $word.Documents.Add()
    $text = @(
        "Markup export sample",
        "The first paragraph is plain body text that runs long enough to wrap across more than one line of the page, so that a comment anchored inside it sits beside a full line of text.",
        "The second paragraph carries a short comment on a single word and a tracked insertion later on.",
        "The third paragraph has a word that will be deleted with changes tracked, and another formatted in bold as a tracked formatting change.",
        "The fourth paragraph holds the long comment, whose text is far longer than its balloon can show beside the page.",
        "The fifth paragraph closes the first page's worth of text with one more comment near its end."
    )
    $r = $doc.Content
    $r.Text = ($text -join "`r")
    $doc.Paragraphs(1).Style = -2   # wdStyleHeading1
    # (padding so the document runs onto a second page)
    $pad = $doc.Content; $pad.InsertParagraphAfter()
    for ($i = 1; $i -le 12; $i++) { $doc.Content.InsertAfter("Filler paragraph $i adds length so the export spans two pages and the balloons of the second page are placed too.`r") }
    $find = {
        param($p, $word)
        $rng = $doc.Paragraphs($p).Range
        $f = $rng.Find; $f.ClearFormatting()
        if ($f.Execute($word)) { return $rng } else { throw "not found: $word" }
    }
    $null = $doc.Comments.Add((& $find 2 "comment anchored"), "A first comment on the opening paragraph.")
    $null = $doc.Comments.Add((& $find 3 "single"), "Short.")
    $long = (1..$LongLines | ForEach-Object { "Line $_ of a long comment that goes on and on so that its balloon has to be cut short beside the page." }) -join " "
    $null = $doc.Comments.Add((& $find 5 "long comment"), $long)
    $null = $doc.Comments.Add((& $find 6 "near its end"), "The last comment on page one.")
    $doc.TrackRevisions = $true
    $ins = & $find 3 "tracked insertion"; $ins.InsertAfter(" (inserted with changes tracked)")
    $del = & $find 4 "deleted"; $null = $del.Delete()
    $b = & $find 4 "bold"; $b.Font.Bold = $true
    $doc.TrackRevisions = $false
    $doc.SaveAs2([string]$Out, 16)
    $view = $doc.ActiveWindow.View
    $view.ShowRevisionsAndComments = $true
    $view.RevisionsFilter.Markup = 2   # wdRevisionsMarkupAll
    # ExportAsFixedFormat(path, wdExportFormatPDF=17, open, optimize, range all=0, from, to, Item wdExportDocumentWithMarkup=7)
    $doc.ExportAsFixedFormat([IO.Path]::ChangeExtension($Out, ".word-markup.pdf"), 17, $false, 0, 0, 1, 1, 7)
    $doc.Close(0)
    # (every author, initials and property to the sample's own name)
    Add-Type -AssemblyName System.IO.Compression
    $zip = [IO.Compression.ZipFile]::Open([string]$Out, "Update")
    try {
        foreach ($entry in @($zip.Entries | Where-Object { $_.FullName -like "*.xml" })) {
            $reader = New-Object IO.StreamReader($entry.Open()); $xml = $reader.ReadToEnd(); $reader.Close()
            $new = $xml -replace '(w:author|w15:author|w:initials)="[^"]*"', '$1="Sample Reviewer"' `
                -replace 'w:initials="Sample Reviewer"', 'w:initials="SR"' `
                -replace '(<(dc:creator|cp:lastModifiedBy)>)[^<]*', '$1Sample Reviewer' `
                -replace '(w15:userId|w15:providerId)="[^"]*"', '$1="None"'
            if ($new -ne $xml) {
                $name = $entry.FullName; $entry.Delete()
                $writer = New-Object IO.StreamWriter(($zip.CreateEntry($name)).Open(), (New-Object Text.UTF8Encoding($false)))
                $writer.Write($new); $writer.Close()
            }
        }
    } finally { $zip.Dispose() }
    "written $Out"
} finally {
    $word.UserName = $oldUser; $word.UserInitials = $oldInit
    $word.Quit()
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}

