param(
    [Parameter(Mandatory = $true)][string]$Path,
    [string]$Output = ""
)
# Open a .docx in Microsoft Word, refresh every field (TOC, PAGE, NUMPAGES, REF),
# and save it back as a modern Word document (wdFormatDocumentDefault = 16).
# Word re-serialises the whole package, so the result is byte-for-byte what
# Word itself would write. Exit codes: 0 ok, 3 Word not available, 1 error.
$ErrorActionPreference = "Stop"
$src = (Resolve-Path -LiteralPath $Path).Path
if (-not $Output) { $Output = $src }
$dest = [System.IO.Path]::GetFullPath($Output)

try {
    $word = New-Object -ComObject Word.Application
} catch {
    [Console]::Error.WriteLine("Microsoft Word is not available: $_")
    exit 3
}

$doc = $null
try {
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.Options.UpdateLinksAtOpen = $false
    $doc = $word.Documents.Open($src, $false, $false, $false)
    foreach ($toc in $doc.TablesOfContents) { $toc.Update() | Out-Null }
    foreach ($story in $doc.StoryRanges) {
        $range = $story
        while ($null -ne $range) {
            $range.Fields.Update() | Out-Null
            $range = $range.NextStoryRange
        }
    }
    foreach ($section in $doc.Sections) {
        foreach ($footer in $section.Footers) { $footer.Range.Fields.Update() | Out-Null }
        foreach ($header in $section.Headers) { $header.Range.Fields.Update() | Out-Null }
    }
    # Run Microsoft Word's built-in Document Inspector cleaners (wdRDI* constants)
    # without touching clean page-number footers:
    # 1=Comments, 2=Revisions, 3=Versions, 4=RemovePersonalInformation,
    # 5=EmailHeader, 6=RoutingSlip, 7=SendForReview, 8=DocumentProperties,
    # 9=Template, 10=DocumentWorkspace, 11=InkAnnotations, 14=ServerProperties,
    # 15=ManagementPolicy, 16=ContentType, 17=TaskpaneWebExtensions
    foreach ($rdi in @(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 14, 15, 16, 17)) {
        try { $doc.RemoveDocumentInformation($rdi) } catch { }
    }
    $doc.RemovePersonalInformation = $true
    if ($dest -ieq $src) {
        $doc.Save()
    } else {
        $doc.SaveAs2($dest, 16, $false, "", $false, "", $false, $false, $false, $false, $false, 15)
    }
    Write-Output "refreshed: $dest"
} catch {
    [Console]::Error.WriteLine("Word refresh failed: $_")
    exit 1
} finally {
    if ($null -ne $doc) { $doc.Close(0) | Out-Null }
    $word.Quit() | Out-Null
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
exit 0
