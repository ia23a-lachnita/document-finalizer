param(
    [Parameter(Mandatory = $true, Position = 0)]
    [string]$Path
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$file = Resolve-Path -LiteralPath $Path
$ext = [System.IO.Path]::GetExtension($file.Path).ToLowerInvariant()

Write-Host "== Sloptrim (supports docx/pptx/xlsx) ==" -ForegroundColor Cyan
& python (Join-Path $root ".opencode\skills\sloptrim\scripts\detect.py") $file.Path
Write-Host ""

if ($ext -in @(".md", ".markdown", ".txt", ".rst", ".html", ".tex")) {
    Write-Host "== Avoid AI Writing detector (text) ==" -ForegroundColor Cyan
    $detector = Join-Path $root "node_modules\.bin\avoid-ai-writing.cmd"
    & $detector $file.Path
    Write-Host ""
}

Write-Host "== Provenance surfaces ==" -ForegroundColor Cyan
& python (Join-Path $root "vendor\watermarks-remover\service\scripts\inspect_file.py") $file.Path
