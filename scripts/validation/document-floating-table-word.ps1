param(
    [string] $ArtifactRoot = '.codex-artifacts/validation-20261208-cont/docs-floating-table-office'
)

$ErrorActionPreference = 'Stop'
$workspace = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$directory = [IO.Path]::GetFullPath((Join-Path $workspace $ArtifactRoot))
$sourcePath = Join-Path $directory 'exported-floating-table.docx'
$targetPath = Join-Path $directory 'word-floating-table.docx'
$reportPath = Join-Path $directory 'word-roundtrip.json'
$contract = ConvertFrom-Json ([IO.File]::ReadAllText((Join-Path $directory 'contract.json'), [Text.Encoding]::UTF8))
$word = $null
$document = $null
$content = $null
$options = $null
$documents = $null
$tables = $null
$updateLinks = $null
$report = [ordered]@{ status = 'failed'; sourcePath = $sourcePath; roundtripPath = $targetPath }

function Release-Com($value) {
    if ($null -ne $value -and [Runtime.InteropServices.Marshal]::IsComObject($value)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($value)
    }
}

try {
    # Use the same hidden, noninteractive native Office lifecycle as native-office-roundtrip.ps1.
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $options = $word.Options
    $updateLinks = $options.UpdateLinksAtOpen
    $options.UpdateLinksAtOpen = $false
    $report.version = [string]$word.Version
    $report.build = [string]$word.Build
    $report.sourceSha256 = (Get-FileHash -LiteralPath $sourcePath -Algorithm SHA256).Hash.ToLowerInvariant()
    $documents = $word.Documents
    $document = $documents.Open($sourcePath, $false, $true, $false)
    $content = $document.Content
    $text = [string]$content.Text
    foreach ($paragraph in $contract.source.body) {
        if (-not $text.Contains($paragraph)) { throw 'Word omitted authored body text' }
    }
    foreach ($row in $contract.source.rows) {
        foreach ($cell in $row) {
            if (-not $text.Contains($cell)) { throw "Word omitted table cell text: $cell" }
        }
    }
    $tables = $document.Tables
    $report.tableCount = $tables.Count
    if ($tables.Count -ne 1) { throw 'Word did not retain exactly one authored table' }
    [void]$document.GetType().InvokeMember('SaveAs2', [Reflection.BindingFlags]::InvokeMethod,
        $null, $document, [object[]]@([string]$targetPath, [int]12))
    $document.Close(0)
    Release-Com $document
    $document = $null
    $report.roundtripSha256 = (Get-FileHash -LiteralPath $targetPath -Algorithm SHA256).Hash.ToLowerInvariant()
    $report.status = 'passed'
} catch {
    $report.error = $_.Exception.Message
} finally {
    if ($null -ne $document) { $document.Close(0) }
    Release-Com $tables
    Release-Com $content
    Release-Com $document
    Release-Com $documents
    if ($null -ne $options -and $null -ne $updateLinks) { $options.UpdateLinksAtOpen = $updateLinks }
    Release-Com $options
    if ($null -ne $word) { $word.Quit() }
    Release-Com $word
}

[IO.File]::WriteAllText($reportPath, (ConvertTo-Json $report -Depth 12), [Text.UTF8Encoding]::new($false))
Write-Output (ConvertTo-Json $report -Depth 12)
if ($report.status -ne 'passed') { exit 1 }
