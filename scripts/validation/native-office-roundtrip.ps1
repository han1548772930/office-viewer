param(
    [string] $ArtifactRoot = 'test-results/production-office-io',
    [string] $Output = 'test-results/native-office-roundtrip.json',
    [ValidateSet('all', 'workbook', 'document')][string] $Kind = 'all',
    [string] $FileName = ''
)

$ErrorActionPreference = 'Stop'
$workspace = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$artifactPath = [IO.Path]::GetFullPath((Join-Path $workspace $ArtifactRoot))
$outputPath = [IO.Path]::GetFullPath((Join-Path $workspace $Output))
$contractPath = Join-Path $workspace 'tests/fixtures/exchange/native-office-expectations.json'
$contracts = ConvertFrom-Json ([IO.File]::ReadAllText($contractPath, [Text.Encoding]::UTF8))
if ($Kind -ne 'all') { $contracts = @($contracts | Where-Object { $_.kind -eq $Kind }) }
if ($FileName) { $contracts = @($contracts | Where-Object { $_.fileName -ceq $FileName }) }
if (-not @($contracts).Count) { throw 'No native Office validation contract matches the requested case' }
$artifacts = @(Get-ChildItem -LiteralPath $artifactPath -Recurse -File -Filter 'exported-*')
$results = [Collections.Generic.List[object]]::new()
$excel = $null
$word = $null
$versions = @{}
$originalAskToUpdateLinks = $null
$originalUpdateLinksAtOpen = $null
$suffix = [DateTime]::UtcNow.ToString('yyyyMMddHHmmssfff')
$roundtripDirectory = Join-Path $workspace 'test-results/native-office-files'
[IO.Directory]::CreateDirectory($roundtripDirectory) | Out-Null

function Release-Com($value) {
    if ($null -ne $value -and [Runtime.InteropServices.Marshal]::IsComObject($value)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($value)
    }
}

try {
    if (@($contracts | Where-Object { $_.kind -eq 'workbook' }).Count) {
    $excel = New-Object -ComObject Excel.Application
    $originalAskToUpdateLinks = $excel.AskToUpdateLinks
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3
    $versions.excel = [string]$excel.Version
    $versions.excelBuild = [string]$excel.Build
    }
    if (@($contracts | Where-Object { $_.kind -eq 'document' }).Count) {
    $word = New-Object -ComObject Word.Application
    $originalUpdateLinksAtOpen = $word.Options.UpdateLinksAtOpen
    $word.Visible = $false
    $word.DisplayAlerts = 0
    $word.AutomationSecurity = 3
    $word.Options.UpdateLinksAtOpen = $false
    $versions.word = [string]$word.Version
    $versions.wordBuild = [string]$word.Build
    }

    foreach ($contract in $contracts) {
        $book = $null
        $sheet = $null
        $document = $null
        $content = $null
        $row = [ordered]@{ fileName = $contract.fileName; kind = $contract.kind; status = 'failed' }
        Write-Output ("BEGIN: $($contract.fileName)")
        try {
            $matches = @($artifacts | Where-Object { $_.Name -ceq $contract.fileName })
            if ($matches.Count -ne 1) { throw "Expected exactly one browser export: $($contract.fileName), got $($matches.Count)" }
            $source = $matches[0]
            $row.sourcePath = $source.FullName
            $row.sourceSha256 = (Get-FileHash -LiteralPath $source.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
            $roundtrip = Join-Path $roundtripDirectory ("$suffix-" + $contract.fileName)
            if ($contract.kind -eq 'workbook') {
                $book = $excel.Workbooks.Open($source.FullName, 0, $true)
                Write-Output 'Excel opened the browser export'
                $sheet = $book.Worksheets.Item(1)
                $cells = @{}
                $formulas = @{}
                foreach ($property in $contract.cells.PSObject.Properties) {
                    $range = $sheet.Range($property.Name)
                    try { $actual = [string]$range.Value2 } finally { Release-Com $range }
                    if ($actual -cne $property.Value) { throw "Excel cell $($property.Name) differs from the browser export" }
                    $cells[$property.Name] = $actual
                }
                foreach ($property in $contract.formulas.PSObject.Properties) {
                    $range = $sheet.Range($property.Name)
                    try { $actual = [string]$range.Formula } finally { Release-Com $range }
                    if ($actual -cne $property.Value) { throw "Excel formula $($property.Name) differs from the browser export" }
                    $formulas[$property.Name] = $actual
                }
                $row.fileFormat = $book.FileFormat
                $row.worksheetCount = $book.Worksheets.Count
                $row.verifiedCells = $cells
                $row.verifiedFormulas = $formulas
                $book.SaveAs($roundtrip, 51)
            } else {
                $document = $word.Documents.Open($source.FullName, $false, $true, $false)
                Write-Output 'Word opened the browser export'
                $content = $document.Content
                $text = [string]$content.Text
                foreach ($expected in $contract.contains) {
                    if (-not $text.Contains($expected)) { throw 'Word omitted expected edited or original text' }
                }
                $row.verifiedText = $contract.contains
                $row.textLength = $text.Length
                $row.tableCount = $document.Tables.Count
                Write-Output 'Word text verified; saving the independent roundtrip'
                [void]$document.GetType().InvokeMember('SaveAs2', [Reflection.BindingFlags]::InvokeMethod,
                    $null, $document, [object[]]@([string]$roundtrip, [int]12))
            }
            $row.roundtripPath = $roundtrip
            $row.status = 'passed'
        } catch {
            $row.error = $_.Exception.Message
        } finally {
            if ($null -ne $book) { $book.Close($false) }
            if ($null -ne $document) { $document.Close(0) }
            Release-Com $content
            Release-Com $sheet
            Release-Com $book
            Release-Com $document
        }
        if ($row.status -eq 'passed') {
            try { $row.roundtripSha256 = (Get-FileHash -LiteralPath $row.roundtripPath -Algorithm SHA256).Hash.ToLowerInvariant() }
            catch { $row.status = 'failed'; $row.error = $_.Exception.Message }
        }
        $results.Add([pscustomobject]$row)
        Write-Output ("$($row.status): $($row.fileName)")
    }
} finally {
    if ($null -ne $word -and $null -ne $originalUpdateLinksAtOpen) { $word.Options.UpdateLinksAtOpen = $originalUpdateLinksAtOpen }
    if ($null -ne $excel -and $null -ne $originalAskToUpdateLinks) { $excel.AskToUpdateLinks = $originalAskToUpdateLinks }
    if ($null -ne $word) { $word.Quit() }
    if ($null -ne $excel) { $excel.Quit() }
    Release-Com $word
    Release-Com $excel
}

$report = [ordered]@{ generatedAt = [DateTime]::UtcNow.ToString('o'); applications = $versions; cases = @($results.ToArray()) }
[IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($outputPath)) | Out-Null
[IO.File]::WriteAllText($outputPath, (ConvertTo-Json $report -Depth 12), [Text.UTF8Encoding]::new($false))
if (@($results | Where-Object { $_.status -ne 'passed' }).Count -ne 0) { exit 1 }
