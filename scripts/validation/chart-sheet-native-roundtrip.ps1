param(
    [string]$SourcePath = 'test-results/final-batch-2026-12-03/chart-sheet-and-merge.xlsx',
    [string]$OutputDirectory = 'test-results/final-batch-2026-12-03'
)

$ErrorActionPreference = 'Stop'
$source = (Resolve-Path -LiteralPath $SourcePath).Path
$output = [IO.Path]::GetFullPath($OutputDirectory)
[IO.Directory]::CreateDirectory($output) | Out-Null
$savedPath = Join-Path $output 'chart-sheet-excel-saved.xlsx'
$reportPath = Join-Path $output 'chart-sheet-excel.json'
if ($source -eq $savedPath) { throw 'The independent save must use a different file.' }

function Release-OwnedCom($instance) {
    if ($null -ne $instance -and [Runtime.InteropServices.Marshal]::IsComObject($instance)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($instance)
    }
}

$excel = $null; $book = $null; $chart = $null; $sheet = $null; $series = $null
$report = [ordered]@{ sourcePath = $source; sourceSha256 = (Get-FileHash -LiteralPath $source -Algorithm SHA256).Hash; status = 'failed' }
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AskToUpdateLinks = $false
    $excel.AutomationSecurity = 3
    $report.excelVersion = [string]$excel.Version
    $report.excelBuild = [string]$excel.Build
    $book = $excel.Workbooks.Open($source, 0, $true)
    if ($book.Charts.Count -ne 1 -or $book.Worksheets.Count -ne 1) { throw 'Excel must see one native chart sheet and one source grid.' }
    $chart = $book.Charts.Item('Report')
    if ([string]$chart.ChartTitle.Text -ne 'Page chart') { throw 'Excel did not retain the editable chart title.' }
    $series = $chart.SeriesCollection(1)
    $values = @($series.Values)
    if ($values.Count -ne 2 -or $values[0] -ne 7 -or $values[1] -ne 3) { throw 'Excel chart series differ from the original source values.' }
    $sheet = $book.Worksheets.Item(1)
    $merge = $sheet.Range('E6').MergeArea
    try {
        $report.mergeArea = [string]$merge.Address($false, $false)
        if ($report.mergeArea -ne 'D5:F7') { throw 'Excel did not retain the full source merged range.' }
    } finally { Release-OwnedCom $merge }
    if ([string]$sheet.Range('D5').Value2 -ne 'Imported merge') { throw 'The merged owner value changed in Excel.' }
    if ($sheet.Range('B2').Value2 -ne 7 -or $sheet.Range('B3').Value2 -ne 3) { throw 'The chart source grid changed in Excel.' }
    $report.seriesFormula = [string]$series.Formula
    $report.seriesValues = $values
    $report.chartSheets = [int]$book.Charts.Count
    $report.gridSheets = [int]$book.Worksheets.Count
    $book.SaveAs($savedPath, 51)
    $report.savedPath = $savedPath
    $report.status = 'passed'
} catch {
    $report.error = $_.Exception.Message
} finally {
    if ($null -ne $book) { $book.Close($false) }
    Release-OwnedCom $series
    Release-OwnedCom $chart
    Release-OwnedCom $sheet
    Release-OwnedCom $book
    if ($null -ne $excel) { $excel.Quit() }
    Release-OwnedCom $excel
}

if ($report.status -eq 'passed') {
    try { $report.savedSha256 = (Get-FileHash -LiteralPath $savedPath -Algorithm SHA256).Hash }
    catch { $report.status = 'failed'; $report.error = $_.Exception.Message }
}
[IO.File]::WriteAllText($reportPath, (ConvertTo-Json $report -Depth 8), [Text.UTF8Encoding]::new($false))
Write-Output (ConvertTo-Json $report -Depth 8)
if ($report.status -ne 'passed') { exit 1 }
