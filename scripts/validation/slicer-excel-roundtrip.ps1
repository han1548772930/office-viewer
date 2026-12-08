param(
    [Parameter(Mandatory = $true)][string] $InputFile,
    [Parameter(Mandatory = $true)][string] $OutputFile,
    [Parameter(Mandatory = $true)][string] $ReportFile,
    [switch] $Filtered
)
$ErrorActionPreference = 'Stop'
$workspace = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$inputPath = [IO.Path]::GetFullPath((Join-Path $workspace $InputFile))
$outputPath = [IO.Path]::GetFullPath((Join-Path $workspace $OutputFile))
$reportPath = [IO.Path]::GetFullPath((Join-Path $workspace $ReportFile))
function Release-Com($value) {
    if ($null -ne $value -and [Runtime.InteropServices.Marshal]::IsComObject($value)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($value)
    }
}
$excel = $null; $book = $null
$report = [ordered]@{ status = 'failed'; input = $inputPath; output = $outputPath; caches = @() }
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false; $excel.DisplayAlerts = $false; $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3; $excel.AskToUpdateLinks = $false
    $report.version = [string]$excel.Version; $report.build = [string]$excel.Build
    $book = $excel.Workbooks.Open($inputPath, 0, $true)
    if ($book.SlicerCaches.Count -ne 3) { throw "Expected 3 native caches, got $($book.SlicerCaches.Count)" }
    for ($index = 1; $index -le $book.SlicerCaches.Count; $index++) {
        $cache = $book.SlicerCaches.Item($index)
        try {
            $entry = [ordered]@{ name = [string]$cache.Name; type = [int]$cache.SlicerCacheType; views = @(); reports = [int]$cache.PivotTables.Count }
            for ($viewIndex = 1; $viewIndex -le $cache.Slicers.Count; $viewIndex++) {
                $view = $cache.Slicers.Item($viewIndex)
                try { $entry.views += [string]$view.Name } finally { Release-Com $view }
            }
            if ($entry.type -eq 2) {
                if ($Filtered) {
                    $state = $cache.TimelineState
                    try { $entry.start = ([datetime]$state.StartDate).ToString('yyyy-MM-dd'); $entry.end = ([datetime]$state.EndDate).ToString('yyyy-MM-dd') }
                    finally { Release-Com $state }
                    if ($entry.start -ne '2026-01-01' -or $entry.end -ne '2026-01-03') { throw 'Timeline date selection differs in Excel' }
                }
            } else {
                $entry.selected = @()
                for ($memberIndex = 1; $memberIndex -le $cache.SlicerItems.Count; $memberIndex++) {
                    $member = $cache.SlicerItems.Item($memberIndex)
                    try { if ($member.Selected) { $entry.selected += [string]$member.Name } } finally { Release-Com $member }
                }
                if ($Filtered) {
                    $expected = if ($entry.views -contains 'RegionTableControl') { 'North' } else { 'South' }
                    if (($entry.selected -join ',') -cne $expected) { throw "Unexpected selected items: $($entry.selected -join ',')" }
                }
            }
            $report.caches += [pscustomobject]$entry
        } finally { Release-Com $cache }
    }
    if ($Filtered) {
        $sheet = $book.Worksheets.Item('Reports')
        try {
            $range = $sheet.Range('B4:B5')
            try { $report.values = @($range.Value2 | ForEach-Object { $_ }) } finally { Release-Com $range }
            if (@($report.values | Where-Object { $_ -ne 15 }).Count -gt 0) { throw 'Filtered PivotTable cells differ in Excel' }
        } finally { Release-Com $sheet }
    }
    $book.SaveAs($outputPath, 51)
    $report.status = 'passed'
} catch {
    $report.error = $_.Exception.Message
} finally {
    if ($null -ne $book) { $book.Close($false) }; Release-Com $book
    if ($null -ne $excel) { $excel.Quit() }; Release-Com $excel
    $report.finished = [DateTime]::UtcNow.ToString('o')
    [IO.File]::WriteAllText($reportPath, (ConvertTo-Json $report -Depth 12), [Text.UTF8Encoding]::new($false))
}
Get-Content -Encoding UTF8 -LiteralPath $reportPath
if ($report.status -ne 'passed') { exit 1 }
