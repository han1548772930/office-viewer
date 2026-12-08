param(
    [string] $ArtifactRoot = 'test-results/document-watermark-office/artifacts',
    [string] $Output = 'test-results/document-watermark-office/word-matrix.json',
    [string] $CaseId = ''
)

$ErrorActionPreference = 'Stop'
$workspace = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$artifactPath = [IO.Path]::GetFullPath((Join-Path $workspace $ArtifactRoot))
$outputPath = [IO.Path]::GetFullPath((Join-Path $workspace $Output))
$contracts = @(Get-ChildItem -LiteralPath $artifactPath -Recurse -File -Filter 'contract.json')
if ($CaseId) { $contracts = @($contracts | Where-Object {
    (ConvertFrom-Json ([IO.File]::ReadAllText($_.FullName, [Text.Encoding]::UTF8))).id -ceq $CaseId
}) }
if (-not $contracts.Count) { throw 'No production Docs watermark contracts found' }
$results = [Collections.Generic.List[object]]::new()
$suffix = [DateTime]::UtcNow.ToString('yyyyMMddHHmmssfff')
$roundtripDirectory = Join-Path $workspace ('test-results/document-watermark-office/word/' + $suffix)
[IO.Directory]::CreateDirectory($roundtripDirectory) | Out-Null
$word = $null
$wordOptions = $null
$originalUpdateLinksAtOpen = $null
$applications = @{}

function Write-MatrixReport {
    $report = [ordered]@{ generatedAt = [DateTime]::UtcNow.ToString('o'); applications = $applications; cases = @($results.ToArray()) }
    [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($outputPath)) | Out-Null
    [IO.File]::WriteAllText($outputPath, (ConvertTo-Json $report -Depth 18), [Text.UTF8Encoding]::new($false))
}

function Release-Com($value) {
    if ($null -ne $value -and [Runtime.InteropServices.Marshal]::IsComObject($value)) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($value)
    }
}
function Range-Information($range, [int] $kind) {
    return $range.GetType().InvokeMember('Information', [Reflection.BindingFlags]::GetProperty,
        $null, $range, [object[]]@($kind))
}
function Get-WordFacts($document, [bool] $updateFields) {
    $storyFacts = [Collections.Generic.List[object]]::new()
    $fieldFacts = [Collections.Generic.List[object]]::new()
    $allText = [Text.StringBuilder]::new()
    $stories = $document.StoryRanges
    try {
        foreach ($seed in $stories) {
            $range = $seed
            while ($null -ne $range) {
                $next = $null
                $fields = $null
                try {
                    $next = $range.NextStoryRange
                    $fields = $range.Fields
                    $updateResult = 0
                    if ($updateFields -and $fields.Count -gt 0) { $updateResult = [int]$fields.Update() }
                    [void]$allText.Append([string]$range.Text)
                    $storyFacts.Add([pscustomobject]@{ storyType = [int]$range.StoryType;
                        fieldCount = [int]$fields.Count; updateResult = $updateResult })
                    for ($index = 1; $index -le $fields.Count; $index++) {
                        $field = $null; $codeRange = $null; $resultRange = $null
                        try {
                            $field = $fields.Item($index); $codeRange = $field.Code; $resultRange = $field.Result
                            $fieldFacts.Add([pscustomobject]@{ code = [string]$codeRange.Text;
                                result = [string]$resultRange.Text; locked = [bool]$field.Locked;
                                storyType = [int]$range.StoryType })
                        } finally { Release-Com $codeRange; Release-Com $resultRange; Release-Com $field }
                    }
                } finally { Release-Com $fields; Release-Com $range }
                $range = $next
            }
        }
    } finally { Release-Com $stories }
    [void]$document.Repaginate()
    $pageCount = [int]$document.ComputeStatistics(2)
    $bookmarks = $document.Bookmarks
    $bookmarkFacts = [Collections.Generic.List[object]]::new()
    try {
        $bookmarks.ShowHidden = $true
        foreach ($bookmark in $bookmarks) {
            $bookmarkRange = $null
            try {
                $name = [string]$bookmark.Name
                if (-not $name.StartsWith('_OfficeWatermarkPage_')) { continue }
                $bookmarkRange = $bookmark.Range
                [void]$bookmarkRange.Collapse(1)
                $bookmarkFacts.Add([pscustomobject]@{ name = $name;
                    physicalPage = [int](Range-Information $bookmarkRange 3);
                    logicalPage = [int](Range-Information $bookmarkRange 1);
                    storyType = [int]$bookmarkRange.StoryType })
            } finally { Release-Com $bookmarkRange; Release-Com $bookmark }
        }
    } finally { Release-Com $bookmarks }
    $controls = $document.ContentControls
    $controlFacts = [Collections.Generic.List[object]]::new()
    try {
        foreach ($control in $controls) {
            $mapping = $null; $customPart = $null
            try {
                $mapping = $control.XMLMapping
                $binding = $null
                if ($mapping.IsMapped) {
                    $customPart = $mapping.CustomXMLPart
                    $binding = @{ xpath = [string]$mapping.XPath; storeItemID = [string]$customPart.Id }
                }
                $controlFacts.Add([pscustomobject]@{ id = [string]$control.ID; type = [int]$control.Type;
                    alias = [string]$control.Title; tag = [string]$control.Tag; binding = $binding })
            } finally { Release-Com $customPart; Release-Com $mapping; Release-Com $control }
        }
    } finally { Release-Com $controls }
    $footnotes = $document.Footnotes; $endnotes = $document.Endnotes
    try { $noteCounts = @{ footnote = [int]$footnotes.Count; endnote = [int]$endnotes.Count } }
    finally { Release-Com $footnotes; Release-Com $endnotes }
    return [pscustomobject]@{ pageCount = $pageCount; stories = @($storyFacts.ToArray());
        fields = @($fieldFacts.ToArray()); bookmarks = @($bookmarkFacts.ToArray());
        controls = @($controlFacts.ToArray()); noteCounts = $noteCounts; allStoryText = $allText.ToString() }
}
function Export-WordPdf($document, [string] $path) {
    [void]$document.GetType().InvokeMember('ExportAsFixedFormat', [Reflection.BindingFlags]::InvokeMethod,
        $null, $document, [object[]]@($path, [int]17, $false))
}

try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false; $word.DisplayAlerts = 0; $word.AutomationSecurity = 3
    $wordOptions = $word.Options; $originalUpdateLinksAtOpen = $wordOptions.UpdateLinksAtOpen
    $wordOptions.UpdateLinksAtOpen = $false
    $applications.word = [string]$word.Version; $applications.wordBuild = [string]$word.Build
    foreach ($file in $contracts) {
        $document = $null
        $contract = ConvertFrom-Json ([IO.File]::ReadAllText($file.FullName, [Text.Encoding]::UTF8))
        $row = [ordered]@{ id = $contract.id; status = 'failed'; contractPath = $file.FullName }
        Write-Output ('BEGIN: ' + $contract.id)
        try {
            $sourcePath = Join-Path $file.DirectoryName $contract.fileName
            $baselinePath = Join-Path $file.DirectoryName $contract.baselineFileName
            if ((Get-FileHash -LiteralPath $sourcePath -Algorithm SHA256).Hash.ToLowerInvariant() -cne $contract.sha256) {
                throw 'Production DOCX hash differs from its browser contract'
            }
            if ((Get-FileHash -LiteralPath $baselinePath -Algorithm SHA256).Hash.ToLowerInvariant() -cne $contract.baselineSha256) {
                throw 'Production baseline hash differs from its browser contract'
            }
            $row.sourcePath = $sourcePath; $row.sourceSha256 = $contract.sha256
            $row.baselinePdfPath = Join-Path $roundtripDirectory ($contract.id + '-baseline.pdf')
            $row.pdfPath = Join-Path $roundtripDirectory ($contract.id + '-updated.pdf')
            $row.roundtripPath = Join-Path $roundtripDirectory ($contract.id + '-word.docx')
            $document = $word.Documents.Open($baselinePath, $false, $true, $false)
            [void]$document.Repaginate()
            $row.baselinePageCount = [int]$document.ComputeStatistics(2)
            Export-WordPdf $document $row.baselinePdfPath
            $document.Close(0); Release-Com $document; $document = $null
            $document = $word.Documents.Open($sourcePath, $false, $true, $false)
            [void]$document.Repaginate()
            $row.initialPageCount = [int]$document.ComputeStatistics(2)
            $facts = Get-WordFacts $document $true
            $row.pageCount = $facts.pageCount; $row.stories = $facts.stories; $row.fields = $facts.fields
            $row.bookmarks = $facts.bookmarks; $row.controls = $facts.controls; $row.noteCounts = $facts.noteCounts
            Export-WordPdf $document $row.pdfPath
            [void]$document.GetType().InvokeMember('SaveAs2', [Reflection.BindingFlags]::InvokeMethod,
                $null, $document, [object[]]@([string]$row.roundtripPath, [int]12))
            if ($facts.pageCount -ne @($contract.pages).Count) { throw 'Word physical page count differs from the real editor layout' }
            if (@($facts.stories | Where-Object { $_.updateResult -ne 0 }).Count) { throw 'A Word story Fields.Update returned an error' }
            if (@($facts.fields | Where-Object { $_.result -match 'Error!|\u9519\u8BEF[!\uFF01]|\u672A\u5B9A\u4E49\u4E66\u7B7E|\u672A\u627E\u5230\u5F15\u7528\u6E90' }).Count) {
                throw 'Word field result contains a reference error'
            }
            foreach ($expected in $contract.source.text) {
                if (-not $facts.allStoryText.Contains([string]$expected)) { throw ('Word omitted authored text: ' + $expected) }
            }
            foreach ($expected in $contract.expectedBookmarks) {
                $matches = @($facts.bookmarks | Where-Object { $_.name -ceq $expected.name })
                if ($matches.Count -ne 1) { throw ('Word source bookmark is missing or duplicated: ' + $expected.name) }
                if ($matches[0].physicalPage -ne $expected.physicalPage -or $matches[0].logicalPage -ne $expected.logicalPage) {
                    throw ('Word source bookmark physical/logical page differs: ' + $expected.name)
                }
            }
            $nativeIds = @($facts.controls | ForEach-Object { $_.id } | Sort-Object)
            if (@($nativeIds | Select-Object -Unique).Count -ne $nativeIds.Count -or
                (ConvertTo-Json -Compress -InputObject $nativeIds) -cne (ConvertTo-Json -Compress -InputObject @($contract.nativeControlIds | Sort-Object))) {
                throw 'Word changed or duplicated native content-control identity'
            }
            foreach ($expected in $contract.source.controls) {
                $matches = @($facts.controls | Where-Object { $_.tag -ceq $expected.tag })
                if ($matches.Count -ne 1 -or $matches[0].alias -cne $expected.alias) { throw 'Word content-control properties differ' }
                if ($expected.dataBinding -and ($null -eq $matches[0].binding -or
                    $matches[0].binding.xpath -cne $expected.dataBinding.xpath -or
                    $matches[0].binding.storeItemID.ToLowerInvariant() -cne $expected.dataBinding.storeItemID.ToLowerInvariant())) {
                    throw 'Word omitted the actual custom XML binding'
                }
            }
            foreach ($expected in $contract.referenceFields) {
                $matches = @($facts.fields | Where-Object { $_.code.Trim() -match ('^REF\s+' + [regex]::Escape($expected.name) + '(\s|$)') })
                if (-not $matches.Count -or @($matches | Where-Object { $_.result -cne $expected.cache }).Count) {
                    throw ('Word REF update differs from its single author owner: ' + $expected.name)
                }
            }
            foreach ($kind in @('footnote', 'endnote')) {
                if ($facts.noteCounts[$kind] -ne @($contract.source.notes.$kind).Count) { throw ('Word changed ' + $kind + ' identity/count') }
            }
            $row.status = 'passed'
        } catch { $row.error = $_.Exception.Message }
        finally {
            if ($null -ne $document) { $document.Close(0) }
            Release-Com $document
        }
        if ($row.roundtripPath -and (Test-Path -LiteralPath $row.roundtripPath -PathType Leaf)) {
            $row.roundtripSha256 = (Get-FileHash -LiteralPath $row.roundtripPath -Algorithm SHA256).Hash.ToLowerInvariant()
        }
        $results.Add([pscustomobject]$row)
        # Keep each completed Office result recoverable if the host session stops.
        Write-MatrixReport
        Write-Output ($row.status + ': ' + $contract.id + $(if ($row.error) { ' - ' + $row.error } else { '' }))
    }
} finally {
    if ($null -ne $wordOptions -and $null -ne $originalUpdateLinksAtOpen) { $wordOptions.UpdateLinksAtOpen = $originalUpdateLinksAtOpen }
    if ($null -ne $word) { $word.Quit() }
    Release-Com $wordOptions; Release-Com $word
}
Write-MatrixReport
if (@($results | Where-Object { $_.status -ne 'passed' }).Count) { exit 1 }
