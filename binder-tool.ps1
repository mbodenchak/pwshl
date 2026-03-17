param(
    [Parameter(Position = 0, Mandatory = $true)]
    [ValidateSet("analyze", "deconstruct", "build")]
    [string]$Command,

    [Parameter(Position = 1, Mandatory = $true)]
    [string]$InputPath,

    [switch]$WriteCsv
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Write-Info {
    param([string]$Message)
    Write-Host "[INFO] $Message"
}

function Write-WarnMsg {
    param([string]$Message)
    Write-Warning $Message
}

function Write-ErrMsg {
    param([string]$Message)
    Write-Host "[ERROR] $Message" -ForegroundColor Red
}

function Test-ExternalTool {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ToolName
    )

    $cmd = Get-Command $ToolName -ErrorAction SilentlyContinue
    if (-not $cmd) {
        throw "Required tool not found in PATH: $ToolName"
    }
}

function Test-FileExists {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        throw "Path does not exist: $Path"
    }
}

function Get-PdfPageCount {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PdfPath
    )

    $output = & qpdf --warning-exit-0 --show-npages $PdfPath 2>&1

    if ($LASTEXITCODE -ne 0) {
        throw "Failed to get page count for $PdfPath. qpdf output: $output"
    }

    $lines = @($output | ForEach-Object { $_.ToString().Trim() }) | Where-Object { $_ }
    $pageCountLine = $lines | Where-Object { $_ -match '^\d+$' } | Select-Object -First 1

    if (-not $pageCountLine) {
        throw "Could not parse page count from qpdf output: $($lines -join ' | ')"
    }

    return [int]$pageCountLine
}

function Get-PdfTextPerPage {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PdfPath,

        [Parameter(Mandatory = $true)]
        [int]$PageCount
    )

    $pages = @()

    for ($pageNum = 1; $pageNum -le $PageCount; $pageNum++) {
        $output = & pdftotext -layout -f $pageNum -l $pageNum $PdfPath - 2>&1

        if ($LASTEXITCODE -ne 0) {
            throw "Failed to extract text from page $pageNum of $PdfPath. pdftotext output: $output"
        }

        $text = ($output | Out-String)

        $pages += [pscustomobject]@{
            PageNumber = $pageNum
            Text       = $text
        }
    }

    return $pages
}

function Get-TabPages {
    param(
        [Parameter(Mandatory = $true)]
        [array]$PageTextObjects
    )

    $tabPages = @()

    foreach ($page in $PageTextObjects) {
        $match = [regex]::Match(
            $page.Text,
            'TAB\s+(\d+)',
            [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
        )

        if ($match.Success) {
            $tabNumber = [int]$match.Groups[1].Value
            $tabPages += [pscustomobject]@{
                PageNumber = $page.PageNumber
                TabNumber  = $tabNumber
            }
        }
    }

    return @($tabPages | Sort-Object PageNumber)
}

function Get-ZeroPadWidth {
    param(
        [Parameter(Mandatory = $true)]
        [int]$MaxNumber
    )

    return [Math]::Max(2, $MaxNumber.ToString().Length)
}

function Convert-ToPaddedIndexNumber {
    param(
        [Parameter(Mandatory = $true)]
        [int]$Number,

        [Parameter(Mandatory = $true)]
        [int]$Width
    )

    return $Number.ToString("D$Width")
}

function Convert-ToSafeFilenameFragment {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Text
    )

    $safe = $Text

    # Normalize unicode dashes to plain hyphen
    $safe = $safe -replace '[\u2012\u2013\u2014\u2015]', '-'

    # Replace Windows-invalid or awkward path characters
    $safe = $safe -replace '[\\/]+', ' - '
    $safe = $safe -replace ':', '.'
    $safe = $safe -replace '[\*\?"<>\|]', ''

    # Collapse whitespace and repeated separator spacing
    $safe = $safe -replace '\s*-\s*', ' - '
    $safe = $safe -replace '\s+', ' '

    $safe = $safe.Trim()
    $safe = $safe.TrimEnd('.')

    return $safe
}

function Convert-DateTextToFilenameDate {
    param(
        [Parameter(Mandatory = $true)]
        [string]$DateText
    )

    $trimmed = $DateText.Trim()

    if ($trimmed -match '^(0[1-9]|1[0-2])/(0[1-9]|[12]\d|3[01])/(\d{4})$') {
        $month = $matches[1]
        $day = $matches[2]
        $year = $matches[3]
        $yy = $year.Substring(2, 2)
        return "$yy.$month.$day"
    }

    if ($trimmed -match '^\d{4}$') {
        return $trimmed
    }

    if ($trimmed -match '^\d{4}\s*-\s*\d{4}$') {
        return ($trimmed -replace '\s+', '')
    }

    if ($trimmed -match '^(?i)undated$') {
        return "undated"
    }

    return Convert-ToSafeFilenameFragment -Text $trimmed
}

function Get-ProposedDocumentFilename {
    param(
        [Parameter(Mandatory = $true)]
        [string]$IndexNo,

        [Parameter(Mandatory = $true)]
        [string]$Title,

        [Parameter(Mandatory = $true)]
        [string]$DateText
    )

    $safeDate = Convert-DateTextToFilenameDate -DateText $DateText
    $safeTitle = Convert-ToSafeFilenameFragment -Text $Title
    return "$IndexNo - $safeDate $safeTitle.pdf"
}

function Export-PdfPageRange {
    param(
        [Parameter(Mandatory = $true)]
        [string]$SourcePdf,

        [Parameter(Mandatory = $true)]
        [int]$StartPage,

        [Parameter(Mandatory = $true)]
        [int]$EndPage,

        [Parameter(Mandatory = $true)]
        [string]$OutputPdf
    )

    if ($StartPage -gt $EndPage) {
        throw "Invalid page range: $StartPage-$EndPage"
    }

    $range = "$StartPage-$EndPage"
    $output = & qpdf --warning-exit-0 $SourcePdf --pages $SourcePdf $range -- $OutputPdf 2>&1

    if ($LASTEXITCODE -ne 0) {
        throw "Failed to export page range $range from $SourcePdf to $OutputPdf. qpdf output: $output"
    }
}

function Get-IndexPdfFromBinder {
    param(
        [Parameter(Mandatory = $true)]
        [string]$BinderPdf,

        [Parameter(Mandatory = $true)]
        [int]$FirstTabPage,

        [Parameter(Mandatory = $true)]
        [string]$OutputPdf
    )

    $indexEndPage = $FirstTabPage - 1

    if ($indexEndPage -lt 1) {
        throw "Could not determine index pages. First tab page was $FirstTabPage."
    }

    Export-PdfPageRange -SourcePdf $BinderPdf -StartPage 1 -EndPage $indexEndPage -OutputPdf $OutputPdf
    return $OutputPdf
}

function Parse-IndexRows {
    param(
        [Parameter(Mandatory = $true)]
        [string]$IndexPdfPath,

        [Parameter(Mandatory = $true)]
        [int]$PadWidth
    )

    $output = & pdftotext -layout $IndexPdfPath - 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw "Failed to extract index text from $IndexPdfPath. pdftotext output: $output"
    }

    $text = ($output | Out-String)
    $lines = $text -split "(`r`n|`n|`r)"

    $rows = @()

    foreach ($rawLine in $lines) {
        $line = ($rawLine -replace '\s+', ' ').Trim()

        if ([string]::IsNullOrWhiteSpace($line)) {
            continue
        }

        if ($line -match '^(Date compiled|CLIENT NAME|MATTER NAME|BINDER NAME)$') {
            continue
        }

        if ($line -match '^(\d+)\.\s+(.*?)\s+((0[1-9]|1[0-2])/(0[1-9]|[12]\d|3[01])/\d{4}|\d{4}\s*-\s*\d{4}|\d{4}|Undated)\s*$') {
            $num = [int]$matches[1]
            $title = ($matches[2] -replace '\s+', ' ').Trim()
            $dateText = $matches[3].Trim()

            if (-not [string]::IsNullOrWhiteSpace($title)) {
                $rows += [pscustomobject]@{
                    index_no  = Convert-ToPaddedIndexNumber -Number $num -Width $PadWidth
                    title     = $title
                    date_text = $dateText
                }
            }
        }
    }

    return @($rows)
}

function Show-AnalyzeReport {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PdfPath,

        [Parameter(Mandatory = $true)]
        [int]$PageCount,

        [AllowNull()]
        [AllowEmptyCollection()]
        [array]$TabPages = @(),

        [AllowNull()]
        [AllowEmptyCollection()]
        [array]$IndexRows = @()
    )

    if ($null -eq $TabPages) {
        $TabPages = @()
    }

    if ($null -eq $IndexRows) {
        $IndexRows = @()
    }

    Write-Host ""
    Write-Host "Analyzing $PdfPath"
    Write-Host ""
    Write-Host "Total pages: $PageCount"
    Write-Host ""

    if ($TabPages.Count -gt 0) {
        $firstTabPage = ($TabPages | Sort-Object PageNumber | Select-Object -First 1).PageNumber
        Write-Host "Index pages:"
        Write-Host "1-$($firstTabPage - 1)"
    }
    else {
        Write-Host "Index pages:"
        Write-Host "Unable to determine, no tabs detected."
    }

    Write-Host ""
    Write-Host "Detected tabs:"
    if ($TabPages.Count -eq 0) {
        Write-Host "  none"
    }
    else {
        foreach ($tab in $TabPages) {
            Write-Host ("  page {0} -> TAB {1}" -f $tab.PageNumber, $tab.TabNumber)
        }
    }

    Write-Host ""
    Write-Host "Parsed index rows:"
    if ($IndexRows.Count -eq 0) {
        Write-Host "  none yet"
    }
    else {
        foreach ($row in $IndexRows) {
            Write-Host ("  {0} | {1} | {2}" -f $row.index_no, $row.title, $row.date_text)
        }
    }

    Write-Host ""
    Write-Host "Proposed filenames:"
    if ($IndexRows.Count -eq 0) {
        Write-Host "  none yet"
    }
    else {
        foreach ($row in $IndexRows) {
            $name = Get-ProposedDocumentFilename -IndexNo $row.index_no -Title $row.title -DateText $row.date_text
            Write-Host "  $name"
        }
    }

    Write-Host ""
    Write-Host "Warnings:"
    if ($TabPages.Count -eq 0) {
        Write-Host "  no tabs detected"
    }
    elseif ($IndexRows.Count -eq 0) {
        Write-Host "  no index rows parsed"
    }
    elseif ($TabPages.Count -ne $IndexRows.Count) {
        Write-Host "  tab count does not match parsed index row count"
    }
    else {
        Write-Host "  none"
    }

    Write-Host ""
}

function Invoke-Analyze {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PdfPath,

        [switch]$WriteCsv
    )

    Test-FileExists -Path $PdfPath
    Test-ExternalTool -ToolName "qpdf"
    Test-ExternalTool -ToolName "pdftotext"

    Write-Info "Getting page count"
    $pageCount = Get-PdfPageCount -PdfPath $PdfPath

    Write-Info "Extracting page text"
    $pageTexts = Get-PdfTextPerPage -PdfPath $PdfPath -PageCount $pageCount

    Write-Info "Detecting tabs"
    $tabPages = @(Get-TabPages -PageTextObjects $pageTexts)

    if ($tabPages.Count -eq 0) {
        Write-WarnMsg "No tab pages were detected."
        Show-AnalyzeReport -PdfPath $PdfPath -PageCount $pageCount -TabPages $tabPages -IndexRows @()
        return
    }

    $maxTab = ($tabPages | Measure-Object -Property TabNumber -Maximum).Maximum
    $padWidth = Get-ZeroPadWidth -MaxNumber $maxTab

    $firstTabPage = ($tabPages | Sort-Object PageNumber | Select-Object -First 1).PageNumber
    Write-Info "First tab detected on page $firstTabPage"

    $parentDir = Split-Path -Parent $PdfPath
    if ([string]::IsNullOrWhiteSpace($parentDir)) {
        $parentDir = (Get-Location).Path
    }

    $indexPdfPath = Join-Path $parentDir "index.extracted.pdf"

    Write-Info "Extracting index pages"
    Get-IndexPdfFromBinder -BinderPdf $PdfPath -FirstTabPage $firstTabPage -OutputPdf $indexPdfPath | Out-Null

    Write-Info "Parsing index rows"
    $indexRows = @(Parse-IndexRows -IndexPdfPath $indexPdfPath -PadWidth $padWidth)

    if ($WriteCsv) {
        $csvPath = Join-Path $parentDir "manifest.csv"
        $indexRows | Export-Csv -LiteralPath $csvPath -NoTypeInformation
        Write-Info "Wrote CSV to $csvPath"
    }

    Show-AnalyzeReport -PdfPath $PdfPath -PageCount $pageCount -TabPages $tabPages -IndexRows $indexRows
}

function Invoke-Deconstruct {
    param(
        [Parameter(Mandatory = $true)]
        [string]$PdfPath
    )

    Test-FileExists -Path $PdfPath
    Test-ExternalTool -ToolName "qpdf"
    Test-ExternalTool -ToolName "pdftotext"

    Write-Info "Getting page count"
    $pageCount = Get-PdfPageCount -PdfPath $PdfPath

    Write-Info "Extracting page text"
    $pageTexts = Get-PdfTextPerPage -PdfPath $PdfPath -PageCount $pageCount

    Write-Info "Detecting tabs"
    $tabPages = @(Get-TabPages -PageTextObjects $pageTexts)

    if ($tabPages.Count -eq 0) {
        throw "No tab pages were detected."
    }

    $maxTab = ($tabPages | Measure-Object -Property TabNumber -Maximum).Maximum
    $padWidth = Get-ZeroPadWidth -MaxNumber $maxTab

    $firstTabPage = ($tabPages | Sort-Object PageNumber | Select-Object -First 1).PageNumber

    $parentDir = Split-Path -Parent $PdfPath
    if ([string]::IsNullOrWhiteSpace($parentDir)) {
        $parentDir = (Get-Location).Path
    }

    $binderBaseName = [System.IO.Path]::GetFileNameWithoutExtension($PdfPath)
    $outputDir = Join-Path $parentDir ($binderBaseName + "_output")

    if (-not (Test-Path -LiteralPath $outputDir)) {
        New-Item -ItemType Directory -Path $outputDir | Out-Null
    }

    $indexPdfPath = Join-Path $outputDir "index.pdf"

    Write-Info "Extracting index.pdf"
    Get-IndexPdfFromBinder -BinderPdf $PdfPath -FirstTabPage $firstTabPage -OutputPdf $indexPdfPath | Out-Null

    Write-Info "Parsing index rows"
    $indexRows = @(Parse-IndexRows -IndexPdfPath $indexPdfPath -PadWidth $padWidth)

    $rowMap = @{}
    foreach ($row in $indexRows) {
        $rowMap[$row.index_no] = $row
    }

    Write-Info "Writing manifest.csv"
    $manifestPath = Join-Path $outputDir "manifest.csv"
    $indexRows | Export-Csv -LiteralPath $manifestPath -NoTypeInformation

    $sortedTabs = @($tabPages | Sort-Object PageNumber)

    for ($i = 0; $i -lt $sortedTabs.Count; $i++) {
        $tab = $sortedTabs[$i]
        $tabNumberRaw = $tab.TabNumber
        $tabIndexNo = Convert-ToPaddedIndexNumber -Number $tabNumberRaw -Width $padWidth

        $tabOutputPath = Join-Path $outputDir ("tab{0}.pdf" -f $tabIndexNo)
        Write-Info "Extracting $([System.IO.Path]::GetFileName($tabOutputPath))"
        Export-PdfPageRange -SourcePdf $PdfPath -StartPage $tab.PageNumber -EndPage $tab.PageNumber -OutputPdf $tabOutputPath

        $exhibitStartPage = $tab.PageNumber + 1

        if ($i -lt ($sortedTabs.Count - 1)) {
            $nextTab = $sortedTabs[$i + 1]
            $exhibitEndPage = $nextTab.PageNumber - 1
        }
        else {
            $exhibitEndPage = $pageCount
        }

        if ($exhibitStartPage -gt $exhibitEndPage) {
            Write-WarnMsg "TAB $tabNumberRaw has no exhibit pages after it."
            continue
        }

        if ($rowMap.ContainsKey($tabIndexNo)) {
            $row = $rowMap[$tabIndexNo]
            $docFileName = Get-ProposedDocumentFilename -IndexNo $row.index_no -Title $row.title -DateText $row.date_text
        }
        else {
            $docFileName = "{0} - unmatched.pdf" -f $tabIndexNo
            Write-WarnMsg "TAB $tabNumberRaw has no matching populated index row. Using fallback filename '$docFileName'."
        }

        $docOutputPath = Join-Path $outputDir $docFileName
        Write-Info "Extracting $docFileName"
        Export-PdfPageRange -SourcePdf $PdfPath -StartPage $exhibitStartPage -EndPage $exhibitEndPage -OutputPdf $docOutputPath
    }

    Write-Host ""
    Write-Host "Deconstruction complete."
    Write-Host "Output folder: $outputDir"
    Write-Host ""
}


function Get-NumericIndexValue {
    param(
        [Parameter(Mandatory = $true)]
        [string]$IndexNo
    )

    $clean = $IndexNo.Trim()
    if ($clean -notmatch '^\d+$') {
        throw "Invalid index_no value: '$IndexNo'"
    }

    return [int]$clean
}

function Get-ManifestRowsFromCsv {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ManifestPath
    )

    Test-FileExists -Path $ManifestPath

    $rows = @(Import-Csv -LiteralPath $ManifestPath)

    foreach ($row in $rows) {
        if ([string]::IsNullOrWhiteSpace($row.index_no)) {
            throw "manifest.csv contains a row with missing index_no."
        }
        if ([string]::IsNullOrWhiteSpace($row.title)) {
            throw "manifest.csv contains a row with missing title for index_no '$($row.index_no)'."
        }
        if ([string]::IsNullOrWhiteSpace($row.date_text)) {
            throw "manifest.csv contains a row with missing date_text for index_no '$($row.index_no)'."
        }
    }

    $sorted = @(
        $rows | Sort-Object @{ Expression = { Get-NumericIndexValue -IndexNo $_.index_no } }
    )

    return $sorted
}

function Get-ExpectedDocumentPath {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectPath,

        [Parameter(Mandatory = $true)]
        [pscustomobject]$Row
    )

    $fileName = Get-ProposedDocumentFilename -IndexNo $Row.index_no -Title $Row.title -DateText $Row.date_text
    return (Join-Path $ProjectPath $fileName)
}

function Get-TabPathForIndex {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectPath,

        [Parameter(Mandatory = $true)]
        [string]$IndexNo
    )

    return (Join-Path $ProjectPath ("tab{0}.pdf" -f $IndexNo))
}

function Get-UnmatchedTabObjects {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectPath,

        [Parameter(Mandatory = $true)]
        [array]$ManifestRows
    )

    $manifestIndexSet = @{}
    foreach ($row in $ManifestRows) {
        $manifestIndexSet[$row.index_no] = $true
    }

    $tabFiles = @(Get-ChildItem -LiteralPath $ProjectPath -Filter "tab*.pdf" -File)

    $results = @()

    foreach ($tabFile in $tabFiles) {
        if ($tabFile.Name -match '^tab(\d+)\.pdf$') {
            $indexNo = $matches[1]

            if (-not $manifestIndexSet.ContainsKey($indexNo)) {
                $docPath = Join-Path $ProjectPath ("{0} - unmatched.pdf" -f $indexNo)

                $results += [pscustomobject]@{
                    index_no = $indexNo
                    tab_path  = $tabFile.FullName
                    doc_path  = $docPath
                }
            }
        }
    }

    $sorted = @(
        $results | Sort-Object @{ Expression = { Get-NumericIndexValue -IndexNo $_.index_no } }
    )

    return $sorted
}

function Join-PdfFiles {
    param(
        [Parameter(Mandatory = $true)]
        [string[]]$InputFiles,

        [Parameter(Mandatory = $true)]
        [string]$OutputPdf
    )

    if ($InputFiles.Count -eq 0) {
        throw "No input PDFs were provided for merge."
    }

    foreach ($file in $InputFiles) {
        if (-not (Test-Path -LiteralPath $file)) {
            throw "Cannot merge missing PDF: $file"
        }
    }

    $args = @("--warning-exit-0", "--empty", "--pages")
    $args += $InputFiles
    $args += @("--", $OutputPdf)

    $output = & qpdf @args 2>&1

    if ($LASTEXITCODE -ne 0) {
        throw "Failed to merge PDFs into $OutputPdf. qpdf output: $output"
    }
}


function Invoke-Build {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectPath
    )

    if (-not (Test-Path -LiteralPath $ProjectPath)) {
        throw "Project path does not exist: $ProjectPath"
    }

    Test-ExternalTool -ToolName "qpdf"

    $manifestPath = Join-Path $ProjectPath "manifest.csv"
    $indexPdfPath = Join-Path $ProjectPath "index.pdf"
    $outputBinderPath = Join-Path $ProjectPath "binder.rebuilt.pdf"

    Test-FileExists -Path $manifestPath
    Test-FileExists -Path $indexPdfPath

    Write-Info "Reading manifest.csv"
    $manifestRows = @(Get-ManifestRowsFromCsv -ManifestPath $manifestPath)

    if ($manifestRows.Count -eq 0) {
        throw "manifest.csv contains no usable rows."
    }

    $mergeList = @()
    $mergeList += $indexPdfPath

    Write-Info "Adding matched tab and exhibit PDFs from manifest"

    foreach ($row in $manifestRows) {
        $tabPath = Get-TabPathForIndex -ProjectPath $ProjectPath -IndexNo $row.index_no
        $docPath = Get-ExpectedDocumentPath -ProjectPath $ProjectPath -Row $row

        if (-not (Test-Path -LiteralPath $tabPath)) {
            throw "Missing tab PDF for index_no '$($row.index_no)': $tabPath"
        }

        if (-not (Test-Path -LiteralPath $docPath)) {
            throw "Missing exhibit PDF for index_no '$($row.index_no)': $docPath"
        }

        $mergeList += $tabPath
        $mergeList += $docPath
    }

    $unmatchedTabs = @(Get-UnmatchedTabObjects -ProjectPath $ProjectPath -ManifestRows $manifestRows)

    if ($unmatchedTabs.Count -gt 0) {
        Write-WarnMsg "Found unmatched tab PDFs not represented in manifest.csv. They will be appended in numeric order."

        foreach ($item in $unmatchedTabs) {
            if (-not (Test-Path -LiteralPath $item.tab_path)) {
                throw "Missing unmatched tab PDF: $($item.tab_path)"
            }

            if (-not (Test-Path -LiteralPath $item.doc_path)) {
                throw "Missing unmatched exhibit PDF for tab $($item.index_no): $($item.doc_path)"
            }

            $mergeList += $item.tab_path
            $mergeList += $item.doc_path
        }
    }

    Write-Info "Merging rebuilt binder"
    Join-PdfFiles -InputFiles $mergeList -OutputPdf $outputBinderPath

    Write-Host ""
    Write-Host "Build complete."
    Write-Host "Rebuilt binder: $outputBinderPath"
    Write-Host ""
}












try {
    switch ($Command) {
        "analyze" {
            Invoke-Analyze -PdfPath $InputPath -WriteCsv:$WriteCsv
        }
        "deconstruct" {
            Invoke-Deconstruct -PdfPath $InputPath
        }
        "build" {
            Invoke-Build -ProjectPath $InputPath
        }
        default {
            throw "Unknown command: $Command"
        }
    }
}
catch {
    Write-ErrMsg $_.Exception.Message
    exit 1
}
