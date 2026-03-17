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

function Invoke-Build {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProjectPath
    )

    throw "Build mode is not implemented yet."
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
