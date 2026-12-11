param(
    [string[]]$InputPath,
    [string]$WorkingFolder = $PSScriptRoot,
    [string]$OutputPath = 'Prelim Results - Extracted.xlsx'
)
$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $WorkingFolder
Add-Type -AssemblyName System.IO.Compression

function Open-ReadZip($Path) {
    $stream = [IO.File]::Open((Get-Item -LiteralPath $Path).FullName,'Open','Read','ReadWrite')
    try { [IO.Compression.ZipArchive]::new($stream) }
    catch { $stream.Dispose(); throw }
}
function Read-XmlPart($Zip,$Name) {
    $reader = [IO.StreamReader]::new($Zip.GetEntry($Name).Open())
    try { [xml]$reader.ReadToEnd() } finally { $reader.Dispose() }
}
function New-Result($Name,$Id,$Class,$Results) {
    if ([string]::IsNullOrWhiteSpace($Name) -and [string]::IsNullOrWhiteSpace($Id)) { return }
    $missing = @(
        if ([string]::IsNullOrWhiteSpace($Name)) { 'Name' }
        if ([string]::IsNullOrWhiteSpace($Id)) { 'Prison No. (student ID)' }
        if ([string]::IsNullOrWhiteSpace($Class)) { 'Class' }
        if (!$Results.Count) { 'Prelim results' }
    )
    if ($missing.Count) { throw "Skipped report. Missing fields: $($missing -join ', ')." }
    [pscustomobject]@{ Name = $Name.Trim(); Id = $Id.Trim().ToUpperInvariant()
        Class = $Class.Trim().ToUpperInvariant() -replace '^NA[I|L]$','NA1'
        Results = $Results -join "`n" }
}
function Format-Subject($Subject,$Marks,$Grade) {
    '{0} | Marks {1} | Grade {2}' -f $Subject.Trim(),$Marks.Trim(),$Grade.Trim()
}
function Read-WordReports($Path) {
    $zip = Open-ReadZip $Path
    try { $doc = Read-XmlPart $zip 'word/document.xml' } finally { $zip.Dispose() }
    $foundTable = $false
    $name = $id = $class = ''
    foreach ($table in $doc.document.body.tbl) {
        $results = @()
        $isResults = $false
        foreach ($row in $table.tr) {
            $cells = @($row.tc | ForEach-Object {
                ($_.SelectNodes(".//*[local-name()='t']") | ForEach-Object InnerText) -join ''
            })
            if (!$cells.Count) { continue }
            $label = $cells[0].Trim()
            if ($label -match '^(Name|Prison\s*No\.?|ID\s*(?:No\.?|Number)|Class)\s*:\s*(.*)$') {
                $value = ((@($Matches[2]) + @($cells | Select-Object -Skip 1)) -join ' ').Trim()
                switch -Regex ($Matches[1]) {
                    '^Name$' { $name = $value; $id = $class = '' }
                    '^Class$' { $class = $value }
                    default { $id = $value }
                }
            } elseif ($label -match '^Subject\s*:\s*$') {
                $isResults = $true
            } elseif ($isResults -and $label -and $cells.Count -ge 3) {
                $results += Format-Subject $label $cells[1] $cells[2]
            }
        }
        if ($isResults) {
            $foundTable = $true
            try { New-Result $name $id $class $results }
            catch { Write-Warning "$([IO.Path]::GetFileName($Path)): $_" }
        }
    }
    if (!$foundTable) { Write-Warning "$([IO.Path]::GetFileName($Path)): No prelim results table found." }
}
function Read-PdfReport($Page) {
    $lines = @($Page.Lines | ForEach-Object {
        $word = $_.Words | Select-Object -First 1
        [pscustomobject]@{ Text = $_.Text; X = $word.BoundingRect.X; Y = $word.BoundingRect.Y }
    })
    $fields = foreach ($pattern in '^Name\s*:', '^(?:Prison\s*No\.?|ID\s*(?:No\.?|Number))\s*:', '^Class\s*:') {
        $label = $lines | Where-Object Text -Match $pattern | Select-Object -First 1
        if (!$label) { throw 'A student detail label was unreadable.' }
        $value = ($label.Text -replace $pattern,'').Trim()
        if (!$value) {
            $value = ($lines | Where-Object { $_.X -gt $label.X + 100 -and [Math]::Abs($_.Y - $label.Y) -lt 23 } |
                Sort-Object X | ForEach-Object Text) -join ' '
        }
        $value
    }

    $subject = $lines | Where-Object Text -Match '^Subject\s*[:.]?$' | Select-Object -First 1
    $marks = $lines | Where-Object Text -Match '^Marks\s*[:.]?$' | Select-Object -First 1
    $grade = $lines | Where-Object Text -Match '^Grade\s*[:.]?$' | Select-Object -First 1
    $end = $lines | Where-Object Text -Match 'Participation in Enrichment' | Select-Object -First 1
    if (!$subject -or !$marks -or !$grade -or !$end) { throw 'The prelim table headings were unreadable.' }
    $startY = $subject.Y + 25
    $endY = $end.Y - 22
    $markBoundary = ($subject.X + $marks.X) / 2
    $gradeBoundary = ($marks.X + $grade.X) / 2
    $table = @($lines | Where-Object { $_.Y -gt $startY -and $_.Y -lt $endY })
    $subjects = @($table | Where-Object { $_.X -ge $subject.X - 35 -and $_.X -lt $markBoundary -and $_.Text -match '\p{L}' } | Sort-Object Y)
    $markValues = @($table | Where-Object { $_.X -ge $markBoundary -and $_.X -lt $gradeBoundary })
    $gradeValues = @($table | Where-Object { $_.X -ge $gradeBoundary })
    $results = foreach ($entry in $subjects) {
        $m = ($markValues | Where-Object { [Math]::Abs($_.Y - $entry.Y) -lt 22 } | Sort-Object X | ForEach-Object Text) -join ' '
        $g = ($gradeValues | Where-Object { [Math]::Abs($_.Y - $entry.Y) -lt 22 } | Sort-Object X | ForEach-Object Text) -join ' '
        if (!$m -or !$g) { Write-Warning "Page $($Page.Number), $($entry.Text): check marks or grade." }
        Format-Subject $entry.Text $m $g
    }
    New-Result $fields[0] ($fields[1] -replace '\s','') $fields[2] @($results)
}
function Add-Cell($Row,$Address,$Value,$Style,[switch]$Number) {
    $cell = $sheet.CreateElement('c',$ns)
    $cell.SetAttribute('r',$Address)
    $cell.SetAttribute('s',[string]$Style)
    if ($Number) {
        $node = $sheet.CreateElement('v',$ns)
        $node.InnerText = $Value
        [void]$cell.AppendChild($node)
    } else {
        $cell.SetAttribute('t','inlineStr')
        $container = $sheet.CreateElement('is',$ns)
        $node = $sheet.CreateElement('t',$ns)
        $node.InnerText = $Value
        [void]$container.AppendChild($node)
        [void]$cell.AppendChild($container)
    }
    [void]$Row.AppendChild($cell)
}
function Write-Workbook($Path,$Records) {
    $data = $sheet.worksheet.sheetData
    foreach ($row in @($data.row | Select-Object -Skip 1)) { [void]$data.RemoveChild($row) }
    $formats = $styles.styleSheet.cellXfs
    $wrappedStyle = $formats.ChildNodes.Count
    $format = $formats.ChildNodes[3].CloneNode($true)
    $alignment = $format.SelectSingleNode("./*[local-name()='alignment']")
    if (!$alignment) { $alignment = $format.AppendChild($styles.CreateElement('alignment',$ns)) }
    $alignment.SetAttribute('wrapText','1')
    $alignment.SetAttribute('vertical','top')
    $format.SetAttribute('applyAlignment','1')
    [void]$formats.AppendChild($format)
    $formats.SetAttribute('count',[string]$formats.ChildNodes.Count)
    $i = 1
    foreach ($record in $Records) {
        $i++
        $row = $sheet.CreateElement('row',$ns)
        $row.SetAttribute('r',[string]$i)
        $row.SetAttribute('ht',[string]([Math]::Min(409,15 * (($record.Results -split "`n").Count + 1))))
        $row.SetAttribute('customHeight','1')
        Add-Cell $row "A$i" ($i - 1) 3 -Number
        Add-Cell $row "B$i" $record.Id 3
        Add-Cell $row "C$i" $record.Name 3
        Add-Cell $row "D$i" $record.Class 3
        Add-Cell $row "E$i" $record.Results $wrappedStyle
        [void]$data.AppendChild($row)
    }
    $sheet.worksheet.dimension.SetAttribute('ref',"A1:E$i")
    $sheet.worksheet.cols.col | Where-Object { [int]$_.min -le 5 -and [int]$_.max -ge 5 } |
        ForEach-Object { $_.SetAttribute('width','62') }
    $partial = Join-Path ([IO.Path]::GetDirectoryName($Path)) ('.extract-' + [guid]::NewGuid() + '.xlsx')
    try {
        Copy-Item -LiteralPath $template -Destination $partial
        $stream = [IO.File]::Open($partial,'Open','ReadWrite','None')
        try {
            $archive = [IO.Compression.ZipArchive]::new($stream,'Update')
            try {
                foreach ($part in @('xl/worksheets/sheet1.xml','xl/styles.xml','xl/sharedStrings.xml')) {
                    $archive.GetEntry($part).Delete()
                    $entry = $archive.CreateEntry($part)
                    $target = $entry.Open()
                    try {
                        switch ($part) {
                            'xl/styles.xml' { $styles.Save($target) }
                            'xl/sharedStrings.xml' { $strings.Save($target) }
                            default { $sheet.Save($target) }
                        }
                    } finally { $target.Dispose() }
                }
            } finally { $archive.Dispose() }
        } finally { $stream.Dispose() }
        [IO.File]::Move($partial,$Path)
    } finally {
        if ([IO.File]::Exists($partial)) { [IO.File]::Delete($partial) }
    }
}

$templateFile = Get-Item -LiteralPath 'Prelim Results.xlsx', 'Sample\Prelim Results.xlsx' -ErrorAction SilentlyContinue |
    Select-Object -First 1
if (!$templateFile) {
    throw "Cannot find Prelim Results.xlsx in '$WorkingFolder' or its Sample folder."
}
$template = $templateFile.FullName
$output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
if ($output -eq $template) { throw 'Choose a different output path to preserve the Excel template.' }
if ([IO.Path]::GetExtension($output) -ne '.xlsx') { throw 'Output path must end in .xlsx.' }
$zip = Open-ReadZip $template
try {
    $sheet = Read-XmlPart $zip 'xl/worksheets/sheet1.xml'
    $styles = Read-XmlPart $zip 'xl/styles.xml'
    $strings = Read-XmlPart $zip 'xl/sharedStrings.xml'
} finally { $zip.Dispose() }
$ns = $sheet.DocumentElement.NamespaceURI
$roster = @{}
foreach ($row in ($sheet.worksheet.sheetData.row | Select-Object -Skip 1)) {
    $idCell = $row.c | Where-Object { $_.r -match '^B\d+$' }
    $nameCell = $row.c | Where-Object { $_.r -match '^C\d+$' }
    if ($idCell.t -eq 's' -and $nameCell.t -eq 's') {
        $roster[$strings.sst.si[[int]$idCell.v].InnerText] = $strings.sst.si[[int]$nameCell.v].InnerText
    }
}
# Retain just the five template header strings. Output rows use inline strings.
while ($strings.sst.si.Count -gt 5) { [void]$strings.sst.RemoveChild($strings.sst.si[-1]) }
$strings.sst.SetAttribute('count','5')
$strings.sst.SetAttribute('uniqueCount','5')

if (!$InputPath) {
    $InputPath = @(Get-ChildItem -File | Where-Object { $_.Extension -in '.docx','.pdf' -and $_.Name -notlike '~$*' } |
        Sort-Object Name | ForEach-Object FullName)
}
$records = [ordered]@{}
foreach ($inputFile in $InputPath) {
    try {
        $file = Get-Item -LiteralPath $inputFile
        switch ($file.Extension) {
            '.docx' { $extracted = @(Read-WordReports $file.FullName) }
            '.pdf' {
                if (!(Get-Command Read-PdfPages -ErrorAction SilentlyContinue)) { . (Join-Path $PSScriptRoot 'PdfOcr.ps1') }
                $extracted = @(Read-PdfPages $file.FullName | ForEach-Object {
                    $page = $_; try { Read-PdfReport $page }
                    catch {
                        Write-Warning "$($file.Name), page $($page.Number): $_"
                    }
                })
            }
            default { throw 'Choose a DOCX or PDF report.' }
        }
        foreach ($record in $extracted) {
            if ($roster.ContainsKey($record.Id)) {
                $record.Name = $roster[$record.Id]
            } else {
                $matchingIds = @($roster.Keys | Where-Object {
                    ($roster[$_] -replace '[^\p{L}]','') -eq ($record.Name -replace '[^\p{L}]','')
                })
                if ($matchingIds.Count -eq 1) { $record.Id = $matchingIds[0]; $record.Name = $roster[$record.Id] }
            }
            if ($record.Id -notmatch '^[A-Z0-9]+$') { Write-Warning "$($file.Name): review an ID containing unexpected characters." }
            if ($records.Contains($record.Id)) { Write-Warning "$($file.Name): duplicate ID. Kept the first report."; continue }
            $records.Add($record.Id,$record)
        }
    } catch { Write-Warning "$inputFile : $_" }
}
if (!$records.Count) { throw 'No complete student results were found. No workbook was written.' }
if ([IO.File]::Exists($output)) {
    $parent = [IO.Path]::GetDirectoryName($output)
    $stem = [IO.Path]::GetFileNameWithoutExtension($output)
    $suffix = 2
    do {
        $output = Join-Path $parent "$stem ($suffix).xlsx"
        $suffix++
    } while ([IO.File]::Exists($output))
}
Write-Workbook $output @($records.Values)
Write-Host "Wrote $($records.Count) student record(s) to $output"
