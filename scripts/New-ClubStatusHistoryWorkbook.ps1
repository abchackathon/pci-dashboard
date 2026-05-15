[CmdletBinding()]
param(
    [string]$DataDirectory,
    [string]$OutputPath,
    [int]$DaysToInclude = 5
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$scriptRoot = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($scriptRoot)) {
    $scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
}
if ([string]::IsNullOrWhiteSpace($scriptRoot)) {
    $scriptRoot = Join-Path (Get-Location).Path 'scripts'
}

if ([string]::IsNullOrWhiteSpace($DataDirectory)) {
    $DataDirectory = Join-Path $scriptRoot '..\Merchant Status'
}

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $scriptRoot '..\5-day club status history.xlsx'
}

if ($DaysToInclude -lt 1) {
    throw 'DaysToInclude must be 1 or greater.'
}

$statusBits = @(
    [pscustomobject]@{ Code = 1; Label = 'SAQ Not Compliant'; Meaning = 'SAQ compliance status is NOTCOMPLIANT.' },
    [pscustomobject]@{ Code = 2; Label = 'SAQ Partially Compliant'; Meaning = 'SAQ compliance status is PARTIALLY_COMPLIANT.' },
    [pscustomobject]@{ Code = 4; Label = 'Scan Not Compliant'; Meaning = 'Scan is required and scan compliance status is not COMPLIANT.' },
    [pscustomobject]@{ Code = 8; Label = 'Validation Expired'; Meaning = 'Validation status is VALIDATIONEXPIRED.' },
    [pscustomobject]@{ Code = 16; Label = 'Never Validated'; Meaning = 'Validation status is NEVERVALIDATED.' }
)

function Get-SnapshotDate {
    param([string]$FileName)

    if ($FileName -match '(\d{4}-\d{2}-\d{2})T') {
        return $Matches[1]
    }

    throw "Could not determine snapshot date from file name: $FileName"
}

function ConvertTo-Bool {
    param([AllowNull()][string]$Value)

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return $false
    }

    return $Value.Trim().ToLowerInvariant() -eq 'true'
}

function Get-ClubStatusCode {
    param($Row)

    $code = 0
    $validationStatus = ([string]$Row.validationStatus).Trim().ToUpperInvariant()
    $saqComplianceStatus = ([string]$Row.saqComplianceStatus).Trim().ToUpperInvariant()
    $scanRequired = ConvertTo-Bool $Row.scanRequired
    $scanComplianceStatus = ([string]$Row.scanComplianceStatus).Trim().ToUpperInvariant()

    if ($saqComplianceStatus -eq 'NOTCOMPLIANT') {
        $code += 1
    }
    elseif ($saqComplianceStatus -eq 'PARTIALLY_COMPLIANT') {
        $code += 2
    }

    if ($scanRequired -and $scanComplianceStatus -ne 'COMPLIANT') {
        $code += 4
    }

    if ($validationStatus -eq 'VALIDATIONEXPIRED') {
        $code += 8
    }
    elseif ($validationStatus -eq 'NEVERVALIDATED') {
        $code += 16
    }

    return $code
}

function Get-CodeMeaning {
    param([int]$Code)

    if ($Code -eq 0) {
        return 'Compliant'
    }

    $labels = foreach ($bit in $statusBits) {
        if (($Code -band $bit.Code) -ne 0) {
            $bit.Label
        }
    }

    return "Non-compliant: $($labels -join '; ')"
}

function ConvertTo-XmlText {
    param([AllowNull()]$Value)

    if ($null -eq $Value) {
        return ''
    }

    return [System.Security.SecurityElement]::Escape([string]$Value)
}

function Test-NumericCell {
    param([AllowNull()]$Value)

    return $Value -is [byte] -or
        $Value -is [int16] -or
        $Value -is [int32] -or
        $Value -is [int64] -or
        $Value -is [single] -or
        $Value -is [double] -or
        $Value -is [decimal]
}

function Write-XlsxRow {
    param(
        [System.IO.StreamWriter]$Writer,
        [int]$RowNumber,
        [object[]]$Values
    )

    $Writer.Write("<row r=`"$RowNumber`">")
    foreach ($value in $Values) {
        if ($null -eq $value -or [string]::IsNullOrWhiteSpace([string]$value)) {
            $Writer.Write('<c/>')
        }
        elseif (Test-NumericCell $value) {
            $numeric = [Convert]::ToString($value, [Globalization.CultureInfo]::InvariantCulture)
            $Writer.Write("<c><v>$numeric</v></c>")
        }
        else {
            $text = ConvertTo-XmlText $value
            $Writer.Write("<c t=`"inlineStr`"><is><t>$text</t></is></c>")
        }
    }
    $Writer.WriteLine('</row>')
}

function Write-XlsxSheet {
    param(
        [string]$Path,
        [object[]]$Headers,
        [scriptblock]$Rows
    )

    $writer = [System.IO.StreamWriter]::new($Path, $false, [System.Text.UTF8Encoding]::new($false))
    try {
        $writer.WriteLine('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
        $writer.WriteLine('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
        $writer.WriteLine('<sheetViews><sheetView workbookViewId="0"/></sheetViews>')
        $writer.WriteLine('<sheetData>')

        $rowNumber = 1
        Write-XlsxRow -Writer $writer -RowNumber $rowNumber -Values $Headers

        foreach ($row in (& $Rows)) {
            $rowNumber += 1
            Write-XlsxRow -Writer $writer -RowNumber $rowNumber -Values ([object[]]$row)
        }

        $writer.WriteLine('</sheetData>')
        $writer.WriteLine('</worksheet>')
    }
    finally {
        $writer.Dispose()
    }
}

function Write-TextFile {
    param([string]$Path, [string]$Content)

    [System.IO.File]::WriteAllText($Path, $Content, [System.Text.UTF8Encoding]::new($false))
}

$allCsvFileEntries = @(Get-ChildItem -Path $DataDirectory -Filter '*.csv' | ForEach-Object {
    $snapshotDate = Get-SnapshotDate $_.Name
    [pscustomobject]@{
        File = $_
        DateText = $snapshotDate
        Date = [datetime]::ParseExact($snapshotDate, 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)
    }
} | Sort-Object Date, @{ Expression = { $_.File.Name } })

if ($allCsvFileEntries.Count -eq 0) {
    throw "No CSV files were found in $DataDirectory"
}

$selectedEntries = @($allCsvFileEntries | Select-Object -Last $DaysToInclude)
$historyByDate = [ordered]@{}
$clubKeys = @{}
$clubDelegates = @{}
$clubProgramStatuses = @{}

foreach ($entry in $selectedEntries) {
    $codesByClub = @{}

    Import-Csv -Path $entry.File.FullName | ForEach-Object {
        $mid = ([string]$_.mid).Trim()
        if ([string]::IsNullOrWhiteSpace($mid)) {
            return
        }

        $programStatus = ([string]$_.programStatus).Trim().ToUpperInvariant()
        $aocDelegate = ([string]$_.aocDelegate).Trim()
        $code = Get-ClubStatusCode $_

        if (-not $codesByClub.ContainsKey($mid)) {
            $codesByClub[$mid] = [pscustomobject]@{
                ProgramStatus = $programStatus
                Code = $code
                AocDelegate = $aocDelegate
            }
        }
        else {
            $existing = $codesByClub[$mid]
            if ($existing.ProgramStatus -ne 'OPEN' -and $programStatus -eq 'OPEN') {
                $codesByClub[$mid] = [pscustomobject]@{
                    ProgramStatus = $programStatus
                    Code = $code
                    AocDelegate = $aocDelegate
                }
            }
        }

        $clubKeys[$mid] = $true
        $selectedDelegate = $codesByClub[$mid].AocDelegate
        if (-not [string]::IsNullOrWhiteSpace($selectedDelegate) -or -not $clubDelegates.ContainsKey($mid)) {
            $clubDelegates[$mid] = $selectedDelegate
        }
        $selectedProgramStatus = $codesByClub[$mid].ProgramStatus
        if (-not [string]::IsNullOrWhiteSpace($selectedProgramStatus) -or -not $clubProgramStatuses.ContainsKey($mid)) {
            $clubProgramStatuses[$mid] = $selectedProgramStatus
        }
    }

    $historyByDate[$entry.DateText] = $codesByClub
}

$clubs = @($clubKeys.Keys | Sort-Object)
$dateList = @($historyByDate.Keys)

$outputDirectory = Split-Path -Parent $OutputPath
if ([string]::IsNullOrWhiteSpace($outputDirectory)) {
    $outputDirectory = (Get-Location).Path
}
elseif (-not (Test-Path $outputDirectory)) {
    New-Item -ItemType Directory -Path $outputDirectory | Out-Null
}

$outputFullPath = Join-Path (Resolve-Path $outputDirectory).Path (Split-Path -Leaf $OutputPath)
$buildDirectory = Join-Path ([System.IO.Path]::GetTempPath()) "club-history-xlsx-$([guid]::NewGuid().ToString('N'))"
$worksheetDirectory = Join-Path $buildDirectory 'xl\worksheets'
$relationshipDirectory = Join-Path $buildDirectory '_rels'
$workbookRelationshipDirectory = Join-Path $buildDirectory 'xl\_rels'

New-Item -ItemType Directory -Path $worksheetDirectory -Force | Out-Null
New-Item -ItemType Directory -Path $relationshipDirectory -Force | Out-Null
New-Item -ItemType Directory -Path $workbookRelationshipDirectory -Force | Out-Null

$sheets = @(
    [pscustomobject]@{ Name = 'History'; File = 'sheet1.xml'; Headers = @('MID', 'AOC Delegate', 'Club Status') + $dateList; Rows = {
        foreach ($club in $clubs) {
            $row = [System.Collections.Generic.List[object]]::new()
            $row.Add($club)
            if ($clubDelegates.ContainsKey($club)) {
                $row.Add($clubDelegates[$club])
            }
            else {
                $row.Add('')
            }
            if ($clubProgramStatuses.ContainsKey($club)) {
                if ($clubProgramStatuses[$club] -eq 'OPEN') {
                    $row.Add('Open')
                }
                else {
                    $row.Add('Closed')
                }
            }
            else {
                $row.Add('')
            }
            foreach ($date in $dateList) {
                $codesByClub = $historyByDate[$date]
                if ($codesByClub.ContainsKey($club)) {
                    $row.Add([int]$codesByClub[$club].Code)
                }
                else {
                    $row.Add('')
                }
            }
            ,$row.ToArray()
        }
    } }
    [pscustomobject]@{ Name = 'Legend'; File = 'sheet2.xml'; Headers = @('Code', 'Status', 'Meaning'); Rows = {
        ,([object[]]@(0, 'Compliant', 'Club is compliant for the dashboard rule.'))
        foreach ($bit in $statusBits) {
            ,([object[]]@($bit.Code, 'Non-compliant reason bit', $bit.Meaning))
        }
        ,([object[]]@('', 'How to decode combinations', 'Non-zero codes are additive. Example: 13 = 1 + 4 + 8 = SAQ Not Compliant, Scan Not Compliant, and Validation Expired.'))
    } }
    [pscustomobject]@{ Name = 'Code Decoder'; File = 'sheet3.xml'; Headers = @('Code', 'Compliance Status', 'Blockers'); Rows = {
        for ($code = 0; $code -lt 32; $code += 1) {
            ,([object[]]@($code, $(if ($code -eq 0) { 'Compliant' } else { 'Non-compliant' }), (Get-CodeMeaning $code)))
        }
    } }
    [pscustomobject]@{ Name = 'Metadata'; File = 'sheet4.xml'; Headers = @('Field', 'Value'); Rows = {
        ,([object[]]@('Purpose', 'Five-day club status history with one MID per row, AOC delegate in column B, club status in column C, and snapshot dates in columns.'))
        ,([object[]]@('Source folder', (Resolve-Path $DataDirectory).Path))
        ,([object[]]@('Snapshots used', $selectedEntries.Count))
        ,([object[]]@('First date', $dateList[0]))
        ,([object[]]@('Last date', $dateList[$dateList.Count - 1]))
        ,([object[]]@('Club rows', $clubs.Count))
        ,([object[]]@('Compliance rule', 'Code 0 means no blocker bits are present. Non-zero codes identify non-compliance reason bits.'))
        ,([object[]]@('Duplicate MID handling', 'If a MID appears more than once in a snapshot, an OPEN programStatus row is preferred.'))
    } }
)

try {
    for ($i = 0; $i -lt $sheets.Count; $i += 1) {
        $sheet = $sheets[$i]
        $sheetPath = Join-Path $worksheetDirectory $sheet.File
        Write-XlsxSheet -Path $sheetPath -Headers $sheet.Headers -Rows $sheet.Rows
    }

    $contentTypeOverrides = ($sheets | ForEach-Object {
        "<Override PartName=`"/xl/worksheets/$($_.File)`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml`"/>"
    }) -join ''
    Write-TextFile -Path (Join-Path $buildDirectory '[Content_Types].xml') -Content "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><Types xmlns=`"http://schemas.openxmlformats.org/package/2006/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/><Override PartName=`"/xl/workbook.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml`"/>$contentTypeOverrides</Types>"
    Write-TextFile -Path (Join-Path $relationshipDirectory '.rels') -Content '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'

    $workbookSheets = [System.Text.StringBuilder]::new()
    $workbookRels = [System.Text.StringBuilder]::new()
    for ($i = 0; $i -lt $sheets.Count; $i += 1) {
        $sheetId = $i + 1
        $name = ConvertTo-XmlText $sheets[$i].Name
        [void]$workbookSheets.Append("<sheet name=`"$name`" sheetId=`"$sheetId`" r:id=`"rId$sheetId`"/>")
        [void]$workbookRels.Append("<Relationship Id=`"rId$sheetId`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`" Target=`"worksheets/$($sheets[$i].File)`"/>")
    }

    Write-TextFile -Path (Join-Path $buildDirectory 'xl\workbook.xml') -Content "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><workbook xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`"><sheets>$workbookSheets</sheets></workbook>"
    Write-TextFile -Path (Join-Path $workbookRelationshipDirectory 'workbook.xml.rels') -Content "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?><Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`">$workbookRels</Relationships>"

    if (Test-Path $outputFullPath) {
        Remove-Item -LiteralPath $outputFullPath -Force
    }

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [System.IO.Compression.ZipFile]::CreateFromDirectory($buildDirectory, $outputFullPath)
}
finally {
    if (Test-Path $buildDirectory) {
        Remove-Item -LiteralPath $buildDirectory -Recurse -Force
    }
}

Write-Host "Generated $outputFullPath"
Write-Host "Dates: $($dateList -join ', ')"
Write-Host "Club rows: $($clubs.Count)"
