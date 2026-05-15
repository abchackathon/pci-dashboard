[CmdletBinding()]
param(
    [string]$DataJsPath,
    [string]$OutputPath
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

if ([string]::IsNullOrWhiteSpace($DataJsPath)) {
    $DataJsPath = Join-Path $scriptRoot '..\dashboard-data.js'
}

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $scriptRoot '..\PCI-Dashboard-GPT-Reference.xlsx'
}

$blockerLabels = @(
    'SAQ Not Compliant',
    'SAQ Partially Compliant',
    'Scan Not Compliant',
    'Validation Expired',
    'Never Validated'
)

function ConvertTo-Percent {
    param([int]$Compliant, [int]$Total)

    if ($Total -le 0) {
        return 0
    }

    return [math]::Round(($Compliant / $Total) * 100, 2)
}

function Get-MidCompliance {
    param($Mid)

    return [bool]$Mid.overallCompliance -and
        $Mid.validationStatus -eq 'VALIDATED' -and
        $Mid.saqComplianceStatus -eq 'COMPLIANT' -and
        ((-not [bool]$Mid.scanRequired) -or $Mid.scanComplianceStatus -eq 'COMPLIANT')
}

function Get-MidBlockers {
    param($Mid)

    $blockers = [System.Collections.Generic.List[string]]::new()

    if ($Mid.validationStatus -eq 'VALIDATIONEXPIRED') {
        $blockers.Add('Validation Expired')
    }
    elseif ($Mid.validationStatus -eq 'NEVERVALIDATED') {
        $blockers.Add('Never Validated')
    }

    if ($Mid.saqComplianceStatus -eq 'NOTCOMPLIANT') {
        $blockers.Add('SAQ Not Compliant')
    }
    elseif ($Mid.saqComplianceStatus -eq 'PARTIALLY_COMPLIANT') {
        $blockers.Add('SAQ Partially Compliant')
    }

    if ([bool]$Mid.scanRequired -and $Mid.scanComplianceStatus -ne 'COMPLIANT') {
        $blockers.Add('Scan Not Compliant')
    }

    return $blockers.ToArray()
}

function Get-GroupStatus {
    param([int]$Compliant, [int]$Total)

    if ($Total -gt 0 -and $Compliant -eq $Total) {
        return 'Fully compliant'
    }

    if ($Compliant -gt 0) {
        return 'Partially compliant'
    }

    return 'Not compliant'
}

function Format-ContactSummary {
    param([hashtable]$Contacts)

    $contactList = @($Contacts.Keys | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | Sort-Object)
    if ($contactList.Count -eq 0) {
        return 'No contact listed'
    }

    if ($contactList.Count -le 2) {
        return ($contactList -join ', ')
    }

    return "$($contactList[0]), $($contactList[1]) + $($contactList.Count - 2) more"
}

function New-GroupAccumulator {
    $blockers = @{}
    foreach ($label in $blockerLabels) {
        $blockers[$label] = 0
    }

    return [pscustomobject]@{
        Delegate = ''
        RepresentativeAccount = ''
        Total = 0
        Compliant = 0
        Contacts = @{}
        Blockers = $blockers
    }
}

function Get-GroupRows {
    param(
        [string]$Scope,
        [object[]]$Mids
    )

    $groups = @{}

    foreach ($mid in $Mids) {
        $delegate = [string]$mid.delegate
        if ([string]::IsNullOrWhiteSpace($delegate)) {
            $delegate = 'Unassigned'
        }

        if (-not $groups.ContainsKey($delegate)) {
            $groups[$delegate] = New-GroupAccumulator
            $groups[$delegate].Delegate = $delegate
        }

        $group = $groups[$delegate]
        $group.Total += 1

        $midCompliant = Get-MidCompliance $mid
        if ($midCompliant) {
            $group.Compliant += 1
        }
        else {
            foreach ($blocker in (Get-MidBlockers $mid)) {
                $group.Blockers[$blocker] += 1
            }
        }

        if ([string]::IsNullOrWhiteSpace($group.RepresentativeAccount) -or $mid.mid -eq $delegate) {
            $group.RepresentativeAccount = [string]($mid.accountName)
            if ([string]::IsNullOrWhiteSpace($group.RepresentativeAccount)) {
                $group.RepresentativeAccount = [string]($mid.tradingAsName)
            }
        }

        if (-not [string]::IsNullOrWhiteSpace([string]$mid.contact)) {
            $group.Contacts[[string]$mid.contact] = $true
        }
    }

    foreach ($group in ($groups.Values | Sort-Object @{ Expression = { ConvertTo-Percent $_.Compliant $_.Total } }, @{ Expression = { $_.Delegate } })) {
        $nonCompliant = $group.Total - $group.Compliant
        $topBlockers = @(@(
            foreach ($label in $blockerLabels) {
                if ($group.Blockers[$label] -gt 0) {
                    [pscustomobject]@{ Label = $label; Count = $group.Blockers[$label] }
                }
            }
        ) | Sort-Object @{ Expression = { $_.Count }; Descending = $true }, @{ Expression = { $_.Label } })

        $topBlockerText = if ($topBlockers.Count -gt 0) {
            (($topBlockers | ForEach-Object { "$($_.Label) ($($_.Count))" }) -join '; ')
        }
        else {
            'No listed blockers'
        }

        ,([object[]]@(
            $Scope,
            $group.Delegate,
            $group.RepresentativeAccount,
            (Get-GroupStatus $group.Compliant $group.Total),
            $group.Total,
            $group.Compliant,
            $nonCompliant,
            (ConvertTo-Percent $group.Compliant $group.Total),
            (Format-ContactSummary $group.Contacts),
            $topBlockerText,
            $group.Blockers['SAQ Not Compliant'],
            $group.Blockers['SAQ Partially Compliant'],
            $group.Blockers['Scan Not Compliant'],
            $group.Blockers['Validation Expired'],
            $group.Blockers['Never Validated']
        ))
    }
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

$dataJsFullPath = (Resolve-Path $DataJsPath).Path
$rawData = [System.IO.File]::ReadAllText($dataJsFullPath)
$json = $rawData -replace '^\s*window\.COMPLIANCE_DATA\s*=\s*', ''
$json = $json -replace ';\s*$', ''
$data = $json | ConvertFrom-Json

$latestMids = @($data.latestMids)
$openMids = @($latestMids | Where-Object { $_.programStatus -eq 'OPEN' })
$latestCurrent = $data.snapshots[$data.snapshots.Count - 1].current
$latestAll = $data.snapshots[$data.snapshots.Count - 1].all

$outputDirectory = Split-Path -Parent $OutputPath
if ([string]::IsNullOrWhiteSpace($outputDirectory)) {
    $outputDirectory = (Get-Location).Path
}
elseif (-not (Test-Path $outputDirectory)) {
    New-Item -ItemType Directory -Path $outputDirectory | Out-Null
}

$outputFullPath = Join-Path (Resolve-Path $outputDirectory).Path (Split-Path -Leaf $OutputPath)
$buildDirectory = Join-Path (Resolve-Path $outputDirectory).Path ".xlsx-build-$([guid]::NewGuid().ToString('N'))"
$worksheetDirectory = Join-Path $buildDirectory 'xl\worksheets'
$relationshipDirectory = Join-Path $buildDirectory '_rels'
$workbookRelationshipDirectory = Join-Path $buildDirectory 'xl\_rels'

New-Item -ItemType Directory -Path $worksheetDirectory -Force | Out-Null
New-Item -ItemType Directory -Path $relationshipDirectory -Force | Out-Null
New-Item -ItemType Directory -Path $workbookRelationshipDirectory -Force | Out-Null

$sheets = @(
    [pscustomobject]@{ Name = 'README'; File = 'sheet1.xml'; Headers = @('Field', 'Value'); Rows = {
        ,([object[]]@('Purpose', 'Reference workbook for a custom GPT to answer questions about the PCI Compliance Dashboard.'))
        ,([object[]]@('Dashboard data source', $data.source.folder))
        ,([object[]]@('Latest source file', $data.source.latestFile))
        ,([object[]]@('Snapshots used', $data.source.fileCount))
        ,([object[]]@('Available snapshots in folder', $data.source.availableFileCount))
        ,([object[]]@('Date window', "$($data.source.firstDate) through $($data.source.lastDate)"))
        ,([object[]]@('Window days', $data.source.windowDays))
        ,([object[]]@('Default dashboard scope', 'Open MIDs only. AOC applicable is not used as a filter.'))
        ,([object[]]@('MID compliance rule', 'overallCompliance=true; validationStatus=VALIDATED; saqComplianceStatus=COMPLIANT; and scanComplianceStatus=COMPLIANT only when scanRequired=true.'))
        ,([object[]]@('Possible blocker badges', ($blockerLabels -join '; ')))
        ,([object[]]@('Contact rule', 'Use pciContactName. If blank, use emailAddress.'))
    } }
    [pscustomobject]@{ Name = 'Summary'; File = 'sheet2.xml'; Headers = @('Scope', 'MIDs', 'Compliant MIDs', 'Non-compliant MIDs', 'AOC Groups', 'Fully Compliant Groups', 'Partially Compliant Groups', 'Not Compliant Groups', 'MID Compliance Rate'); Rows = {
        ,([object[]]@('Open MIDs', $latestCurrent.mids, $latestCurrent.compliant, $latestCurrent.nonCompliant, $latestCurrent.groups, $latestCurrent.fullyCompliantGroups, $latestCurrent.partiallyCompliantGroups, $latestCurrent.nonCompliantGroups, $latestCurrent.complianceRate))
        ,([object[]]@('All MIDs in export', $latestAll.mids, $latestAll.compliant, $latestAll.nonCompliant, $latestAll.groups, $latestAll.fullyCompliantGroups, $latestAll.partiallyCompliantGroups, $latestAll.nonCompliantGroups, $latestAll.complianceRate))
    } }
    [pscustomobject]@{ Name = 'AOC_Groups'; File = 'sheet3.xml'; Headers = @('Scope', 'AOC Delegate', 'Representative Account', 'Group Status', 'Total MIDs', 'Compliant MIDs', 'Non-compliant MIDs', 'Compliance Rate', 'Contact', 'Top Blockers', 'SAQ Not Compliant', 'SAQ Partially Compliant', 'Scan Not Compliant', 'Validation Expired', 'Never Validated'); Rows = {
        foreach ($row in (Get-GroupRows -Scope 'Open MIDs' -Mids $openMids)) { ,$row }
        foreach ($row in (Get-GroupRows -Scope 'All MIDs in export' -Mids $latestMids)) { ,$row }
    } }
    [pscustomobject]@{ Name = 'MIDs_Latest'; File = 'sheet4.xml'; Headers = @('MID', 'AOC Delegate', 'Account Name', 'Trading As Name', 'Program Status', 'Included In Open Scope', 'Compliant', 'Overall Compliance', 'Validation Status', 'SAQ Compliance Status', 'Scan Required', 'Scan Compliance Status', 'Contact', 'PCI Contact Name', 'Email Address', 'Blockers'); Rows = {
        foreach ($mid in $latestMids) {
            $blockers = Get-MidBlockers $mid
            ,([object[]]@(
                $mid.mid,
                $mid.delegate,
                $mid.accountName,
                $mid.tradingAsName,
                $mid.programStatus,
                ($mid.programStatus -eq 'OPEN'),
                (Get-MidCompliance $mid),
                $mid.overallCompliance,
                $mid.validationStatus,
                $mid.saqComplianceStatus,
                $mid.scanRequired,
                $mid.scanComplianceStatus,
                $mid.contact,
                $mid.pciContactName,
                $mid.emailAddress,
                ($blockers -join '; ')
            ))
        }
    } }
    [pscustomobject]@{ Name = 'Trend_Summary'; File = 'sheet5.xml'; Headers = @('Date', 'Scope', 'MIDs', 'Compliant MIDs', 'Non-compliant MIDs', 'AOC Groups', 'Fully Compliant Groups', 'Partially Compliant Groups', 'Not Compliant Groups', 'MID Compliance Rate'); Rows = {
        foreach ($snapshot in $data.snapshots) {
            foreach ($scopeInfo in @(
                [pscustomobject]@{ Label = 'Open MIDs'; Key = 'current' },
                [pscustomobject]@{ Label = 'All MIDs in export'; Key = 'all' }
            )) {
                $metric = $snapshot.PSObject.Properties[$scopeInfo.Key].Value
                ,([object[]]@($snapshot.date, $scopeInfo.Label, $metric.mids, $metric.compliant, $metric.nonCompliant, $metric.groups, $metric.fullyCompliantGroups, $metric.partiallyCompliantGroups, $metric.nonCompliantGroups, $metric.complianceRate))
            }
        }
    } }
    [pscustomobject]@{ Name = 'Group_Trends_Open'; File = 'sheet6.xml'; Headers = @('Date', 'AOC Delegate', 'Total MIDs', 'Compliant MIDs', 'Non-compliant MIDs', 'Compliance Rate'); Rows = {
        foreach ($property in ($data.delegateHistory.current.PSObject.Properties | Sort-Object Name)) {
            foreach ($point in $property.Value) {
                $dateIndex = [int]$point[0]
                $total = [int]$point[1]
                $compliant = [int]$point[2]
                ,([object[]]@($data.dates[$dateIndex], $property.Name, $total, $compliant, ($total - $compliant), (ConvertTo-Percent $compliant $total)))
            }
        }
    } }
    [pscustomobject]@{ Name = 'Group_Trends_All'; File = 'sheet7.xml'; Headers = @('Date', 'AOC Delegate', 'Total MIDs', 'Compliant MIDs', 'Non-compliant MIDs', 'Compliance Rate'); Rows = {
        foreach ($property in ($data.delegateHistory.all.PSObject.Properties | Sort-Object Name)) {
            foreach ($point in $property.Value) {
                $dateIndex = [int]$point[0]
                $total = [int]$point[1]
                $compliant = [int]$point[2]
                ,([object[]]@($data.dates[$dateIndex], $property.Name, $total, $compliant, ($total - $compliant), (ConvertTo-Percent $compliant $total)))
            }
        }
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
        try {
            Remove-Item -LiteralPath $buildDirectory -Recurse -Force
        }
        catch {
            Write-Warning "Temporary workbook build folder could not be removed: $buildDirectory"
            Write-Warning $_.Exception.Message
        }
    }
}

Write-Host "Generated $outputFullPath"
Write-Host "Sheets: $($sheets.Name -join ', ')"
