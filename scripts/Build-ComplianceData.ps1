[CmdletBinding()]
param(
    [string]$DataDirectory,
    [string]$OutputPath,
    [int]$DaysToInclude = 90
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
    $OutputPath = Join-Path $scriptRoot '..\dashboard-data.js'
}

if ($DaysToInclude -lt 1) {
    throw 'DaysToInclude must be 1 or greater.'
}

function ConvertTo-Bool {
    param([AllowNull()][string]$Value)

    if ([string]::IsNullOrWhiteSpace($Value)) {
        return $false
    }

    return $Value.Trim().ToLowerInvariant() -eq 'true'
}

function Get-DelegateKey {
    param($Row)

    $delegate = [string]$Row.aocDelegate
    if ([string]::IsNullOrWhiteSpace($delegate)) {
        return 'Unassigned'
    }

    return $delegate.Trim()
}

function Get-SnapshotDate {
    param([string]$FileName)

    if ($FileName -match '(\d{4}-\d{2}-\d{2})T') {
        return $Matches[1]
    }

    throw "Could not determine snapshot date from file name: $FileName"
}

function Get-RelativePathText {
    param(
        [string]$BasePath,
        [string]$TargetPath
    )

    $baseFullPath = [System.IO.Path]::GetFullPath($BasePath)
    $targetFullPath = [System.IO.Path]::GetFullPath($TargetPath)

    if (-not $baseFullPath.EndsWith([System.IO.Path]::DirectorySeparatorChar)) {
        $baseFullPath += [System.IO.Path]::DirectorySeparatorChar
    }

    $baseUri = [System.Uri]::new($baseFullPath)
    $targetUri = [System.Uri]::new($targetFullPath)
    $relativePath = [System.Uri]::UnescapeDataString($baseUri.MakeRelativeUri($targetUri).ToString())

    if ([string]::IsNullOrWhiteSpace($relativePath)) {
        return '.'
    }

    return $relativePath -replace '/', [System.IO.Path]::DirectorySeparatorChar
}

function New-GroupAccumulator {
    return [pscustomobject]@{
        total = 0
        compliant = 0
        mids = @{}
    }
}

function Add-ToGroup {
    param(
        [hashtable]$Groups,
        [string]$Delegate,
        [string]$Mid,
        [bool]$IsCompliant
    )

    if (-not $Groups.ContainsKey($Delegate)) {
        $Groups[$Delegate] = New-GroupAccumulator
    }

    $midKey = $Mid.Trim()
    if ([string]::IsNullOrWhiteSpace($midKey)) {
        $midKey = 'Unassigned MID'
    }

    if ($Groups[$Delegate].mids.ContainsKey($midKey)) {
        return $false
    }

    $Groups[$Delegate].mids[$midKey] = $true
    $Groups[$Delegate].total += 1
    if ($IsCompliant) {
        $Groups[$Delegate].compliant += 1
    }

    return $true
}

function Get-Metrics {
    param(
        [int]$MidCount,
        [int]$CompliantCount,
        [hashtable]$Groups
    )

    $fullyCompliantGroups = 0
    $partiallyCompliantGroups = 0
    $nonCompliantGroups = 0

    foreach ($group in $Groups.Values) {
        if ($group.total -gt 0 -and $group.compliant -eq $group.total) {
            $fullyCompliantGroups += 1
        }
        elseif ($group.compliant -gt 0) {
            $partiallyCompliantGroups += 1
        }
        else {
            $nonCompliantGroups += 1
        }
    }

    $complianceRate = 0
    if ($MidCount -gt 0) {
        $complianceRate = [math]::Round(($CompliantCount / $MidCount) * 100, 2)
    }

    return [ordered]@{
        mids = $MidCount
        compliant = $CompliantCount
        nonCompliant = $MidCount - $CompliantCount
        groups = $Groups.Count
        fullyCompliantGroups = $fullyCompliantGroups
        partiallyCompliantGroups = $partiallyCompliantGroups
        nonCompliantGroups = $nonCompliantGroups
        complianceRate = $complianceRate
    }
}

function Get-Contact {
    param($Row)

    $pciContact = [string]$Row.pciContactName
    if (-not [string]::IsNullOrWhiteSpace($pciContact)) {
        return $pciContact.Trim()
    }

    $emailAddress = [string]$Row.emailAddress
    if (-not [string]::IsNullOrWhiteSpace($emailAddress)) {
        return $emailAddress.Trim()
    }

    return ''
}

function Add-HistoryPoint {
    param(
        [hashtable]$History,
        [string]$Delegate,
        [int]$DateIndex,
        $Group
    )

    if (-not $History.ContainsKey($Delegate)) {
        $History[$Delegate] = [System.Collections.Generic.List[object]]::new()
    }

    $History[$Delegate].Add(@($DateIndex, $Group.total, $Group.compliant))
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

$latestEntry = $allCsvFileEntries | Select-Object -Last 1
$windowStartDate = $latestEntry.Date.Date.AddDays(-1 * ($DaysToInclude - 1))
$csvFileEntries = @($allCsvFileEntries | Where-Object {
    $_.Date.Date -ge $windowStartDate -and $_.Date.Date -le $latestEntry.Date.Date
})
$csvFiles = @($csvFileEntries | ForEach-Object { $_.File })
$latestFile = $latestEntry.File
$dates = [System.Collections.Generic.List[string]]::new()
$snapshots = [System.Collections.Generic.List[object]]::new()
$delegateHistoryCurrent = @{}
$delegateHistoryAll = @{}
$latestMids = [System.Collections.Generic.List[object]]::new()
$latestMidKeys = @{}

for ($fileIndex = 0; $fileIndex -lt $csvFiles.Count; $fileIndex += 1) {
    $file = $csvFiles[$fileIndex]
    $snapshotDate = Get-SnapshotDate $file.Name
    $dates.Add($snapshotDate)

    $allGroups = @{}
    $currentGroups = @{}
    $allMids = 0
    $allCompliant = 0
    $currentMids = 0
    $currentCompliant = 0
    $isLatestFile = $file.FullName -eq $latestFile.FullName

    Import-Csv -Path $file.FullName | ForEach-Object {
        $mid = ([string]$_.mid).Trim()
        $delegate = Get-DelegateKey $_
        $overallCompliance = ConvertTo-Bool $_.overallCompliance
        $validationStatus = ([string]$_.validationStatus).Trim().ToUpperInvariant()
        $saqComplianceStatus = ([string]$_.saqComplianceStatus).Trim().ToUpperInvariant()
        $scanRequired = ConvertTo-Bool $_.scanRequired
        $scanComplianceStatus = ([string]$_.scanComplianceStatus).Trim().ToUpperInvariant()
        $isCompliant = $overallCompliance -and
            ($validationStatus -eq 'VALIDATED') -and
            ($saqComplianceStatus -eq 'COMPLIANT') -and
            ((-not $scanRequired) -or ($scanComplianceStatus -eq 'COMPLIANT'))
        $programStatus = ([string]$_.programStatus).Trim().ToUpperInvariant()
        $isOpen = $programStatus -eq 'OPEN'
        $isAocApplicable = ConvertTo-Bool $_.aocApplicable
        $isCurrentScope = $isOpen

        $addedToAll = Add-ToGroup -Groups $allGroups -Delegate $delegate -Mid $mid -IsCompliant $isCompliant
        if ($addedToAll) {
            $allMids += 1
            if ($isCompliant) {
                $allCompliant += 1
            }
        }

        if ($isCurrentScope) {
            $addedToCurrent = Add-ToGroup -Groups $currentGroups -Delegate $delegate -Mid $mid -IsCompliant $isCompliant
            if ($addedToCurrent) {
                $currentMids += 1
                if ($isCompliant) {
                    $currentCompliant += 1
                }
            }
        }

        if ($isLatestFile) {
            $latestMidKey = "$delegate|$mid"
            $latestRecord = [ordered]@{
                mid = $mid
                accountName = [string]$_.accountName
                tradingAsName = [string]$_.tradingAsName
                delegate = $delegate
                programStatus = $programStatus
                aocApplicable = $isAocApplicable
                compliance = $isCompliant
                overallCompliance = $overallCompliance
                validationStatus = $validationStatus
                reportingMethod = ([string]$_.reportingMethod).Trim().ToUpperInvariant()
                profileStatus = ([string]$_.profileStatus).Trim().ToUpperInvariant()
                saqComplianceStatus = $saqComplianceStatus
                scanRequired = $scanRequired
                scanComplianceStatus = $scanComplianceStatus
                pciContactName = ([string]$_.pciContactName).Trim()
                emailAddress = ([string]$_.emailAddress).Trim()
                contact = Get-Contact $_
                registered = ConvertTo-Bool $_.registered
                saqType = ([string]$_.saqType).Trim()
                complianceExpiresDate = ([string]$_.complianceExpiresDate).Trim()
                complianceRevokedDate = ([string]$_.complianceRevokedDate).Trim()
                dateLastValidationExpired = ([string]$_.dateLastValidationExpired).Trim()
                lastScanCompliantDate = ([string]$_.lastScanCompliantDate).Trim()
                lastScanNonCompliantDate = ([string]$_.lastScanNonCompliantDate).Trim()
                latestScanResultDate = ([string]$_.latestScanResultDate).Trim()
            }

            if (-not $latestMidKeys.ContainsKey($latestMidKey)) {
                $latestMidKeys[$latestMidKey] = $latestMids.Count
                $latestMids.Add($latestRecord)
            }
            else {
                $existingIndex = [int]$latestMidKeys[$latestMidKey]
                $existingRecord = $latestMids[$existingIndex]
                if ($existingRecord.programStatus -ne 'OPEN' -and $programStatus -eq 'OPEN') {
                    $latestMids[$existingIndex] = $latestRecord
                }
            }
        }
    }

    foreach ($delegate in $allGroups.Keys) {
        Add-HistoryPoint -History $delegateHistoryAll -Delegate $delegate -DateIndex $fileIndex -Group $allGroups[$delegate]
    }

    foreach ($delegate in $currentGroups.Keys) {
        Add-HistoryPoint -History $delegateHistoryCurrent -Delegate $delegate -DateIndex $fileIndex -Group $currentGroups[$delegate]
    }

    $snapshots.Add([ordered]@{
        date = $snapshotDate
        all = Get-Metrics -MidCount $allMids -CompliantCount $allCompliant -Groups $allGroups
        current = Get-Metrics -MidCount $currentMids -CompliantCount $currentCompliant -Groups $currentGroups
    })
}

function Convert-HistoryOutput {
    param([hashtable]$History)

    $output = [ordered]@{}
    foreach ($delegate in ($History.Keys | Sort-Object)) {
        $output[$delegate] = $History[$delegate].ToArray()
    }

    return $output
}

$dashboardRoot = Resolve-Path (Join-Path $scriptRoot '..')
$sourceFolder = Get-RelativePathText -BasePath $dashboardRoot.Path -TargetPath (Resolve-Path $DataDirectory).Path

$payload = [ordered]@{
    generatedAt = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ssK')
    source = [ordered]@{
        folder = $sourceFolder
        availableFileCount = $allCsvFileEntries.Count
        fileCount = $csvFiles.Count
        firstDate = $dates[0]
        lastDate = $dates[$dates.Count - 1]
        latestFile = $latestFile.Name
        windowDays = $DaysToInclude
        windowStartDate = $windowStartDate.ToString('yyyy-MM-dd')
        windowEndDate = $latestEntry.Date.ToString('yyyy-MM-dd')
        defaultScope = 'OPEN programStatus'
    }
    dates = $dates.ToArray()
    snapshots = $snapshots.ToArray()
    latestMids = $latestMids.ToArray()
    delegateHistory = [ordered]@{
        current = Convert-HistoryOutput $delegateHistoryCurrent
        all = Convert-HistoryOutput $delegateHistoryAll
    }
}

$json = $payload | ConvertTo-Json -Depth 12 -Compress
$script = "window.COMPLIANCE_DATA = $json;`n"

$outputDirectory = Split-Path -Parent $OutputPath
if ([string]::IsNullOrWhiteSpace($outputDirectory)) {
    $outputDirectory = (Get-Location).Path
}
elseif (-not (Test-Path $outputDirectory)) {
    New-Item -ItemType Directory -Path $outputDirectory | Out-Null
}

$outputFullPath = Join-Path (Resolve-Path $outputDirectory).Path (Split-Path -Leaf $OutputPath)
[System.IO.File]::WriteAllText($outputFullPath, $script, [System.Text.UTF8Encoding]::new($false))

Write-Host "Generated $outputFullPath from $($csvFiles.Count) of $($allCsvFileEntries.Count) CSV snapshots."
Write-Host "Date window: $($dates[0]) through $($dates[$dates.Count - 1]) ($DaysToInclude days ending on latest snapshot)."
