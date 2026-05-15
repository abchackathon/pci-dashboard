[CmdletBinding()]
param(
    [string]$DashboardPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

if ([string]::IsNullOrWhiteSpace($DashboardPath)) {
    $scriptRoot = $PSScriptRoot
    if ([string]::IsNullOrWhiteSpace($scriptRoot)) {
        $scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
    }
    $DashboardPath = Join-Path $scriptRoot '..'
}

$dashboardRoot = Resolve-Path $DashboardPath
$requiredFiles = @(
    'index.html',
    'styles.css',
    'dashboard.js',
    'dashboard-data.js'
)

$missing = [System.Collections.Generic.List[string]]::new()
foreach ($file in $requiredFiles) {
    if (-not (Test-Path (Join-Path $dashboardRoot.Path $file))) {
        $missing.Add($file)
    }
}

if ($missing.Count -gt 0) {
    throw "Missing required dashboard file(s): $($missing -join ', ')"
}

$index = Get-Content (Join-Path $dashboardRoot.Path 'index.html') -Raw
$assetRefs = [regex]::Matches($index, '(?:src|href)="([^"]+)"') | ForEach-Object {
    $_.Groups[1].Value
} | Where-Object {
    $_ -match '^(?:\./)?(?:styles\.css|dashboard\.js|dashboard-data\.js)$'
}

foreach ($assetRef in $assetRefs) {
    $assetPath = Join-Path $dashboardRoot.Path $assetRef
    if (-not (Test-Path $assetPath)) {
        throw "Missing referenced asset: $assetRef"
    }
}

$dataText = Get-Content (Join-Path $dashboardRoot.Path 'dashboard-data.js') -TotalCount 1
if ($dataText -match 'C:\\|file:///|OneDrive|DKub01') {
    throw 'dashboard-data.js still contains a local absolute path.'
}

if ($dataText -notmatch '"source":\{"folder":"Merchant Status"') {
    Write-Warning 'dashboard-data.js did not expose source.folder as "Merchant Status".'
}

Write-Host "Portable dashboard check passed: $($dashboardRoot.Path)"
Write-Host "Referenced assets: $($assetRefs -join ', ')"
