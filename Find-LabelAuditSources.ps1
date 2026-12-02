<#
.SYNOPSIS
    Counts every label-related Unified audit log record type, to find where label numbers come from.

.DESCRIPTION
    For each record type below, asks Search-UnifiedAuditLog for the number of records in the period
    (one quick call each) and saves 3 sample records of every type that has any. Nothing is changed.

    Use it to see which record type holds the bulk of the Purview dashboard's labelled items.

.PARAMETER Days
    How many days back from now. Default 7 (the dashboard's "last 7 days").

.EXAMPLE
    .\Find-LabelAuditSources.ps1
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 180)]
    [int]$Days = 7,

    [string]$UserPrincipalName,

    [switch]$SkipConnect,

    [string]$OutFolder = $PSScriptRoot
)

$ErrorActionPreference = 'Stop'
$end = Get-Date
$start = $end.AddDays(-$Days)
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'

$recordTypes = @(
    'SharePointFileOperation'               # FileSensitivityLabelApplied/Changed (filtered below)
    'SensitivityLabelAction'                # Office apps: SensitivityLabelApplied/Updated
    'SensitivityLabeledFileAction'
    'MipAutoLabelSharePointItem'            # auto-labelling policy matches (incl. simulation)
    'MipAutoLabelSharePointPolicyLocation'
    'MipAutoLabelExchangeItem'
    'MIPLabel'                              # email
    'SensitivityLabelPolicyMatch'
    'MipLabelAnalyticsAuditRecord'
    'OfficeNative'
    'AipSensitivityLabelAction'
    'AipDiscover'
    'AipProtectionAction'
    'MicrosoftTeamsSensitivityLabelAction'
)
$labelOps = 'FileSensitivityLabelApplied', 'FileSensitivityLabelChanged', 'FileSensitivityLabelRemoved'

if (-not $SkipConnect) {
    Import-Module ExchangeOnlineManagement
    Write-Host 'Connecting to Exchange Online (audit log)...' -ForegroundColor Cyan
    if ($UserPrincipalName) { Connect-ExchangeOnline -UserPrincipalName $UserPrincipalName -ShowBanner:$false }
    else { Connect-ExchangeOnline -ShowBanner:$false }
}

if (-not (Test-Path $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder | Out-Null }
$samplePath = Join-Path $OutFolder "LabelAuditSources-Sample-$stamp.jsonl"
$sampleWriter = [System.IO.StreamWriter]::new($samplePath, $false, [System.Text.UTF8Encoding]::new($false))

Write-Host ("Counting audit records {0:dd/MM/yyyy HH:mm} to {1:dd/MM/yyyy HH:mm}..." -f $start, $end) -ForegroundColor Cyan
$rows = foreach ($rt in $recordTypes) {
    Write-Progress -Activity 'Counting audit record types' -Status $rt
    $filter = @{ RecordType = $rt }
    if ($rt -eq 'SharePointFileOperation') { $filter.Operations = $labelOps }
    try {
        $r = @(Search-UnifiedAuditLog -StartDate $start -EndDate $end @filter -ResultSize 3 -SessionId ([guid]::NewGuid().ToString()) -ErrorAction Stop)
        $count = if ($r.Count) { [int]$r[0].ResultCount } else { 0 }
        $ops = ($r | ForEach-Object Operations | Select-Object -Unique) -join ', '
        foreach ($x in $r) {
            $sampleWriter.WriteLine((@{ RecordType = $rt; Operation = [string]$x.Operations; AuditData = ($x.AuditData | ConvertFrom-Json) } | ConvertTo-Json -Compress -Depth 8))
        }
        [pscustomobject]@{ RecordType = $rt; Records = $count; SampleOperations = $ops; Note = $(if ($count -ge 50000) { '50,000 or more' } else { '' }) }
    }
    catch {
        [pscustomobject]@{ RecordType = $rt; Records = $null; SampleOperations = ''; Note = "Not accepted: $($_.Exception.Message)" }
    }
}
Write-Progress -Activity 'Counting audit record types' -Completed
$sampleWriter.Dispose()

$rows | Sort-Object Records -Descending | Format-Table -AutoSize -Wrap | Out-Host
Write-Host "Samples (3 per record type): $samplePath"
