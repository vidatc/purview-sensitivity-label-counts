<#
.SYNOPSIS
    Weekly sensitivity label counts: by label, by workload and by SharePoint site.

.DESCRIPTION
    Counts files and emails per sensitivity label in the tenant and writes 4 CSVs to -ExportFolder:

      LabelTotals_<yyyyMMdd>.csv      one row per label: SharePoint, OneDrive, Email, Total
      LabelByWorkload_<yyyyMMdd>.csv  one row per label per workload
      LabelBySite_<yyyyMMdd>.csv      one row per SharePoint site per label
      SiteTotals_<yyyyMMdd>.csv       one row per SharePoint site: total files, labelled, unlabelled

    A re-run on the same day adds a time suffix (_HHmmss) to all 4 names. Nothing is overwritten.

    Sources:
      - Labelled counts: Purview Content Explorer (Export-ContentExplorerData). Needs the
        "Content Explorer List Viewer" role. Content Explorer can lag by up to ~7 days.
      - Total files per site: Microsoft Graph usage report getSharePointSiteUsageDetail (D7).
        Needs Reports.Read.All and site URLs not hidden in the M365 admin centre. If either is
        missing the run still completes, without total/unlabelled counts.

    Sign-ins (done by the person running it):
      1. Graph device code (in a child Windows PowerShell process, so the Graph and Exchange
         modules don't clash)
      2. Purview browser sign-in (Connect-IPPSSession)

    Log: Documents\LabelMonitoring\Logs\<yyyy-MM-dd>\run.log, raw data in ...\raw\

    Windows PowerShell 5.1 only. PowerShell 7 can break Connect-IPPSSession.

.PARAMETER ExportFolder
    Where the 4 CSVs go.

.PARAMETER LogRoot
    Root for logs. Default: Documents\LabelMonitoring\Logs

.PARAMETER UserPrincipalName
    Optional admin account for Connect-IPPSSession.

.PARAMETER UsageReportCsv
    Use this saved usage report CSV instead of calling Graph (testing, or a re-run).

.PARAMETER SkipUsageReport
    Don't call Graph. Site totals then have labelled counts only.

.EXAMPLE
    .\Get-WeeklyLabelCounts.ps1 -ExportFolder "..\Exports"
#>
[CmdletBinding()]
param(
    [string]$ExportFolder,

    [string]$LogRoot = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'LabelMonitoring\Logs'),

    [string]$UserPrincipalName,

    [string]$UsageReportCsv,

    [switch]$SkipUsageReport,

    # Internal: used when the script calls itself to get the Graph usage report.
    [switch]$UsageReportOnly,
    [string]$UsageOut,
    [string]$StatusOut
)

$ErrorActionPreference = 'Stop'

# Module path for Windows PowerShell 5.1:
#  - Drop PS7 paths (inherited when started from PS7; PS7 modules fail in 5.1).
#  - Put the built-in Windows paths first and the user path (in OneDrive) last, so modules
#    in both places (PowerShellGet, PackageManagement) load from the local built-in copy.
#    Some user-path copies are OneDrive online-only and fail with "The cloud file provider
#    is not running" when OneDrive can't download them.
if ($PSVersionTable.PSEdition -eq 'Desktop') {
    $wpUser = Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'WindowsPowerShell\Modules'
    $keep = @($env:PSModulePath -split ';' | Where-Object { $_ -and $_ -notmatch '\\PowerShell\\Modules\\?$' -and $_ -notmatch 'microsoft\.powershell_' } | Select-Object -Unique)
    $userPaths = @($keep | Where-Object { $_.TrimEnd('\') -eq $wpUser.TrimEnd('\') -or $_ -like "$env:USERPROFILE\*" })
    $otherPaths = @($keep | Where-Object { $userPaths -notcontains $_ })
    if ($userPaths -notcontains $wpUser) { $userPaths += $wpUser }
    $env:PSModulePath = (@($otherPaths) + @($userPaths)) -join ';'
}

# ======================================================================= settings
# Fixed for V1. Don't change without agreeing it first (output columns depend on them).

$LabelList = @('Internal', 'Confidential', 'Highly Confidential', 'Public', 'Highly Confidential - External')

$Workloads = [ordered]@{ SPO = 'SharePoint'; ODB = 'OneDrive'; EXO = 'Email' }

$UsagePeriod = 'D7'

# Fields to look in, in order, for the site URL and the item count in Content Explorer's
# aggregated (-Aggregate) SPO records. If the site rows don't add up to the SharePoint total,
# open Logs\<date>\raw\SPO_*.json and fix these two lists.
$SiteUrlFields = @('SiteUrl', 'Site', 'Url', 'Location', 'Name', 'FolderPath', 'Path')
$CountFields = @('Count', 'ItemCount', 'TotalCount', 'FileCount', 'Items', 'Value')

# ======================================================================= Graph child mode

if ($UsageReportOnly) {
    # Runs in its own powershell.exe so Microsoft.Graph and ExchangeOnlineManagement never
    # load into the same process. Writes the CSV to $UsageOut and a status JSON to $StatusOut.
    $status = [ordered]@{ Ok = $false; Warning = ''; Scopes = '' }
    try {
        Import-Module Microsoft.Graph.Authentication
        Write-Host ''
        Write-Host 'Sign-in 1 of 2: Microsoft Graph (device code). Use an admin account for the tenant.' -ForegroundColor Cyan
        Connect-MgGraph -Scopes 'Reports.Read.All' -UseDeviceCode -NoWelcome -ContextScope Process
        $ctx = Get-MgContext
        $status.Scopes = ($ctx.Scopes -join ' ')
        if ($ctx.Scopes -notcontains 'Reports.Read.All') {
            $status.Warning = "Signed in, but the token has no Reports.Read.All (consent missing). Scopes: $($status.Scopes)"
        }
        else {
            $uri = "https://graph.microsoft.com/v1.0/reports/getSharePointSiteUsageDetail(period='$UsagePeriod')"
            Invoke-MgGraphRequest -Method GET -Uri $uri -OutputFilePath $UsageOut
            $status.Ok = $true
        }
    }
    catch {
        $status.Warning = $_.Exception.Message
    }
    finally {
        try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { }
        $status | ConvertTo-Json | Set-Content -Path $StatusOut -Encoding UTF8
    }
    return
}

# ======================================================================= checks and logging

if ($PSVersionTable.PSEdition -ne 'Desktop') {
    throw 'Run this in Windows PowerShell 5.1 (powershell.exe), not PowerShell 7. PS7 breaks Connect-IPPSSession here.'
}
if (-not $ExportFolder) { throw 'Pass -ExportFolder (the folder for the CSVs).' }
if (-not (Test-Path $ExportFolder)) { New-Item -ItemType Directory -Path $ExportFolder | Out-Null }
$ExportFolder = (Resolve-Path $ExportFolder).Path

$runStart = Get-Date
$runDate = $runStart.ToString('yyyy-MM-dd')
$fileDate = $runStart.ToString('yyyyMMdd')
$logDir = Join-Path $LogRoot $runDate
$rawDir = Join-Path $logDir 'raw'
New-Item -ItemType Directory -Path $rawDir -Force | Out-Null
$logFile = Join-Path $logDir 'run.log'
$warnings = New-Object System.Collections.Generic.List[string]

function Write-Log {
    param([string]$Message, [ValidateSet('INFO', 'WARN', 'ERROR')][string]$Level = 'INFO')
    $line = '{0} [{1}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    Add-Content -Path $logFile -Value $line -Encoding UTF8
    switch ($Level) {
        'WARN'  { $warnings.Add($Message); Write-Warning $Message }
        'ERROR' { Write-Host $Message -ForegroundColor Red }
        default { Write-Host $Message }
    }
}

function Invoke-WithRetry {
    param([scriptblock]$Script, [string]$What)
    $waits = 15, 45, 120
    for ($i = 0; ; $i++) {
        try { return & $Script }
        catch {
            $msg = $_.Exception.Message
            if ($msg -match 'access denied|not authori[sz]ed|unauthori[sz]ed|forbidden|insufficient permission') {
                throw "Access denied on Export-ContentExplorerData ($What). The account is probably missing the Content Explorer List Viewer role. Detail: $msg"
            }
            $transient = $msg -match 'throttl|too many|429|timed? ?out|temporar|service unavailable|503|try again'
            if (-not $transient -or $i -ge $waits.Count) { throw }
            Write-Log "$What : $msg (retry in $($waits[$i]) s)" 'WARN'
            Start-Sleep -Seconds $waits[$i]
        }
    }
}

function Get-SafeName([string]$s) { ($s -replace '[^A-Za-z0-9]+', '_').Trim('_') }

# Reduces any SharePoint URL to its site URL, lower case, no trailing slash.
function Get-SiteKey([string]$Url) {
    if (-not $Url) { return $null }
    $u = $Url.Trim().TrimEnd('/')
    if ($u -match '^(https://[^/]+/(sites|teams|personal)/[^/]+)') { return $Matches[1].ToLower() }
    if ($u -match '^(https://[^/]+)') { return $Matches[1].ToLower() }
    return $null
}

# Turns Content Explorer aggregated SPO records into one row per site with a count.
# Uses $SiteUrlFields and $CountFields. Returns @{ Rows = ...; Unread = n }
function ConvertTo-SiteCounts {
    param([object[]]$Records, [string]$Label)
    $bySite = @{}
    $unread = 0
    foreach ($rec in $Records) {
        $url = $null
        foreach ($f in $SiteUrlFields) {
            $p = $rec.PSObject.Properties[$f]
            if ($p -and [string]$p.Value -match '^https://') { $url = [string]$p.Value; break }
        }
        $count = $null
        foreach ($f in $CountFields) {
            $p = $rec.PSObject.Properties[$f]
            if ($p -and $null -ne $p.Value -and [string]$p.Value -match '^\d+$') { $count = [int64]$p.Value; break }
        }
        $key = Get-SiteKey $url
        if (-not $key -or $null -eq $count) { $unread++; continue }
        if ($bySite.ContainsKey($key)) { $bySite[$key] += $count } else { $bySite[$key] = $count }
    }
    $rows = foreach ($k in $bySite.Keys) {
        [pscustomobject]@{ SiteUrl = $k; Label = $Label; Count = $bySite[$k] }
    }
    @{ Rows = @($rows); Unread = $unread }
}

Write-Log "=== Get-WeeklyLabelCounts V1 started. Export folder: $ExportFolder"
Write-Log "PowerShell $($PSVersionTable.PSVersion), log folder: $logDir"

try {
    # =================================================================== 1. usage report (Graph)

    $usage = @{}          # site key -> total files
    $usageDate = ''
    $usageOk = $false

    if ($SkipUsageReport) {
        Write-Log 'Usage report skipped (-SkipUsageReport): no total or unlabelled counts.' 'WARN'
    }
    else {
        if (-not $UsageReportCsv) {
            $UsageReportCsv = Join-Path $rawDir ("SPO_SiteUsage_{0}.csv" -f $runStart.ToString('HHmmss'))
            $statusFile = Join-Path $rawDir 'graph_status.json'
            if (Test-Path $statusFile) { Remove-Item $statusFile }
            Write-Log 'Getting the SharePoint site usage report from Graph (child process)...'
            & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath -UsageReportOnly -UsageOut $UsageReportCsv -StatusOut $statusFile
            $gs = $null
            if (Test-Path $statusFile) { $gs = Get-Content $statusFile -Raw | ConvertFrom-Json }
            if (-not $gs) {
                Write-Log 'Usage report: the Graph step ended without a status. No unlabelled counts this run.' 'WARN'
                $UsageReportCsv = $null
            }
            elseif (-not $gs.Ok) {
                Write-Log "Usage report failed: $($gs.Warning). The run continues without unlabelled counts." 'WARN'
                $UsageReportCsv = $null
            }
            else {
                Write-Log "Graph scopes: $($gs.Scopes)"
            }
        }

        if ($UsageReportCsv -and (Test-Path $UsageReportCsv)) {
            $ur = @(Import-Csv $UsageReportCsv)
            $live = @($ur | Where-Object { $_.'Is Deleted' -ne 'True' })
            $withUrl = @($live | Where-Object { $_.'Site URL' -match '^https://' })
            if ($live.Count -gt 0 -and $withUrl.Count -eq 0) {
                Write-Log "Usage report hides site URLs (M365 admin centre > Settings > Org settings > Reports > 'Display concealed user, group, and site names' is off). $($live.Count) sites, no URLs, so no unlabelled counts this run." 'WARN'
            }
            elseif ($live.Count -eq 0) {
                Write-Log 'Usage report came back empty. No unlabelled counts this run.' 'WARN'
            }
            else {
                foreach ($r in $withUrl) {
                    $k = Get-SiteKey $r.'Site URL'
                    if (-not $k) { continue }
                    $fc = 0; [int64]::TryParse([string]$r.'File Count', [ref]$fc) | Out-Null
                    if ($usage.ContainsKey($k)) { $usage[$k] += $fc } else { $usage[$k] = [int64]$fc }
                }
                $usageDate = ($withUrl | Select-Object -First 1).'Report Refresh Date'
                $usageOk = $true
                Write-Log ("Usage report: {0} sites with URLs (of {1} live), refresh date {2}." -f $usage.Count, $live.Count, $usageDate)
                if ($withUrl.Count -lt $live.Count) {
                    Write-Log ("Usage report: {0} live sites have no URL and are left out of site totals." -f ($live.Count - $withUrl.Count)) 'WARN'
                }
            }
        }
    }

    # =================================================================== 2. Purview sign-in

    Import-Module ExchangeOnlineManagement
    Write-Host ''
    Write-Host 'Sign-in 2 of 2: Purview (browser). Use an admin account for the tenant.' -ForegroundColor Cyan
    if ($UserPrincipalName) { Connect-IPPSSession -UserPrincipalName $UserPrincipalName -ShowBanner:$false }
    else { Connect-IPPSSession -ShowBanner:$false }
    Write-Log 'Connected to Security & Compliance PowerShell.'

    if (-not (Get-Command Export-ContentExplorerData -ErrorAction SilentlyContinue)) {
        throw 'Access denied: Export-ContentExplorerData is not available. The account is missing the Content Explorer List Viewer role.'
    }
    $hasAggregate = (Get-Command Export-ContentExplorerData).Parameters.ContainsKey('Aggregate')
    if (-not $hasAggregate) {
        Write-Log 'This ExchangeOnlineManagement version has no -Aggregate, so there are no per-site counts. Update the module.' 'WARN'
    }

    # =================================================================== 3. labels

    $tenantLabels = @(Get-Label)
    $tenantNames = @($tenantLabels | ForEach-Object { $_.DisplayName })
    foreach ($l in $LabelList) {
        if ($tenantNames -notcontains $l) { Write-Log "Label '$l' not found by Get-Label. Counting it anyway; expect 0." 'WARN' }
    }

    # =================================================================== 4. counts

    $byWorkload = New-Object System.Collections.Generic.List[object]
    $bySite = New-Object System.Collections.Generic.List[object]
    $spoTotal = @{}

    $i = 0
    $steps = $LabelList.Count * $Workloads.Count
    foreach ($label in $LabelList) {
        $safe = Get-SafeName $label
        foreach ($wl in $Workloads.Keys) {
            $i++
            Write-Progress -Activity 'Counting labelled items' -Status "$label / $($Workloads[$wl])" -PercentComplete (100 * $i / $steps)
            $r = @(Invoke-WithRetry -What "$label / $wl" -Script {
                Export-ContentExplorerData -TagType Sensitivity -TagName $label -Workload $wl -PageSize 1 -ErrorAction Stop
            })
            $meta = $r[0]
            $total = 0
            if ($meta -and $null -ne $meta.TotalCount) { $total = [int64]$meta.TotalCount }
            $byWorkload.Add([pscustomobject]@{ RunDate = $runDate; Label = $label; Workload = $Workloads[$wl]; Count = $total })
            if ($wl -eq 'SPO') { $spoTotal[$label] = $total }
            Write-Log ("{0} / {1}: {2:N0}" -f $label, $Workloads[$wl], $total)
        }

        # Per-site (SharePoint only)
        if ($hasAggregate -and $spoTotal[$label] -gt 0) {
            $records = New-Object System.Collections.Generic.List[object]
            $cookie = $null
            $page = 0
            do {
                $page++
                $p = @{ TagType = 'Sensitivity'; TagName = $label; Workload = 'SPO'; Aggregate = $true; PageSize = 5000; ErrorAction = 'Stop' }
                if ($cookie) { $p.PageCookie = $cookie }
                $r = @(Invoke-WithRetry -What "$label / SPO by site (page $page)" -Script { Export-ContentExplorerData @p })
                $meta = $r[0]
                foreach ($rec in ($r | Select-Object -Skip 1)) { $records.Add($rec) }
                $cookie = $meta.PageCookie
            } while ($meta.MorePagesAvailable -eq $true -and $cookie)

            $records | ConvertTo-Json -Depth 6 | Set-Content -Path (Join-Path $rawDir "SPO_$safe.json") -Encoding UTF8

            $sc = ConvertTo-SiteCounts -Records $records.ToArray() -Label $label
            foreach ($row in $sc.Rows) {
                $bySite.Add([pscustomobject]@{ RunDate = $runDate; SiteUrl = $row.SiteUrl; Label = $label; Count = $row.Count })
            }
            $sum = [int64](($sc.Rows | Measure-Object -Property Count -Sum).Sum)
            if ($sc.Unread -gt 0) {
                $first = ''
                if ($records.Count) { $first = ($records[0].PSObject.Properties.Name -join ', ') }
                Write-Log ("{0}: {1} of {2} site records had no readable site URL or count. Fields seen: {3}" -f $label, $sc.Unread, $records.Count, $first) 'WARN'
            }
            if ($sum -ne $spoTotal[$label]) {
                Write-Log ("{0}: Site rows add to {1:N0} but SharePoint total is {2:N0}. Check raw\SPO_{3}.json and the field lists in the script." -f $label, $sum, $spoTotal[$label], $safe) 'WARN'
            }
            else {
                Write-Log ("{0}: {1} sites, site rows match the SharePoint total." -f $label, @($sc.Rows).Count)
            }
        }
    }
    Write-Progress -Activity 'Counting labelled items' -Completed

    # =================================================================== 5. build outputs

    $totals = foreach ($label in $LabelList) {
        $o = [ordered]@{ RunDate = $runDate; Label = $label }
        $sum = [int64]0
        foreach ($wl in $Workloads.Keys) {
            $c = ($byWorkload | Where-Object { $_.Label -eq $label -and $_.Workload -eq $Workloads[$wl] } | Select-Object -First 1).Count
            $o[$Workloads[$wl]] = $c
            $sum += $c
        }
        $o['Total'] = $sum
        [pscustomobject]$o
    }

    $labelledBySite = @{}
    foreach ($r in $bySite) {
        if ($labelledBySite.ContainsKey($r.SiteUrl)) { $labelledBySite[$r.SiteUrl] += $r.Count } else { $labelledBySite[$r.SiteUrl] = [int64]$r.Count }
    }
    $allSites = @($labelledBySite.Keys) + @($usage.Keys) | Select-Object -Unique
    $siteTotals = foreach ($s in $allSites) {
        $lab = [int64]0
        if ($labelledBySite.ContainsKey($s)) { $lab = $labelledBySite[$s] }
        $tot = ''; $unl = ''; $pct = ''; $note = ''
        if ($usageOk) {
            if ($usage.ContainsKey($s)) {
                $tot = $usage[$s]
                $unl = [math]::Max([int64]0, $tot - $lab)
                if ($tot -gt 0) { $pct = [math]::Round(100 * [math]::Min($lab, $tot) / $tot, 1) }
                if ($lab -gt $tot) { $note = 'More labelled than total files (report timing)' }
            }
            else { $note = 'Not in usage report' }
        }
        [pscustomobject][ordered]@{
            RunDate         = $runDate
            SiteUrl         = $s
            TotalFiles      = $tot
            Labelled        = $lab
            Unlabelled      = $unl
            PercentLabelled = $pct
            UsageReportDate = $usageDate
            Notes           = $note
        }
    }
    $siteTotals = @($siteTotals | Sort-Object @{ Expression = { if ($_.TotalFiles -eq '') { -1 } else { [int64]$_.TotalFiles } }; Descending = $true }, @{ Expression = 'Labelled'; Descending = $true })

    # =================================================================== 6. write CSVs (never overwrite)

    $names = [ordered]@{
        LabelTotals     = 'LabelTotals_'
        LabelByWorkload = 'LabelByWorkload_'
        LabelBySite     = 'LabelBySite_'
        SiteTotals      = 'SiteTotals_'
    }
    $suffix = $fileDate
    $clash = $names.Values | Where-Object { Test-Path (Join-Path $ExportFolder "$_$fileDate.csv") }
    if ($clash) { $suffix = '{0}_{1}' -f $fileDate, (Get-Date -Format 'HHmmss') }

    $out = @{}
    foreach ($k in $names.Keys) { $out[$k] = Join-Path $ExportFolder ("{0}{1}.csv" -f $names[$k], $suffix) }

    @($totals) | Export-Csv -Path $out.LabelTotals -NoTypeInformation -Encoding UTF8
    $byWorkload | Export-Csv -Path $out.LabelByWorkload -NoTypeInformation -Encoding UTF8
    if ($bySite.Count) {
        $bySite | Sort-Object SiteUrl, Label | Export-Csv -Path $out.LabelBySite -NoTypeInformation -Encoding UTF8
    }
    else {
        Set-Content -Path $out.LabelBySite -Value '"RunDate","SiteUrl","Label","Count"' -Encoding UTF8
    }
    if ($siteTotals.Count) {
        $siteTotals | Export-Csv -Path $out.SiteTotals -NoTypeInformation -Encoding UTF8
    }
    else {
        Set-Content -Path $out.SiteTotals -Value '"RunDate","SiteUrl","TotalFiles","Labelled","Unlabelled","PercentLabelled","UsageReportDate","Notes"' -Encoding UTF8
    }
    foreach ($k in $names.Keys) { Write-Log "Saved $($out[$k])" }

    # =================================================================== 7. summary

    Write-Host ''
    Write-Host 'Label totals' -ForegroundColor Green
    @($totals) | Format-Table Label, SharePoint, OneDrive, Email, Total -AutoSize | Out-Host
    if ($usageOk) { Write-Host 'Top 10 sites by total files' -ForegroundColor Green }
    else { Write-Host 'Top 10 sites by labelled files (no usage report, so no total or unlabelled)' -ForegroundColor Green }
    $siteTotals | Select-Object -First 10 | Format-Table SiteUrl, TotalFiles, Labelled, Unlabelled, PercentLabelled -AutoSize | Out-Host

    $mins = [math]::Round(((Get-Date) - $runStart).TotalMinutes, 1)
    Write-Log ("=== Finished in {0} min with {1} warning(s)." -f $mins, $warnings.Count)
}
catch {
    Write-Log ("FAILED: {0}" -f $_.Exception.Message) 'ERROR'
    throw
}
finally {
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null } catch { }
}
