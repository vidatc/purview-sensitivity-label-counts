<#
.SYNOPSIS
    Sensitivity label counts that match the Purview Information Protection dashboard.

.DESCRIPTION
    Reads label activities from Activity explorer (Export-ActivityExplorerData), the source behind
    the Purview dashboard, and counts them by label, workload, how applied and site.

    Checked against a tenant's dashboard on 02/12/2026 for the last 7 days: total 210,762 vs 212.0K,
    top label 175,503 vs 176.73k, second label 35,199 vs 35.04k, SharePoint 206,696 vs 208.22k,
    Exchange 2,248 vs 2.2k, auto 208,379 vs 209.75k. Small gaps come from the moving 7-day window.

    Fields used (as returned by Activity explorer): Activity, Workload, SensitivityLabel (label GUID),
    HowApplied (Auto, Default, Manual), FilePath.

    Nothing is changed. Activity explorer only allows the last 30 days.

    Needs:
      - PowerShell 7 and ExchangeOnlineManagement 3.x
      - An account that can open Activity explorer in Purview (for example Compliance Administrator)
      - ImportExcel for the Excel workbook (otherwise CSV files)

.PARAMETER Days
    Days back from now (1 to 29). Default 7, the dashboard's "last 7 days".

.PARAMETER Activity
    Activity explorer activities to count. Default: LabelApplied, LabelChanged.

.PARAMETER Csv
    Save CSV files instead of an Excel workbook.

.EXAMPLE
    .\Get-LabelActivity.ps1

.EXAMPLE
    .\Get-LabelActivity.ps1 -Days 29
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 29)]
    [int]$Days = 7,

    [string[]]$Activity = @('LabelApplied', 'LabelChanged'),

    [string]$UserPrincipalName,

    [switch]$SkipConnect,

    [switch]$Csv,

    [string]$OutFolder = $PSScriptRoot,

    [int]$MaxPages = 2000
)

$ErrorActionPreference = 'Stop'
# End a few minutes ago: Activity explorer rejects ranges past 30 days or into the future.
$end = (Get-Date).AddMinutes(-5)
$start = $end.AddDays(-$Days)
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'

function Invoke-WithRetry {
    param([scriptblock]$Script, [string]$What)
    $waits = 15, 45, 120
    for ($i = 0; ; $i++) {
        try { return & $Script }
        catch {
            $msg = $_.Exception.Message
            $transient = $msg -match 'throttl|too many|429|timed? ?out|temporar|service unavailable|503|try again'
            if (-not $transient -or $i -ge $waits.Count) { throw }
            Write-Warning "$What : $msg  (retry in $($waits[$i]) s)"
            Start-Sleep -Seconds $waits[$i]
        }
    }
}

function Get-SiteFromPath {
    param([string]$Path, [string]$Wl)
    if ($Path -match '^(https://[^/]+/(sites|teams|personal)/[^/]+)') { return $Matches[1] }
    if ($Path -match '^(https://[^/]+)/') { return $Matches[1] }
    if ($Wl -match 'Exchange') { return '(Exchange)' }
    if ($Wl -match 'Endpoint') { return '(Endpoint devices)' }
    return '(Unknown)'
}

# ---------------------------------------------------------------- connect

if (-not $SkipConnect) {
    if (-not (Get-Module -ListAvailable ExchangeOnlineManagement)) {
        throw 'ExchangeOnlineManagement module not found. Install-Module ExchangeOnlineManagement -Scope CurrentUser'
    }
    Import-Module ExchangeOnlineManagement
    Write-Host 'Connecting to Security & Compliance PowerShell...' -ForegroundColor Cyan
    if ($UserPrincipalName) { Connect-IPPSSession -UserPrincipalName $UserPrincipalName -ShowBanner:$false }
    else { Connect-IPPSSession -ShowBanner:$false }
}
if (-not (Get-Command Export-ActivityExplorerData -ErrorAction SilentlyContinue)) {
    throw 'Export-ActivityExplorerData is not available. The account needs a role that can open Activity explorer in Purview (for example Compliance Administrator).'
}

# ---------------------------------------------------------------- labels (GUID -> name)

$labelName = @{}
try {
    $all = @(Get-Label)
    $byKey = @{}; foreach ($l in $all) { $byKey[[string]$l.Guid] = $l }
    foreach ($l in $all) {
        $p = if ($l.ParentId) { $byKey[[string]$l.ParentId] } else { $null }
        $labelName[([string]$l.Guid).ToLower()] = if ($p) { "$($p.DisplayName) / $($l.DisplayName)" } else { $l.DisplayName }
    }
}
catch { Write-Warning "Get-Label failed, so labels will show as GUIDs: $($_.Exception.Message)" }

function Resolve-Label {
    param([string]$Value)
    if (-not $Value) { return '(No label)' }
    $n = $labelName[$Value.ToLower()]
    if ($n) { return $n }
    return $Value
}

# ---------------------------------------------------------------- read and count

$params = @{
    StartTime    = $start
    EndTime      = $end
    OutputFormat = 'Json'
    PageSize     = 5000
    Filter1      = @('Activity') + $Activity
}

$total = 0
$byLabel = @{}; $byWl = @{}; $byHow = @{}; $byAct = @{}; $bySite = @{}
$page = 0
Write-Host ("Reading Activity explorer {0:dd/MM/yyyy HH:mm} to {1:dd/MM/yyyy HH:mm} ({2})..." -f $start, $end, ($Activity -join ', ')) -ForegroundColor Cyan
do {
    $page++
    $res = Invoke-WithRetry -What "page $page" -Script { Export-ActivityExplorerData @params -ErrorAction Stop }
    $recs = if ($res.ResultData) { @($res.ResultData | ConvertFrom-Json) } else { @() }
    foreach ($r in $recs) {
        $total++
        $label = Resolve-Label ([string]$r.SensitivityLabel)
        $wl    = if ($r.Workload) { [string]$r.Workload } else { '(Unknown)' }
        $how   = if ($r.HowApplied) { [string]$r.HowApplied } else { '(Not recorded)' }
        $act   = [string]$r.Activity
        $site  = Get-SiteFromPath -Path ([string]$r.FilePath) -Wl $wl

        $byLabel[$label] = 1 + [int]$byLabel[$label]
        $byWl[$wl] = 1 + [int]$byWl[$wl]
        $byHow[$how] = 1 + [int]$byHow[$how]
        $byAct[$act] = 1 + [int]$byAct[$act]
        $k = "$site`t$label"
        $bySite[$k] = 1 + [int]$bySite[$k]
    }
    Write-Progress -Activity 'Reading Activity explorer' -Status ("{0:N0} label activities, page {1}" -f $total, $page)
    $params.PageCookie = $res.WaterMark
} while (-not $res.LastPage -and $res.WaterMark -and $recs.Count -gt 0 -and $page -lt $MaxPages)
Write-Progress -Activity 'Reading Activity explorer' -Completed
if ($page -ge $MaxPages) { Write-Warning "Stopped at $MaxPages pages ($total activities). Re-run with a higher -MaxPages for the full count." }

# ---------------------------------------------------------------- tables

function ConvertTo-Rows {
    param($Map, [string]$NameCol)
    $Map.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object {
        [pscustomobject]@{ $NameCol = $_.Key; Count = [int64]$_.Value }
    }
}
function Get-Count { param($Map, [string]$Pattern)
    [int64](($Map.GetEnumerator() | Where-Object { $_.Key -match $Pattern } | Measure-Object Value -Sum).Sum)
}

$summary = @(
    [pscustomobject]@{ Metric = 'Total labelled items';     Value = [int64]$total }
    [pscustomobject]@{ Metric = 'Auto-labelled items';      Value = (Get-Count $byHow '^Auto') }
    [pscustomobject]@{ Metric = 'Manually labelled items';  Value = (Get-Count $byHow '^Manual') }
    [pscustomobject]@{ Metric = 'Labelled by default';      Value = (Get-Count $byHow '^Default') }
    [pscustomobject]@{ Metric = 'How applied not recorded'; Value = (Get-Count $byHow '^\(Not recorded\)$|^None$') }
)
$labelRows = ConvertTo-Rows $byLabel 'Label'
$wlRows    = ConvertTo-Rows $byWl 'Workload'
$howRows   = ConvertTo-Rows $byHow 'HowApplied'
$actRows   = ConvertTo-Rows $byAct 'Activity'
$siteRows  = $bySite.GetEnumerator() | ForEach-Object {
    $p = $_.Key -split "`t"
    [pscustomobject]@{ Site = $p[0]; Label = $p[1]; Count = [int64]$_.Value }
} | Sort-Object Site, @{ Expression = 'Count'; Descending = $true }

$summary   | Format-Table -AutoSize | Out-Host
$labelRows | Format-Table -AutoSize | Out-Host
$wlRows    | Format-Table -AutoSize | Out-Host
$howRows   | Format-Table -AutoSize | Out-Host

$about = @(
    [pscustomobject]@{ Item = 'Run at';     Value = (Get-Date -Format 'dd/MM/yyyy HH:mm') }
    [pscustomobject]@{ Item = 'Period';     Value = ('{0:dd/MM/yyyy HH:mm} to {1:dd/MM/yyyy HH:mm} ({2} days)' -f $start, $end, $Days) }
    [pscustomobject]@{ Item = 'Source';     Value = 'Microsoft Purview Activity explorer (Export-ActivityExplorerData), the source behind the Information Protection dashboard' }
    [pscustomobject]@{ Item = 'Activities'; Value = (($actRows | ForEach-Object { "$($_.Activity): $($_.Count)" }) -join '; ') }
    [pscustomobject]@{ Item = 'Note';       Value = 'Counts match the Purview dashboard for the same period. The dashboard''s 7-day window moves, so numbers taken at different times differ slightly.' }
)

# ---------------------------------------------------------------- save

if (-not (Test-Path $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder | Out-Null }
$sheets = [ordered]@{
    'Summary'        = $summary
    'By label'       = $labelRows
    'By workload'    = $wlRows
    'By how applied' = $howRows
    'By site'        = $siteRows
    'About'          = $about
}

$useExcel = -not $Csv -and (Get-Module -ListAvailable ImportExcel)
if (-not $Csv -and -not $useExcel) { Write-Warning 'ImportExcel module not found, so saving CSV files instead. Install-Module ImportExcel -Scope CurrentUser' }

if ($useExcel) {
    Import-Module ImportExcel
    $xlsx = Join-Path $OutFolder "LabelActivity-$stamp.xlsx"
    foreach ($name in $sheets.Keys) {
        $data = @($sheets[$name])
        if (-not $data) { continue }
        if ($name -eq 'About') {
            $data | Export-Excel -Path $xlsx -WorksheetName $name -AutoSize -BoldTopRow
        }
        else {
            $data | Export-Excel -Path $xlsx -WorksheetName $name -TableName ($name -replace '[^A-Za-z]', '') -TableStyle Medium2 -AutoSize -FreezeTopRow -BoldTopRow
        }
    }
    Write-Host "Saved: $xlsx" -ForegroundColor Green
}
else {
    foreach ($name in $sheets.Keys) {
        $p = Join-Path $OutFolder ("LabelActivity-{0}-{1}.csv" -f ($name -replace '\s', ''), $stamp)
        @($sheets[$name]) | Export-Csv -Path $p -Encoding utf8
        Write-Host "Saved: $p"
    }
}
