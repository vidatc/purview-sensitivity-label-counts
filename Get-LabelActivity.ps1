<#
.SYNOPSIS
    Rebuilds the Purview Information Protection dashboard numbers (label activity) from Activity explorer.

.DESCRIPTION
    The Purview dashboard ("Key metrics", "Label distribution and adoption") is built from
    Activity explorer: every time a label is applied or changed. This script pulls the same events
    with Export-ActivityExplorerData and summarises them:

      - Summary: labelled items, auto-labelled, manually labelled, labelled by default
      - By label: events, distinct items, and items whose latest label in the period is this one
      - By how applied, by workload, by label and how applied, by site

    Nothing is changed. Activity explorer keeps about 30 days of history.

    Needs:
      - PowerShell 7 and ExchangeOnlineManagement 3.x
      - An account that can open Activity explorer in Purview (for example Compliance Administrator
        or an Information Protection role). Without it Export-ActivityExplorerData is missing.
      - ImportExcel for the Excel workbook (otherwise CSV files)

.PARAMETER Days
    How many days back from now. Default 30 (Activity explorer's limit). Ignored if -StartDate is set.

.PARAMETER StartDate
    Start of the period. Use with -EndDate (default: now).

.PARAMETER EndDate
    End of the period. Default: now.

.PARAMETER Activity
    Activity explorer activities to include. Default: LabelApplied, LabelChanged.

.PARAMETER Workload
    Only these workloads (SharePoint, OneDrive, Exchange, Endpoint). Default: all.

.PARAMETER SaveRaw
    Also save every event as JSON lines (can be large) so the raw fields can be checked.

.PARAMETER Csv
    Save CSV files instead of an Excel workbook.

.EXAMPLE
    .\Get-LabelActivity.ps1

.EXAMPLE
    .\Get-LabelActivity.ps1 -Days 7 -SaveRaw
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 30)]
    [int]$Days = 30,

    [datetime]$StartDate,

    [datetime]$EndDate,

    [string[]]$Activity = @('LabelApplied', 'LabelChanged'),

    [ValidateSet('SharePoint', 'OneDrive', 'Exchange', 'Endpoint')]
    [string[]]$Workload,

    [string]$UserPrincipalName,

    [switch]$SkipConnect,

    [switch]$SaveRaw,

    [switch]$Csv,

    [string]$OutFolder = $PSScriptRoot
)

$ErrorActionPreference = 'Stop'
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$end = if ($EndDate) { $EndDate } else { Get-Date }
$start = if ($StartDate) { $StartDate } else { $end.AddDays(-$Days) }
if ($start -ge $end) { throw 'StartDate must be before EndDate.' }

# ---------------------------------------------------------------- helpers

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

# First non-empty value among several possible field names.
function Get-Field {
    param($Rec, [string[]]$Names)
    foreach ($n in $Names) {
        $p = $Rec.PSObject.Properties[$n]
        if ($p -and $null -ne $p.Value -and "$($p.Value)" -ne '') { return $p.Value }
    }
    return $null
}

function Get-HowCategory {
    param([string]$How)
    if (-not $How) { return 'Unknown' }
    switch -Regex ($How) {
        'auto|policy|service|simulation' { return 'Auto-labelling' }
        'default'                        { return 'Default label' }
        'manual|standard|privileged|user|recommend|mandatory' { return 'Manual' }
        default                          { return "Other ($How)" }
    }
}

function Get-SiteFromPath {
    param([string]$Path, [string]$Wl, [string]$Device)
    if ($Path -match '^(https://[^/]+/(sites|teams|personal)/[^/]+)') { return $Matches[1] }
    if ($Path -match '^(https://[^/]+)/') { return $Matches[1] }
    if ($Wl -eq 'Exchange') { return '(Exchange)' }
    if ($Wl -eq 'Endpoint') { if ($Device) { return "(Device) $Device" } else { return '(Endpoint)' } }
    return '(Unknown)'
}

$guidRx = '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$'

# Field names Activity explorer may use. The first one present wins.
$F = @{
    Activity = 'Activity'
    Workload = 'Workload'
    LabelId  = 'SensitivityLabelId', 'LabelId', 'SensitivityLabel'
    LabelNm  = 'SensitivityLabelName', 'LabelName', 'SensitivityLabel'
    How      = 'HowApplied', 'HowAppliedDetail', 'LabelEventType', 'LabelAppliedBy', 'ApplicationMode'
    Item     = 'FilePath', 'ObjectId', 'TargetFilePath', 'ItemName', 'EmailId', 'MessageId', 'Id'
    Time     = 'Happened', 'CreationTime', 'TimeStamp', 'Timestamp'
    Device   = 'DeviceName', 'Device'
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
    throw 'Export-ActivityExplorerData is not available in this session. The account needs a role that can open Activity explorer in Purview (for example Compliance Administrator). Add it, wait for it to apply, then reconnect.'
}

# ---------------------------------------------------------------- labels (GUID -> name)

Write-Host 'Reading sensitivity labels...' -ForegroundColor Cyan
$labelName = @{}
try {
    $all = @(Get-Label)
    $byKey = @{}
    foreach ($l in $all) { $byKey[[string]$l.Guid] = $l; if ($l.Name) { $byKey[[string]$l.Name] = $l } }
    foreach ($l in $all) {
        $parent = if ($l.ParentId) { $byKey[[string]$l.ParentId] } else { $null }
        $labelName[([string]$l.Guid).ToLower()] = if ($parent) { "$($parent.DisplayName) / $($l.DisplayName)" } else { $l.DisplayName }
    }
}
catch { Write-Warning "Get-Label failed, so labels will show as GUIDs: $($_.Exception.Message)" }

function Resolve-Label {
    param($Rec)
    $id = Get-Field $Rec $F.LabelId
    if ($id -and "$id" -match $guidRx) {
        $n = $labelName[("$id").ToLower()]
        if ($n) { return $n }
        $nm = Get-Field $Rec $F.LabelNm
        if ($nm -and "$nm" -notmatch $guidRx) { return [string]$nm }
        return [string]$id
    }
    $nm = Get-Field $Rec $F.LabelNm
    if ($nm) { return [string]$nm }
    if ($id) { return [string]$id }
    return '(No label)'
}

# ---------------------------------------------------------------- pull events

$params = @{
    StartTime    = $start
    EndTime      = $end
    OutputFormat = 'Json'
    PageSize     = 5000
    Filter1      = @('Activity') + $Activity
}
if ($Workload) { $params.Filter2 = @('Workload') + $Workload }

if (-not (Test-Path $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder | Out-Null }
$rawPath = Join-Path $OutFolder "LabelActivity-Raw-$stamp.jsonl"
if ($SaveRaw) { $rawWriter = [System.IO.StreamWriter]::new($rawPath, $false, [System.Text.UTF8Encoding]::new($false)) }

# Aggregates
$events      = 0
$fieldsSeen  = [System.Collections.Generic.HashSet[string]]::new()
$howRawSeen  = @{}
$byKey4      = @{}   # label|how|workload|site -> event count
$itemsAll    = [System.Collections.Generic.HashSet[string]]::new()
$itemsLabel  = @{}   # label -> HashSet of items
$itemsHow    = @{}   # how -> HashSet
$itemsWl     = @{}   # workload -> HashSet
$latest      = @{}   # item -> @{ Time; Label }

function Add-ToSet { param($Map, $Key, $Item)
    if (-not $Map.ContainsKey($Key)) { $Map[$Key] = [System.Collections.Generic.HashSet[string]]::new() }
    [void]$Map[$Key].Add($Item)
}

Write-Host ("Pulling Activity explorer events {0:dd/MM/yyyy HH:mm} to {1:dd/MM/yyyy HH:mm} ({2})..." -f $start, $end, ($Activity -join ', ')) -ForegroundColor Cyan
$page = 0
do {
    $page++
    $res = Invoke-WithRetry -What "page $page" -Script { Export-ActivityExplorerData @params -ErrorAction Stop }
    $recs = @()
    if ($res.ResultData) { $recs = @($res.ResultData | ConvertFrom-Json) }

    foreach ($r in $recs) {
        $events++
        if ($fieldsSeen.Count -lt 500) { foreach ($p in $r.PSObject.Properties.Name) { [void]$fieldsSeen.Add($p) } }
        if ($SaveRaw) { $rawWriter.WriteLine(($r | ConvertTo-Json -Compress -Depth 6)) }

        $label  = Resolve-Label $r
        $howRaw = [string](Get-Field $r $F.How)
        $how    = Get-HowCategory $howRaw
        if ($howRaw) { $howRawSeen[$howRaw] = 1 + [int]$howRawSeen[$howRaw] }
        $wl     = [string](Get-Field $r $F.Workload); if (-not $wl) { $wl = '(Unknown)' }
        $item   = [string](Get-Field $r $F.Item);     if (-not $item) { $item = "(event $events)" }
        $site   = Get-SiteFromPath -Path $item -Wl $wl -Device ([string](Get-Field $r $F.Device))
        $t      = Get-Field $r $F.Time
        $time   = try { [datetime]$t } catch { [datetime]::MinValue }

        $k = "$label`t$how`t$wl`t$site"
        $byKey4[$k] = 1 + [int]$byKey4[$k]
        [void]$itemsAll.Add($item)
        Add-ToSet $itemsLabel $label $item
        Add-ToSet $itemsHow $how $item
        Add-ToSet $itemsWl $wl $item
        $prev = $latest[$item]
        if (-not $prev -or $time -ge $prev.Time) { $latest[$item] = @{ Time = $time; Label = $label } }
    }

    Write-Progress -Activity 'Reading Activity explorer' -Status ("{0:N0} events, page {1}" -f $events, $page)
    $params.PageCookie = $res.WaterMark
} while (-not $res.LastPage -and $res.WaterMark -and $recs.Count -gt 0)
Write-Progress -Activity 'Reading Activity explorer' -Completed
if ($SaveRaw) { $rawWriter.Dispose() }

if ($events -eq 0) {
    Write-Warning 'No events came back for this period and filter.'
}

# Warn if the fields we rely on weren't there, so the mapping can be fixed after the first run.
foreach ($need in 'LabelId', 'How', 'Item') {
    if (-not ($F[$need] | Where-Object { $fieldsSeen.Contains($_) })) {
        Write-Warning "None of these fields were in the data: $($F[$need] -join ', '). Re-run with -SaveRaw and check the field names."
    }
}

# ---------------------------------------------------------------- summarise

$split = foreach ($kv in $byKey4.GetEnumerator()) {
    $p = $kv.Key -split "`t"
    [pscustomobject]@{ Label = $p[0]; HowApplied = $p[1]; Workload = $p[2]; Site = $p[3]; Events = [int64]$kv.Value }
}

$latestByLabel = @{}
foreach ($v in $latest.Values) { $latestByLabel[$v.Label] = 1 + [int]$latestByLabel[$v.Label] }

$byLabel = $split | Group-Object Label | ForEach-Object {
    [pscustomobject]@{
        Label              = $_.Name
        Events             = [int64]($_.Group | Measure-Object Events -Sum).Sum
        DistinctItems      = $itemsLabel[$_.Name].Count
        ItemsLatestIsLabel = [int64]$latestByLabel[$_.Name]
    }
} | Sort-Object Events -Descending

$byHow = $split | Group-Object HowApplied | ForEach-Object {
    [pscustomobject]@{ HowApplied = $_.Name; Events = [int64]($_.Group | Measure-Object Events -Sum).Sum; DistinctItems = $itemsHow[$_.Name].Count }
} | Sort-Object Events -Descending

$byWl = $split | Group-Object Workload | ForEach-Object {
    [pscustomobject]@{ Workload = $_.Name; Events = [int64]($_.Group | Measure-Object Events -Sum).Sum; DistinctItems = $itemsWl[$_.Name].Count }
} | Sort-Object Events -Descending

$byLabelHow = $split | Group-Object Label, HowApplied | ForEach-Object {
    [pscustomobject]@{ Label = $_.Group[0].Label; HowApplied = $_.Group[0].HowApplied; Events = [int64]($_.Group | Measure-Object Events -Sum).Sum }
} | Sort-Object Label, HowApplied

$bySite = $split | Group-Object Site, Workload, Label | ForEach-Object {
    [pscustomobject]@{ Site = $_.Group[0].Site; Workload = $_.Group[0].Workload; Label = $_.Group[0].Label; Events = [int64]($_.Group | Measure-Object Events -Sum).Sum }
} | Sort-Object Site, Label

function Get-HowItems { param($Name) if ($itemsHow.ContainsKey($Name)) { $itemsHow[$Name].Count } else { 0 } }
$summary = @(
    [pscustomobject]@{ Metric = 'Total labelled items (distinct)'; Value = $itemsAll.Count }
    [pscustomobject]@{ Metric = 'Auto-labelled items';             Value = (Get-HowItems 'Auto-labelling') }
    [pscustomobject]@{ Metric = 'Manually labelled items';         Value = (Get-HowItems 'Manual') }
    [pscustomobject]@{ Metric = 'Labelled by default';             Value = (Get-HowItems 'Default label') }
    [pscustomobject]@{ Metric = 'How applied unknown';             Value = (Get-HowItems 'Unknown') }
    [pscustomobject]@{ Metric = 'Label events (all)';              Value = $events }
)

# ---------------------------------------------------------------- show

$summary | Format-Table -AutoSize | Out-Host
$byLabel | Format-Table -AutoSize | Out-Host
$byWl    | Format-Table -AutoSize | Out-Host
if ($howRawSeen.Count) {
    Write-Host 'How-applied values seen (raw -> grouped):' -ForegroundColor Cyan
    $howRawSeen.GetEnumerator() | Sort-Object Value -Descending |
        ForEach-Object { [pscustomobject]@{ Raw = $_.Key; Grouped = (Get-HowCategory $_.Key); Events = $_.Value } } |
        Format-Table -AutoSize | Out-Host
}

$about = @(
    [pscustomobject]@{ Item = 'Run at';     Value = (Get-Date -Format 'dd/MM/yyyy HH:mm') }
    [pscustomobject]@{ Item = 'Period';     Value = ('{0:dd/MM/yyyy HH:mm} to {1:dd/MM/yyyy HH:mm}' -f $start, $end) }
    [pscustomobject]@{ Item = 'Source';     Value = 'Microsoft Purview Activity explorer (Export-ActivityExplorerData), same data as the Information Protection dashboard' }
    [pscustomobject]@{ Item = 'Activities'; Value = ($Activity -join ', ') }
    [pscustomobject]@{ Item = 'Workloads';  Value = if ($Workload) { $Workload -join ', ' } else { 'All' } }
    [pscustomobject]@{ Item = 'Note';       Value = 'Counts labelling activity in the period, not every labelled file. Distinct items = unique file/email paths. "Items latest is label" = items whose most recent label event in the period set this label.' }
    [pscustomobject]@{ Item = 'Fields seen'; Value = (($fieldsSeen | Sort-Object) -join ', ') }
)

# ---------------------------------------------------------------- save

$sheets = [ordered]@{
    'Summary'          = $summary
    'By label'         = $byLabel
    'By how applied'   = $byHow
    'By workload'      = $byWl
    'By label and how' = $byLabelHow
    'By site'          = $bySite
    'About'            = $about
}

$useExcel = -not $Csv -and (Get-Module -ListAvailable ImportExcel)
if (-not $Csv -and -not $useExcel) { Write-Warning 'ImportExcel module not found, so saving CSV files instead. Install-Module ImportExcel -Scope CurrentUser' }

if ($useExcel) {
    Import-Module ImportExcel
    $xlsx = Join-Path $OutFolder "LabelActivity-$stamp.xlsx"
    foreach ($name in $sheets.Keys) {
        $data = @($sheets[$name])
        if (-not $data) { continue }
        $tbl = ($name -replace '[^A-Za-z]', '')
        if ($name -eq 'About') {
            $data | Export-Excel -Path $xlsx -WorksheetName $name -AutoSize -BoldTopRow
        }
        else {
            $data | Export-Excel -Path $xlsx -WorksheetName $name -TableName $tbl -TableStyle Medium2 -AutoSize -FreezeTopRow -BoldTopRow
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
if ($SaveRaw) { Write-Host "Raw events: $rawPath" }
