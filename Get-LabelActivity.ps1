<#
.SYNOPSIS
    Rebuilds the Purview Information Protection dashboard numbers (label activity) from the Unified audit log.

.DESCRIPTION
    Pulls sensitivity label events from the Unified audit log with Search-UnifiedAuditLog and
    summarises them like the Purview dashboard ("Key metrics", "Label distribution and adoption"):

      - Summary: labelled items, auto-labelled, manually labelled, labelled by default
      - By label: events, distinct items, and items whose latest label in the period is this one
      - By how applied, by workload, by label and how applied, by site

    Events read (names from Microsoft's audit activity list):
      - FileSensitivityLabelApplied, FileSensitivityLabelChanged
        (Office for the web, SharePoint details pane, Teams Files tab, auto-labelling policies)
      - SensitivityLabelApplied, SensitivityLabelUpdated (Microsoft 365 desktop and mobile apps)
      - RecordType MIPLabel (emails labelled in the Exchange transport pipeline)
      - RecordType MipAutoLabelSharePointItem (auto-labelling policies in SharePoint and OneDrive).
        Simulation matches (RuleMode "Audit", no LabelId) are skipped: they aren't labels.

    Search-UnifiedAuditLog returns at most 50,000 records per search, so the period is split into
    smaller time slices automatically until each slice is under the limit.

    Nothing is changed.

    Needs:
      - PowerShell 7 and ExchangeOnlineManagement 3.x
      - An account with the "View-Only Audit Logs" or "Audit Logs" role in Exchange Online
      - ImportExcel for the Excel workbook (otherwise CSV files)

.PARAMETER Days
    How many days back from now. Default 30. Ignored if -StartDate is set.

.PARAMETER StartDate
    Start of the period. Use with -EndDate (default: now).

.PARAMETER EndDate
    End of the period. Default: now.

.PARAMETER Operations
    Audit operations to read. Default: FileSensitivityLabelApplied, FileSensitivityLabelChanged,
    SensitivityLabelApplied, SensitivityLabelUpdated.

.PARAMETER NoEmail
    Skip email label events (RecordType MIPLabel).

.PARAMETER NoAutoLabelRecords
    Skip auto-labelling policy records (RecordType MipAutoLabelSharePointItem).

.PARAMETER SaveRaw
    Also save every audit record's AuditData as JSON lines (can be large).

.PARAMETER Csv
    Save CSV files instead of an Excel workbook.

.EXAMPLE
    .\Get-LabelActivity.ps1

.EXAMPLE
    .\Get-LabelActivity.ps1 -Days 7 -SaveRaw
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 180)]
    [int]$Days = 30,

    [datetime]$StartDate,

    [datetime]$EndDate,

    [string[]]$Operations = @('FileSensitivityLabelApplied', 'FileSensitivityLabelChanged', 'SensitivityLabelApplied', 'SensitivityLabelUpdated'),

    [switch]$NoEmail,

    [switch]$NoAutoLabelRecords,

    [string]$UserPrincipalName,

    [switch]$SkipConnect,

    [switch]$SaveRaw,

    [switch]$Csv,

    [string]$OutFolder = $PSScriptRoot,

    # Records per search before a time slice is split. Search-UnifiedAuditLog stops at 50,000.
    [int]$SliceLimit = 45000
)

$ErrorActionPreference = 'Stop'
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$end = if ($EndDate) { $EndDate } else { Get-Date }
$start = if ($StartDate) { $StartDate } else { $end.AddDays(-$Days) }
if ($start -ge $end) { throw 'StartDate must be before EndDate.' }

# ---------------------------------------------------------------- helpers

function Invoke-WithRetry {
    param([scriptblock]$Script, [string]$What)
    $waits = 15, 45, 120, 300
    for ($i = 0; ; $i++) {
        try { return & $Script }
        catch {
            $msg = $_.Exception.Message
            $transient = $msg -match 'throttl|too many|429|timed? ?out|temporar|service unavailable|503|try again|server side error'
            if (-not $transient -or $i -ge $waits.Count) { throw }
            Write-Warning "$What : $msg  (retry in $($waits[$i]) s)"
            Start-Sleep -Seconds $waits[$i]
        }
    }
}

# Value at a dotted path (e.g. 'SensitivityLabelEventData.ActionSource'), or $null.
function Get-PathValue {
    param($Obj, [string]$Path)
    $cur = $Obj
    foreach ($part in $Path.Split('.')) {
        if ($null -eq $cur) { return $null }
        $p = $cur.PSObject.Properties[$part]
        if (-not $p) { return $null }
        $cur = $p.Value
    }
    return $cur
}

# First non-empty value among several possible field paths. Returns @(value, path).
function Get-Field {
    param($Obj, [string[]]$Paths)
    foreach ($n in $Paths) {
        $v = Get-PathValue $Obj $n
        if ($null -ne $v -and "$v" -ne '') { return , @($v, $n) }
    }
    return , @($null, $null)
}

# Groups a raw "how applied" value into the dashboard's three buckets.
# Email (MIPLabel) ApplicationMode is documented: Privileged = manual, Standard = automatic.
# The numeric ActionSource mapping (1 default, 2 auto, 3 manual, 4 recommended) is not documented
# by Microsoft and must be checked against the first real run.
function Get-HowCategory {
    param([string]$How, [bool]$SystemUser)
    if ($How -match '^\d+$') {
        switch ([int]$How) {
            1 { return 'Default label' }
            2 { return 'Auto-labelling' }
            3 { return 'Manual' }
            4 { return 'Manual' }
        }
    }
    switch -Regex ($How) {
        'default'                          { return 'Default label' }
        'auto|policy|service|standard'     { return 'Auto-labelling' }
        'manual|privileged|user|recommend|mandatory' { return 'Manual' }
    }
    if ($SystemUser) { return 'System (auto or default)' }
    if (-not $How) { return 'Unknown' }
    return "Other ($How)"
}

function Get-SiteFromPath {
    param([string]$Path, [string]$SiteUrl, [string]$Wl)
    if ($SiteUrl) { return $SiteUrl.TrimEnd('/') }
    if ($Path -match '^(https://[^/]+/(sites|teams|personal)/[^/]+)') { return $Matches[1] }
    if ($Path -match '^(https://[^/]+)/') { return $Matches[1] }
    if ($Wl -eq 'Exchange') { return '(Exchange)' }
    return '(Unknown)'
}

$guidRx = '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$'
$systemRx = 'app@sharepoint|sharepoint\\system|^nt authority|serviceprincipal|^s-1-|@microsoft\.com$|^Microsoft'

# AuditData field paths. The first one present wins.
$F = @{
    LabelId = 'SensitivityLabelId', 'SensitivityLabelEventData.SensitivityLabelId', 'LabelId', 'AppliedSensitivityLabelId', 'TargetLabelId', 'DestinationLabel'
    LabelNm = 'LabelName', 'SensitivityLabelName'
    How     = 'SensitivityLabelEventData.ActionSource', 'ActionSource', 'ApplicationMode'
    Item    = 'SharePointMetaData.FilePathUrl', 'ObjectId', 'ItemName', 'SourceFileName'
    Site    = 'SiteUrl', 'SharePointMetaData.SiteCollectionUrl'
    Wl      = 'Workload'
}

# ---------------------------------------------------------------- connect

if (-not $SkipConnect) {
    if (-not (Get-Module -ListAvailable ExchangeOnlineManagement)) {
        throw 'ExchangeOnlineManagement module not found. Install-Module ExchangeOnlineManagement -Scope CurrentUser'
    }
    Import-Module ExchangeOnlineManagement
    Write-Host 'Connecting to Exchange Online (audit log)...' -ForegroundColor Cyan
    if ($UserPrincipalName) { Connect-ExchangeOnline -UserPrincipalName $UserPrincipalName -ShowBanner:$false }
    else { Connect-ExchangeOnline -ShowBanner:$false }
}

if (-not (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue)) {
    throw 'Search-UnifiedAuditLog is not available. The account needs the "View-Only Audit Logs" or "Audit Logs" role in Exchange Online.'
}

# ---------------------------------------------------------------- labels (GUID -> name)

# Get-Label lives in Security & Compliance PowerShell. Try it; fall back to GUIDs.
$labelName = @{}
if (-not (Get-Command Get-Label -ErrorAction SilentlyContinue) -and -not $SkipConnect) {
    try {
        Write-Host 'Connecting to Security & Compliance PowerShell for label names...' -ForegroundColor Cyan
        if ($UserPrincipalName) { Connect-IPPSSession -UserPrincipalName $UserPrincipalName -ShowBanner:$false }
        else { Connect-IPPSSession -ShowBanner:$false }
    }
    catch { Write-Warning "Couldn't connect for label names, so labels may show as GUIDs: $($_.Exception.Message)" }
}
if (Get-Command Get-Label -ErrorAction SilentlyContinue) {
    try {
        $all = @(Get-Label)
        $byKey = @{}
        foreach ($l in $all) { $byKey[[string]$l.Guid] = $l; if ($l.Name) { $byKey[[string]$l.Name] = $l } }
        foreach ($l in $all) {
            $parent = if ($l.ParentId) { $byKey[[string]$l.ParentId] } else { $null }
            $labelName[([string]$l.Guid).ToLower()] = if ($parent) { "$($parent.DisplayName) / $($l.DisplayName)" } else { $l.DisplayName }
        }
    }
    catch { Write-Warning "Get-Label failed, so labels may show as GUIDs: $($_.Exception.Message)" }
}

function Resolve-Label {
    param($Ad)
    $id = (Get-Field $Ad $F.LabelId)[0]
    if ($id -and "$id" -match $guidRx) {
        $n = $labelName[("$id").ToLower()]
        if ($n) { return $n }
    }
    $nm = (Get-Field $Ad $F.LabelNm)[0]
    if ($nm) { return [string]$nm }
    if ($id) { return [string]$id }
    return '(No label)'
}

# ---------------------------------------------------------------- search, sliced by time

# Each search: a probe for ResultCount, then paging with ReturnLargeSet. Slices with more than
# $SliceLimit hits are split in half until they fit.
function Get-AuditRecords {
    param([datetime]$From, [datetime]$To, [hashtable]$Filter, [string]$What)

    $probe = Invoke-WithRetry -What "$What count" -Script {
        Search-UnifiedAuditLog -StartDate $From -EndDate $To @Filter -ResultSize 1 -SessionId ([guid]::NewGuid().ToString()) -ErrorAction Stop
    }
    $count = if ($probe) { [int](@($probe)[0].ResultCount) } else { 0 }
    if ($count -eq 0) { return }

    if ($count -gt $SliceLimit -and ($To - $From).TotalMinutes -gt 1) {
        $mid = $From.AddTicks([long](($To - $From).Ticks / 2))
        Get-AuditRecords -From $From -To $mid -Filter $Filter -What $What
        Get-AuditRecords -From $mid -To $To -Filter $Filter -What $What
        return
    }
    if ($count -gt $SliceLimit) { Write-Warning "$What : $count records in one minute at $From. Only the first 50,000 can be read." }

    $sid = [guid]::NewGuid().ToString()
    $got = 0
    while ($true) {
        $page = @(Invoke-WithRetry -What "$What page" -Script {
            Search-UnifiedAuditLog -StartDate $From -EndDate $To @Filter -ResultSize 5000 -SessionId $sid -SessionCommand ReturnLargeSet -ErrorAction Stop
        })
        if (-not $page -or $page.Count -eq 0) { break }
        $page
        $got += $page.Count
        Write-Progress -Activity "Reading audit log: $What" -Status ("{0:dd/MM HH:mm} to {1:dd/MM HH:mm}: {2:N0} of {3:N0}" -f $From, $To, $got, $count)
        if ($got -ge $count) { break }
    }
}

# ---------------------------------------------------------------- aggregate

if (-not (Test-Path $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder | Out-Null }
$rawPath = Join-Path $OutFolder "LabelActivity-Raw-$stamp.jsonl"
if ($SaveRaw) { $rawWriter = [System.IO.StreamWriter]::new($rawPath, $false, [System.Text.UTF8Encoding]::new($false)) }
# Always keep a few records of each operation, so field names can be checked without -SaveRaw.
$samplePath = Join-Path $OutFolder "LabelActivity-Sample-$stamp.jsonl"
$sampleWriter = [System.IO.StreamWriter]::new($samplePath, $false, [System.Text.UTF8Encoding]::new($false))
$sampleCount = @{}

$seenIds    = [System.Collections.Generic.HashSet[string]]::new()
$events     = 0
$dupes      = 0
$simSkipped = 0
$fieldsSeen = [System.Collections.Generic.HashSet[string]]::new()
$howRawSeen = @{}
$howPathSeen = @{}
$opsSeen    = @{}
$byKey4     = @{}
$itemsAll   = [System.Collections.Generic.HashSet[string]]::new()
$itemsLabel = @{}
$itemsHow   = @{}
$itemsWl    = @{}
$latest     = @{}

function Add-ToSet { param($Map, $Key, $Item)
    if (-not $Map.ContainsKey($Key)) { $Map[$Key] = [System.Collections.Generic.HashSet[string]]::new() }
    [void]$Map[$Key].Add($Item)
}

function Add-Record {
    param($Rec)
    $id = [string]$Rec.Identity
    if ($id -and -not $seenIds.Add($id)) { $script:dupes++; return }   # ReturnLargeSet can repeat records

    $ad = $Rec.AuditData | ConvertFrom-Json
    $rt = [string]$Rec.RecordType
    # Auto-labelling simulation: the policy matched the file but applied no label.
    if ($rt -match 'MipAutoLabel' -and ($ad.RuleMode -eq 'Audit' -or -not $ad.LabelId)) {
        $script:simSkipped++
        if ([int]$sampleCount['(simulation)'] -lt 5) {
            $sampleCount['(simulation)'] = 1 + [int]$sampleCount['(simulation)']
            $sampleWriter.WriteLine((@{ RecordType = $rt; Operation = [string]$Rec.Operations; Skipped = 'simulation'; AuditData = $ad } | ConvertTo-Json -Compress -Depth 8))
        }
        return
    }
    $script:events++
    if ($fieldsSeen.Count -lt 500) { foreach ($p in $ad.PSObject.Properties.Name) { [void]$fieldsSeen.Add($p) } }
    if ($SaveRaw) { $rawWriter.WriteLine($Rec.AuditData) }

    $op = [string]$Rec.Operations
    $opKey = if ($rt -match 'MipAutoLabel') { "$op ($rt)" } else { $op }
    $opsSeen[$opKey] = 1 + [int]$opsSeen[$opKey]
    if ([int]$sampleCount[$opKey] -lt 5) {
        $sampleCount[$opKey] = 1 + [int]$sampleCount[$opKey]
        $sampleWriter.WriteLine((@{ RecordType = $rt; Operation = $op; AuditData = $ad } | ConvertTo-Json -Compress -Depth 8))
    }

    $label  = Resolve-Label $ad
    $howF   = Get-Field $ad $F.How
    $howRaw = [string]$howF[0]
    if ($howF[1]) { $howPathSeen[$howF[1]] = 1 + [int]$howPathSeen[$howF[1]] }
    $user   = [string]$ad.UserId
    $how    = Get-HowCategory -How $howRaw -SystemUser ($user -match $systemRx)
    if ($rt -match 'MipAutoLabel') { $how = 'Auto-labelling'; $howF = @($howRaw, '(record type)') }   # auto-labelling policy record
    $rawKey = "$($howF[1])=$howRaw | $opKey"
    $howRawSeen[$rawKey] = 1 + [int]$howRawSeen[$rawKey]

    $wl   = [string](Get-Field $ad $F.Wl)[0]; if (-not $wl) { $wl = '(Unknown)' }
    $item = [string](Get-Field $ad $F.Item)[0]; if (-not $item) { $item = "(record $id)" }
    $site = Get-SiteFromPath -Path $item -SiteUrl ([string](Get-Field $ad $F.Site)[0]) -Wl $wl
    $time = try { [datetime]$ad.CreationTime } catch { [datetime]$Rec.CreationDate }

    $k = "$label`t$how`t$wl`t$site"
    $byKey4[$k] = 1 + [int]$byKey4[$k]
    [void]$itemsAll.Add($item)
    Add-ToSet $itemsLabel $label $item
    Add-ToSet $itemsHow $how $item
    Add-ToSet $itemsWl $wl $item
    $prev = $latest[$item]
    if (-not $prev -or $time -ge $prev.Time) { $latest[$item] = @{ Time = $time; Label = $label } }
}

Write-Host ("Reading the audit log {0:dd/MM/yyyy HH:mm} to {1:dd/MM/yyyy HH:mm}..." -f $start, $end) -ForegroundColor Cyan
Get-AuditRecords -From $start -To $end -Filter @{ Operations = $Operations } -What 'file label events' | ForEach-Object { Add-Record $_ }
if (-not $NoEmail) {
    Get-AuditRecords -From $start -To $end -Filter @{ RecordType = 'MIPLabel' } -What 'email label events' | ForEach-Object { Add-Record $_ }
}
if (-not $NoAutoLabelRecords) {
    Get-AuditRecords -From $start -To $end -Filter @{ RecordType = 'MipAutoLabelSharePointItem' } -What 'auto-labelling policy records' | ForEach-Object { Add-Record $_ }
}
Write-Progress -Activity 'Reading audit log' -Completed
if ($SaveRaw) { $rawWriter.Dispose() }
$sampleWriter.Dispose()

if ($events -eq 0) { Write-Warning 'No label events came back for this period. Check the account has an audit role and that auditing is on.' }
foreach ($need in 'LabelId', 'How', 'Item') {
    if ($events -and -not ($F[$need] | Where-Object { $fieldsSeen.Contains($_.Split('.')[0]) })) {
        Write-Warning "None of these fields were in the data: $($F[$need] -join ', '). Re-run with -SaveRaw -Days 1 and check the field names."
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

$howCheck = $howRawSeen.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object {
    $parts = $_.Key -split ' \| ', 2
    $fv = $parts[0] -split '=', 2
    [pscustomobject]@{ Operation = $parts[1]; Field = $fv[0]; RawValue = $fv[1]; GroupedAs = $(if ($fv[0] -eq '(record type)') { 'Auto-labelling' } else { Get-HowCategory -How $fv[1] -SystemUser $false }); Events = $_.Value }
}

function Get-HowItems { param($Name) if ($itemsHow.ContainsKey($Name)) { $itemsHow[$Name].Count } else { 0 } }
$summary = @(
    [pscustomobject]@{ Metric = 'Total labelled items (distinct)'; Value = $itemsAll.Count }
    [pscustomobject]@{ Metric = 'Auto-labelled items';             Value = (Get-HowItems 'Auto-labelling') }
    [pscustomobject]@{ Metric = 'Manually labelled items';         Value = (Get-HowItems 'Manual') }
    [pscustomobject]@{ Metric = 'Labelled by default';             Value = (Get-HowItems 'Default label') }
    [pscustomobject]@{ Metric = 'System, auto or default';         Value = (Get-HowItems 'System (auto or default)') }
    [pscustomobject]@{ Metric = 'How applied unknown';             Value = (Get-HowItems 'Unknown') }
    [pscustomobject]@{ Metric = 'Label events (all)';              Value = $events }
)

# ---------------------------------------------------------------- show

$summary | Format-Table -AutoSize | Out-Host
$byLabel | Format-Table -AutoSize | Out-Host
$byWl    | Format-Table -AutoSize | Out-Host
if ($howCheck) {
    Write-Host 'How-applied values seen (check the grouping):' -ForegroundColor Cyan
    $howCheck | Format-Table -AutoSize | Out-Host
}
if ($dupes) { Write-Host "Skipped $dupes duplicate audit records." }
if ($simSkipped) { Write-Host "Skipped $simSkipped auto-labelling simulation matches (RuleMode Audit, no label applied)." }

$about = @(
    [pscustomobject]@{ Item = 'Run at';      Value = (Get-Date -Format 'dd/MM/yyyy HH:mm') }
    [pscustomobject]@{ Item = 'Period';      Value = ('{0:dd/MM/yyyy HH:mm} to {1:dd/MM/yyyy HH:mm}' -f $start, $end) }
    [pscustomobject]@{ Item = 'Source';      Value = 'Unified audit log (Search-UnifiedAuditLog)' }
    [pscustomobject]@{ Item = 'Operations';  Value = (($Operations + $(if (-not $NoEmail) { 'RecordType MIPLabel (email)' }) + $(if (-not $NoAutoLabelRecords) { 'RecordType MipAutoLabelSharePointItem (auto-labelling policies)' })) -join ', ') }
    [pscustomobject]@{ Item = 'Seen';        Value = (($opsSeen.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { "$($_.Key): $($_.Value)" }) -join '; ') }
    [pscustomobject]@{ Item = 'Note';        Value = 'Counts label applied/changed events in the period, not every labelled file. Distinct items = unique file paths or emails. "Items latest is label" = items whose most recent label event in the period set this label. The how-applied grouping for files is not documented by Microsoft; see the How applied check sheet.' }
    [pscustomobject]@{ Item = 'Simulation matches skipped'; Value = $simSkipped }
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
    'How applied check' = $howCheck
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
Write-Host "Sample records (5 per operation): $samplePath"
if ($SaveRaw) { Write-Host "Raw audit data: $rawPath" }
