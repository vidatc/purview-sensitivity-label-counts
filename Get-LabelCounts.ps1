<#
.SYNOPSIS
    Counts how many files carry each sensitivity label across the whole tenant.

.DESCRIPTION
    Reads the counts from Microsoft Purview Content Explorer (Export-ContentExplorerData),
    which already indexes every labelled item in SharePoint and OneDrive. Nothing is crawled
    and nothing is changed.

    For each label from Get-Label it asks Content Explorer for the total number of items in
    each workload (SharePoint and OneDrive by default) and saves one row per label to an Excel
    workbook (LabelCounts-<date>.xlsx, needs the ImportExcel module) or CSV.

    With -BySite it also adds a "By site" sheet with the counts per site (SharePoint) and per
    OneDrive, using Content Explorer's aggregated view.

    Needs:
      - PowerShell 7 and ExchangeOnlineManagement 3.x
      - The signed-in account in the "Content Explorer List Viewer" role group (Purview portal >
        Settings > Roles and scopes > Role groups). Without it Export-ContentExplorerData is missing.

    Content Explorer numbers can lag behind real life by up to about 7 days.

.PARAMETER Workload
    Which Content Explorer workloads to count. SPO = SharePoint, ODB = OneDrive,
    EXO = Exchange (emails, not files), Teams = Teams messages. Default: SPO, ODB.

.PARAMETER LabelName
    Only count these labels (display name, name or GUID). Default: every label.

.PARAMETER BySite
    Also write per-site / per-OneDrive counts (SPO and ODB only).

.PARAMETER UserPrincipalName
    Admin account to sign in with (Connect-IPPSSession).

.PARAMETER SkipConnect
    Use the Security & Compliance session that's already open.

.PARAMETER OutFolder
    Where the output goes. Default: the script's folder.

.PARAMETER Csv
    Save CSV files instead of an Excel workbook. CSV is also used if the ImportExcel module
    isn't installed.

.EXAMPLE
    .\Get-LabelCounts.ps1 -UserPrincipalName admin@contoso.onmicrosoft.com

.EXAMPLE
    .\Get-LabelCounts.ps1 -SkipConnect -BySite
#>
[CmdletBinding()]
param(
    [ValidateSet('SPO', 'ODB', 'EXO', 'Teams')]
    [string[]]$Workload = @('SPO', 'ODB'),

    [string[]]$LabelName,

    [switch]$BySite,

    [string]$UserPrincipalName,

    [switch]$SkipConnect,

    [string]$OutFolder = $PSScriptRoot,

    [switch]$Csv
)

$ErrorActionPreference = 'Stop'
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'

# ---------------------------------------------------------------- helpers

function Invoke-WithRetry {
    param([scriptblock]$Script, [string]$What)
    $waits = 15, 45, 120
    for ($i = 0; ; $i++) {
        try {
            return & $Script
        }
        catch {
            $msg = $_.Exception.Message
            $transient = $msg -match 'throttl|too many|429|timed? ?out|temporar|service unavailable|503|try again'
            if (-not $transient -or $i -ge $waits.Count) { throw }
            Write-Warning "$What : $msg  (retry in $($waits[$i]) s)"
            Start-Sleep -Seconds $waits[$i]
        }
    }
}

# Returns the total item count for one label in one workload,
# or $null if Content Explorer doesn't recognise the tag name.
function Get-TagCount {
    param([string]$TagName, [string]$Wl)
    try {
        $r = Invoke-WithRetry -What "$TagName / $Wl" -Script {
            Export-ContentExplorerData -TagType Sensitivity -TagName $TagName -Workload $Wl -PageSize 1 -ErrorAction Stop
        }
    }
    catch {
        $msg = $_.Exception.Message
        if ($msg -match 'not found|does not exist|invalid|could not find|isn''t valid|not valid') { return $null }
        throw
    }
    $meta = @($r)[0]
    if ($null -eq $meta -or $null -eq $meta.TotalCount) { return [int64]0 }
    return [int64]$meta.TotalCount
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

if (-not (Get-Command Export-ContentExplorerData -ErrorAction SilentlyContinue)) {
    throw 'Export-ContentExplorerData is not available in this session. Add the account to the "Content Explorer List Viewer" role group, wait for it to apply, then reconnect.'
}

# ---------------------------------------------------------------- labels

Write-Host 'Reading sensitivity labels...' -ForegroundColor Cyan
$allLabels = @(Get-Label | Sort-Object Priority)
if (-not $allLabels) { throw 'Get-Label returned no labels.' }

# ParentId can be the parent's GUID or name, so index both.
$byKey = @{}
foreach ($l in $allLabels) {
    $byKey[[string]$l.Guid] = $l
    if ($l.ImmutableId) { $byKey[[string]$l.ImmutableId] = $l }
    if ($l.Name) { $byKey[[string]$l.Name] = $l }
}
$dupNames = $allLabels | Group-Object DisplayName | Where-Object Count -gt 1 | ForEach-Object Name

$labels = $allLabels
if ($LabelName) {
    $labels = $allLabels | Where-Object {
        $LabelName -contains $_.DisplayName -or $LabelName -contains $_.Name -or $LabelName -contains [string]$_.Guid
    }
    if (-not $labels) { throw "None of these labels were found: $($LabelName -join ', ')" }
}

# ---------------------------------------------------------------- counts

$rows = [System.Collections.Generic.List[object]]::new()
$siteRows = [System.Collections.Generic.List[object]]::new()
$hasAggregate = (Get-Command Export-ContentExplorerData).Parameters.ContainsKey('Aggregate')
if ($BySite -and -not $hasAggregate) {
    Write-Warning 'This module version has no -Aggregate on Export-ContentExplorerData, so -BySite is skipped. Update ExchangeOnlineManagement.'
}

$n = 0
foreach ($l in $labels) {
    $n++
    $parent = if ($l.ParentId) { $byKey[[string]$l.ParentId] } else { $null }
    $fullName = if ($parent) { "$($parent.DisplayName) / $($l.DisplayName)" } else { $l.DisplayName }
    Write-Progress -Activity 'Counting labelled items' -Status $fullName -PercentComplete (100 * $n / $labels.Count)

    # Content Explorer is keyed on the label's display name. Fall back to the internal name.
    $candidates = @($l.DisplayName, $l.Name) | Where-Object { $_ } | Select-Object -Unique

    $row = [ordered]@{
        Label       = $fullName
        ParentLabel = if ($parent) { $parent.DisplayName } else { '' }
        LabelGuid   = [string]$l.Guid
        Priority    = $l.Priority
    }
    $tagUsed = $null
    $notes = @()

    foreach ($wl in $Workload) {
        $count = $null
        # Once a name has worked, try it first for the other workloads.
        $order = if ($tagUsed) { @($tagUsed) + ($candidates | Where-Object { $_ -ne $tagUsed }) } else { $candidates }
        foreach ($c in $order) {
            $x = Get-TagCount -TagName $c -Wl $wl
            if ($null -eq $x) { continue }
            if ($null -eq $count -or $x -gt $count) { $count = $x; $tagUsed = $c }
            if ($x -gt 0) { break }   # 0 with this name: try the other name too
        }
        $row[$wl] = if ($null -eq $count) { '' } else { $count }
        if ($null -eq $count) { $notes += "$wl not recognised" }
    }

    $row['Total'] = [int64]($Workload | ForEach-Object { if ($row[$_] -ne '') { [int64]$row[$_] } else { 0 } } | Measure-Object -Sum).Sum
    $row['TagNameUsed'] = $tagUsed
    if ($dupNames -contains $l.DisplayName) { $notes += 'Display name shared with another label, so counts may include both' }
    if ($l.Disabled) { $notes += 'Label is disabled' }
    $row['Notes'] = $notes -join '; '
    $rows.Add([pscustomobject]$row)

    # Per-site counts
    if ($BySite -and $hasAggregate -and $tagUsed) {
        foreach ($wl in ($Workload | Where-Object { $_ -in 'SPO', 'ODB' })) {
            $cookie = $null
            do {
                $params = @{ TagType = 'Sensitivity'; TagName = $tagUsed; Workload = $wl; Aggregate = $true; PageSize = 5000 }
                if ($cookie) { $params.PageCookie = $cookie }
                $r = @(Invoke-WithRetry -What "$tagUsed / $wl by site" -Script { Export-ContentExplorerData @params -ErrorAction Stop })
                $meta = $r[0]
                foreach ($rec in ($r | Select-Object -Skip 1)) {
                    $o = [ordered]@{ Label = $fullName; Workload = $wl }
                    foreach ($p in $rec.PSObject.Properties) { $o[$p.Name] = $p.Value }
                    $siteRows.Add([pscustomobject]$o)
                }
                $cookie = $meta.PageCookie
            } while ($meta.MorePagesAvailable -eq $true -and $cookie)
        }
    }
}
Write-Progress -Activity 'Counting labelled items' -Completed

# ---------------------------------------------------------------- output

if (-not (Test-Path $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder | Out-Null }

$cols = @('Label') + $Workload + @('Total')
$rows | Format-Table -Property $cols -AutoSize | Out-Host

$grand = [int64]($rows | Measure-Object -Property Total -Sum).Sum
Write-Host ("Labelled items across all labels: {0:N0}" -f $grand) -ForegroundColor Green

$flagged = $rows | Where-Object Notes
if ($flagged) {
    Write-Warning 'Some rows have notes (see the Notes column):'
    $flagged | Format-Table Label, Notes -AutoSize -Wrap | Out-Host
}

# Per-site records can have different properties, so union the column names.
$siteOut = $null
if ($siteRows.Count) {
    $allCols = $siteRows | ForEach-Object { $_.PSObject.Properties.Name } | Select-Object -Unique
    $siteOut = $siteRows | Select-Object -Property $allCols
}

$useExcel = -not $Csv -and (Get-Module -ListAvailable ImportExcel)
if (-not $Csv -and -not $useExcel) {
    Write-Warning 'ImportExcel module not found, so saving CSV files instead. For an Excel workbook: Install-Module ImportExcel -Scope CurrentUser'
}

if ($useExcel) {
    Import-Module ImportExcel
    $xlsx = Join-Path $OutFolder "LabelCounts-$stamp.xlsx"

    # Blank workload cells (label not recognised) stay blank; everything else is a number.
    $totals = @{}
    foreach ($w in @($Workload) + 'Total') { $totals[$w] = 'Sum' }
    $rows | Export-Excel -Path $xlsx -WorksheetName 'Label counts' -TableName 'LabelCounts' -TableStyle Medium2 `
        -AutoSize -FreezeTopRow -BoldTopRow -TableTotalSettings $totals -NumberFormat '#,##0'

    if ($siteOut) {
        $siteOut | Export-Excel -Path $xlsx -WorksheetName 'By site' -TableName 'BySite' -TableStyle Medium2 `
            -AutoSize -FreezeTopRow -BoldTopRow
    }

    $about = @(
        [pscustomobject]@{ Item = 'Run at';            Value = (Get-Date -Format 'dd/MM/yyyy HH:mm') }
        [pscustomobject]@{ Item = 'Source';            Value = 'Microsoft Purview Content Explorer (Export-ContentExplorerData)' }
        [pscustomobject]@{ Item = 'Workloads';         Value = (($Workload | ForEach-Object { @{SPO='SharePoint';ODB='OneDrive';EXO='Exchange';Teams='Teams'}[$_] }) -join ', ') }
        [pscustomobject]@{ Item = 'Labels counted';    Value = $rows.Count }
        [pscustomobject]@{ Item = 'Labelled items';    Value = $grand }
        [pscustomobject]@{ Item = 'Note';              Value = 'Content Explorer counts can be up to about 7 days behind. Only labelled items are counted.' }
    )
    $about | Export-Excel -Path $xlsx -WorksheetName 'About' -AutoSize -BoldTopRow

    Write-Host "Saved: $xlsx"
}
else {
    $outCsv = Join-Path $OutFolder "LabelCounts-$stamp.csv"
    $rows | Export-Csv -Path $outCsv -Encoding utf8
    Write-Host "Saved: $outCsv"
    if ($siteOut) {
        $siteCsv = Join-Path $OutFolder "LabelCounts-BySite-$stamp.csv"
        $siteOut | Export-Csv -Path $siteCsv -Encoding utf8
        Write-Host "Saved: $siteCsv ($($siteRows.Count) rows)"
    }
}
