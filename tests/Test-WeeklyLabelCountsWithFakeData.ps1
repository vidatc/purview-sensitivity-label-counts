# Runs Get-WeeklyLabelCounts.ps1 against stand-in cmdlets and a fake usage report, so the
# logic can be checked without a tenant. Run it in Windows PowerShell 5.1. Output goes to tests\out.
#   -Case normal     site URLs in the usage report, all 4 CSVs filled
#   -Case concealed  usage report hides site URLs (warning, no totals)
#   -Case badfield   Content Explorer returns unknown field names (reconcile warning)
param([string]$Case = 'normal')
$Script = Join-Path $PSScriptRoot '..\Get-WeeklyLabelCounts.ps1'
$Root = Join-Path $PSScriptRoot "out\$Case"
New-Item -ItemType Directory -Force $Root | Out-Null
$ErrorActionPreference = 'Stop'

function global:Mock-Connect { param([string]$UserPrincipalName, [switch]$ShowBanner) }
function global:Mock-Disconnect { param([switch]$Confirm) }
function global:Mock-GetLabel {
    'Internal', 'Confidential', 'Highly Confidential', 'Public', 'Highly Confidential - External', 'Internal_test' |
        ForEach-Object { [pscustomobject]@{ DisplayName = $_ } }
}
function global:Mock-Export {
    [CmdletBinding()]
    param($TagType, $TagName, $Workload, $PageSize, [switch]$Aggregate, $PageCookie)
    $sites = @{
        'Internal'            = @(@{u = 'https://contoso.sharepoint.com/sites/Finance'; c = 100 }, @{u = 'https://contoso.sharepoint.com/sites/HR/Shared Documents'; c = 50 })
        'Confidential'        = @(@{u = 'https://contoso.sharepoint.com/sites/Finance'; c = 7 })
        'Highly Confidential' = @(@{u = 'https://contoso.sharepoint.com/sites/Legal'; c = 3 })
    }
    $list = @()
    if ($sites.ContainsKey($TagName)) { $list = $sites[$TagName] }
    if ($Workload -eq 'SPO') { $total = ($list | ForEach-Object { $_.c } | Measure-Object -Sum).Sum; if (-not $total) { $total = 0 } }
    elseif ($Workload -eq 'ODB') { $total = 2 } else { $total = 5 }
    if ($Aggregate) {
        if ($global:Case -eq 'badfield') {
            [pscustomobject]@{ TotalCount = $list.Count; MorePagesAvailable = $false; PageCookie = $null }
            foreach ($s in $list) { [pscustomobject]@{ SiteAddress = $s.u; Hits = $s.c } }
            return
        }
        [pscustomobject]@{ TotalCount = $list.Count; MorePagesAvailable = $false; PageCookie = $null }
        foreach ($s in $list) { [pscustomobject]@{ Name = $s.u; Count = $s.c } }
        return
    }
    [pscustomobject]@{ TotalCount = $total; MorePagesAvailable = $false; PageCookie = 'x' }
}
$global:Case = $Case
function global:Mock-Import { param($Name) }
Set-Alias -Name Import-Module -Value Mock-Import -Scope Global
Set-Alias -Name Connect-IPPSSession -Value Mock-Connect -Scope Global
Set-Alias -Name Disconnect-ExchangeOnline -Value Mock-Disconnect -Scope Global
Set-Alias -Name Get-Label -Value Mock-GetLabel -Scope Global
Set-Alias -Name Export-ContentExplorerData -Value Mock-Export -Scope Global

$usage = Join-Path $Root 'usage.csv'
if ($Case -eq 'concealed') {
@'
Report Refresh Date,Site Id,Site URL,Owner Display Name,Is Deleted,Last Activity Date,File Count,Active File Count,Page View Count,Visited Page Count,Storage Used (Byte),Storage Allocated (Byte),Root Web Template,Owner Principal Name,Report Period
2026-11-30,AAAA,,X,False,2026-11-29,500,10,0,0,0,0,Team Site,x,7
'@ | Set-Content $usage
} else {
@'
Report Refresh Date,Site Id,Site URL,Owner Display Name,Is Deleted,Last Activity Date,File Count,Active File Count,Page View Count,Visited Page Count,Storage Used (Byte),Storage Allocated (Byte),Root Web Template,Owner Principal Name,Report Period
2026-11-30,1,https://contoso.sharepoint.com/sites/Finance,X,False,2026-11-29,500,10,0,0,0,0,Team Site,x,7
2026-11-30,2,https://contoso.sharepoint.com/sites/HR/,X,False,2026-11-29,40,10,0,0,0,0,Team Site,x,7
2026-11-30,3,https://contoso.sharepoint.com/sites/Empty,X,False,2026-11-29,900,10,0,0,0,0,Team Site,x,7
2026-11-30,4,https://contoso.sharepoint.com/sites/Gone,X,True,2026-11-29,77,10,0,0,0,0,Team Site,x,7
'@ | Set-Content $usage
}

& $Script -ExportFolder (Join-Path $Root 'Exports') -LogRoot (Join-Path $Root 'Logs') -UsageReportCsv $usage

