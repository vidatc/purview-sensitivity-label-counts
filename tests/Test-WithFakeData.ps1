# Runs Get-LabelCounts.ps1 against stand-in Get-Label and Export-ContentExplorerData,
# so the logic can be checked without a tenant. Output goes to tests\out.
function Get-Label { @(
    [pscustomobject]@{ DisplayName = 'Internal';      Name = 'Internal'; Guid = [guid]'00000000-0000-0000-0000-000000000001'; ParentId = $null; Priority = 1; Disabled = $false }
    [pscustomobject]@{ DisplayName = 'Confidential';  Name = 'Conf';     Guid = [guid]'00000000-0000-0000-0000-000000000002'; ParentId = $null; Priority = 2; Disabled = $false }
    [pscustomobject]@{ DisplayName = 'All Employees'; Name = 'Conf-AE';  Guid = [guid]'00000000-0000-0000-0000-000000000003'; ParentId = '00000000-0000-0000-0000-000000000002'; Priority = 3; Disabled = $false }
    [pscustomobject]@{ DisplayName = 'Old';           Name = 'OldLbl';   Guid = [guid]'00000000-0000-0000-0000-000000000004'; ParentId = $null; Priority = 4; Disabled = $true }
) }

function Export-ContentExplorerData {
    param($TagType, $TagName, $Workload, $PageSize, $PageCookie, [switch]$Aggregate)
    $counts = @{ 'Internal|SPO' = 120; 'Internal|ODB' = 30; 'Confidential|SPO' = 5; 'Conf-AE|SPO' = 7 }
    if ($TagName -eq 'Old') { throw 'Tag not found' }   # display name not recognised, falls back to Name
    $c = [int]$counts["$TagName|$Workload"]
    if ($Aggregate) {
        return @(
            [pscustomobject]@{ TotalCount = 2; MorePagesAvailable = $false; PageCookie = $null }
            [pscustomobject]@{ Name = 'https://contoso.sharepoint.com/sites/A'; Count = $c }
            [pscustomobject]@{ Name = 'https://contoso.sharepoint.com/sites/B'; Count = 1 }
        )
    }
    @([pscustomobject]@{ TotalCount = $c; MorePagesAvailable = $false; PageCookie = $null; RecordsReturned = [math]::Min($c, 1) })
}

& (Join-Path $PSScriptRoot '..\Get-LabelCounts.ps1') -SkipConnect -BySite -OutFolder (Join-Path $PSScriptRoot 'out')
# Expected: Internal 120/30/150, Confidential 5/0/5, Confidential / All Employees 7/0/7, Old 0 (disabled), grand total 162
