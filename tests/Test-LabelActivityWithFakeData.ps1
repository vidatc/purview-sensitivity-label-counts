# Runs Get-LabelActivity.ps1 against stand-in Get-Label and Export-ActivityExplorerData (2 pages of
# fake activities, field names as Activity explorer returns them), so the logic can be checked
# without a tenant. Output goes to tests\out.
function Get-Label { @(
    [pscustomobject]@{ DisplayName = 'Internal';      Guid = [guid]'00000000-0000-0000-0000-000000000001'; ParentId = $null }
    [pscustomobject]@{ DisplayName = 'Confidential';  Guid = [guid]'00000000-0000-0000-0000-000000000002'; ParentId = $null }
    [pscustomobject]@{ DisplayName = 'All Employees'; Guid = [guid]'00000000-0000-0000-0000-000000000003'; ParentId = '00000000-0000-0000-0000-000000000002' }
) }

$site = 'https://contoso.sharepoint.com/sites/Fin'
$global:pages = @(
    @(
        @{ Activity = 'Label applied'; Workload = 'SharePoint'; SensitivityLabel = '00000000-0000-0000-0000-000000000001'; HowApplied = 'Auto';    FilePath = "$site/Docs/a.docx" }
        @{ Activity = 'Label applied'; Workload = 'SharePoint'; SensitivityLabel = '00000000-0000-0000-0000-000000000001'; HowApplied = 'Auto';    FilePath = "$site/Docs/b.docx" }
        @{ Activity = 'Label applied'; Workload = 'OneDrive';   SensitivityLabel = '00000000-0000-0000-0000-000000000003'; HowApplied = 'Default'; FilePath = 'https://contoso-my.sharepoint.com/personal/jo_contoso_com/Documents/c.xlsx' }
    ),
    @(
        @{ Activity = 'Label changed'; Workload = 'SharePoint';       SensitivityLabel = '00000000-0000-0000-0000-000000000002'; HowApplied = 'Manual'; FilePath = "$site/Docs/a.docx" }
        @{ Activity = 'Label applied'; Workload = 'Exchange';         SensitivityLabel = '00000000-0000-0000-0000-000000000002'; HowApplied = 'Manual' }
        @{ Activity = 'Label applied'; Workload = 'Endpoint devices'; SensitivityLabel = '00000000-0000-0000-0000-000000000001'; HowApplied = 'None';   FilePath = 'C:\Users\x\d.docx' }
    )
)

function Export-ActivityExplorerData {
    param($StartTime, $EndTime, $OutputFormat, $PageSize, $PageCookie, $Filter1)
    if ($EndTime -gt (Get-Date) -or $StartTime -lt (Get-Date).AddDays(-30)) { throw 'Date range must be within the past 30 days and cannot include future dates.' }
    $i = if ($PageCookie) { [int]$PageCookie } else { 0 }
    [pscustomobject]@{ RecordCount = $global:pages[$i].Count; LastPage = ($i -eq $global:pages.Count - 1); WaterMark = [string]($i + 1); ResultData = ($global:pages[$i] | ConvertTo-Json -Depth 4 -AsArray) }
}

& (Join-Path $PSScriptRoot '..\Get-LabelActivity.ps1') -SkipConnect -Days 29 -OutFolder (Join-Path $PSScriptRoot 'out')
# Expected: total 6; auto 2, manual 2, default 1, not recorded 1 (HowApplied None).
# By label: Internal 3, Confidential 2, Confidential / All Employees 1. By workload: SharePoint 3, others 1 each.
