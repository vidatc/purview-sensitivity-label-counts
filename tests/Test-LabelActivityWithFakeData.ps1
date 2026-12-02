# Runs Get-LabelActivity.ps1 against stand-in Get-Label and Export-ActivityExplorerData
# (6 fake events over 2 pages), so the logic can be checked without a tenant. Output goes to tests\out.
function Get-Label { @(
  [pscustomobject]@{DisplayName='Internal';Name='Internal';Guid=[guid]'00000000-0000-0000-0000-000000000001';ParentId=$null}
  [pscustomobject]@{DisplayName='Confidential';Name='Conf';Guid=[guid]'00000000-0000-0000-0000-000000000002';ParentId=$null}
  [pscustomobject]@{DisplayName='All Employees';Name='Conf-AE';Guid=[guid]'00000000-0000-0000-0000-000000000003';ParentId='00000000-0000-0000-0000-000000000002'}
)}
$global:pages = @(
  @(
    @{Activity='LabelApplied';Workload='SharePoint';SensitivityLabelId='00000000-0000-0000-0000-000000000001';HowApplied='Automatic';FilePath='https://contoso.sharepoint.com/sites/Fin/Docs/a.docx';Happened='2026-11-28T01:00:00Z'}
    @{Activity='LabelApplied';Workload='SharePoint';SensitivityLabelId='00000000-0000-0000-0000-000000000001';HowApplied='Automatic';FilePath='https://contoso.sharepoint.com/sites/Fin/Docs/b.docx';Happened='2026-11-28T01:00:00Z'}
    @{Activity='LabelApplied';Workload='OneDrive';SensitivityLabelId='00000000-0000-0000-0000-000000000003';HowApplied='Default';FilePath='https://contoso-my.sharepoint.com/personal/jo_contoso_com/Documents/c.xlsx';Happened='2026-11-29T01:00:00Z'}
  ),
  @(
    @{Activity='LabelChanged';Workload='SharePoint';SensitivityLabelId='00000000-0000-0000-0000-000000000002';HowApplied='Manual';FilePath='https://contoso.sharepoint.com/sites/Fin/Docs/a.docx';Happened='2026-11-30T01:00:00Z'}
    @{Activity='LabelApplied';Workload='Exchange';SensitivityLabelId='00000000-0000-0000-0000-000000000002';HowApplied='Standard';EmailId='<m1@contoso>';Happened='2026-11-30T02:00:00Z'}
    @{Activity='LabelApplied';Workload='Endpoint';SensitivityLabelId='00000000-0000-0000-0000-000000000001';HowApplied='Manual';FilePath='C:\Users\x\d.docx';DeviceName='PC01';Happened='2026-11-30T03:00:00Z'}
  )
)
function Export-ActivityExplorerData { param($StartTime,$EndTime,$OutputFormat,$PageSize,$PageCookie,$Filter1,$Filter2)
  $i = if ($PageCookie) { [int]$PageCookie } else { 0 }
  [pscustomobject]@{ RecordCount=$global:pages[$i].Count; LastPage=($i -eq $global:pages.Count-1); WaterMark=[string]($i+1); ResultData=($global:pages[$i] | ConvertTo-Json -Depth 4 -AsArray) }
}
& (Join-Path $PSScriptRoot '..\Get-LabelActivity.ps1') -SkipConnect -SaveRaw -OutFolder (Join-Path $PSScriptRoot 'out')

# Expected summary: 5 distinct items, 2 auto, 3 manual, 1 default, 6 events
