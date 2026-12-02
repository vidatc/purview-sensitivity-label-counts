# Runs Get-LabelActivity.ps1 against stand-in Get-Label and Search-UnifiedAuditLog, so the logic
# can be checked without a tenant. -SliceLimit 3 forces the time-slicing code to split the period.
# Output goes to tests\out.
function Get-Label { @(
    [pscustomobject]@{ DisplayName = 'Internal';      Name = 'Internal'; Guid = [guid]'00000000-0000-0000-0000-000000000001'; ParentId = $null }
    [pscustomobject]@{ DisplayName = 'Confidential';  Name = 'Conf';     Guid = [guid]'00000000-0000-0000-0000-000000000002'; ParentId = $null }
    [pscustomobject]@{ DisplayName = 'All Employees'; Name = 'Conf-AE';  Guid = [guid]'00000000-0000-0000-0000-000000000003'; ParentId = '00000000-0000-0000-0000-000000000002' }
) }

$now = Get-Date
function New-Rec($n, $op, $rt, $hoursAgo, [hashtable]$ad) {
    $t = $now.AddHours(-$hoursAgo)
    $ad.CreationTime = $t.ToUniversalTime().ToString('o')
    [pscustomobject]@{ Identity = "id-$n"; Operations = $op; RecordType = $rt; CreationDate = $t; AuditData = ($ad | ConvertTo-Json -Depth 5 -Compress) }
}
$site = 'https://contoso.sharepoint.com/sites/Fin'
$global:pool = @(
    New-Rec 1 'FileSensitivityLabelApplied' 'SharePointFileOperation' 50 @{ Workload = 'SharePoint'; UserId = 'app@sharepoint'; SiteUrl = "$site/"; ObjectId = "$site/Docs/a.docx"; SensitivityLabelId = '00000000-0000-0000-0000-000000000001'; SensitivityLabelEventData = @{ ActionSource = 2 } }
    New-Rec 2 'FileSensitivityLabelApplied' 'SharePointFileOperation' 49 @{ Workload = 'SharePoint'; UserId = 'app@sharepoint'; SiteUrl = "$site/"; ObjectId = "$site/Docs/b.docx"; SensitivityLabelId = '00000000-0000-0000-0000-000000000001'; SensitivityLabelEventData = @{ ActionSource = 2 } }
    New-Rec 3 'FileSensitivityLabelApplied' 'SharePointFileOperation' 40 @{ Workload = 'OneDrive'; UserId = 'jo@contoso.com'; ObjectId = 'https://contoso-my.sharepoint.com/personal/jo_contoso_com/Documents/c.xlsx'; SensitivityLabelId = '00000000-0000-0000-0000-000000000003'; SensitivityLabelEventData = @{ ActionSource = 1 } }
    New-Rec 4 'FileSensitivityLabelChanged' 'SharePointFileOperation' 30 @{ Workload = 'SharePoint'; UserId = 'jo@contoso.com'; SiteUrl = "$site/"; ObjectId = "$site/Docs/a.docx"; SensitivityLabelId = '00000000-0000-0000-0000-000000000002'; SensitivityLabelEventData = @{ ActionSource = 3 } }
    New-Rec 5 'SensitivityLabelApplied' 'SensitivityLabelAction' 20 @{ Workload = 'SharePoint'; UserId = 'jo@contoso.com'; ObjectId = "$site/Docs/d.docx"; SensitivityLabelId = '00000000-0000-0000-0000-000000000001' }
    New-Rec 6 'MIPLabel' 'MIPLabel' 10 @{ Workload = 'Exchange'; UserId = 'jo@contoso.com'; ItemName = '<m1@contoso.com>'; LabelId = '00000000-0000-0000-0000-000000000002'; LabelName = 'Confidential'; ApplicationMode = 'Privileged' }
    New-Rec 6 'MIPLabel' 'MIPLabel' 10 @{ Workload = 'Exchange'; UserId = 'jo@contoso.com'; ItemName = '<m1@contoso.com>'; LabelId = '00000000-0000-0000-0000-000000000002'; LabelName = 'Confidential'; ApplicationMode = 'Privileged' }  # duplicate
    New-Rec 7 'AutoSensitivityLabelRuleMatch' 'MipAutoLabelSharePointItem' 5 @{ Workload = 'SharePoint'; UserId = 'Policy'; RuleMode = 'Enforce'; ObjectId = 'SPO_x1'; LabelId = '00000000-0000-0000-0000-000000000001'; SharePointMetaData = @{ FilePathUrl = "$site/Docs/e.docx"; SiteCollectionUrl = $site } }
    New-Rec 8 'AutoSensitivityLabelRuleMatch' 'MipAutoLabelSharePointItem' 4 @{ Workload = 'SharePoint'; UserId = 'Policy'; RuleMode = 'Enforce'; ObjectId = 'SPO_x2'; LabelId = '00000000-0000-0000-0000-000000000001'; SharePointMetaData = @{ FilePathUrl = "$site/Docs/f.docx"; SiteCollectionUrl = $site } }
    New-Rec 9 'AutoSensitivityLabelRuleMatch' 'MipAutoLabelSharePointItem' 3 @{ Workload = 'SharePoint'; UserId = 'Policy_test'; RuleMode = 'Audit'; ObjectId = 'SPO_x3'; LabelId = ''; SharePointMetaData = @{ FilePathUrl = "$site/Docs/g.docx"; SiteCollectionUrl = $site } }  # simulation, skipped
)
$global:sessions = @{}

function Search-UnifiedAuditLog {
    param($StartDate, $EndDate, $Operations, $RecordType, $ResultSize, $SessionId, $SessionCommand)
    $hits = @($global:pool | Where-Object {
        $_.CreationDate -ge $StartDate -and $_.CreationDate -lt $EndDate -and
        (($Operations -and $Operations -contains $_.Operations) -or ($RecordType -and $_.RecordType -eq $RecordType))
    })
    $off = [int]$global:sessions[$SessionId]
    $page = @($hits | Select-Object -Skip $off -First $ResultSize)
    $global:sessions[$SessionId] = $off + $page.Count
    foreach ($p in $page) { $p | Add-Member -NotePropertyName ResultCount -NotePropertyValue $hits.Count -Force -PassThru }
}

& (Join-Path $PSScriptRoot '..\Get-LabelActivity.ps1') -SkipConnect -Days 3 -SliceLimit 3 -OutFolder (Join-Path $PSScriptRoot 'out')
# Expected: 7 distinct items, 8 events (1 duplicate and 1 simulation match skipped). Auto 4 (2 ActionSource + 2 auto-label records), default 1,
# manual 2, unknown 1 (d.docx has no how field). By label: Internal 5 events, Confidential 2, Confidential / All Employees 1.
