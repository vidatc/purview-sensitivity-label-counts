# Purview sensitivity label counts

Two scripts that report sensitivity label use across a Microsoft 365 tenant:

| | `Get-LabelCounts.ps1` | `Get-LabelActivity.ps1` |
|---|---|---|
| Source | Content Explorer | Unified audit log (the Purview Information Protection dashboard's source) |
| Counts | Files that have each label now | Label applied/changed events, and distinct items, in a period |
| Period | All time (up to ~7 days behind) | Last 1 to 180 days |
| How labelled | No | Yes: auto-labelling, default label, manual |
| Workloads | SharePoint, OneDrive | SharePoint, OneDrive, Exchange |

If your numbers need to match the Purview dashboard, use `Get-LabelActivity.ps1`. [Jump to it](#label-activity-matches-the-purview-dashboard).

## Label counts (Content Explorer)

`Get-LabelCounts.ps1` counts how many files carry each sensitivity label across a whole Microsoft 365 tenant (SharePoint and OneDrive). It reads the counts from Microsoft Purview Content Explorer, so it doesn't crawl any site and changes nothing.

### Before you run it

- PowerShell 7 and the ExchangeOnlineManagement module 3.x (`Install-Module ExchangeOnlineManagement -Scope CurrentUser`)
- For an Excel workbook: the ImportExcel module (`Install-Module ImportExcel -Scope CurrentUser`). Without it the script saves CSV files instead
- The account you sign in with must be in the **Content Explorer List Viewer** role group (Purview portal > Settings > Roles and scopes > Role groups). Without it, `Export-ContentExplorerData` isn't available and the script stops with a message. A new role can take up to an hour to apply.

### Run it

```powershell
.\Get-LabelCounts.ps1
```

A Microsoft sign-in window opens. Sign in with the admin account that has the role. To skip the account picker, add `-UserPrincipalName admin@contoso.onmicrosoft.com`.

| Option | What it does |
|---|---|
| `-BySite` | Also adds counts per site and per OneDrive (a "By site" sheet, or a second CSV) |
| `-Workload SPO,ODB,EXO` | Choose workloads. Default is SharePoint (`SPO`) and OneDrive (`ODB`). `EXO` counts emails, `Teams` counts Teams messages |
| `-LabelName "Confidential","Internal"` | Count only these labels (display name, name or GUID) |
| `-SkipConnect` | Use a `Connect-IPPSSession` session that's already open |
| `-OutFolder <path>` | Where the output goes (default: the script's folder) |
| `-Csv` | Save CSV files instead of an Excel workbook |

### What you get

- On screen: a table of label, count per workload and total, then the total of labelled items across all labels.
- `LabelCounts-<date>.xlsx`, an Excel workbook with these sheets:
  - **Label counts**: one row per label with Label (sublabels shown as `Parent / Child`), LabelGuid, Priority, a count per workload, Total, TagNameUsed and Notes, plus a totals row
  - **By site** (with `-BySite`): Content Explorer's per-location rows, with Label and Workload columns added. The other columns are whatever Content Explorer returns
  - **About**: when it ran, which workloads, how many labels and labelled items, and the data-lag note
- With `-Csv`, or without ImportExcel: `LabelCounts-<date>.csv` and `LabelCounts-BySite-<date>.csv` instead.

### How it works

1. `Get-Label` lists every label, including sublabels and disabled labels.
2. For each label and workload it calls `Export-ContentExplorerData -TagType Sensitivity -PageSize 1` and reads `TotalCount` from the first record returned.
3. It tries the label's display name first and falls back to its internal name, and records which one worked in `TagNameUsed`.
4. Throttling and timeouts are retried after 15, 45 and 120 seconds.

### Good to know

- Content Explorer numbers can be **up to about 7 days behind**.
- It counts items that *have* a label. It can't tell you how many supported files are still unlabelled.
- The **Notes** column flags labels Content Explorer didn't recognise, disabled labels, and labels that share a display name with another label (their counts may be combined).
- `-BySite` needs a module version where `Export-ContentExplorerData` has `-Aggregate`. Without it, the script skips the per-site file and warns.

### Testing

`tests\Test-WithFakeData.ps1` runs the script against stand-in `Get-Label` and `Export-ContentExplorerData` functions, so you can check the logic without a tenant:

```powershell
.\tests\Test-WithFakeData.ps1
```

The expected numbers are listed at the bottom of the test file. So far the script has only been tested this way, not yet against a real tenant.

## Label activity (matches the Purview dashboard)

`Get-LabelActivity.ps1` rebuilds the Purview Information Protection dashboard ("Key metrics", "Label distribution and adoption") from the **Unified audit log**, using `Search-UnifiedAuditLog`.

It reads these label events (names from Microsoft's audit activity list):

| Event | Where it comes from |
|---|---|
| `FileSensitivityLabelApplied`, `FileSensitivityLabelChanged` | Office for the web, SharePoint details pane, Teams Files tab, auto-labelling policies |
| `SensitivityLabelApplied`, `SensitivityLabelUpdated` | Microsoft 365 desktop and mobile apps |
| RecordType `MIPLabel` | Emails labelled in Exchange (skip with `-NoEmail`) |
| RecordType `MipAutoLabelSharePointItem` | Auto-labelling policy records in SharePoint and OneDrive. Simulation matches (`RuleMode` Audit, no `LabelId`) are skipped because no label was applied (skip all with `-NoAutoLabelRecords`) |

A search stops at 50,000 records, so the script splits the period into smaller time slices until each one fits. Duplicate records are skipped.

### Before you run it

- PowerShell 7, ExchangeOnlineManagement 3.x, and ImportExcel for the workbook (otherwise CSV)
- An account with the **View-Only Audit Logs** or **Audit Logs** role in Exchange Online. The script signs in to Exchange Online, then to Security & Compliance to get the label names

### Run it

```powershell
.\Get-LabelActivity.ps1
```

| Option | What it does |
|---|---|
| `-Days 7` | Period back from now (1 to 180, default 30) |
| `-StartDate` / `-EndDate` | Exact period instead of `-Days` |
| `-NoEmail` | Files only, no email label events |
| `-NoAutoLabelRecords` | Leave out auto-labelling policy records |
| `-SaveRaw` | Also save every audit record to `LabelActivity-Raw-<date>.jsonl` |
| `-Csv` | CSV files instead of Excel |
| `-UserPrincipalName <email>` | Sign in as this account without the account picker |

### What you get

`LabelActivity-<date>.xlsx`, with one sheet per dashboard panel:

| Purview dashboard | Sheet |
|---|---|
| Key metrics (total, auto, manual, default) | Summary |
| Sensitivity label usage | By label |
| Label activities by workload | By workload |
| Label activities by application method | By how applied |
| Not on the dashboard | By label and how, By site |

Plus **How applied check** (each raw "how applied" value and the group it was put in) and **About** (period, source, events seen, field names).

It also saves `LabelActivity-Sample-<date>.jsonl`: 5 raw records of each operation, for checking field names.

### Good to know

- It counts labelling **activity** in the period, not every labelled file. For files that have each label now, use `Get-LabelCounts.ps1`.
- Audit log history is 180 days on standard licensing.
- The totals can be much lower than the Purview Information Protection dashboard. The dashboard's "labelled items" come from Microsoft's label analytics data, not from these audit events, so the script reports the label events the audit log actually holds.
- `Find-LabelAuditSources.ps1` counts every label-related audit record type for a period and saves samples, to check what a tenant's audit log contains.
- Auto-labelling policy records are always grouped as auto-labelling. A file can have both an auto-labelling record and a `FileSensitivityLabelApplied` event, so use the distinct item counts rather than events.
- Microsoft doesn't document which audit field says *how* a file was labelled. The script reads `SensitivityLabelEventData.ActionSource` (then `ActionSource`, `ApplicationMode`) and groups 1 = default, 2 = auto, 3 or 4 = manual. For email, `ApplicationMode` Privileged = manual and Standard = auto, which is documented. Check the **How applied check** sheet after the first run.
- Endpoint device labelling isn't in these audit events, so the dashboard's "Endpoint devices" number isn't included.
- Tested with fake records only so far: `.\tests\Test-LabelActivityWithFakeData.ps1`.
