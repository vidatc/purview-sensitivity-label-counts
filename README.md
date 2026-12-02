# Purview sensitivity label counts

Two scripts that report sensitivity label use across a Microsoft 365 tenant:

| | `Get-LabelCounts.ps1` | `Get-LabelActivity.ps1` |
|---|---|---|
| Source | Content Explorer | Activity explorer (the Purview Information Protection dashboard's source) |
| Counts | Files that have each label now | Label applied/changed activities in a period, matching the Purview dashboard |
| Period | All time (up to ~7 days behind) | Last 1 to 29 days (default 7) |
| How labelled | No | Yes: auto-labelling, default label, manual |
| Workloads | SharePoint, OneDrive | SharePoint, OneDrive, Exchange, endpoint devices |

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

`Get-LabelActivity.ps1` gives the same counts as the Purview Information Protection dashboard ("Key metrics", "Sensitivity label usage", "Label activities by workload", "Label activities by application method"). The dashboard is built from **Activity explorer**, so the script reads Activity explorer with `Export-ActivityExplorerData`.

Checked against a real tenant's dashboard, last 7 days:

| | Script | Dashboard |
|---|---|---|
| Total labelled items | 210,762 | 212.0K |
| Top label | 175,503 | 176.73k |
| Second label | 35,199 | 35.04k |
| SharePoint | 206,696 | 208.22k |
| Exchange | 2,248 | 2.2k |
| Endpoint devices | 1,682 | 1.63k |
| Auto / default / manual | 208,379 / 2,018 / 251 | 209.75k / 1.97k / 241 |

The small gaps come from the dashboard's moving 7-day window (the screenshot and the run were taken at different times).

### Before you run it

- PowerShell 7, ExchangeOnlineManagement 3.x, and ImportExcel for the workbook (otherwise CSV)
- An account that can open Activity explorer in Purview (for example Compliance Administrator)

### Run it

```powershell
.\Get-LabelActivity.ps1
```

| Option | What it does |
|---|---|
| `-Days 29` | Days back from now (1 to 29, default 7 like the dashboard) |
| `-Activity LabelApplied,LabelChanged,LabelRemoved` | Which activities to count (default: applied and changed) |
| `-Csv` | CSV files instead of Excel |
| `-UserPrincipalName <email>` | Sign in as this account without the account picker |
| `-SkipConnect` | Use a `Connect-IPPSSession` session that's already open |

### What you get

`LabelActivity-<date>.xlsx`, one sheet per dashboard panel:

| Purview dashboard | Sheet |
|---|---|
| Key metrics (total, auto, manual, default) | Summary |
| Sensitivity label usage | By label |
| Label activities by workload | By workload |
| Label activities by application method | By how applied |
| Not on the dashboard | By site (count per site and label) |

Plus **About** (period, source, activity counts).

### Good to know

- Activity explorer only allows the last 30 days. The script ends the period 5 minutes before now, because a range that touches "now" or goes past 30 days is rejected.
- Fields used: `Activity`, `Workload`, `SensitivityLabel` (the label GUID, turned into its name with `Get-Label`), `HowApplied` (Auto, Default, Manual), `FilePath` (for the site).
- The Unified audit log and Content Explorer give different numbers: the audit log doesn't hold most auto-labelling activity, and Content Explorer counts files at rest. `Find-LabelAuditSources.ps1` counts each label-related audit record type if you need to check that.
- Tested with fake data: `.\tests\Test-LabelActivityWithFakeData.ps1`.
