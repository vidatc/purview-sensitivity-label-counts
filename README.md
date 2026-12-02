# Purview sensitivity label counts

Two scripts that report sensitivity label use across a Microsoft 365 tenant:

| | `Get-LabelCounts.ps1` | `Get-LabelActivity.ps1` |
|---|---|---|
| Source | Content Explorer | Activity explorer (same data as the Purview Information Protection dashboard) |
| Counts | Files that have each label now | Label applied/changed events, and distinct items, in a period |
| Period | All time (up to ~7 days behind) | Last 1 to 30 days |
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

`Get-LabelActivity.ps1` rebuilds the Purview Information Protection dashboard ("Key metrics", "Label distribution and adoption"). That dashboard is built from **Activity explorer**, so the script reads Activity explorer with `Export-ActivityExplorerData`, 5,000 events per page.

### Before you run it

- PowerShell 7, ExchangeOnlineManagement 3.x, and ImportExcel for the workbook (otherwise CSV)
- An account that can open Activity explorer in Purview (for example Compliance Administrator). Without it, `Export-ActivityExplorerData` isn't available and the script stops with a message.

### Run it

```powershell
# First run: one day, keep the raw events so the field names can be checked
.\Get-LabelActivity.ps1 -Days 1 -SaveRaw
# Full run: last 30 days
.\Get-LabelActivity.ps1
```

| Option | What it does |
|---|---|
| `-Days 7` | Period back from now (1 to 30, default 30) |
| `-StartDate` / `-EndDate` | Exact period instead of `-Days` |
| `-Activity LabelApplied,LabelChanged,LabelRemoved` | Which activities (default: applied and changed) |
| `-Workload SharePoint,OneDrive` | Only these workloads (default: all) |
| `-SaveRaw` | Also save every event to `LabelActivity-Raw-<date>.jsonl` |
| `-Csv` | CSV files instead of Excel |
| `-UserPrincipalName` / `-SkipConnect` | Same as `Get-LabelCounts.ps1` |

### What you get

`LabelActivity-<date>.xlsx`:

- **Summary**: total labelled items (distinct), auto-labelled, manually labelled, labelled by default, unknown, and total events
- **By label**: events, distinct items, and items whose latest label event in the period set this label
- **By how applied**, **By workload**, **By label and how**, **By site** (SharePoint site, OneDrive, Exchange or device)
- **About**: period, source, activities, and the field names seen in the data

The screen also lists each raw "how applied" value and the group it was put in (auto, default or manual), so the grouping can be checked.

### Good to know

- It counts labelling **activity** in the period, not every labelled file. For files that have each label now, use `Get-LabelCounts.ps1`.
- Activity explorer keeps about 30 days of history.
- The field names it reads (`SensitivityLabelId`, `HowApplied`, `FilePath`, `Workload`, `Happened`) are a best guess, and it tries other names too. If a run warns that fields are missing, check the `-SaveRaw` file and adjust the `$F` table at the top of the script.
- Tested with fake events only so far: `.\tests\Test-LabelActivityWithFakeData.ps1`.
