# Purview sensitivity label counts

`Get-LabelCounts.ps1` counts how many files carry each sensitivity label across a whole Microsoft 365 tenant (SharePoint and OneDrive). It reads the counts from Microsoft Purview Content Explorer, so it doesn't crawl any site and changes nothing.

## Before you run it

- PowerShell 7 and the ExchangeOnlineManagement module 3.x (`Install-Module ExchangeOnlineManagement -Scope CurrentUser`)
- For an Excel workbook: the ImportExcel module (`Install-Module ImportExcel -Scope CurrentUser`). Without it the script saves CSV files instead
- The account you sign in with must be in the **Content Explorer List Viewer** role group (Purview portal > Settings > Roles and scopes > Role groups). Without it, `Export-ContentExplorerData` isn't available and the script stops with a message. A new role can take up to an hour to apply.

## Run it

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

## What you get

- On screen: a table of label, count per workload and total, then the total of labelled items across all labels.
- `LabelCounts-<date>.xlsx`, an Excel workbook with these sheets:
  - **Label counts**: one row per label with Label (sublabels shown as `Parent / Child`), LabelGuid, Priority, a count per workload, Total, TagNameUsed and Notes, plus a totals row
  - **By site** (with `-BySite`): Content Explorer's per-location rows, with Label and Workload columns added. The other columns are whatever Content Explorer returns
  - **About**: when it ran, which workloads, how many labels and labelled items, and the data-lag note
- With `-Csv`, or without ImportExcel: `LabelCounts-<date>.csv` and `LabelCounts-BySite-<date>.csv` instead.

## How it works

1. `Get-Label` lists every label, including sublabels and disabled labels.
2. For each label and workload it calls `Export-ContentExplorerData -TagType Sensitivity -PageSize 1` and reads `TotalCount` from the first record returned.
3. It tries the label's display name first and falls back to its internal name, and records which one worked in `TagNameUsed`.
4. Throttling and timeouts are retried after 15, 45 and 120 seconds.

## Good to know

- Content Explorer numbers can be **up to about 7 days behind**.
- It counts items that *have* a label. It can't tell you how many supported files are still unlabelled.
- The **Notes** column flags labels Content Explorer didn't recognise, disabled labels, and labels that share a display name with another label (their counts may be combined).
- `-BySite` needs a module version where `Export-ContentExplorerData` has `-Aggregate`. Without it, the script skips the per-site file and warns.

## Testing

`tests\Test-WithFakeData.ps1` runs the script against stand-in `Get-Label` and `Export-ContentExplorerData` functions, so you can check the logic without a tenant:

```powershell
.\tests\Test-WithFakeData.ps1
```

The expected numbers are listed at the bottom of the test file. So far the script has only been tested this way, not yet against a real tenant.
