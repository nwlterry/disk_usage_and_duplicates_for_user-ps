# Disk Usage & Duplicate Finder (PowerShell)

User-friendly PowerShell script for normal Windows users.  
Scans disk usage and finds true duplicate files (SHA-256 hash).  
Generates a clean offline HTML report that opens in your browser.

Inspired by [nwlterry/disk_space_analysis-windows-ps](https://github.com/nwlterry/disk_space_analysis-windows-ps).

## Features

- Scan any folder, drive, or multiple paths
- Skips folders and locked files that local Administrators or LOCAL SYSTEM cannot read (`System Volume Information`, `WindowsApps`, `Windows\CSC`, WinRE, live registry hives, `pagefile.sys`). One denied folder no longer stops a `C:\` or `D:\` scan.
- Defaults to common user folders (Documents, Downloads, Desktop, Pictures, Videos, Music) if no path is given
- Largest folders & files
- Breakdown by file type (extension) and by age
- True duplicate detection with SHA-256 (only files above a size threshold are hashed for speed)
- Standalone HTML report (dark theme, tabs, progress bars)
- CSV + JSON exports, including a full `folders-*.csv` snapshot
- Compare two or more snapshots (folders or files) with `Compare-DiskUsage.ps1`
- Read-only — never deletes or modifies files
- Works as a normal user (no admin required for most personal folders)

## Quick Start

1. Open PowerShell in the folder where you saved the script.
2. Allow the script for this session:

   ```powershell
   Set-ExecutionPolicy -Scope Process Bypass
   ```

3. Run it:

   ```powershell
   .\Get-DiskUsageAndDuplicates.ps1
   ```

### Specifying paths

**Recommended (always works):**

```powershell
# Single path
.\Get-DiskUsageAndDuplicates.ps1 -Path "C:\Users\terry.ng"

# Multiple paths as a single comma-separated string
.\Get-DiskUsageAndDuplicates.ps1 -Path "C:\Users\terry.ng,C:\Backup"

# Multiple paths as an array (works when run inside PowerShell)
.\Get-DiskUsageAndDuplicates.ps1 -Path "C:\Users\terry.ng","C:\Backup"
```

**Note:** If you launch the script with `powershell.exe -File script.ps1 ...`, prefer the single comma-separated string form. The array form works reliably when you are already inside a PowerShell session.

## Compare snapshots

`Compare-DiskUsage.ps1` is adapted from [Compare-DiskAnalysis.ps1](https://github.com/nwlterry/disk_space_analysis-windows/blob/main/powershell/Compare-DiskAnalysis.ps1). It accepts two or more files and compares them in filename time order (oldest first). Each step reports what grew, shrank, was added, or was removed. With three or more snapshots it also writes the first-to-last overall change.

Pass the report folder and it compares every `folders-*.csv` in it. If that folder also has two or more `largest-files-*.csv` files, those are compared as a separate file-level report.

```powershell
# Every folder snapshot already in the report folder
.\Compare-DiskUsage.ps1 -Snapshot .\DiskUsageReport

# Explicit files, any order
.\Compare-DiskUsage.ps1 -Snapshot `
  .\DiskUsageReport\folders-20261101-090000.csv, `
  .\DiskUsageReport\folders-20261115-090000.csv, `
  .\DiskUsageReport\folders-20261201-090000.csv

# File-level compare (largest-files exports)
.\Compare-DiskUsage.ps1 -Snapshot .\run1\largest-files-20261101-090000.csv, .\run2\largest-files-20261201-090000.csv
```

| Parameter | Default | Description |
|-----------|---------|-------------|
| `-Snapshot` | required | Two or more CSV/JSON files, or one report folder |
| `-OutDir` | `.\DiskUsageCompare` | HTML, JSON, and CSV output |
| `-Top` | `100` | Rows kept per grew/shrank/added/removed list |
| `-MinDeltaBytes` | `1MB` | Ignore changes smaller than this |

`folders-*.csv` is the full tree (parent size includes children). `top-folders-*.csv` and the report JSON only contain the top folders, so added/removed from those is incomplete.

## Parameters

| Parameter       | Default                  | Description                                      |
|-----------------|--------------------------|--------------------------------------------------|
| `-Path`         | User profile folders     | Folder(s) or drive(s) to scan. Accepts a single path, an array, or a comma/semicolon-separated string |
| `-OutDir`       | `.\DiskUsageReport`      | Output folder for HTML / CSV / JSON              |
| `-MinHashMB`    | `5`                      | Minimum file size (MB) to consider for hashing   |
| `-MaxFilesToHash` | `50000`                | Safety limit on number of files to hash          |

## Output

- `disk-usage-report-YYYYMMDD-HHMMSS.html` — main report (opens automatically)
- `disk-usage-report-YYYYMMDD-HHMMSS.json`
- `folders-*.csv` — every folder, for later comparison
- `largest-files-*.csv`
- `top-folders-*.csv`
- `by-extension-*.csv`
- `by-age-*.csv`
- `duplicates-*.csv` (if any duplicates found)
- Compare output: `compare-folders.html`, `compare-files.html` (when file snapshots are compared), plus CSV for each step

## Notes

- Hashing is the slow part. Raising `-MinHashMB` makes it faster.
- Access-denied folders are skipped and listed in the report errors section.
- Junctions and reparse points are not followed.
- The HTML report is fully offline and self-contained.

## Example

```powershell
.\Get-DiskUsageAndDuplicates.ps1 -Path "C:\Users\terry.ng,C:\Backup" -MinHashMB 2
```
