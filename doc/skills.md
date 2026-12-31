# Excel Editing & `xlsgit` Skill Guide

A practical guide for AI agents and developers inspecting, editing, verifying, and diffing Excel (`.xlsx` / `.xlsm`) workbooks safely — from small tables to 10k+ row sheets — using **`xlsgit`** and clean automation scripts.

---

## Core Rules

1. **Never edit `.xlsx` as plain text.** An `.xlsx`/`.xlsm` file is a binary **ZIP archive of XML parts** (`xl/workbook.xml`, `xl/worksheets/sheet1.xml`, `xl/styles.xml`, `xl/sharedStrings.xml`, etc.). Always edit it with Excel COM, a spreadsheet library (e.g., `openpyxl`), or a proper ZIP/XML script.
2. **Never kill `EXCEL.EXE`.** If the workbook is open in Microsoft Excel on Windows, attach to it via COM instead of force-closing it or fighting file locks.
3. **Back up or commit first.** Ensure the original is in Git or copied to a temp backup so you can revert and compare with `xlsgit diff`.
4. **Never dump huge sheets into chat.** For 10k+ row workbooks, do all reading, filtering, transforming, and auditing inside a local script. Return only headers, counts, totals, errors, and small sample slices.
5. **Always verify after editing.** Check row/column counts, totals, formula errors, and `xlsgit diff` output before declaring done.
6. **Keep temporary scripts out of the repo.** Write one-off scripts to a scratch/temp directory unless the user wants a reusable tool.

---

## Choose the Right Editing Method

| Situation | Best Method | Why |
| --- | --- | --- |
| Workbook is **open in Excel** (Windows) | **Excel COM automation** | Avoids file-lock errors, recalculates formulas, preserves charts/pivots/VBA/theme styles. |
| Workbook is **closed**, Python available | **`openpyxl`** (or `pandas` for raw data) | Cross-platform, fast, clean API. Note: `openpyxl` does not recalculate cached formula values. |
| Workbook is **closed**, Windows without Python | **PowerShell + .NET `ZipArchive` + `XmlWriter`** | Zero extra installs, exact XML control, fast for large sheets. |
| **10k+ row** bulk reads/writes | **Bulk 2D array** in COM or **direct library/XML** | Cell-by-cell COM loops are slow; bulk `Range.Value2 = $arr` finishes in seconds. |
| PivotTables, slicers, charts, Power Query, macros (`.xlsm`) | **Excel COM automation** | Raw XML edits and some libraries can silently drop complex Excel-only parts. |

---

## Using `xlsgit` in Your Workflow

### 1. Setup (once per repo or globally)
```bash
# Current repository (adds .gitattributes, .gitignore, diff.xlsx.textconv)
xlsgit init

# Or globally across all Git repositories
xlsgit init --global
```

### 2. Inspect a workbook safely (non-locking on Windows)
```bash
# Print a readable grid snapshot (merges rendered centered) and exit
xlsgit watch path/to/file.xlsx --once

# Inspect a specific sheet by name or 1-based index
xlsgit watch path/to/file.xlsx --sheet Summary --once

# Convert all sheets to diff-friendly text (default: row mode + # sha256: trailer)
xlsgit textconv path/to/file.xlsx

# Legacy cell-per-line format: Sheet!Cell: value [=formula]
xlsgit textconv path/to/file.xlsx --cells
```

### 3. Diff before vs. after editing
```bash
# Direct workbook comparison (exits 0 if identical, 1 if cell or byte changes exist)
xlsgit diff before.xlsx after.xlsx
xlsgit diff before.xlsx after.xlsx --cells

# In a Git repo configured with xlsgit init
git diff
git log -p
```

> **Note:** Style-only, merge-only, or macro-only changes won't alter cell values, so `xlsgit textconv` appends a `# sha256:` trailer and `xlsgit diff` exits `1` reporting workbook bytes/styles/macros differ.

### 4. Live watching while iterating
```bash
xlsgit watch path/to/file.xlsx
```
Useful controls:
- `d` — toggle live Git diff drawer (vs `HEAD` / staged index)
- `l` — toggle change logs drawer
- `w`/`s` or `Shift+↑`/`↓` or `PgUp`/`PgDn` — scroll the open drawer
- `Tab` / `[` / `]` — switch sheets
- `c` / `t` — copy selected cell ID / text (resolves to merge anchor inside merged ranges)
- Click any cell, merged banner, or sheet tab; mouse wheel scrolls grid or open drawer
- `q` / `Ctrl+C` — quit immediately (`Esc` closes open drawer first)

---

## Editing Recipes

### Recipe A: Live Edit in Open Excel (PowerShell COM, Windows)

Use this when the user currently has the `.xlsx` open in Microsoft Excel. Write the script to a temporary `.ps1` file and execute with `powershell -File script.ps1` (avoids inline `-Command` quote-escaping bugs with `$vars`).

```powershell
$ErrorActionPreference = 'Stop'
$targetPath = [System.IO.Path]::GetFullPath('D:\path\to\file.xlsx')

# Attach to the running Excel instance (never kill EXCEL.EXE)
$excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
$wb = $null
foreach ($w in $excel.Workbooks) {
    if ([System.IO.Path]::GetFullPath($w.FullName) -ieq $targetPath) {
        $wb = $w
        break
    }
}
if (-not $wb) {
    throw "Workbook is not open in Excel: $targetPath"
}

$ws = $wb.Worksheets.Item('Users')

# Example 1: Style a merged 3-row banner (NOTE: COM colors are BGR, NOT RGB!)
# Sky blue #87CEEB -> R=0x87, G=0xCE, B=0xEB -> BGR = 0xEBCE87
# Dark navy #0F2942 -> R=0x0F, G=0x29, B=0x42 -> BGR = 0x42290F
$banner = $ws.Range('A1:L3')
$banner.Merge()
$ws.Cells.Item(1, 1).Value2 = 'NovaTech Solutions — Employee Directory'
$banner.Interior.Color = 0xEBCE87
$banner.Font.Color = 0x42290F
$banner.Font.Bold = $true
$banner.Font.Size = 16
$banner.HorizontalAlignment = -4108 # xlCenter
$banner.VerticalAlignment   = -4108 # xlCenter

# Example 2: Update a formula (Excel recalculates cached values automatically)
$ws.Range('C56').Formula = '=ROUND(AVERAGE(C5:C54),0)'

# Example 3: Bulk write for 10k+ rows (FAST — avoid cell-by-cell loops)
$rowCount = 10000
$colCount = 3
$data = New-Object 'object[,]' $rowCount, $colCount
for ($i = 0; $i -lt $rowCount; $i++) {
    $data[$i, 0] = $i + 1
    $data[$i, 1] = "User $($i + 1)"
    $data[$i, 2] = 50000 + ($i % 20) * 1000
}
$ws.Range($ws.Cells.Item(2, 1), $ws.Cells.Item($rowCount + 1, $colCount)).Value2 = $data

$excel.Calculate()
$wb.Save()
Write-Output "Saved $targetPath"
```

---

### Recipe B: Direct ZIP/XML Read/Write (Windows PowerShell, no Python)

Use this when the workbook is closed and you want zero external dependencies.

**Non-locking read** (safe even while Excel has the file open):
```powershell
Add-Type -AssemblyName System.IO.Compression
$fs = [System.IO.File]::Open($path, 'Open', 'Read', 'ReadWrite,Delete')
try {
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Read)
    $entry = $zip.GetEntry('xl/styles.xml')
    $sr = New-Object System.IO.StreamReader($entry.Open())
    $xml = $sr.ReadToEnd()
    $sr.Close()
    $zip.Dispose()
} finally {
    $fs.Close()
}
```

**Safe UTF-8 XML write** (never use `StringWriter`, which emits `encoding="utf-16"`):
```powershell
$ms = New-Object System.IO.MemoryStream
$settings = New-Object System.Xml.XmlWriterSettings
$settings.Encoding = New-Object System.Text.UTF8Encoding($false) # UTF-8 without BOM
$settings.Indent = $false
$writer = [System.Xml.XmlWriter]::Create($ms, $settings)
$xmlDoc.Save($writer)
$writer.Close()
$bytes = $ms.ToArray()
$ms.Dispose()
```

When rebuilding a `.xlsx` ZIP:
- Copy unchanged entries byte-for-byte.
- Always use **forward slashes** (`/`) in entry names (never `\`).
- Write to a temporary file first, validate it opens with `xlsgit textconv`, then replace the original.

---

### Recipe C: Python `openpyxl` (macOS / Linux / Windows)

Use this when Python and `openpyxl` are available and the file is closed:

```python
from pathlib import Path
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

path = Path("book.xlsx")
tmp = path.with_suffix(".tmp.xlsx")

# data_only=False keeps existing formulas intact!
wb = openpyxl.load_workbook(path, data_only=False)
ws = wb["Users"]

# Merge and style a sky-blue banner
ws.merge_cells("A1:L3")
cell = ws["A1"]
cell.value = "NovaTech Solutions — Employee Directory"
cell.fill = PatternFill(fill_type="solid", fgColor="87CEEB")
cell.font = Font(bold=True, size=16, color="0F2942")
cell.alignment = Alignment(horizontal="center", vertical="center")

# Update cells or formulas
ws["C56"] = "=ROUND(AVERAGE(C5:C54),0)"

wb.save(tmp)
tmp.replace(path)
```

> **Note:** After saving with `openpyxl`, formula cells keep their formula strings, but cached values may be blank until opened and saved in Excel/LibreOffice (or evaluated). Use `xlsgit textconv` to confirm formulas are intact.

---

### Recipe D: Handling 10k+ Row Workbooks

1. **Inspect structure first (tiny output):** sheet names, row/column counts, header row, first 5 rows, last 5 rows.
2. **Back up before changing anything:** `Copy-Item file.xlsx file.bak.xlsx` (or ensure clean Git state).
3. **Transform deterministically in code:**
   - Trim/normalize strings, standardize dates, deduplicate by key, merge/join lookup tables, apply formulas.
   - Use bulk array read/write (`$ws.UsedRange.Value2` / `Range.Value2 = $arr`) in COM, or `openpyxl` (`read_only=True` / `write_only=True` for massive data-only pipelines).
4. **Run a post-edit audit script** printing only compact numbers:
   - Row count & column count (before vs. after)
   - Blank count per key column
   - Duplicate key count
   - Numeric column sums/averages (reconciled before vs. after)
   - Scan for Excel formula errors: `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`
5. **Summarize the diff** with `xlsgit diff file.bak.xlsx file.xlsx` (pipe to a file or head/count changed rows rather than printing thousands of lines into chat).

---

## Common Gotchas Checklist

- **COM `.Color` is BGR, not RGB.** Convert `#RRGGBB` to `0xBBGGRR` (e.g., sky blue `#87CEEB` → `0xEBCE87`).
- **PowerShell `StringWriter` emits `utf-16`.** Always write XML via `MemoryStream` + `XmlWriterSettings` with `UTF8Encoding($false)`.
- **ZIP entry paths must use `/`.** Backslashes break OOXML readers on macOS/Linux and strict parsers.
- **Inline PowerShell `-Command "..."` eats `$variables`.** Always write scripts to a `.ps1` file and invoke with `-File`.
- **Inserting rows shifts references.** If you insert a header/banner above data, also update `autoFilter`, freeze panes, and cross-sheet formula ranges (e.g., `Users!L2:L51` → `Users!L5:L54`).
- **Date systems:** Respect 1900 vs. `date1904` workbooks (serial 60 is Excel's fictitious `1900-02-29`). Time-only values are fractional serials `< 1.0`. Elapsed durations use `[h]:mm:ss`.
- **Absolute vs. relative merges:** OOXML `<mergeCell>` refs can include `$` (e.g., `$A$1:$L$3`).
- **Theme colors & tints:** Excel often stores fills as `theme` + HSL luminance `tint` rather than explicit `rgb`.
- **Reinstalling `xlsgit` while watching:** On Windows, close `xlsgit watch` (`q`) before running `cargo install --path . --force` to avoid `Access is denied (os error 5)`.

---

## Post-Edit Verification Checklist

- [ ] Sheet names, row counts, and column counts match expectations
- [ ] Cross-sheet formulas still point to the right ranges
- [ ] Zero unexpected formula errors (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A`, `#NUM!`)
- [ ] Totals/averages match expected math
- [ ] `xlsgit diff before.xlsx after.xlsx` (or `git diff`) shows only intended edits
- [ ] Workbook opens cleanly in `xlsgit watch file.xlsx --once`
- [ ] Temporary scratch scripts and backup copies cleaned up (once the user confirms)
