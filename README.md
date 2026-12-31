# xlsgit

Fast, single-binary CLI for **cell-level Git diffs** and **live terminal watching** of Excel (`.xlsx` / `.xlsm`) files across all sheets.

## Install

### Windows (PowerShell)
```powershell
irm https://raw.githubusercontent.com/snvshal/xlsgit/main/install.ps1 | iex
```

### macOS / Linux
```bash
curl -fsSL https://raw.githubusercontent.com/snvshal/xlsgit/main/install.sh | sh
```

### From source (requires Rust)
```bash
cargo install --git https://github.com/snvshal/xlsgit --locked
# or locally:
cargo install --path . --locked
```

## Quick Start

```bash
# Configure the current Git repo (adds .gitattributes, .gitignore & diff.xlsx.textconv)
xlsgit init

# Or configure globally so it works in EVERY Git repo automatically
xlsgit init --global

# Normal Git commands now show previous-row / new-row diffs across every sheet
git diff
git log -p

# Compare two Excel files directly (row-paired by default, or --cells for cell-per-line)
# Exits 0 if identical, 1 if cell or byte differences exist
xlsgit diff old.xlsx new.xlsx
xlsgit diff old.xlsx new.xlsx --cells

# Convert a workbook to text (also supports --cells for legacy cell-per-line output)
xlsgit textconv sheet.xlsx
xlsgit textconv sheet.xlsx --cells

# Watch an Excel workbook live in the terminal with change highlights
xlsgit watch random_users.xlsx
```

## Watch Mode Controls
- **Mouse**: left-click any cell (or merged banner) to select it, left-click a sheet tab to switch, scroll wheel over the grid or open Diff/Logs drawer *(hold `Shift` to drag-select terminal text)*
- **Merged banners & fills**: merged ranges render centered across their spanned columns with solid RGB, theme, or indexed banner fills (normal unmerged cells keep native dark terminal colors)
- **Arrow keys**: move cursor & scroll (`Ctrl+Arrows`: fast scroll — 10 rows / 3 cols; `j`/`k` also scroll vertically)
- **`PgUp` / `PgDn`**: jump 10 rows (scrolls open Diff/Logs drawer by 5 lines)
- **`Home` / `End`**: jump to the top or bottom of the spreadsheet
- **`Tab` / `[` / `]`**: switch between sheet tabs (auto-switches when another sheet changes)
- **`d`**: toggle the live Git diff box for the active sheet (vs `HEAD` or staged index)
- **`l`**: toggle the responsive change logs box (2–10 rows)
- **`w` / `s`** (or **`Shift+↑` / `Shift+↓`**): scroll the open Diff or Logs box
- **`c`**: copy selected cell ID (e.g., `C3`) to clipboard
- **`t`**: copy selected cell text/value to clipboard
- **`q` / `Ctrl+C`**: quit immediately (`Esc` closes an open Diff/Logs drawer first, then quits)
- **Watch CLI flags**: `--sheet <name-or-index>`, `--interval-ms <ms>` (default `350`), `--highlight-secs <s>` (default `4`), `--once` (print one snapshot and exit)

## Publishing a Release

```bash
git tag v0.1.0
git push origin v0.1.0
```
GitHub Actions automatically tests on Windows, macOS, and Linux, builds release archives for all 4 targets, generates `SHA256SUMS.txt`, and publishes them with `install.sh` and `install.ps1`.
