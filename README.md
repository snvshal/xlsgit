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
cargo install --git https://github.com/snvshal/xlsgit
# or locally:
cargo install --path .
```

## Quick Start

```bash
# Configure the current Git repo (adds .gitattributes, .gitignore & diff.xlsx.textconv)
xlsgit init

# Or configure globally so it works in EVERY Git repo automatically
xlsgit init --global

# Normal Git commands now show real cell-by-cell diffs across every sheet (Sheet!Cell)
git diff
git log -p

# Compare two Excel files directly (even without Git)
xlsgit diff old.xlsx new.xlsx

# Watch an Excel workbook live in the terminal with change highlights
xlsgit watch random_users.xlsx
```

## Watch Mode Controls
- **Arrow keys**: move cursor & scroll (`Ctrl+Arrows`: fast scroll — 10 rows / 3 cols; `j`/`k` also scroll vertically)
- **`PgUp` / `PgDn`**: jump 10 rows (scrolls open Diff/Logs drawer by 5 lines)
- **`Home` / `End`**: jump to the top or bottom of the spreadsheet
- **`Tab` / `[` / `]`**: switch between sheet tabs (auto-switches when another sheet changes)
- **`d`**: toggle the live Git diff box for the active sheet (vs `HEAD` or staged index)
- **`l`**: toggle the responsive change logs box (2–10 rows)
- **`w` / `s`** (or **`Shift+↑` / `Shift+↓`**): scroll the open Diff or Logs box
- **`c`**: copy selected cell ID (e.g., `C3`) to clipboard
- **`t`**: copy selected cell text/value to clipboard
- **`q` / `Ctrl+C`** (or **`Esc`**): quit (closes open drawer first)
- **`--once`**: print a single plain-text snapshot and exit

## Publishing a Release

```bash
git tag v0.1.0
git push origin v0.1.0
```
GitHub Actions automatically tests on Windows, macOS, and Linux, builds release archives for all 4 targets, generates `SHA256SUMS.txt`, and publishes them with `install.sh` and `install.ps1`.
