# AGENTS.md

Guide for coding agents working in `xlsgit` (`https://github.com/snvshal/xlsgit`).

## Overview
`xlsgit` is a cross-platform, single-binary Rust CLI (edition 2024) for:
- Row-paired Git diffs (`textconv`) across all `.xlsx`/`.xlsm` files and all sheets (`Sheet!R<n>: A=val | B=val` with `--cells` fallback for `Sheet!Cell: value [=formula]`)
- Direct workbook-to-workbook diffing (`xlsgit diff old.xlsx new.xlsx`)
- Live terminal spreadsheet watching (`xlsgit watch file.xlsx`) built with `ratatui` (using `ratatui::crossterm` re-export — do not add a separate `crossterm` crate)

## Repository Layout
- `src/main.rs` — `clap` CLI definitions and subcommand dispatch (`init`, `textconv`, `diff`, `watch`)
- `src/xlsx.rs` — Pure `zip` + `quick-xml` parser (no Excel/COM/Python dependency)
- `src/diff.rs` — `format_textconv` (row-paired `Sheet!R<n>: COL=val` with escaped `|`/`\` by default, or `--cells` for cell-per-line, plus `# sha256:` trailer), `diff_workbook_rows`, and colored/plain diff reporting
- `src/git_setup.rs` — Idempotent `init` / `init --global` (writes `.gitattributes`, `.gitignore`, `diff.xlsx.textconv`, `diff.xlsx.cachetextconv false`)
- `src/watch.rs` — Live `ratatui` TUI: sheet tabs, scrolling, green flash highlights, copy hotkeys (`c`/`t`), boxed cell/formula bar (top) & status bar (bottom), toggleable scrollable Logs (`l`) & live Git Diff (`d`) drawers
- `install.sh` / `install.ps1` — One-line installers targeting `snvshal/xlsgit` GitHub Releases with strict SHA-256 verification
- `.github/workflows/ci.yml` — Test + release build matrix (`ubuntu-latest`, `macos-latest`, `windows-latest`)
- `.github/workflows/release.yml` — Tag `v*` release builds (`windows-latest`, `ubuntu-latest`, `macos-latest`, `macos-15-intel`) + `SHA256SUMS.txt`

## Key Invariants & Gotchas
1. **Non-locking reads (Windows):** `read_file_bytes_non_locking` opens files with `share_mode(0x7)` (`READ | WRITE | DELETE`) and reads everything into memory immediately so Excel saves never collide with `watch` or `textconv`.
2. **OOXML parsing (`src/xlsx.rs`):**
   - Handle both `inlineStr` and `xl/sharedStrings.xml` (ignoring phonetic `<rPh>` runs).
   - Normalize relationship target paths with `normalize_zip_path("xl", target)` so `.`, `..`, `\`, and leading `/` resolve cleanly.
   - Respect `<workbookPr date1904="1|true"/>` (1904 epoch = `1904-01-01`, serial `>= 0.0`).
   - 1900 date system: serials `1..=59` use base `1899-12-31` (`1 = 1900-01-01`, `59 = 1900-02-28`), serial `60` is fictitious `1900-02-29`, serials `>= 61` use base `1899-12-30` (`61 = 1900-03-01`).
   - Carry fractional-second rounding (`total_secs == 86_400`) into `days` before formatting the calendar date so midnight rollover advances the date.
   - Classify `Date`, `Time`, and `DateTime` separately (preserving elapsed bracketed time tokens like `[h]`, `[m]`, `[s]`). Time-only cells accept `serial >= 0.0` even in the 1900 system (`0.5` → `12:00:00`).
   - `quick-xml` 0.43 returns `&str` (not `&[u8]`) from `local_name()`, `attr.value`, and text events. `zip` 9.x `file_names()` yields `Result<Cow<'_, str>, ZipError>`.
   - Parse `<mergeCell ref="..."/>` (stripping `$` in absolute refs), sort `Sheet::merges` by `(start_row, start_col)`, and guard `max_row`/`max_col` against pathological full-sheet merges.
   - Store solid fills (RGB, `xl/theme/theme1.xml` + `tint`, and legacy `indexed` palette, respecting `applyFill="0"` and ignoring pure white) in `Sheet::fills` (not `Sheet::cells`) so empty styled anchors render without polluting diffs.
3. **Diff output (`src/diff.rs`):** `format_textconv` defaults to one row per line (`Sheet!R<n>: A=val | B=val`, escaping `|` and `\`) so `git diff` renders previous-row / new-row diffs; `--cells` switches to cell-per-line (`Sheet!Cell: value [=formula]`). Quote sheet names with spaces/`!`/`'`. `xlsgit watch` (`d` drawer) uses `diff_workbook_rows` aligned directly to the grid's `visible_cols`.
4. **Watch TUI (`src/watch.rs`):**
   - Keep `copy_to_clipboard` tail expressions idiomatic (no needless `return`) across all three `#[cfg]` blocks (`windows`, `macos`, `unix`).
   - Keep `README.md` controls in sync with `handle_key` (`l` toggles Logs, `d` toggles Git Diff, `w`/`s` + `Shift+↑`/`↓` + `PgUp`/`PgDn` scroll the open drawer, `Home`/`End` jump the spreadsheet, `c`/`t` copy cell ID/text).
5. **Installers & CI:**
   - Never silently skip checksum verification in `install.sh` or `install.ps1` — fail closed if the entry or hash tool is missing or mismatched.
   - Keep `install.sh` LF-terminated (`.gitattributes` enforces `*.sh text eol=lf`).
   - Do not use retired `macos-13` runner; use `macos-15-intel` for x86_64 macOS until Intel retirement.

## Checks to Run Before Committing / Tagging
```bash
cargo clippy --all-targets -- -D warnings
cargo test --locked
cargo build --release --locked
```
On installers/workflows:
- `sh -n install.sh`
- PowerShell parser check on `install.ps1`
- Confirm no stray `OWNER/xlsgit` placeholders or `target/` artifacts are staged.
- Wait for GitHub CI to finish green on `main` before creating/pushing an annotated release tag (`git tag -a vX.Y.Z -m "Release vX.Y.Z"`).
