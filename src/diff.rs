use crate::xlsx::{Sheet, Workbook, col_to_letters};
use std::collections::{BTreeSet, HashMap};
use std::fmt::Write;

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct CellChange {
    pub sheet: String,
    pub reference: String,
    pub row: u32,
    pub col: u32,
    pub old_value: String,
    pub new_value: String,
    pub old_formula: Option<String>,
    pub new_formula: Option<String>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RowChangeKind {
    Added,
    Removed,
    Modified,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RowCellDiff {
    pub col: u32,
    pub old_value: String,
    pub new_value: String,
    pub old_formula: Option<String>,
    pub new_formula: Option<String>,
    pub changed: bool,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct RowChange {
    pub sheet: String,
    pub row: u32,
    pub kind: RowChangeKind,
    pub cells: Vec<RowCellDiff>,
}

impl RowChange {
    pub fn cell(&self, col: u32) -> Option<&RowCellDiff> {
        // O(1) fast path for dense rows (cols 1..=last_col), O(log C) fallback otherwise.
        if let Some(idx) = col.checked_sub(1).map(|i| i as usize)
            && let Some(c) = self.cells.get(idx)
            && c.col == col
        {
            return Some(c);
        }
        self.cells
            .binary_search_by_key(&col, |c| c.col)
            .ok()
            .map(|idx| &self.cells[idx])
    }
}

/// Renders an entire workbook (all sheets) as deterministic text for Git's `diff.xlsx.textconv`.
/// By default outputs one row per line (`Sheet!R2: col1 | col2 | ...`) so `git diff` displays
/// previous-row / new-row diffs. With `cells_mode = true`, outputs one cell per line.
pub fn format_textconv(wb: &Workbook, cells_mode: bool) -> String {
    let mut out = String::new();
    for sheet in &wb.sheets {
        let prefix = format_sheet_prefix(&sheet.name);
        let _ = writeln!(out, "=== Sheet: {} ===", sheet.name);
        if cells_mode {
            for cell in sheet.cells.values() {
                let f_sfx = format_formula_suffix(&cell.formula);
                let _ = writeln!(out, "{prefix}!{}: {}{f_sfx}", cell.reference, cell.value);
            }
        } else {
            // `sheet.cells` is a BTreeMap sorted by (row, col). Emit only populated cells
            // as `COL=value` with `\` and `|` escaped so sparse rows stay compact and unambiguous.
            let mut cur_row: Option<u32> = None;
            let mut cols: Vec<String> = Vec::new();
            for (&(row, col), cell) in &sheet.cells {
                if cur_row != Some(row) {
                    if let Some(prev_row) = cur_row {
                        let _ = writeln!(out, "{prefix}!R{prev_row}: {}", cols.join(" | "));
                        cols.clear();
                    }
                    cur_row = Some(row);
                }
                let f_sfx = escape_row_cell(&format_formula_suffix(&cell.formula));
                let escaped = escape_row_cell(&cell.value);
                cols.push(format!("{}={escaped}{f_sfx}", col_to_letters(col)));
            }
            if let Some(last_row) = cur_row {
                let _ = writeln!(out, "{prefix}!R{last_row}: {}", cols.join(" | "));
            }
        }
    }
    // Always include the workbook hash so non-cell edits (styles, macros, charts, comments)
    // still surface in `git diff` instead of silently showing empty output.
    if !wb.hash.is_empty() {
        let _ = writeln!(out, "# sha256: {}", wb.hash);
    }
    out
}

pub fn format_sheet_prefix(name: &str) -> String {
    if name.contains(' ') || name.contains('!') || name.contains('\'') {
        format!("'{}'", name.replace('\'', "''"))
    } else {
        name.to_string()
    }
}

fn escape_row_cell(value: &str) -> String {
    if !value.contains('|') && !value.contains('\\') {
        return value.to_string();
    }
    value.replace('\\', "\\\\").replace('|', "\\|")
}

/// Computes cell-level differences across every sheet between two workbooks.
pub fn diff_workbooks(old_wb: &Workbook, new_wb: &Workbook) -> Vec<CellChange> {
    let mut changes = Vec::new();
    for name in collect_sheet_names(old_wb, new_wb) {
        let old_sheet = old_wb.sheets.iter().find(|s| s.name == name);
        let new_sheet = new_wb.sheets.iter().find(|s| s.name == name);
        changes.extend(diff_sheets(&name, old_sheet, new_sheet));
    }
    changes
}

/// Computes row-grouped differences across every sheet, keeping full row context so UIs
/// can render previous-row (`-`) and new-row (`+`) diffs with changed cells highlighted.
pub fn diff_workbook_rows(old_wb: &Workbook, new_wb: &Workbook) -> Vec<RowChange> {
    let mut out = Vec::new();
    for name in collect_sheet_names(old_wb, new_wb) {
        let old_sheet = old_wb.sheets.iter().find(|s| s.name == name);
        let new_sheet = new_wb.sheets.iter().find(|s| s.name == name);
        out.extend(diff_sheet_rows(&name, old_sheet, new_sheet));
    }
    out
}

fn collect_sheet_names(old_wb: &Workbook, new_wb: &Workbook) -> Vec<String> {
    let mut sheet_names = Vec::new();
    let mut seen = BTreeSet::new();
    for s in &old_wb.sheets {
        if seen.insert(s.name.clone()) {
            sheet_names.push(s.name.clone());
        }
    }
    for s in &new_wb.sheets {
        if seen.insert(s.name.clone()) {
            sheet_names.push(s.name.clone());
        }
    }
    sheet_names
}

fn diff_sheets(
    name: &str,
    old_sheet: Option<&Sheet>,
    new_sheet: Option<&Sheet>,
) -> Vec<CellChange> {
    let mut coords = BTreeSet::new();
    if let Some(s) = old_sheet {
        coords.extend(s.cells.keys().copied());
    }
    if let Some(s) = new_sheet {
        coords.extend(s.cells.keys().copied());
    }

    let mut out = Vec::new();
    for (row, col) in coords {
        let old_cell = old_sheet.and_then(|s| s.cell(row, col));
        let new_cell = new_sheet.and_then(|s| s.cell(row, col));

        let old_val = old_cell.map(|c| c.value.as_str()).unwrap_or("");
        let new_val = new_cell.map(|c| c.value.as_str()).unwrap_or("");
        let old_f = old_cell.and_then(|c| c.formula.clone());
        let new_f = new_cell.and_then(|c| c.formula.clone());

        if old_val != new_val || old_f != new_f {
            let reference = new_cell
                .or(old_cell)
                .map(|c| c.reference.clone())
                .unwrap_or_default();
            out.push(CellChange {
                sheet: name.to_string(),
                reference,
                row,
                col,
                old_value: old_val.to_string(),
                new_value: new_val.to_string(),
                old_formula: old_f,
                new_formula: new_f,
            });
        }
    }

    out
}

fn diff_sheet_rows(
    name: &str,
    old_sheet: Option<&Sheet>,
    new_sheet: Option<&Sheet>,
) -> Vec<RowChange> {
    let changed_rows: BTreeSet<u32> = diff_sheets(name, old_sheet, new_sheet)
        .into_iter()
        .map(|c| c.row)
        .collect();

    // Single O(populated cells) pass per sheet, skipping unchanged rows so distant columns
    // like XFD and large unchanged sheets never blow up memory.
    let mut row_cols: HashMap<u32, (bool, bool, BTreeSet<u32>)> = HashMap::new();
    if let Some(s) = old_sheet {
        for &(r, c) in s.cells.keys() {
            if !changed_rows.contains(&r) {
                continue;
            }
            let entry = row_cols.entry(r).or_insert_with(|| (false, false, BTreeSet::new()));
            entry.0 = true;
            entry.2.insert(c);
        }
    }
    if let Some(s) = new_sheet {
        for &(r, c) in s.cells.keys() {
            if !changed_rows.contains(&r) {
                continue;
            }
            let entry = row_cols.entry(r).or_insert_with(|| (false, false, BTreeSet::new()));
            entry.1 = true;
            entry.2.insert(c);
        }
    }

    let mut out = Vec::new();
    for row in changed_rows {
        let Some((has_old, has_new, cols)) = row_cols.remove(&row) else {
            continue;
        };

        let kind = match (has_old, has_new) {
            (false, true) => RowChangeKind::Added,
            (true, false) => RowChangeKind::Removed,
            _ => RowChangeKind::Modified,
        };

        let mut cells = Vec::with_capacity(cols.len());
        for col in cols {
            let old_cell = old_sheet.and_then(|s| s.cell(row, col));
            let new_cell = new_sheet.and_then(|s| s.cell(row, col));
            let old_val = old_cell.map(|c| c.value.as_str()).unwrap_or("");
            let new_val = new_cell.map(|c| c.value.as_str()).unwrap_or("");
            let old_f = old_cell.and_then(|c| c.formula.clone());
            let new_f = new_cell.and_then(|c| c.formula.clone());
            let changed = old_val != new_val || old_f != new_f;

            cells.push(RowCellDiff {
                col,
                old_value: old_val.to_string(),
                new_value: new_val.to_string(),
                old_formula: old_f,
                new_formula: new_f,
                changed,
            });
        }

        out.push(RowChange {
            sheet: name.to_string(),
            row,
            kind,
            cells,
        });
    }

    out
}

pub fn format_diff_with_status(
    old_wb: &Workbook,
    new_wb: &Workbook,
    cells_mode: bool,
    use_color: bool,
) -> (String, bool) {
    let bytes_differ =
        !old_wb.hash.is_empty() && !new_wb.hash.is_empty() && old_wb.hash != new_wb.hash;
    if cells_mode {
        let changes = diff_workbooks(old_wb, new_wb);
        if changes.is_empty() && bytes_differ {
            return (
                "No cell value/formula changes (workbook bytes/styles/macros differ).\n"
                    .to_string(),
                true,
            );
        }
        let has_diff = !changes.is_empty() || bytes_differ;
        return (format_cell_diff_report(&changes, use_color), has_diff);
    }

    let rows = diff_workbook_rows(old_wb, new_wb);
    if rows.is_empty() && bytes_differ {
        return (
            "No cell value/formula changes (workbook bytes/styles/macros differ).\n".to_string(),
            true,
        );
    }
    let has_diff = !rows.is_empty() || bytes_differ;
    (format_row_diff_report(&rows, use_color), has_diff)
}

#[cfg(test)]
pub fn format_diff_report(
    old_wb: &Workbook,
    new_wb: &Workbook,
    cells_mode: bool,
    use_color: bool,
) -> String {
    format_diff_with_status(old_wb, new_wb, cells_mode, use_color).0
}

fn format_cell_diff_report(changes: &[CellChange], use_color: bool) -> String {
    if changes.is_empty() {
        return "No cell changes.\n".to_string();
    }

    let (red, green, cyan, reset) = if use_color {
        ("\x1b[31m", "\x1b[32m", "\x1b[36m", "\x1b[0m")
    } else {
        ("", "", "", "")
    };

    let mut out = String::new();
    let mut current_sheet = "";
    for ch in changes {
        if ch.sheet != current_sheet {
            current_sheet = &ch.sheet;
            let _ = writeln!(out, "{cyan}=== Sheet: {} ==={reset}", ch.sheet);
        }

        let old_f = format_formula_suffix(&ch.old_formula);
        let new_f = format_formula_suffix(&ch.new_formula);

        if !ch.old_value.is_empty() || ch.old_formula.is_some() {
            let _ = writeln!(out, "{red}- {}: {}{old_f}{reset}", ch.reference, ch.old_value);
        }
        if !ch.new_value.is_empty() || ch.new_formula.is_some() {
            let _ = writeln!(out, "{green}+ {}: {}{new_f}{reset}", ch.reference, ch.new_value);
        }
    }
    out
}

fn format_row_diff_report(rows: &[RowChange], use_color: bool) -> String {
    if rows.is_empty() {
        return "No cell changes.\n".to_string();
    }

    let (red, bold_red, green, bold_green, dim, cyan, reset) = if use_color {
        (
            "\x1b[31m",
            "\x1b[1;31m",
            "\x1b[32m",
            "\x1b[1;32m",
            "\x1b[2m",
            "\x1b[36m",
            "\x1b[0m",
        )
    } else {
        ("", "", "", "", "", "", "")
    };

    let mut out = String::new();
    let mut idx = 0;
    while idx < rows.len() {
        let sheet_name = &rows[idx].sheet;
        let end = rows[idx..]
            .iter()
            .position(|r| r.sheet != *sheet_name)
            .map(|rel| idx + rel)
            .unwrap_or(rows.len());
        let sheet_rows = &rows[idx..end];
        idx = end;

        let max_row = sheet_rows.iter().map(|r| r.row).max().unwrap_or(1);
        let row_w = max_row.to_string().len().max(2);

        let _ = writeln!(out, "{cyan}=== Sheet: {sheet_name} ==={reset}");
        for rc in sheet_rows {
            // Dense contiguous rows (1..=N) render as clean positional columns; sparse rows use `COL=val`.
            let populated: Vec<&RowCellDiff> = rc.cells.iter().collect();
            let is_sparse = populated
                .iter()
                .enumerate()
                .any(|(i, c)| c.col != (i + 1) as u32);

            if matches!(rc.kind, RowChangeKind::Removed | RowChangeKind::Modified) {
                let mut line = String::new();
                let _ = write!(line, "{red}- {:>row_w$} │{reset} ", rc.row);
                for (c_i, cell) in populated.iter().enumerate() {
                    if c_i > 0 {
                        let _ = write!(line, "{dim} │ {reset}");
                    }
                    let val = escape_row_cell(&cell.old_value);
                    let f_sfx = escape_row_cell(&format_formula_suffix(&cell.old_formula));
                    let txt = if is_sparse {
                        format!("{}={val}{f_sfx}", col_to_letters(cell.col))
                    } else {
                        format!("{val}{f_sfx}")
                    };
                    if cell.changed {
                        let _ = write!(line, "{bold_red}{txt}{reset}");
                    } else {
                        let _ = write!(line, "{dim}{txt}{reset}");
                    }
                }
                let _ = writeln!(out, "{line}");
            }
            if matches!(rc.kind, RowChangeKind::Added | RowChangeKind::Modified) {
                let mut line = String::new();
                let _ = write!(line, "{green}+ {:>row_w$} │{reset} ", rc.row);
                for (c_i, cell) in populated.iter().enumerate() {
                    if c_i > 0 {
                        let _ = write!(line, "{dim} │ {reset}");
                    }
                    let val = escape_row_cell(&cell.new_value);
                    let f_sfx = escape_row_cell(&format_formula_suffix(&cell.new_formula));
                    let txt = if is_sparse {
                        format!("{}={val}{f_sfx}", col_to_letters(cell.col))
                    } else {
                        format!("{val}{f_sfx}")
                    };
                    if cell.changed {
                        let _ = write!(line, "{bold_green}{txt}{reset}");
                    } else {
                        let _ = write!(line, "{dim}{txt}{reset}");
                    }
                }
                let _ = writeln!(out, "{line}");
            }
        }
    }
    out
}

fn format_formula_suffix(formula: &Option<String>) -> String {
    match formula {
        Some(f) if !f.is_empty() => format!(" [={f}]"),
        Some(_) => " [=<shared formula>]".to_string(),
        None => String::new(),
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::xlsx::Cell;
    use std::collections::BTreeMap;

    type RawCell<'a> = (u32, u32, &'a str, &'a str, Option<&'a str>);

    fn make_wb(sheets: Vec<(&str, Vec<RawCell<'_>>)>) -> Workbook {
        let parsed = sheets
            .into_iter()
            .map(|(name, raw)| {
                let mut cells = BTreeMap::new();
                let mut max_row = 0;
                let mut max_col = 0;
                for (row, col, reference, value, formula) in raw {
                    max_row = max_row.max(row);
                    max_col = max_col.max(col);
                    cells.insert(
                        (row, col),
                        Cell {
                            col,
                            row,
                            reference: reference.to_string(),
                            value: value.to_string(),
                            formula: formula.map(str::to_string),
                        },
                    );
                }
                Sheet {
                    name: name.to_string(),
                    cells,
                    merges: Vec::new(),
                    fills: std::collections::HashMap::new(),
                    max_row,
                    max_col,
                }
            })
            .collect();
        Workbook {
            sheets: parsed,
            hash: String::new(),
        }
    }

    #[test]
    fn textconv_row_and_cell_modes() {
        let wb = make_wb(vec![(
            "Users",
            vec![
                (1, 1, "A1", "ID", None),
                (1, 2, "B1", "Name", None),
                (2, 1, "A2", "1", None),
                (2, 2, "B2", "Alice", None),
            ],
        )]);

        let row_out = format_textconv(&wb, false);
        assert!(row_out.contains("Users!R1: A=ID | B=Name"));
        assert!(row_out.contains("Users!R2: A=1 | B=Alice"));

        let cell_out = format_textconv(&wb, true);
        assert!(cell_out.contains("Users!A1: ID"));
        assert!(cell_out.contains("Users!B2: Alice"));
    }

    #[test]
    fn row_mode_stays_compact_for_sparse_rows_and_escapes_pipes() {
        let old_wb = make_wb(vec![(
            "Data",
            vec![
                (1, 1, "A1", "a | b", None),
                (1, 100, "CV1", "far", None),
            ],
        )]);
        let new_wb = make_wb(vec![(
            "Data",
            vec![
                (1, 1, "A1", "a | b", None),
                (1, 100, "CV1", "near", None),
            ],
        )]);

        let text = format_textconv(&old_wb, false);
        assert!(text.contains(r"Data!R1: A=a \| b | CV=far"));
        assert!(text.lines().find(|l| l.starts_with("Data!R1:")).unwrap().len() < 40);

        let report = format_diff_report(&old_wb, &new_wb, false, false);
        assert!(report.contains(r"-  1 │ A=a \| b │ CV=far"));
        assert!(report.contains(r"+  1 │ A=a \| b │ CV=near"));

        let f_wb = make_wb(vec![(
            "Data",
            vec![(1, 1, "A1", "ok", Some(r#"IF(A1="a | b","x\y","z")"#))],
        )]);
        let f_text = format_textconv(&f_wb, false);
        assert!(f_text.contains(r#"Data!R1: A=ok [=IF(A1="a \| b","x\\y","z")]"#));
    }

    #[test]
    fn row_diff_groups_modified_added_and_removed_rows() {
        let old_wb = make_wb(vec![(
            "Users",
            vec![
                (1, 1, "A1", "ID", None),
                (1, 2, "B1", "Age", None),
                (2, 1, "A2", "1", None),
                (2, 2, "B2", "28", None),
                (3, 1, "A3", "2", None),
                (3, 2, "B3", "40", None),
            ],
        )]);
        let new_wb = make_wb(vec![(
            "Users",
            vec![
                (1, 1, "A1", "ID", None),
                (1, 2, "B1", "Age", None),
                (2, 1, "A2", "1", None),
                (2, 2, "B2", "29", None),
                (4, 1, "A4", "3", None),
                (4, 2, "B4", "22", None),
            ],
        )]);

        let rows = diff_workbook_rows(&old_wb, &new_wb);
        assert_eq!(rows.len(), 3);
        assert_eq!(rows[0].row, 2);
        assert_eq!(rows[0].kind, RowChangeKind::Modified);
        assert!(!rows[0].cells[0].changed);
        assert!(rows[0].cells[1].changed);
        assert_eq!(rows[1].row, 3);
        assert_eq!(rows[1].kind, RowChangeKind::Removed);
        assert_eq!(rows[2].row, 4);
        assert_eq!(rows[2].kind, RowChangeKind::Added);

        let report = format_diff_report(&old_wb, &new_wb, false, false);
        assert!(report.contains("-  2 │ 1 │ 28"));
        assert!(report.contains("+  2 │ 1 │ 29"));
        assert!(report.contains("-  3 │ 2 │ 40"));
        assert!(report.contains("+  4 │ 3 │ 22"));
    }

    #[test]
    fn quotes_special_sheet_names_in_textconv() {
        let wb = make_wb(vec![
            ("Q4 Sales", vec![(1, 1, "A1", "Rev", None)]),
            ("Bob's!Tab", vec![(1, 1, "A1", "Ok", None)]),
        ]);

        let row_out = format_textconv(&wb, false);
        assert!(row_out.contains("'Q4 Sales'!R1: A=Rev"));
        assert!(row_out.contains("'Bob''s!Tab'!R1: A=Ok"));

        let cell_out = format_textconv(&wb, true);
        assert!(cell_out.contains("'Q4 Sales'!A1: Rev"));
        assert!(cell_out.contains("'Bob''s!Tab'!A1: Ok"));
    }

    #[test]
    fn detects_added_removed_sheets_and_formula_only_changes() {
        let old_wb = make_wb(vec![
            ("Keep", vec![(1, 1, "A1", "10", Some("SUM(B1:B2)"))]),
            ("OldTab", vec![(1, 1, "A1", "bye", None)]),
        ]);
        let new_wb = make_wb(vec![
            ("Keep", vec![(1, 1, "A1", "10", Some("SUM(B1:B3)"))]),
            ("NewTab", vec![(1, 1, "A1", "hi", None)]),
        ]);

        let rows = diff_workbook_rows(&old_wb, &new_wb);
        assert_eq!(rows.len(), 3);

        assert_eq!(rows[0].sheet, "Keep");
        assert_eq!(rows[0].kind, RowChangeKind::Modified);
        assert!(rows[0].cells[0].changed);
        assert_eq!(rows[0].cells[0].old_formula.as_deref(), Some("SUM(B1:B2)"));
        assert_eq!(rows[0].cells[0].new_formula.as_deref(), Some("SUM(B1:B3)"));

        assert_eq!(rows[1].sheet, "OldTab");
        assert_eq!(rows[1].kind, RowChangeKind::Removed);

        assert_eq!(rows[2].sheet, "NewTab");
        assert_eq!(rows[2].kind, RowChangeKind::Added);
    }

    #[test]
    fn textconv_emits_hash_and_diff_reports_non_cell_changes() {
        let mut old_wb = make_wb(vec![("S1", vec![(1, 1, "A1", "same", None)])]);
        old_wb.hash = "aaaa".to_string();
        let mut new_wb = make_wb(vec![("S1", vec![(1, 1, "A1", "same", None)])]);
        new_wb.hash = "bbbb".to_string();

        assert!(format_textconv(&old_wb, false).contains("# sha256: aaaa"));
        assert!(format_textconv(&new_wb, true).contains("# sha256: bbbb"));
        assert!(format_diff_report(&old_wb, &new_wb, false, false).contains("bytes/styles/macros differ"));
    }
}
