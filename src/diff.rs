use crate::xlsx::{Sheet, Workbook};
use std::collections::BTreeSet;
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

/// Renders an entire workbook (all sheets) as deterministic line-per-cell text
/// suitable for Git's `diff.xlsx.textconv`. Every line includes `Sheet!Cell` so
/// Git diff hunks remain unambiguous even thousands of rows below the header.
pub fn format_textconv(wb: &Workbook) -> String {
    let mut out = String::new();
    for sheet in &wb.sheets {
        let prefix = format_sheet_prefix(&sheet.name);
        let _ = writeln!(out, "=== Sheet: {} ===", sheet.name);
        for cell in sheet.cells.values() {
            match &cell.formula {
                Some(f) if !f.is_empty() => {
                    let _ = writeln!(
                        out,
                        "{prefix}!{}: {} [={}]",
                        cell.reference, cell.value, f
                    );
                }
                Some(_) => {
                    let _ = writeln!(
                        out,
                        "{prefix}!{}: {} [=<shared formula>]",
                        cell.reference, cell.value
                    );
                }
                None => {
                    let _ = writeln!(out, "{prefix}!{}: {}", cell.reference, cell.value);
                }
            }
        }
    }
    out
}

fn format_sheet_prefix(name: &str) -> String {
    if name.contains(' ') || name.contains('!') || name.contains('\'') {
        format!("'{}'", name.replace('\'', "''"))
    } else {
        name.to_string()
    }
}

/// Computes cell-level differences across every sheet between two workbooks.
pub fn diff_workbooks(old_wb: &Workbook, new_wb: &Workbook) -> Vec<CellChange> {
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

    let mut changes = Vec::new();
    for name in sheet_names {
        let old_sheet = old_wb.sheets.iter().find(|s| s.name == name);
        let new_sheet = new_wb.sheets.iter().find(|s| s.name == name);
        changes.extend(diff_sheets(&name, old_sheet, new_sheet));
    }

    changes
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

pub fn format_diff_report(changes: &[CellChange], use_color: bool) -> String {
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

fn format_formula_suffix(formula: &Option<String>) -> String {
    match formula {
        Some(f) if !f.is_empty() => format!(" [={f}]"),
        Some(_) => " [=<shared formula>]".to_string(),
        None => String::new(),
    }
}
