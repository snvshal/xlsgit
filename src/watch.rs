use crate::diff::{RowChange, RowChangeKind, diff_workbook_rows, diff_workbooks};
use crate::xlsx::{Sheet, Workbook, col_to_letters, load_workbook, parse_workbook_bytes, read_file_bytes_non_locking};
use anyhow::{Result, bail};
use chrono::Local;
use ratatui::Terminal;
use ratatui::backend::CrosstermBackend;
use ratatui::crossterm::event::{
    self, DisableMouseCapture, EnableMouseCapture, Event, KeyCode, KeyEventKind, KeyModifiers,
    MouseButton, MouseEvent, MouseEventKind,
};
use ratatui::crossterm::execute;
use ratatui::crossterm::terminal::{EnterAlternateScreen, LeaveAlternateScreen, disable_raw_mode, enable_raw_mode};
use ratatui::layout::{Alignment, Constraint, Direction, Layout, Margin, Rect};
use ratatui::style::{Color, Modifier, Style};
use ratatui::text::{Line, Span};
use ratatui::widgets::{Block, Borders, Paragraph, Scrollbar, ScrollbarOrientation, ScrollbarState};
use std::collections::{HashMap, VecDeque};
use std::io;
use std::path::{Path, PathBuf};
use std::process::Command;
use std::sync::mpsc::{self, Receiver};
use std::time::{Duration, Instant, SystemTime};

type DiffResult = (u64, String, Vec<RowChange>, Option<(String, Color)>);

#[derive(Default)]
struct UiHitMap {
    tab_rects: Vec<(u16, u16, usize)>,
    grid_area: Rect,
    grid_data_y: u16,
    grid_first_row: u32,
    grid_last_row: u32,
    grid_cols: Vec<(u16, u16, u32)>,
    drawer_area: Option<Rect>,
}

struct AppState {
    file_name: String,
    file_path: PathBuf,
    workbook: Workbook,
    active_sheet: usize,
    scroll_row: u32,
    scroll_col: u32,
    cursor_row: u32,
    cursor_col: u32,
    highlights: HashMap<(String, u32, u32), Instant>,
    recent_changes: VecDeque<String>,
    log_scroll: usize,
    last_updated: String,
    status_msg: String,
    toast: Option<(String, Instant)>,
    show_logs: bool,
    show_diff: bool,
    diff_scroll: usize,
    diff_label: String,
    diff_sheet: Option<String>,
    diff_rows: Vec<RowChange>,
    diff_message: Option<(String, Color)>,
    diff_gen: u64,
    diff_rx: Option<Receiver<DiffResult>>,
    col_widths_cache: Vec<Vec<usize>>,
    hit_map: UiHitMap,
    highlight_duration: Duration,
    last_mtime: Option<SystemTime>,
    last_len: u64,
}

pub fn run_watch(
    path: &Path,
    sheet_selector: Option<&str>,
    interval_ms: u64,
    highlight_secs: u64,
    once: bool,
) -> Result<()> {
    let workbook = load_workbook(path)?;
    if workbook.sheets.is_empty() {
        bail!("Workbook '{}' contains no readable sheets.", path.display());
    }

    let initial_sheet = match sheet_selector {
        Some(sel) => resolve_sheet_index(&workbook, sel)?,
        None => 0,
    };

    if once {
        print_plain_snapshot(path, &workbook.sheets[initial_sheet]);
        return Ok(());
    }

    let meta = std::fs::metadata(path).ok();
    let file_name = path
        .file_name()
        .map(|n| n.to_string_lossy().to_string())
        .unwrap_or_else(|| path.display().to_string());

    let status_msg = "Watching".to_string();

    let col_widths_cache = workbook.sheets.iter().map(compute_col_widths).collect();
    let mut state = AppState {
        file_name,
        file_path: path.to_path_buf(),
        workbook,
        active_sheet: initial_sheet,
        scroll_row: 1,
        scroll_col: 1,
        cursor_row: 1,
        cursor_col: 1,
        highlights: HashMap::new(),
        recent_changes: VecDeque::new(),
        log_scroll: 0,
        last_updated: Local::now().format("%H:%M:%S").to_string(),
        status_msg,
        toast: None,
        show_logs: false,
        show_diff: false,
        diff_scroll: 0,
        diff_label: String::new(),
        diff_sheet: None,
        diff_rows: Vec::new(),
        diff_message: None,
        diff_gen: 0,
        diff_rx: None,
        col_widths_cache,
        hit_map: UiHitMap::default(),
        highlight_duration: Duration::from_secs(highlight_secs),
        last_mtime: meta.as_ref().and_then(|m| m.modified().ok()),
        last_len: meta.as_ref().map(|m| m.len()).unwrap_or(0),
    };

    struct TerminalGuard;
    impl Drop for TerminalGuard {
        fn drop(&mut self) {
            let _ = execute!(
                io::stdout(),
                DisableMouseCapture,
                LeaveAlternateScreen,
                ratatui::crossterm::cursor::Show
            );
            let _ = disable_raw_mode();
        }
    }

    enable_raw_mode()?;
    let _guard = TerminalGuard;
    let mut stdout = io::stdout();
    execute!(stdout, EnterAlternateScreen, EnableMouseCapture)?;
    let backend = CrosstermBackend::new(stdout);
    let mut terminal = Terminal::new(backend)?;

    let res = run_event_loop(&mut terminal, path, &mut state, Duration::from_millis(interval_ms));
    drop(_guard);
    res
}

fn resolve_sheet_index(wb: &Workbook, selector: &str) -> Result<usize> {
    if let Ok(idx) = selector.parse::<usize>() {
        if idx >= 1 && idx <= wb.sheets.len() {
            return Ok(idx - 1);
        }
        bail!(
            "Sheet index {idx} out of range (1..={})",
            wb.sheets.len()
        );
    }
    if let Some(pos) = wb
        .sheets
        .iter()
        .position(|s| s.name.eq_ignore_ascii_case(selector))
    {
        return Ok(pos);
    }
    let names: Vec<&str> = wb.sheets.iter().map(|s| s.name.as_str()).collect();
    bail!(
        "Sheet '{selector}' not found. Available sheets: {}",
        names.join(", ")
    );
}

fn run_event_loop(
    terminal: &mut Terminal<CrosstermBackend<io::Stdout>>,
    path: &Path,
    state: &mut AppState,
    poll_interval: Duration,
) -> Result<()> {
    let mut last_poll = Instant::now();

    loop {
        let now = Instant::now();
        state.highlights.retain(|_, expires| *expires > now);
        if let Some((_, expires)) = &state.toast
            && *expires <= now
        {
            state.toast = None;
        }

        if let Some(rx) = &state.diff_rx
            && let Ok((gen_id, label, rows, message)) = rx.try_recv()
            && gen_id == state.diff_gen
        {
            state.diff_label = label;
            state.diff_rows = rows;
            state.diff_message = message;
            state.diff_rx = None;
        }

        terminal.draw(|f| draw_ui(f, state))?;

        let timeout = poll_interval
            .saturating_sub(last_poll.elapsed())
            .max(Duration::from_millis(30));

        if event::poll(timeout)? {
            match event::read()? {
                Event::Key(key) if key.kind == KeyEventKind::Press => {
                    if key.code == KeyCode::Char('q')
                        || (key.code == KeyCode::Char('c')
                            && key.modifiers.contains(KeyModifiers::CONTROL))
                    {
                        break;
                    }
                    if key.code == KeyCode::Esc {
                        if state.show_logs || state.show_diff {
                            state.show_logs = false;
                            state.show_diff = false;
                            continue;
                        }
                        break;
                    }
                    handle_key(key.code, key.modifiers, state);
                }
                Event::Mouse(mouse) => handle_mouse(mouse, state),
                _ => {}
            }
        }

        if last_poll.elapsed() >= poll_interval {
            last_poll = Instant::now();
            poll_for_updates(path, state);
        }
    }

    Ok(())
}

fn handle_key(code: KeyCode, modifiers: KeyModifiers, state: &mut AppState) {
    let sheet = &state.workbook.sheets[state.active_sheet];
    let max_row = sheet.max_row.max(1);
    let max_col = sheet.max_col.max(1);
    let ctrl = modifiers.contains(KeyModifiers::CONTROL);
    let row_step: u32 = if ctrl { 10 } else { 1 };
    let col_step: u32 = if ctrl { 3 } else { 1 };

    match code {
        KeyCode::Down if modifiers.contains(KeyModifiers::SHIFT) && (state.show_logs || state.show_diff) => {
            if state.show_diff {
                state.diff_scroll = state.diff_scroll.saturating_add(1);
            } else {
                state.log_scroll = state.log_scroll.saturating_add(1);
            }
        }
        KeyCode::Up if modifiers.contains(KeyModifiers::SHIFT) && (state.show_logs || state.show_diff) => {
            if state.show_diff {
                state.diff_scroll = state.diff_scroll.saturating_sub(1);
            } else {
                state.log_scroll = state.log_scroll.saturating_sub(1);
            }
        }
        KeyCode::Down | KeyCode::Char('j') => {
            if let Some(m) = sheet.merge_at(state.cursor_row, state.cursor_col) {
                let target = if row_step == 1 {
                    m.end_row.saturating_add(1)
                } else {
                    m.end_row.saturating_add(row_step)
                };
                state.cursor_row = target.min(max_row);
            } else {
                state.cursor_row = (state.cursor_row + row_step).min(max_row);
            }
            let (ar, ac) = resolve_cursor_target(sheet, state.cursor_row, state.cursor_col);
            state.cursor_row = ar;
            state.cursor_col = ac;
        }
        KeyCode::Up | KeyCode::Char('k') => {
            if let Some(m) = sheet.merge_at(state.cursor_row, state.cursor_col) {
                state.cursor_row = m.start_row.saturating_sub(row_step).max(1);
            } else {
                state.cursor_row = state.cursor_row.saturating_sub(row_step).max(1);
            }
            let (ar, ac) = resolve_cursor_target(sheet, state.cursor_row, state.cursor_col);
            state.cursor_row = ar;
            state.cursor_col = ac;
        }
        KeyCode::Right => {
            if let Some(m) = sheet.merge_at(state.cursor_row, state.cursor_col) {
                let target = if col_step == 1 {
                    m.end_col.saturating_add(1)
                } else {
                    m.end_col.saturating_add(col_step)
                };
                state.cursor_col = target.min(max_col);
            } else {
                state.cursor_col = (state.cursor_col + col_step).min(max_col);
            }
            let (ar, ac) = resolve_cursor_target(sheet, state.cursor_row, state.cursor_col);
            state.cursor_row = ar;
            state.cursor_col = ac;
        }
        KeyCode::Left => {
            if let Some(m) = sheet.merge_at(state.cursor_row, state.cursor_col) {
                state.cursor_col = m.start_col.saturating_sub(col_step).max(1);
            } else {
                state.cursor_col = state.cursor_col.saturating_sub(col_step).max(1);
            }
            let (ar, ac) = resolve_cursor_target(sheet, state.cursor_row, state.cursor_col);
            state.cursor_row = ar;
            state.cursor_col = ac;
        }
        KeyCode::Char('l') | KeyCode::Char('L') => {
            state.show_logs = !state.show_logs;
            if state.show_logs {
                state.show_diff = false;
            }
        }
        KeyCode::Char('d') | KeyCode::Char('D') => {
            state.show_diff = !state.show_diff;
            if state.show_diff {
                state.show_logs = false;
                state.diff_scroll = 0;
                refresh_git_diff(state);
            }
        }
        KeyCode::Char('w') | KeyCode::Char('W') if state.show_logs || state.show_diff => {
            if state.show_diff {
                state.diff_scroll = state.diff_scroll.saturating_sub(1);
            } else {
                state.log_scroll = state.log_scroll.saturating_sub(1);
            }
        }
        KeyCode::Char('s') | KeyCode::Char('S') if state.show_logs || state.show_diff => {
            if state.show_diff {
                state.diff_scroll = state.diff_scroll.saturating_add(1);
            } else {
                state.log_scroll = state.log_scroll.saturating_add(1);
            }
        }
        KeyCode::PageDown => {
            if state.show_diff {
                state.diff_scroll = state.diff_scroll.saturating_add(5);
            } else if state.show_logs {
                state.log_scroll = state.log_scroll.saturating_add(5);
            } else {
                state.cursor_row = (state.cursor_row + 10).min(max_row);
                let (ar, ac) = resolve_cursor_target(sheet, state.cursor_row, state.cursor_col);
                state.cursor_row = ar;
                state.cursor_col = ac;
            }
        }
        KeyCode::PageUp => {
            if state.show_diff {
                state.diff_scroll = state.diff_scroll.saturating_sub(5);
            } else if state.show_logs {
                state.log_scroll = state.log_scroll.saturating_sub(5);
            } else {
                state.cursor_row = state.cursor_row.saturating_sub(10).max(1);
                let (ar, ac) = resolve_cursor_target(sheet, state.cursor_row, state.cursor_col);
                state.cursor_row = ar;
                state.cursor_col = ac;
            }
        }
        KeyCode::Home => {
            state.cursor_row = 1;
            state.cursor_col = 1;
            state.scroll_row = 1;
            state.scroll_col = 1;
        }
        KeyCode::End => {
            let (ar, ac) = resolve_cursor_target(sheet, max_row, state.cursor_col);
            state.cursor_row = ar;
            state.cursor_col = ac;
        }
        KeyCode::Tab | KeyCode::Char(']') => {
            if state.workbook.sheets.len() > 1 {
                state.active_sheet = (state.active_sheet + 1) % state.workbook.sheets.len();
                state.cursor_row = 1;
                state.cursor_col = 1;
                state.scroll_row = 1;
                state.scroll_col = 1;
                if state.show_diff {
                    state.diff_scroll = 0;
                    refresh_git_diff(state);
                }
            }
        }
        KeyCode::BackTab | KeyCode::Char('[') => {
            if state.workbook.sheets.len() > 1 {
                let len = state.workbook.sheets.len();
                state.active_sheet = (state.active_sheet + len - 1) % len;
                state.cursor_row = 1;
                state.cursor_col = 1;
                state.scroll_row = 1;
                state.scroll_col = 1;
                if state.show_diff {
                    state.diff_scroll = 0;
                    refresh_git_diff(state);
                }
            }
        }
        KeyCode::Char('c') => {
            let (tr, tc) = resolve_cursor_target(sheet, state.cursor_row, state.cursor_col);
            let cell_id = format!("{}{}", col_to_letters(tc), tr);
            let msg = match copy_to_clipboard(&cell_id) {
                Ok(()) => format!("Copied cell ID: {cell_id}"),
                Err(e) => format!("Copy failed: {e}"),
            };
            state.toast = Some((msg, Instant::now() + Duration::from_secs(3)));
        }
        KeyCode::Char('t') => {
            let (tr, tc) = resolve_cursor_target(sheet, state.cursor_row, state.cursor_col);
            let cell_id = format!("{}{}", col_to_letters(tc), tr);
            let text = sheet
                .cell(tr, tc)
                .map(|c| c.value.clone())
                .unwrap_or_default();
            let msg = if text.is_empty() {
                format!("Cell {cell_id} is empty (nothing copied)")
            } else {
                match copy_to_clipboard(&text) {
                    Ok(()) => {
                        let preview = truncate_pad(&text, 28);
                        format!("Copied text from {cell_id}: {}", preview.trim_end())
                    }
                    Err(e) => format!("Copy failed: {e}"),
                }
            };
            state.toast = Some((msg, Instant::now() + Duration::from_secs(3)));
        }
        _ => {}
    }

    if state.cursor_row < state.scroll_row {
        state.scroll_row = state.cursor_row;
    }
    if state.cursor_col < state.scroll_col {
        state.scroll_col = state.cursor_col;
    }
}

fn rect_contains(rect: Rect, x: u16, y: u16) -> bool {
    x >= rect.x
        && x < rect.x.saturating_add(rect.width)
        && y >= rect.y
        && y < rect.y.saturating_add(rect.height)
}

fn handle_mouse(mouse: MouseEvent, state: &mut AppState) {
    let (mx, my) = (mouse.column, mouse.row);
    match mouse.kind {
        MouseEventKind::Down(MouseButton::Left) => {
            // 1. Click a sheet tab along row 0
            if my == 0 {
                if let Some(&(_, _, idx)) = state
                    .hit_map
                    .tab_rects
                    .iter()
                    .find(|&&(x1, x2, _)| mx >= x1 && mx < x2)
                    && idx < state.workbook.sheets.len()
                    && idx != state.active_sheet
                {
                    state.active_sheet = idx;
                    state.cursor_row = 1;
                    state.cursor_col = 1;
                    state.scroll_row = 1;
                    state.scroll_col = 1;
                    if state.show_diff {
                        state.diff_scroll = 0;
                        refresh_git_diff(state);
                    }
                }
                return;
            }

            // 2. Click a spreadsheet cell inside the grid (including absorbed separators inside merges)
            if rect_contains(state.hit_map.grid_area, mx, my) && my >= state.hit_map.grid_data_y {
                let row_offset = (my - state.hit_map.grid_data_y) as u32;
                let clicked_row = state.hit_map.grid_first_row + row_offset;
                if clicked_row <= state.hit_map.grid_last_row {
                    let sheet = &state.workbook.sheets[state.active_sheet];
                    if let Some((r, c)) = hit_test_grid_cell(sheet, &state.hit_map.grid_cols, clicked_row, mx) {
                        state.cursor_row = r;
                        state.cursor_col = c;
                    }
                }
            }
        }
        MouseEventKind::ScrollUp => {
            if let Some(d_area) = state.hit_map.drawer_area
                && rect_contains(d_area, mx, my)
            {
                if state.show_diff {
                    state.diff_scroll = state.diff_scroll.saturating_sub(1);
                } else if state.show_logs {
                    state.log_scroll = state.log_scroll.saturating_sub(1);
                }
            } else if rect_contains(state.hit_map.grid_area, mx, my) {
                if mouse.modifiers.contains(KeyModifiers::SHIFT) {
                    state.cursor_col = state.cursor_col.saturating_sub(1).max(1);
                    if state.cursor_col < state.scroll_col {
                        state.scroll_col = state.cursor_col;
                    }
                } else {
                    state.cursor_row = state.cursor_row.saturating_sub(3).max(1);
                    if state.cursor_row < state.scroll_row {
                        state.scroll_row = state.cursor_row;
                    }
                }
            }
        }
        MouseEventKind::ScrollDown => {
            if let Some(d_area) = state.hit_map.drawer_area
                && rect_contains(d_area, mx, my)
            {
                if state.show_diff {
                    state.diff_scroll = state.diff_scroll.saturating_add(1);
                } else if state.show_logs {
                    state.log_scroll = state.log_scroll.saturating_add(1);
                }
            } else if rect_contains(state.hit_map.grid_area, mx, my) {
                let sheet = &state.workbook.sheets[state.active_sheet];
                if mouse.modifiers.contains(KeyModifiers::SHIFT) {
                    state.cursor_col = (state.cursor_col + 1).min(sheet.max_col.max(1));
                } else {
                    state.cursor_row = (state.cursor_row + 3).min(sheet.max_row.max(1));
                }
            }
        }
        MouseEventKind::ScrollLeft if rect_contains(state.hit_map.grid_area, mx, my) => {
            state.cursor_col = state.cursor_col.saturating_sub(1).max(1);
            if state.cursor_col < state.scroll_col {
                state.scroll_col = state.cursor_col;
            }
        }
        MouseEventKind::ScrollRight if rect_contains(state.hit_map.grid_area, mx, my) => {
            let max_col = state.workbook.sheets[state.active_sheet].max_col.max(1);
            state.cursor_col = (state.cursor_col + 1).min(max_col);
        }
        _ => {}
    }
}

fn copy_to_clipboard(text: &str) -> Result<()> {
    use std::io::Write;
    use std::process::{Command, Stdio};

    #[cfg(windows)]
    {
        let mut child = Command::new("clip")
            .stdin(Stdio::piped())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn()?;
        if let Some(mut stdin) = child.stdin.take() {
            // Write UTF-16LE with BOM so clip.exe preserves Unicode cleanly.
            let mut bytes = Vec::with_capacity(2 + text.len() * 2);
            bytes.extend_from_slice(&[0xFF, 0xFE]);
            for u in text.encode_utf16() {
                bytes.extend_from_slice(&u.to_le_bytes());
            }
            stdin.write_all(&bytes)?;
        }
        let status = child.wait()?;
        if !status.success() {
            bail!("clip exited with {status}");
        }
        Ok(())
    }

    #[cfg(target_os = "macos")]
    {
        let mut child = Command::new("pbcopy")
            .stdin(Stdio::piped())
            .stdout(Stdio::null())
            .stderr(Stdio::null())
            .spawn()?;
        if let Some(mut stdin) = child.stdin.take() {
            stdin.write_all(text.as_bytes())?;
        }
        let status = child.wait()?;
        if !status.success() {
            bail!("pbcopy exited with {status}");
        }
        Ok(())
    }

    #[cfg(all(unix, not(target_os = "macos")))]
    {
        let candidates: &[(&str, &[&str])] = &[
            ("wl-copy", &[]),
            ("xclip", &["-selection", "clipboard"]),
            ("xsel", &["--clipboard", "--input"]),
        ];
        for (cmd, args) in candidates {
            if let Ok(mut child) = Command::new(cmd)
                .args(*args)
                .stdin(Stdio::piped())
                .stdout(Stdio::null())
                .stderr(Stdio::null())
                .spawn()
            {
                let wrote = child
                    .stdin
                    .take()
                    .is_some_and(|mut stdin| stdin.write_all(text.as_bytes()).is_ok());
                let ok = child.wait().is_ok_and(|status| status.success());
                if wrote && ok {
                    return Ok(());
                }
            }
        }
        bail!("no clipboard tool found (install wl-copy, xclip, or xsel)");
    }
}

fn poll_for_updates(path: &Path, state: &mut AppState) {
    let Ok(meta) = std::fs::metadata(path) else {
        return;
    };
    let mtime = meta.modified().ok();
    let len = meta.len();

    if mtime == state.last_mtime && len == state.last_len {
        return;
    }

    let Ok(bytes) = read_file_bytes_non_locking(path) else {
        // File might be mid-save; retry next tick.
        return;
    };
    let Ok(new_wb) = parse_workbook_bytes(&bytes) else {
        return;
    };

    state.last_mtime = mtime;
    state.last_len = len;

    if new_wb.hash == state.workbook.hash {
        return;
    }

    if new_wb.sheets.is_empty() {
        let ts = Local::now().format("%H:%M:%S").to_string();
        state.last_updated = ts.clone();
        state.status_msg = format!("File saved with no readable sheets at {ts}");
        return;
    }

    let changes = diff_workbooks(&state.workbook, &new_wb);
    let ts = Local::now().format("%H:%M:%S").to_string();
    state.last_updated = ts.clone();

    let expires = Instant::now() + state.highlight_duration;
    let mut first_changed_sheet: Option<usize> = None;

    for ch in &changes {
        state
            .highlights
            .insert((ch.sheet.clone(), ch.row, ch.col), expires);
        if first_changed_sheet.is_none() {
            first_changed_sheet = new_wb.sheets.iter().position(|s| s.name == ch.sheet);
        }
    }

    if !changes.is_empty() {
        for ch in changes.iter().take(6) {
            state.recent_changes.push_front(format!(
                "[{ts}] {}!{}: '{}' -> '{}'",
                ch.sheet, ch.reference, ch.old_value, ch.new_value
            ));
        }
        if changes.len() > 6 {
            state
                .recent_changes
                .push_front(format!("[{ts}] ... and {} more cell(s)", changes.len() - 6));
        }
        while state.recent_changes.len() > 200 {
            state.recent_changes.pop_back();
        }
        // Jump back to newest entries when a live change arrives.
        state.log_scroll = 0;
        state.status_msg = format!("Updated {} cell(s) at {ts}", changes.len());

        // Jump to the first changed sheet only if the user's active sheet did not change.
        let active_name = &state.workbook.sheets[state.active_sheet].name;
        let active_changed = changes.iter().any(|ch| ch.sheet == *active_name);
        if !active_changed
            && let Some(idx) = first_changed_sheet
        {
            state.active_sheet = idx;
        }
    } else {
        state.status_msg = format!("File saved (no cell value changes) at {ts}");
    }

    state.col_widths_cache = new_wb.sheets.iter().map(compute_col_widths).collect();
    state.workbook = new_wb;
    if state.active_sheet >= state.workbook.sheets.len() {
        state.active_sheet = 0;
    }
    // Clamp cursor & scroll position immediately if the active sheet shrank.
    let active = &state.workbook.sheets[state.active_sheet];
    let max_row = active.max_row.max(1);
    let max_col = active.max_col.max(1);
    state.cursor_row = state.cursor_row.min(max_row).max(1);
    state.cursor_col = state.cursor_col.min(max_col).max(1);
    state.scroll_row = state.scroll_row.min(state.cursor_row).max(1);
    state.scroll_col = state.scroll_col.min(state.cursor_col).max(1);
    if state.show_diff {
        refresh_git_diff(state);
    }
}

fn strip_windows_verbatim(p: &Path) -> String {
    let s = p.to_string_lossy().replace('\\', "/");
    s.strip_prefix("//?/").unwrap_or(&s).to_string()
}

fn refresh_git_diff(state: &mut AppState) {
    let active_sheet_name = state.workbook.sheets[state.active_sheet].name.clone();
    state.diff_gen = state.diff_gen.wrapping_add(1);
    let gen_id = state.diff_gen;
    state.diff_label = format!("Diff: {active_sheet_name} (loading...)");

    // Clear stale rows immediately when switching sheets; keep them during same-sheet live refresh.
    if state.diff_sheet.as_deref() != Some(active_sheet_name.as_str()) {
        state.diff_rows.clear();
        state.diff_message = Some(("Loading diff...".to_string(), Color::DarkGray));
        state.diff_sheet = Some(active_sheet_name.clone());
    } else if state.diff_rows.is_empty() && state.diff_message.is_none() {
        state.diff_message = Some(("Loading diff...".to_string(), Color::DarkGray));
    }

    let file_path = state.file_path.clone();
    let file_name = state.file_name.clone();
    let new_wb = state.workbook.clone();
    let (tx, rx) = mpsc::channel();
    state.diff_rx = Some(rx);

    std::thread::spawn(move || {
        let (label, rows, msg) = compute_git_diff(&file_path, &file_name, &active_sheet_name, &new_wb);
        let _ = tx.send((gen_id, label, rows, msg));
    });
}

fn relative_git_path(root_str: &str, file_str: &str, fallback_name: &str) -> String {
    if file_str.len() > root_str.len()
        && file_str.is_char_boundary(root_str.len())
        && file_str[..root_str.len()].eq_ignore_ascii_case(root_str)
    {
        let rest = &file_str[root_str.len()..];
        if rest.starts_with('/') {
            return rest.trim_start_matches('/').to_string();
        }
    }
    fallback_name.to_string()
}

fn compute_git_diff(
    file_path: &Path,
    file_name: &str,
    active_sheet_name: &str,
    new_wb: &Workbook,
) -> (String, Vec<RowChange>, Option<(String, Color)>) {
    let abs_path = std::fs::canonicalize(file_path).unwrap_or_else(|_| file_path.to_path_buf());
    let parent = abs_path.parent().unwrap_or_else(|| Path::new("."));

    let Ok(root_out) = Command::new("git")
        .arg("-C")
        .arg(parent)
        .args(["rev-parse", "--show-toplevel"])
        .output()
    else {
        return (
            format!("Diff: {active_sheet_name}"),
            Vec::new(),
            Some(("Git is not available on PATH.".to_string(), Color::DarkGray)),
        );
    };

    if !root_out.status.success() {
        return (
            format!("Diff: {active_sheet_name}"),
            Vec::new(),
            Some(("Not inside a Git repository.".to_string(), Color::DarkGray)),
        );
    }

    let root_raw = String::from_utf8_lossy(&root_out.stdout).trim().to_string();
    let root_canon = std::fs::canonicalize(&root_raw).unwrap_or_else(|_| PathBuf::from(&root_raw));
    let root_str = strip_windows_verbatim(&root_canon).trim_end_matches('/').to_string();
    let file_str = strip_windows_verbatim(&abs_path);

    let rel_path = relative_git_path(&root_str, &file_str, file_name);

    // Prefer committed HEAD; fall back to staged index if repo has no commits yet.
    let mut source = "HEAD";
    let head_spec = format!("HEAD:{rel_path}");
    let mut show_out = Command::new("git")
        .arg("-C")
        .arg(&root_canon)
        .args(["show", &head_spec])
        .output();

    let ok_head = show_out.as_ref().map(|o| o.status.success()).unwrap_or(false);
    if !ok_head {
        source = "staged";
        let idx_spec = format!(":{rel_path}");
        show_out = Command::new("git")
            .arg("-C")
            .arg(&root_canon)
            .args(["show", &idx_spec])
            .output();
    }

    let Ok(out) = show_out else {
        return (
            format!("Diff: {active_sheet_name}"),
            Vec::new(),
            Some(("Failed to read previous version from Git.".to_string(), Color::DarkGray)),
        );
    };

    if !out.status.success() {
        let stderr = String::from_utf8_lossy(&out.stderr).trim().to_string();
        let msg = if stderr.is_empty() {
            "File is not tracked in Git yet (run `git add`).".to_string()
        } else {
            format!("File not in Git ({source}): {stderr}")
        };
        return (
            format!("Diff: {active_sheet_name}"),
            Vec::new(),
            Some((msg, Color::DarkGray)),
        );
    }

    let Ok(old_wb) = parse_workbook_bytes(&out.stdout) else {
        return (
            format!("Diff: {active_sheet_name} vs {source}"),
            Vec::new(),
            Some(("Could not parse previous workbook from Git.".to_string(), Color::Red)),
        );
    };

    let sheet_rows: Vec<RowChange> = diff_workbook_rows(&old_wb, new_wb)
        .into_iter()
        .filter(|r| r.sheet == active_sheet_name)
        .collect();

    let label = format!("Diff: {active_sheet_name} vs {source}");
    if sheet_rows.is_empty() {
        return (
            label,
            Vec::new(),
            Some((format!("No changes vs {source} on {active_sheet_name}."), Color::DarkGray)),
        );
    }

    (format!("{label} ({} rows)", sheet_rows.len()), sheet_rows, None)
}

fn build_diff_drawer_lines(
    diff_rows: &[RowChange],
    diff_message: &Option<(String, Color)>,
    visible_cols: &[(u32, usize)],
    row_label_w: usize,
    has_cols_right: bool,
) -> Vec<Line<'static>> {
    if let Some((msg, color)) = diff_message
        && diff_rows.is_empty()
    {
        let style = if *color == Color::DarkGray {
            Style::default()
                .fg(*color)
                .add_modifier(Modifier::ITALIC)
        } else {
            Style::default().fg(*color)
        };
        return vec![Line::from(Span::styled(format!(" {msg}"), style))];
    }

    let first_vis_col = visible_cols.first().map(|&(c, _)| c).unwrap_or(1);
    let last_vis_col = visible_cols.last().map(|&(c, _)| c).unwrap_or(0);
    let mut out = Vec::new();
    for rc in diff_rows {
        let num_str = rc.row.to_string();
        let label_pad = row_label_w.saturating_sub(num_str.len());
        let label_tail = if label_pad > 0 { " " } else { "" };
        let lead_spaces = " ".repeat(label_pad.saturating_sub(1));

        let offscreen_left = rc.cells.iter().any(|c| c.changed && c.col < first_vis_col);
        let offscreen_right = rc.cells.iter().any(|c| c.changed && c.col > last_vis_col);

        if matches!(rc.kind, RowChangeKind::Removed | RowChangeKind::Modified) {
            let sep_mark = if offscreen_left { "‹" } else { "│" };
            let mut spans = vec![Span::styled(
                format!("-{lead_spaces}{num_str}{label_tail}{sep_mark}"),
                Style::default()
                    .fg(Color::Red)
                    .add_modifier(Modifier::BOLD),
            )];
            for &(col, w) in visible_cols {
                let cell = rc.cell(col);
                let (mut text, changed, formula_changed, formula_opt) = match cell {
                    Some(c) => (
                        c.old_value.clone(),
                        c.changed,
                        c.old_formula != c.new_formula,
                        c.old_formula.as_deref(),
                    ),
                    None => (String::new(), false, false, None),
                };
                // Show formula text explicitly when the formula itself changed; otherwise compact `*`.
                // If only the formula changed (cached value identical), lead with the formula so
                // narrow columns don't truncate the actual diff away.
                if formula_changed {
                    let value_unchanged = cell.is_some_and(|c| c.old_value == c.new_value);
                    let f_txt = match formula_opt {
                        Some("") => "=<shared>".to_string(),
                        Some(f) => format!("={f}"),
                        None => "[no formula]".to_string(),
                    };
                    text = if value_unchanged {
                        f_txt
                    } else {
                        format!("{text} [{f_txt}]")
                    };
                } else if formula_opt.is_some() {
                    text.push('*');
                }
                let formatted = truncate_pad(&format!(" {text}"), w);
                let style = if changed {
                    Style::default()
                        .fg(Color::Red)
                        .add_modifier(Modifier::BOLD)
                } else {
                    Style::default().fg(Color::DarkGray)
                };
                spans.push(Span::styled(formatted, style));
                spans.push(Span::styled("│", Style::default().fg(Color::DarkGray)));
            }
            if has_cols_right {
                if offscreen_right {
                    spans.push(Span::styled(
                        "›",
                        Style::default()
                            .fg(Color::Red)
                            .add_modifier(Modifier::BOLD),
                    ));
                } else {
                    spans.push(Span::styled("›", Style::default().fg(Color::DarkGray)));
                }
            }
            out.push(Line::from(spans));
        }

        if matches!(rc.kind, RowChangeKind::Added | RowChangeKind::Modified) {
            let sep_mark = if offscreen_left { "‹" } else { "│" };
            let mut spans = vec![Span::styled(
                format!("+{lead_spaces}{num_str}{label_tail}{sep_mark}"),
                Style::default()
                    .fg(Color::Green)
                    .add_modifier(Modifier::BOLD),
            )];
            for &(col, w) in visible_cols {
                let cell = rc.cell(col);
                let (mut text, changed, formula_changed, formula_opt) = match cell {
                    Some(c) => (
                        c.new_value.clone(),
                        c.changed,
                        c.old_formula != c.new_formula,
                        c.new_formula.as_deref(),
                    ),
                    None => (String::new(), false, false, None),
                };
                if formula_changed {
                    let value_unchanged = cell.is_some_and(|c| c.old_value == c.new_value);
                    let f_txt = match formula_opt {
                        Some("") => "=<shared>".to_string(),
                        Some(f) => format!("={f}"),
                        None => "[no formula]".to_string(),
                    };
                    text = if value_unchanged {
                        f_txt
                    } else {
                        format!("{text} [{f_txt}]")
                    };
                } else if formula_opt.is_some() {
                    text.push('*');
                }
                let formatted = truncate_pad(&format!(" {text}"), w);
                let style = if changed {
                    Style::default()
                        .fg(Color::Green)
                        .add_modifier(Modifier::BOLD)
                } else {
                    Style::default().fg(Color::DarkGray)
                };
                spans.push(Span::styled(formatted, style));
                spans.push(Span::styled("│", Style::default().fg(Color::DarkGray)));
            }
            if has_cols_right {
                if offscreen_right {
                    spans.push(Span::styled(
                        "›",
                        Style::default()
                            .fg(Color::Green)
                            .add_modifier(Modifier::BOLD),
                    ));
                } else {
                    spans.push(Span::styled("›", Style::default().fg(Color::DarkGray)));
                }
            }
            out.push(Line::from(spans));
        }
    }
    out
}

fn draw_ui(f: &mut ratatui::Frame<'_>, state: &mut AppState) {
    let area = f.area();
    // Responsive drawer (Logs or Diff): up to 10 rows on tall terminals, shrinks smoothly down to 2.
    let drawer_open = state.show_logs || state.show_diff;
    let drawer_body_rows = if drawer_open {
        area.height.saturating_sub(21).clamp(2, 10) as usize
    } else {
        0
    };
    let drawer_height = if drawer_open {
        (drawer_body_rows + 2) as u16
    } else {
        0
    };
    let constraints = vec![
        Constraint::Length(1),             // Minimal top bar
        Constraint::Length(3),             // Boxed cell & formula bar (above grid)
        Constraint::Min(5),                // Grid
        Constraint::Length(drawer_height), // Toggleable logs/diff drawer (l / d)
        Constraint::Length(3),             // Boxed persistent status bar
        Constraint::Length(1),             // Key hints row
    ];
    let chunks = Layout::default()
        .direction(Direction::Vertical)
        .constraints(constraints)
        .split(area);

    let sheet = &state.workbook.sheets[state.active_sheet];
    let max_row = sheet.max_row.max(1);
    let max_col = sheet.max_col.max(1);

    // 1. Minimal 1-line top bar (filename + sheet tabs + size/time)
    let file_label = format!(" {} ", state.file_name);
    let sep_label = "│ ";
    let mut tab_x = (file_label.chars().count() + sep_label.chars().count()) as u16;
    let mut tab_rects = Vec::with_capacity(state.workbook.sheets.len());

    let mut top_left_spans = vec![Span::styled(
        file_label,
        Style::default()
            .fg(Color::White)
            .add_modifier(Modifier::BOLD),
    )];
    top_left_spans.push(Span::styled(sep_label, Style::default().fg(Color::DarkGray)));
    for (idx, s) in state.workbook.sheets.iter().enumerate() {
        let style = if idx == state.active_sheet {
            Style::default()
                .fg(Color::Cyan)
                .add_modifier(Modifier::BOLD | Modifier::UNDERLINED)
        } else {
            Style::default().fg(Color::DarkGray)
        };
        let w = s.name.chars().count() as u16;
        tab_rects.push((tab_x, tab_x.saturating_add(w), idx));
        tab_x = tab_x.saturating_add(w + 2);
        top_left_spans.push(Span::styled(s.name.clone(), style));
        top_left_spans.push(Span::raw("  "));
    }
    state.hit_map.tab_rects = tab_rects;

    let top_right_text = format!("{max_row}r × {max_col}c · {} ", state.last_updated);
    let top_bar_chunks = Layout::default()
        .direction(Direction::Horizontal)
        .constraints([
            Constraint::Min(10),
            Constraint::Length(top_right_text.chars().count() as u16 + 1),
        ])
        .split(chunks[0]);
    f.render_widget(Paragraph::new(Line::from(top_left_spans)), top_bar_chunks[0]);
    f.render_widget(
        Paragraph::new(Line::from(Span::styled(
            top_right_text,
            Style::default().fg(Color::DarkGray),
        )))
        .alignment(Alignment::Right),
        top_bar_chunks[1],
    );

    // 2. Clean 1-line active cell & formula bar (Excel-style right above the grid)
    let (cur_row, cur_col) = resolve_cursor_target(sheet, state.cursor_row, state.cursor_col);
    let cur_ref = format!("{}{}", col_to_letters(cur_col), cur_row);
    let cur_cell = sheet.cell(cur_row, cur_col);
    let cur_val = cur_cell.map(|c| c.value.as_str()).unwrap_or("");
    let cur_formula = match cur_cell.and_then(|c| c.formula.as_deref()) {
        Some("") => "  =<shared>".to_string(),
        Some(f_str) => format!("  ={f_str}"),
        None => String::new(),
    };
    let mut cell_spans = vec![
        Span::raw(" "),
        Span::styled(
            format!(" {cur_ref} "),
            Style::default()
                .fg(Color::Black)
                .bg(Color::Cyan)
                .add_modifier(Modifier::BOLD),
        ),
    ];
    if cur_val.is_empty() && cur_formula.is_empty() {
        cell_spans.push(Span::styled(
            " empty",
            Style::default()
                .fg(Color::DarkGray)
                .add_modifier(Modifier::ITALIC),
        ));
    } else {
        if !cur_val.is_empty() {
            cell_spans.push(Span::styled(
                format!(" {cur_val}"),
                Style::default().fg(Color::White),
            ));
        }
        if !cur_formula.is_empty() {
            cell_spans.push(Span::styled(cur_formula, Style::default().fg(Color::Yellow)));
        }
    }
    let cell_bar = Paragraph::new(Line::from(cell_spans)).block(
        Block::default()
            .borders(Borders::ALL)
            .border_style(Style::default().fg(Color::DarkGray)),
    );
    f.render_widget(cell_bar, chunks[1]);

    // 3. Clean single-frame spreadsheet grid
    let grid_area = chunks[2];
    let inner_w = grid_area.width.saturating_sub(2) as usize;
    let inner_h = grid_area.height.saturating_sub(2) as usize;
    let data_rows_visible = inner_h.saturating_sub(1); // 1 line for column letters

    if data_rows_visible > 0 && state.cursor_row >= state.scroll_row + data_rows_visible as u32 {
        state.scroll_row = state.cursor_row - data_rows_visible as u32 + 1;
    }

    let row_label_w = max_row.to_string().len().max(2);
    let fallback_widths;
    let col_widths: &[usize] = match state.col_widths_cache.get(state.active_sheet) {
        Some(w) => w.as_slice(),
        None => {
            fallback_widths = compute_col_widths(sheet);
            &fallback_widths
        }
    };

    // Reserve 2 chars on the right for the subtle `›` overflow cue.
    let col_fit_w = inner_w.saturating_sub(2);
    ensure_cursor_col_visible(&mut state.scroll_col, state.cursor_col, col_widths, col_fit_w, row_label_w);

    let mut visible_cols: Vec<(u32, usize)> = Vec::new();
    let mut used_w = row_label_w + 3;
    for col in state.scroll_col..=max_col {
        let w = *col_widths.get((col - 1) as usize).unwrap_or(&8);
        if !visible_cols.is_empty() && used_w + w + 1 > col_fit_w {
            break;
        }
        visible_cols.push((col, w));
        used_w += w + 1;
    }

    let first_col = visible_cols.first().map(|c| c.0).unwrap_or(1);
    let last_col = visible_cols.last().map(|c| c.0).unwrap_or(1);
    let cols_left = first_col.saturating_sub(1);
    let cols_right = max_col.saturating_sub(last_col);

    let mut lines: Vec<Line<'_>> = Vec::with_capacity(inner_h);

    // Quiet column letters header
    let mut header_spans = vec![Span::styled(
        format!("{:>width$}  ", "", width = row_label_w),
        Style::default().fg(Color::DarkGray),
    )];
    for &(col, w) in &visible_cols {
        let letter = col_to_letters(col);
        header_spans.push(Span::styled(
            center_pad(&letter, w),
            Style::default().fg(Color::Cyan),
        ));
        header_spans.push(Span::styled(" ", Style::default()));
    }
    if cols_right > 0 {
        header_spans.push(Span::styled("›", Style::default().fg(Color::Cyan)));
    }
    lines.push(Line::from(header_spans));

    let end_row = (state.scroll_row + data_rows_visible as u32)
        .saturating_sub(1)
        .min(max_row);
    let rows_above = state.scroll_row.saturating_sub(1);
    let rows_below = max_row.saturating_sub(end_row);

    // Record exact grid cell & drawer coordinates for mouse click/scroll hit-testing.
    let mut col_x = grid_area.x.saturating_add(1).saturating_add(row_label_w as u16 + 2);
    let mut grid_cols = Vec::with_capacity(visible_cols.len());
    for &(col, w) in &visible_cols {
        let span_w = w as u16;
        grid_cols.push((col_x, col_x.saturating_add(span_w), col));
        col_x = col_x.saturating_add(span_w + 1);
    }
    state.hit_map.grid_area = grid_area;
    state.hit_map.grid_data_y = grid_area.y.saturating_add(2);
    state.hit_map.grid_first_row = state.scroll_row;
    state.hit_map.grid_last_row = end_row;
    state.hit_map.grid_cols = grid_cols;
    state.hit_map.drawer_area = if drawer_open { Some(chunks[3]) } else { None };

    for row in state.scroll_row..=end_row {
        let row_num_style = if row == state.cursor_row {
            Style::default()
                .fg(Color::Cyan)
                .add_modifier(Modifier::BOLD)
        } else {
            Style::default().fg(Color::DarkGray)
        };
        let mut row_spans = vec![Span::styled(
            format!("{row:>row_label_w$} │"),
            row_num_style,
        )];

        row_spans.extend(build_grid_row_spans(
            sheet,
            row,
            &visible_cols,
            state.cursor_row,
            state.cursor_col,
            &state.highlights,
        ));
        if cols_right > 0 {
            row_spans.push(Span::styled("›", Style::default().fg(Color::Cyan)));
        }
        lines.push(Line::from(row_spans));
    }

    let first_col_l = col_to_letters(first_col);
    let last_col_l = col_to_letters(last_col);
    let max_col_l = col_to_letters(max_col);

    let top_left = format!(
        " {}-{} of {} · {}-{} of {} ",
        state.scroll_row, end_row, max_row, first_col_l, last_col_l, max_col_l
    );

    let v_cue = match (rows_above > 0, rows_below > 0) {
        (false, false) => String::new(),
        (false, true) => format!("▼{rows_below}"),
        (true, true) => format!("▲{rows_above} ▼{rows_below}"),
        (true, false) => format!("▲{rows_above} end"),
    };
    let h_cue = match (cols_left > 0, cols_right > 0) {
        (false, false) => String::new(),
        (false, true) => format!("▶{cols_right}"),
        (true, true) => format!("◀{cols_left} ▶{cols_right}"),
        (true, false) => format!("◀{cols_left} end"),
    };
    let overflow_text = match (v_cue.is_empty(), h_cue.is_empty()) {
        (true, true) => " all ".to_string(),
        (false, true) => format!(" {v_cue} "),
        (true, false) => format!(" {h_cue} "),
        (false, false) => format!(" {v_cue} · {h_cue} "),
    };
    let overflow_color = if v_cue.is_empty() && h_cue.is_empty() {
        Color::DarkGray
    } else {
        Color::Cyan
    };

    let grid = Paragraph::new(lines).block(
        Block::default()
            .borders(Borders::ALL)
            .border_style(Style::default().fg(Color::DarkGray))
            .title(Line::from(Span::styled(
                top_left,
                Style::default().fg(Color::Gray),
            )))
            .title(
                Line::from(Span::styled(
                    overflow_text,
                    Style::default().fg(overflow_color),
                ))
                .alignment(Alignment::Right),
            ),
    );
    f.render_widget(grid, grid_area);

    // Thin single-line cyan scrollbars integrated right into the grid frame.
    if max_row > data_rows_visible as u32 {
        let v_max = max_row.saturating_sub(data_rows_visible as u32) as usize;
        let v_pos = (state.scroll_row.saturating_sub(1) as usize).min(v_max);
        let mut v_state = ScrollbarState::new(v_max + 1).position(v_pos);
        let v_bar = Scrollbar::new(ScrollbarOrientation::VerticalRight)
            .begin_symbol(None)
            .end_symbol(None)
            .track_symbol(Some("│"))
            .thumb_symbol("┃")
            .track_style(Style::default().fg(Color::DarkGray))
            .thumb_style(Style::default().fg(Color::Cyan));
        f.render_stateful_widget(
            v_bar,
            grid_area.inner(Margin {
                vertical: 1,
                horizontal: 0,
            }),
            &mut v_state,
        );
    }
    if max_col > visible_cols.len() as u32 {
        let h_max = max_col.saturating_sub(visible_cols.len() as u32) as usize;
        let h_pos = (state.scroll_col.saturating_sub(1) as usize).min(h_max);
        let mut h_state = ScrollbarState::new(h_max + 1).position(h_pos);
        let h_bar = Scrollbar::new(ScrollbarOrientation::HorizontalBottom)
            .begin_symbol(None)
            .end_symbol(None)
            .track_symbol(Some("─"))
            .thumb_symbol("━")
            .track_style(Style::default().fg(Color::DarkGray))
            .thumb_style(Style::default().fg(Color::Cyan));
        f.render_stateful_widget(
            h_bar,
            grid_area.inner(Margin {
                vertical: 0,
                horizontal: 1,
            }),
            &mut h_state,
        );
    }

    // 4. Toggleable scrollable drawer: Logs (`l`) or row-paired Git Diff (`d`)
    if state.show_diff {
        let diff_lines = build_diff_drawer_lines(
            &state.diff_rows,
            &state.diff_message,
            &visible_cols,
            row_label_w,
            cols_right > 0,
        );
        let total = diff_lines.len();
        let max_scroll = total.saturating_sub(drawer_body_rows);
        if state.diff_scroll > max_scroll {
            state.diff_scroll = max_scroll;
        }

        let lines: Vec<Line<'_>> = diff_lines
            .into_iter()
            .skip(state.diff_scroll)
            .take(drawer_body_rows)
            .collect();

        let title = if total > drawer_body_rows {
            let start = state.diff_scroll + 1;
            let end = (state.diff_scroll + drawer_body_rows).min(total);
            format!(" {} ({start}-{end}/{total} · w/s) ", state.diff_label)
        } else {
            format!(" {} ", state.diff_label)
        };
        let diff_box = Paragraph::new(lines).block(
            Block::default()
                .borders(Borders::ALL)
                .title(Line::from(Span::styled(
                    title,
                    Style::default().fg(Color::Cyan),
                )))
                .border_style(Style::default().fg(Color::DarkGray)),
        );
        f.render_widget(diff_box, chunks[3]);

        if total > drawer_body_rows {
            let mut d_state = ScrollbarState::new(max_scroll + 1).position(state.diff_scroll);
            let d_bar = Scrollbar::new(ScrollbarOrientation::VerticalRight)
                .begin_symbol(None)
                .end_symbol(None)
                .track_symbol(Some("│"))
                .thumb_symbol("┃")
                .track_style(Style::default().fg(Color::DarkGray))
                .thumb_style(Style::default().fg(Color::Cyan));
            f.render_stateful_widget(
                d_bar,
                chunks[3].inner(Margin {
                    vertical: 1,
                    horizontal: 0,
                }),
                &mut d_state,
            );
        }
    } else if state.show_logs {
        let total = state.recent_changes.len();
        let max_scroll = total.saturating_sub(drawer_body_rows);
        if state.log_scroll > max_scroll {
            state.log_scroll = max_scroll;
        }

        let log_lines: Vec<Line<'_>> = if total == 0 {
            vec![Line::from(Span::styled(
                " No changes yet.",
                Style::default()
                    .fg(Color::DarkGray)
                    .add_modifier(Modifier::ITALIC),
            ))]
        } else {
            state
                .recent_changes
                .iter()
                .skip(state.log_scroll)
                .take(drawer_body_rows)
                .map(|s| Line::from(Span::styled(format!(" {s}"), Style::default().fg(Color::Gray))))
                .collect()
        };
        let log_title = if total > drawer_body_rows {
            let start = state.log_scroll + 1;
            let end = (state.log_scroll + drawer_body_rows).min(total);
            format!(" Logs ({start}-{end}/{total} · w/s) ")
        } else {
            format!(" Logs ({total}) ")
        };
        let log_box = Paragraph::new(log_lines).block(
            Block::default()
                .borders(Borders::ALL)
                .title(Line::from(Span::styled(
                    log_title,
                    Style::default().fg(Color::Cyan),
                )))
                .border_style(Style::default().fg(Color::DarkGray)),
        );
        f.render_widget(log_box, chunks[3]);

        if total > drawer_body_rows {
            let mut l_state = ScrollbarState::new(max_scroll + 1).position(state.log_scroll);
            let l_bar = Scrollbar::new(ScrollbarOrientation::VerticalRight)
                .begin_symbol(None)
                .end_symbol(None)
                .track_symbol(Some("│"))
                .thumb_symbol("┃")
                .track_style(Style::default().fg(Color::DarkGray))
                .thumb_style(Style::default().fg(Color::Cyan));
            f.render_stateful_widget(
                l_bar,
                chunks[3].inner(Margin {
                    vertical: 1,
                    horizontal: 0,
                }),
                &mut l_state,
            );
        }
    }

    // 5. Boxed persistent status bar (full width, never squeezed by key hints)
    let active_status = state
        .toast
        .as_ref()
        .map(|(m, _)| m.as_str())
        .unwrap_or(&state.status_msg);
    let status_box = Paragraph::new(Line::from(Span::styled(
        format!(" {active_status}"),
        Style::default().fg(Color::Green),
    )))
    .block(
        Block::default()
            .borders(Borders::ALL)
            .border_style(Style::default().fg(Color::DarkGray)),
    );
    f.render_widget(status_box, chunks[4]);

    // 6. Dedicated key hints row
    let hint_text = if state.recent_changes.is_empty() {
        " ↑↓←→ move · ^arrows fast · d diff · l logs · c id · t text · tab sheet · q quit".to_string()
    } else {
        format!(
            " ↑↓←→ move · ^arrows fast · d diff · l logs({}) · c id · t text · tab sheet · q quit",
            state.recent_changes.len()
        )
    };
    f.render_widget(
        Paragraph::new(Line::from(Span::styled(
            hint_text,
            Style::default().fg(Color::DarkGray),
        ))),
        chunks[5],
    );
}

fn resolve_cursor_target(sheet: &Sheet, row: u32, col: u32) -> (u32, u32) {
    if let Some(m) = sheet.merge_at(row, col) {
        (m.start_row, m.start_col)
    } else {
        (row, col)
    }
}

fn hit_test_grid_cell(
    sheet: &Sheet,
    grid_cols: &[(u16, u16, u32)],
    clicked_row: u32,
    mx: u16,
) -> Option<(u32, u32)> {
    if let Some(&(_, _, clicked_col)) = grid_cols.iter().find(|&&(x1, x2, _)| mx >= x1 && mx < x2) {
        return Some(resolve_cursor_target(sheet, clicked_row, clicked_col));
    }
    // Check 1-char internal separators absorbed by a horizontal merge.
    for pair in grid_cols.windows(2) {
        let (_, left_x2, left_col) = pair[0];
        let (right_x1, _, right_col) = pair[1];
        if mx >= left_x2
            && mx < right_x1
            && let Some(m) = sheet.merge_at(clicked_row, left_col)
            && m.contains(clicked_row, right_col)
        {
            return Some((m.start_row, m.start_col));
        }
    }
    None
}

fn contrast_fg(r: u8, g: u8, b: u8) -> Color {
    let luminance = 0.299 * f32::from(r) + 0.587 * f32::from(g) + 0.114 * f32::from(b);
    if luminance > 140.0 {
        Color::Rgb(15, 41, 66)
    } else {
        Color::White
    }
}

fn center_or_truncate(text: &str, width: usize) -> String {
    if text.chars().count() > width {
        truncate_pad(text, width)
    } else {
        center_pad(text, width)
    }
}

fn build_grid_row_spans(
    sheet: &Sheet,
    row: u32,
    visible_cols: &[(u32, usize)],
    cursor_row: u32,
    cursor_col: u32,
    highlights: &HashMap<(String, u32, u32), Instant>,
) -> Vec<Span<'static>> {
    let mut spans = Vec::with_capacity(visible_cols.len() * 2);
    let mut i = 0;
    while i < visible_cols.len() {
        let (col, w) = visible_cols[i];
        if let Some(m) = sheet.merge_at(row, col) {
            let mut merged_w = w;
            while i + 1 < visible_cols.len() && m.contains(row, visible_cols[i + 1].0) {
                i += 1;
                merged_w += 1 + visible_cols[i].1;
            }

            let anchor = sheet.cell(m.start_row, m.start_col);
            let mid_row = (m.start_row + m.end_row) / 2;
            let text = if row == mid_row {
                let mut t = anchor.map(|c| c.value.as_str()).unwrap_or("").to_string();
                if anchor.and_then(|c| c.formula.as_ref()).is_some() {
                    t.push('*');
                }
                t
            } else {
                String::new()
            };

            let formatted = if text.is_empty() {
                " ".repeat(merged_w)
            } else {
                center_or_truncate(&text, merged_w)
            };

            let is_highlighted =
                highlights.contains_key(&(sheet.name.clone(), m.start_row, m.start_col));
            let is_cursor = m.contains(cursor_row, cursor_col);
            let is_formula = anchor.and_then(|c| c.formula.as_ref()).is_some();
            let fill = sheet.fill_at(m.start_row, m.start_col);

            let style = if is_highlighted {
                Style::default()
                    .fg(Color::Black)
                    .bg(Color::Green)
                    .add_modifier(Modifier::BOLD)
            } else if let Some((r, g, b)) = fill {
                let mut s = Style::default()
                    .fg(contrast_fg(r, g, b))
                    .bg(Color::Rgb(r, g, b))
                    .add_modifier(Modifier::BOLD);
                if is_cursor {
                    s = s.add_modifier(Modifier::UNDERLINED);
                }
                s
            } else if is_cursor {
                Style::default()
                    .fg(Color::Black)
                    .bg(Color::White)
                    .add_modifier(Modifier::BOLD)
            } else if m.start_row == 1 {
                Style::default()
                    .fg(Color::White)
                    .add_modifier(Modifier::BOLD)
            } else if is_formula {
                Style::default().fg(Color::Yellow)
            } else {
                Style::default().fg(Color::White)
            };

            let edge_style = if is_cursor && fill.is_some() {
                Style::default()
                    .fg(Color::Cyan)
                    .add_modifier(Modifier::BOLD)
            } else {
                Style::default().fg(Color::DarkGray)
            };

            spans.push(Span::styled(formatted, style));
            spans.push(Span::styled("│", edge_style));
            i += 1;
            continue;
        }

        let cell = sheet.cell(row, col);
        let mut text = cell.map(|c| c.value.as_str()).unwrap_or("").to_string();
        let is_formula = cell.and_then(|c| c.formula.as_ref()).is_some();
        if is_formula {
            text.push('*');
        }
        let formatted = truncate_pad(&format!(" {text}"), w);

        let is_highlighted = highlights.contains_key(&(sheet.name.clone(), row, col));
        let is_cursor = row == cursor_row && col == cursor_col;

        let style = if is_highlighted {
            Style::default()
                .fg(Color::Black)
                .bg(Color::Green)
                .add_modifier(Modifier::BOLD)
        } else if is_cursor {
            Style::default()
                .fg(Color::Black)
                .bg(Color::White)
                .add_modifier(Modifier::BOLD)
        } else if row == 1 {
            Style::default()
                .fg(Color::White)
                .add_modifier(Modifier::BOLD)
        } else if is_formula {
            Style::default().fg(Color::Yellow)
        } else if row.is_multiple_of(2) {
            Style::default().fg(Color::White)
        } else {
            Style::default().fg(Color::Gray)
        };

        spans.push(Span::styled(formatted, style));
        spans.push(Span::styled("│", Style::default().fg(Color::DarkGray)));
        i += 1;
    }
    spans
}

fn compute_col_widths(sheet: &Sheet) -> Vec<usize> {
    let max_col = sheet.max_col.max(1);
    let mut widths: Vec<usize> = (1..=max_col)
        .map(|col| col_to_letters(col).len() + 2)
        .collect();
    // Single O(populated cells) pass so sparse sheets with distant cells stay fast.
    // Skip cells that span multiple columns in a merge so banners don't bloat column A.
    for cell in sheet.cells.values() {
        if cell.col >= 1 && cell.col <= max_col {
            if sheet
                .merge_at(cell.row, cell.col)
                .is_some_and(|m| m.start_col < m.end_col)
            {
                continue;
            }
            let extra = if cell.formula.is_some() { 1 } else { 0 };
            let needed = (cell.value.chars().count() + 2 + extra).min(28);
            let slot = &mut widths[(cell.col - 1) as usize];
            if needed > *slot {
                *slot = needed;
            }
        }
    }
    widths
}

fn ensure_cursor_col_visible(
    scroll_col: &mut u32,
    cursor_col: u32,
    col_widths: &[usize],
    inner_w: usize,
    row_label_w: usize,
) {
    while *scroll_col < cursor_col {
        let mut used = row_label_w + 3;
        let mut fits = false;
        for col in *scroll_col..=cursor_col {
            let w = *col_widths.get((col - 1) as usize).unwrap_or(&8);
            used += w + 1;
            if col == cursor_col && used <= inner_w {
                fits = true;
            }
        }
        if fits {
            break;
        }
        *scroll_col += 1;
    }
}

fn truncate_pad(text: &str, width: usize) -> String {
    let count = text.chars().count();
    if count > width {
        if width > 2 {
            let mut s: String = text.chars().take(width - 2).collect();
            s.push_str("..");
            return s;
        }
        return text.chars().take(width).collect();
    }
    let mut s = text.to_string();
    for _ in 0..(width - count) {
        s.push(' ');
    }
    s
}

fn center_pad(text: &str, width: usize) -> String {
    let count = text.chars().count();
    if count >= width {
        return text.chars().take(width).collect();
    }
    let left = (width - count) / 2;
    let right = width - count - left;
    format!("{}{text}{}", " ".repeat(left), " ".repeat(right))
}

fn print_plain_snapshot(path: &Path, sheet: &Sheet) {
    print!("{}", format_plain_snapshot(path, sheet));
}

fn format_plain_snapshot(path: &Path, sheet: &Sheet) -> String {
    use std::fmt::Write;
    let widths = compute_col_widths(sheet);
    let max_row = sheet.max_row.max(1);
    let max_col = sheet.max_col.max(1);
    let row_label_w = max_row.to_string().len().max(2);
    let mut out = String::new();

    let _ = writeln!(
        out,
        "xlsgit snapshot | {} | Sheet: {} ({} rows x {} cols, {} formulas)",
        path.display(),
        sheet.name,
        sheet.max_row,
        sheet.max_col,
        sheet.formula_count()
    );

    let _ = write!(out, "{:>width$} |", "", width = row_label_w);
    for col in 1..=max_col {
        let w = *widths.get((col - 1) as usize).unwrap_or(&8);
        let _ = write!(out, "{}|", center_pad(&col_to_letters(col), w));
    }
    out.push('\n');

    for row in 1..=max_row {
        let _ = write!(out, "{row:>row_label_w$} |");
        let mut col = 1u32;
        while col <= max_col {
            if let Some(m) = sheet.merge_at(row, col) {
                let mut merged_w = 0usize;
                let mut c = col;
                while c <= m.end_col.min(max_col) {
                    if c > col {
                        merged_w += 1;
                    }
                    merged_w += *widths.get((c - 1) as usize).unwrap_or(&8);
                    c += 1;
                }
                let mid_row = (m.start_row + m.end_row) / 2;
                let text = if row == mid_row {
                    let anchor = sheet.cell(m.start_row, m.start_col);
                    let mut t = anchor.map(|cell| cell.value.as_str()).unwrap_or("").to_string();
                    if anchor.and_then(|cell| cell.formula.as_ref()).is_some() {
                        t.push('*');
                    }
                    t
                } else {
                    String::new()
                };
                let _ = write!(out, "{}|", center_or_truncate(&text, merged_w));
                col = c;
                continue;
            }
            let w = *widths.get((col - 1) as usize).unwrap_or(&8);
            let cell = sheet.cell(row, col);
            let mut text = cell.map(|c| c.value.as_str()).unwrap_or("").to_string();
            if cell.and_then(|c| c.formula.as_ref()).is_some() {
                text.push('*');
            }
            let _ = write!(out, "{}|", truncate_pad(&format!(" {text}"), w));
            col += 1;
        }
        out.push('\n');
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::diff::RowCellDiff;

    #[test]
    fn merged_banner_renders_centered_with_fill_rgb() {
        use crate::xlsx::{Cell, MergeRange};
        use std::collections::BTreeMap;

        let mut cells = BTreeMap::new();
        cells.insert(
            (1, 1),
            Cell {
                col: 1,
                row: 1,
                reference: "A1".to_string(),
                value: "Acme Corp".to_string(),
                formula: None,
            },
        );
        let mut fills = HashMap::new();
        fills.insert((1, 1), (135, 206, 235));
        let sheet = Sheet {
            name: "Users".to_string(),
            cells,
            merges: vec![MergeRange {
                start_row: 1,
                start_col: 1,
                end_row: 3,
                end_col: 3,
            }],
            fills,
            max_row: 3,
            max_col: 3,
        };
        let visible_cols = [(1u32, 8usize), (2u32, 8usize), (3u32, 8usize)];
        let highlights = HashMap::new();

        // Top row of 3-row merge: blank fill spacer spanning all 3 cols (8+1+8+1+8 = 26)
        // with cursor cue preserved on top row (underlined + cyan edge).
        let row1 = build_grid_row_spans(&sheet, 1, &visible_cols, 1, 1, &highlights);
        assert_eq!(row1.len(), 2); // merged span + right edge separator
        assert_eq!(row1[0].content.len(), 26);
        assert_eq!(row1[0].content.trim(), "");
        assert_eq!(row1[0].style.bg, Some(Color::Rgb(135, 206, 235)));
        assert!(row1[0].style.add_modifier.contains(Modifier::UNDERLINED));
        assert_eq!(row1[1].style.fg, Some(Color::Cyan));

        // Middle row: centered text with sky blue bg preserved even when cursor is on A1
        let row2 = build_grid_row_spans(&sheet, 2, &visible_cols, 1, 1, &highlights);
        assert_eq!(row2.len(), 2);
        assert_eq!(row2[0].content.trim(), "Acme Corp");
        assert!(row2[0].content.starts_with(' ') && row2[0].content.ends_with(' '));
        assert_eq!(row2[0].style.bg, Some(Color::Rgb(135, 206, 235)));
        assert_eq!(row2[0].style.fg, Some(Color::Rgb(15, 41, 66)));

        // Multi-column merge anchor should not bloat column A width.
        let widths = compute_col_widths(&sheet);
        assert_eq!(widths[0], 3);

        // Clicking an absorbed internal separator between col 1 and col 2 snaps to anchor (1, 1).
        let grid_cols = [(4u16, 12u16, 1u32), (13u16, 21u16, 2u32), (22u16, 30u16, 3u32)];
        assert_eq!(hit_test_grid_cell(&sheet, &grid_cols, 2, 12), Some((1, 1)));
        assert_eq!(resolve_cursor_target(&sheet, 2, 3), (1, 1));

        // Plain snapshot formats merged banner centered on the middle row.
        let snap = format_plain_snapshot(Path::new("test.xlsx"), &sheet);
        let snap_lines: Vec<&str> = snap.lines().collect();
        assert!(snap_lines[3].contains("Acme Corp"));
        assert!(!snap_lines[2].contains("Acme Corp"));

        // Normal unmerged cells with Excel zebra fills must keep native terminal colors (no bg override).
        let mut normal_cells = BTreeMap::new();
        normal_cells.insert(
            (4, 1),
            Cell {
                col: 1,
                row: 4,
                reference: "A4".to_string(),
                value: "1".to_string(),
                formula: None,
            },
        );
        let mut normal_fills = HashMap::new();
        normal_fills.insert((4, 1), (242, 245, 249));
        let normal_sheet = Sheet {
            name: "Users".to_string(),
            cells: normal_cells,
            merges: Vec::new(),
            fills: normal_fills,
            max_row: 4,
            max_col: 1,
        };
        let row4 = build_grid_row_spans(&normal_sheet, 4, &[(1u32, 6usize)], 1, 1, &highlights);
        assert_eq!(row4[0].style.bg, None);
    }

    #[test]
    fn diff_drawer_marks_offscreen_changed_columns() {
        let rc = RowChange {
            sheet: "Users".to_string(),
            row: 2,
            kind: RowChangeKind::Modified,
            cells: vec![
                RowCellDiff {
                    col: 1,
                    old_value: "old".to_string(),
                    new_value: "new".to_string(),
                    old_formula: None,
                    new_formula: None,
                    changed: true,
                },
                RowCellDiff {
                    col: 2,
                    old_value: "same".to_string(),
                    new_value: "same".to_string(),
                    old_formula: None,
                    new_formula: None,
                    changed: false,
                },
                RowCellDiff {
                    col: 5,
                    old_value: "x".to_string(),
                    new_value: "y".to_string(),
                    old_formula: None,
                    new_formula: None,
                    changed: true,
                },
            ],
        };

        let visible_cols = [(2u32, 8usize)];
        let lines = build_diff_drawer_lines(&[rc], &None, &visible_cols, 2, true);
        assert_eq!(lines.len(), 2);

        let old_prefix = lines[0].spans.first().unwrap().content.as_ref();
        let new_prefix = lines[1].spans.first().unwrap().content.as_ref();
        assert!(old_prefix.starts_with('-') && old_prefix.ends_with('‹'));
        assert!(new_prefix.starts_with('+') && new_prefix.ends_with('‹'));

        assert_eq!(lines[0].spans.last().unwrap().style.fg, Some(Color::Red));
        assert_eq!(lines[1].spans.last().unwrap().style.fg, Some(Color::Green));
    }

    #[test]
    fn relative_git_path_handles_boundaries_and_utf8() {
        assert_eq!(
            relative_git_path("C:/repo", "C:/repo/sub/book.xlsx", "book.xlsx"),
            "sub/book.xlsx"
        );
        // Case-insensitive root match
        assert_eq!(
            relative_git_path("c:/repo", "C:/Repo/sub/book.xlsx", "book.xlsx"),
            "sub/book.xlsx"
        );
        // Sibling directory sharing prefix must not strip
        assert_eq!(
            relative_git_path("C:/repo", "C:/repo-other/book.xlsx", "book.xlsx"),
            "book.xlsx"
        );
        // Multi-byte UTF-8 char straddling root_str.len() must not panic
        assert_eq!(
            relative_git_path("C:/a/b", "C:/a/β.xlsx", "β.xlsx"),
            "β.xlsx"
        );
    }
}
