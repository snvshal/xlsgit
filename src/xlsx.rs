use anyhow::{Context, Result, bail};
use chrono::{Duration, NaiveDate};
use quick_xml::Reader;
use quick_xml::events::{BytesStart, Event};
use sha2::{Digest, Sha256};
use std::collections::{BTreeMap, HashMap};
use std::fs::OpenOptions;
use std::io::{Cursor, Read};
use std::path::Path;
use zip::ZipArchive;

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum NumFmtKind {
    Date,
    Time,
    Duration,
    DateTime,
    /// Locale-dependent built-in IDs (34-35, 52-56) that represent a date in some East Asian
    /// locales and a time in others. Preserves whichever components the serial actually carries.
    DateOrTime,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct MergeRange {
    pub start_row: u32,
    pub start_col: u32,
    pub end_row: u32,
    pub end_col: u32,
}

impl MergeRange {
    pub fn contains(&self, row: u32, col: u32) -> bool {
        row >= self.start_row
            && row <= self.end_row
            && col >= self.start_col
            && col <= self.end_col
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Default)]
struct CellStyle {
    num_fmt: Option<NumFmtKind>,
    fill: Option<(u8, u8, u8)>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Cell {
    pub col: u32,
    pub row: u32,
    pub reference: String,
    pub value: String,
    pub formula: Option<String>,
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Sheet {
    pub name: String,
    pub cells: BTreeMap<(u32, u32), Cell>,
    pub merges: Vec<MergeRange>,
    /// Solid background fills for both populated and empty styled cells (kept separate from
    /// `cells` so empty styled anchors don't affect value/formula diffs).
    pub fills: HashMap<(u32, u32), (u8, u8, u8)>,
    pub max_row: u32,
    pub max_col: u32,
}

impl Sheet {
    pub fn cell(&self, row: u32, col: u32) -> Option<&Cell> {
        self.cells.get(&(row, col))
    }

    pub fn fill_at(&self, row: u32, col: u32) -> Option<(u8, u8, u8)> {
        self.fills.get(&(row, col)).copied()
    }

    pub fn merge_at(&self, row: u32, col: u32) -> Option<MergeRange> {
        if self.merges.is_empty() {
            return None;
        }
        // `merges` is sorted by `(start_row, start_col)`, allowing early exit.
        for &m in &self.merges {
            if m.start_row > row {
                break;
            }
            if m.contains(row, col) {
                return Some(m);
            }
        }
        None
    }

    pub fn formula_count(&self) -> usize {
        self.cells.values().filter(|c| c.formula.is_some()).count()
    }
}

#[derive(Debug, Clone)]
pub struct Workbook {
    pub sheets: Vec<Sheet>,
    pub hash: String,
}

/// Reads an Excel file into memory without taking an exclusive lock on Windows.
pub fn read_file_bytes_non_locking(path: &Path) -> Result<Vec<u8>> {
    let mut opts = OpenOptions::new();
    opts.read(true);

    #[cfg(windows)]
    {
        use std::os::windows::fs::OpenOptionsExt;
        // FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE
        opts.share_mode(0x0000_0001 | 0x0000_0002 | 0x0000_0004);
    }

    let mut file = opts
        .open(path)
        .with_context(|| format!("Failed to open '{}'", path.display()))?;
    let mut bytes = Vec::new();
    file.read_to_end(&mut bytes)
        .with_context(|| format!("Failed to read '{}'", path.display()))?;
    Ok(bytes)
}

pub fn load_workbook(path: &Path) -> Result<Workbook> {
    let bytes = read_file_bytes_non_locking(path)?;
    parse_workbook_bytes(&bytes)
}

pub fn hash_bytes(bytes: &[u8]) -> String {
    let digest = Sha256::digest(bytes);
    let mut out = String::with_capacity(digest.len() * 2);
    for b in digest {
        use std::fmt::Write;
        let _ = write!(&mut out, "{b:02x}");
    }
    out
}

const MAX_XML_ENTRY_BYTES: u64 = 64 * 1024 * 1024; // 64 MiB per XML entry
const MAX_XML_TOTAL_BYTES: u64 = 128 * 1024 * 1024; // 128 MiB per workbook

pub fn parse_workbook_bytes(bytes: &[u8]) -> Result<Workbook> {
    let hash = hash_bytes(bytes);
    let cursor = Cursor::new(bytes);
    let mut archive = ZipArchive::new(cursor).context("Not a valid .xlsx/.xlsm ZIP archive")?;
    let mut total_bytes = 0u64;

    let shared_strings = match read_zip_text(&mut archive, "xl/sharedStrings.xml", &mut total_bytes)? {
        Some(xml) => parse_shared_strings(&xml)?,
        None => Vec::new(),
    };

    let theme_colors = match read_zip_text(&mut archive, "xl/theme/theme1.xml", &mut total_bytes)? {
        Some(xml) => parse_theme_colors(&xml)?,
        None => [None; 12],
    };

    let cell_styles = match read_zip_text(&mut archive, "xl/styles.xml", &mut total_bytes)? {
        Some(xml) => parse_cell_styles(&xml, &theme_colors)?,
        None => HashMap::new(),
    };

    let (sheet_refs, use_date_1904) = resolve_workbook_meta(&mut archive, &mut total_bytes)?;
    let mut sheets = Vec::new();

    for (name, path) in sheet_refs {
        let Some(xml) = read_zip_text(&mut archive, &path, &mut total_bytes)? else {
            continue;
        };
        let sheet = parse_worksheet(&name, &xml, &shared_strings, &cell_styles, use_date_1904)?;
        sheets.push(sheet);
    }

    Ok(Workbook { sheets, hash })
}

fn read_zip_text(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    entry_path: &str,
    total_bytes: &mut u64,
) -> Result<Option<String>> {
    read_zip_text_limited(
        archive,
        entry_path,
        total_bytes,
        MAX_XML_ENTRY_BYTES,
        MAX_XML_TOTAL_BYTES,
    )
}

fn read_zip_text_limited(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    entry_path: &str,
    total_bytes: &mut u64,
    max_entry_bytes: u64,
    max_total_bytes: u64,
) -> Result<Option<String>> {
    let normalized = entry_path.trim_start_matches('/').replace('\\', "/");

    let resolved = if archive.by_name(&normalized).is_ok() {
        Some(normalized)
    } else {
        archive
            .file_names()
            .filter_map(Result::ok)
            .find(|n| n.replace('\\', "/").eq_ignore_ascii_case(&normalized))
            .map(|n| n.into_owned())
    };

    let Some(name) = resolved else {
        return Ok(None);
    };

    let remaining = max_total_bytes.saturating_sub(*total_bytes);
    let cap = max_entry_bytes.min(remaining);
    if cap == 0 {
        bail!("Workbook XML exceeds total decompressed size limit ({max_total_bytes} bytes)");
    }

    let entry = archive.by_name(&name)?;
    let mut limited = entry.take(cap + 1);
    let mut text = String::new();
    limited
        .read_to_string(&mut text)
        .with_context(|| format!("Failed to read XML entry '{name}'"))?;
    let read_len = text.len() as u64;
    if read_len > cap {
        bail!(
            "XML entry '{name}' exceeds decompressed size limit (cap: {cap} bytes, possible zip bomb)"
        );
    }
    *total_bytes = total_bytes.saturating_add(read_len);
    Ok(Some(text))
}

fn unescape_xml_entities(input: &str) -> String {
    if !input.contains('&') {
        return input.to_string();
    }
    let mut out = String::with_capacity(input.len());
    let mut rest = input;
    while let Some(amp) = rest.find('&') {
        out.push_str(&rest[..amp]);
        let after = &rest[amp + 1..];
        if let Some(semi) = after.find(';') {
            let entity = &after[..semi];
            if let Some(ch) = decode_entity(entity) {
                out.push_str(&ch);
            } else {
                out.push('&');
                out.push_str(entity);
                out.push(';');
            }
            rest = &after[semi + 1..];
        } else {
            out.push_str(rest);
            return out;
        }
    }
    out.push_str(rest);
    out
}

fn decode_entity(entity: &str) -> Option<String> {
    match entity {
        "lt" => Some("<".to_string()),
        "gt" => Some(">".to_string()),
        "amp" => Some("&".to_string()),
        "quot" => Some("\"".to_string()),
        "apos" => Some("'".to_string()),
        _ if let Some(hex) = entity.strip_prefix("#x").or_else(|| entity.strip_prefix("#X")) => {
            u32::from_str_radix(hex, 16)
                .ok()
                .and_then(char::from_u32)
                .map(|c| c.to_string())
        }
        _ if let Some(dec) = entity.strip_prefix('#') => dec
            .parse::<u32>()
            .ok()
            .and_then(char::from_u32)
            .map(|c| c.to_string()),
        _ => None,
    }
}

fn attr_value(e: &BytesStart<'_>, local_name: &str) -> Option<String> {
    for attr in e.attributes().flatten() {
        if attr.key.local_name().as_ref() == local_name {
            return Some(unescape_xml_entities(attr.value.as_ref()));
        }
    }
    None
}

fn parse_shared_strings(xml: &str) -> Result<Vec<String>> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(false);

    let mut strings = Vec::new();
    let mut in_si = false;
    let mut in_rph = false;
    let mut in_t = false;
    let mut current = String::new();

    loop {
        match reader.read_event()? {
            Event::Start(e) => match e.local_name().as_ref() {
                "si" => {
                    in_si = true;
                    current.clear();
                }
                "rPh" if in_si => in_rph = true,
                "t" if in_si && !in_rph => in_t = true,
                _ => {}
            },
            Event::Text(e) if in_t => {
                current.push_str(e.as_ref());
            }
            Event::CData(e) if in_t => {
                current.push_str(e.as_ref());
            }
            Event::GeneralRef(e) if in_t => {
                if let Some(decoded) = decode_entity(e.as_ref()) {
                    current.push_str(&decoded);
                }
            }
            Event::End(e) => match e.local_name().as_ref() {
                "t" => in_t = false,
                "rPh" => in_rph = false,
                "si" => {
                    in_si = false;
                    strings.push(std::mem::take(&mut current));
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(strings)
}

// ECMA-376 §18.8.27 default legacy indexed color palette (indices 0..=63).
const INDEXED_PALETTE: [(u8, u8, u8); 64] = [
    (0, 0, 0),       (255, 255, 255), (255, 0, 0),     (0, 255, 0),
    (0, 0, 255),     (255, 255, 0),   (255, 0, 255),   (0, 255, 255),
    (0, 0, 0),       (255, 255, 255), (255, 0, 0),     (0, 255, 0),
    (0, 0, 255),     (255, 255, 0),   (255, 0, 255),   (0, 255, 255),
    (128, 0, 0),     (0, 128, 0),     (0, 0, 128),     (128, 128, 0),
    (128, 0, 128),   (0, 128, 128),   (192, 192, 192), (128, 128, 128),
    (153, 153, 255), (153, 51, 102),  (255, 255, 204), (204, 255, 255),
    (102, 0, 102),   (255, 128, 128), (0, 102, 204),   (204, 204, 255),
    (0, 0, 128),     (255, 0, 255),   (255, 255, 0),   (0, 255, 255),
    (128, 0, 128),   (128, 0, 0),     (0, 128, 128),   (0, 0, 255),
    (0, 204, 255),   (204, 255, 255), (204, 255, 204), (255, 255, 153),
    (153, 204, 255), (255, 153, 204), (204, 153, 255), (255, 204, 153),
    (51, 102, 255),  (51, 204, 204),  (153, 204, 0),   (255, 204, 0),
    (255, 153, 0),   (255, 102, 0),   (102, 102, 153), (150, 150, 150),
    (0, 51, 102),    (51, 153, 102),  (0, 51, 0),      (51, 51, 0),
    (153, 51, 0),    (153, 51, 102),  (51, 51, 153),   (51, 51, 51),
];

fn parse_theme_colors(xml: &str) -> Result<[Option<(u8, u8, u8)>; 12]> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(true);

    let mut colors = [None; 12];
    let mut in_clr_scheme = false;
    let mut current_slot: Option<usize> = None;

    loop {
        match reader.read_event()? {
            Event::Start(e) => match e.local_name().as_ref() {
                "clrScheme" => in_clr_scheme = true,
                name if in_clr_scheme => {
                    if let Some(slot) = theme_slot_index(name) {
                        current_slot = Some(slot);
                    } else if let Some(slot) = current_slot {
                        match name {
                            "srgbClr" => {
                                if let Some(val) = attr_value(&e, "val") {
                                    colors[slot] = parse_rgb_hex_allow_white(&val);
                                }
                            }
                            "sysClr" => {
                                if let Some(val) = attr_value(&e, "lastClr") {
                                    colors[slot] = parse_rgb_hex_allow_white(&val);
                                }
                            }
                            _ => {}
                        }
                    }
                }
                _ => {}
            },
            Event::Empty(e) if in_clr_scheme => {
                if let Some(slot) = current_slot {
                    match e.local_name().as_ref() {
                        "srgbClr" => {
                            if let Some(val) = attr_value(&e, "val") {
                                colors[slot] = parse_rgb_hex_allow_white(&val);
                            }
                        }
                        "sysClr" => {
                            if let Some(val) = attr_value(&e, "lastClr") {
                                colors[slot] = parse_rgb_hex_allow_white(&val);
                            }
                        }
                        _ => {}
                    }
                }
            }
            Event::End(e) => {
                let name = e.local_name();
                if name.as_ref() == "clrScheme" {
                    in_clr_scheme = false;
                    current_slot = None;
                } else if in_clr_scheme && theme_slot_index(name.as_ref()).is_some() {
                    current_slot = None;
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(colors)
}

fn theme_slot_index(name: &str) -> Option<usize> {
    // ECMA-376 Excel theme index mapping (lt1/dk1 and lt2/dk2 are swapped relative to XML order).
    match name {
        "lt1" => Some(0),
        "dk1" => Some(1),
        "lt2" => Some(2),
        "dk2" => Some(3),
        "accent1" => Some(4),
        "accent2" => Some(5),
        "accent3" => Some(6),
        "accent4" => Some(7),
        "accent5" => Some(8),
        "accent6" => Some(9),
        "hlink" => Some(10),
        "folHlink" => Some(11),
        _ => None,
    }
}

/// Applies an ECMA-376 Excel theme `tint` (-1.0..=1.0) in HSL luminance space.
fn apply_tint((r, g, b): (u8, u8, u8), tint: f64) -> (u8, u8, u8) {
    let t = tint.clamp(-1.0, 1.0);
    if t == 0.0 {
        return (r, g, b);
    }

    let rf = f64::from(r) / 255.0;
    let gf = f64::from(g) / 255.0;
    let bf = f64::from(b) / 255.0;

    let max = rf.max(gf).max(bf);
    let min = rf.min(gf).min(bf);
    let delta = max - min;
    let l = (max + min) / 2.0;

    let (h, s) = if delta == 0.0 {
        (0.0, 0.0)
    } else {
        let s = if l > 0.5 {
            delta / (2.0 - max - min)
        } else {
            delta / (max + min)
        };
        let h = if (max - rf).abs() < f64::EPSILON {
            let mut hv = (gf - bf) / delta;
            if gf < bf {
                hv += 6.0;
            }
            hv / 6.0
        } else if (max - gf).abs() < f64::EPSILON {
            ((bf - rf) / delta + 2.0) / 6.0
        } else {
            ((rf - gf) / delta + 4.0) / 6.0
        };
        (h, s)
    };

    let l_tinted = if t < 0.0 {
        l * (1.0 + t)
    } else {
        l * (1.0 - t) + t
    }
    .clamp(0.0, 1.0);

    let (ro, go, bo) = if s == 0.0 {
        (l_tinted, l_tinted, l_tinted)
    } else {
        let q = if l_tinted < 0.5 {
            l_tinted * (1.0 + s)
        } else {
            l_tinted + s - l_tinted * s
        };
        let p = 2.0 * l_tinted - q;
        let hue_to_rgb = |mut tc: f64| -> f64 {
            if tc < 0.0 {
                tc += 1.0;
            } else if tc > 1.0 {
                tc -= 1.0;
            }
            if tc < 1.0 / 6.0 {
                p + (q - p) * 6.0 * tc
            } else if tc < 0.5 {
                q
            } else if tc < 2.0 / 3.0 {
                p + (q - p) * (2.0 / 3.0 - tc) * 6.0
            } else {
                p
            }
        };
        (
            hue_to_rgb(h + 1.0 / 3.0),
            hue_to_rgb(h),
            hue_to_rgb(h - 1.0 / 3.0),
        )
    };

    (
        (ro * 255.0).round().clamp(0.0, 255.0) as u8,
        (go * 255.0).round().clamp(0.0, 255.0) as u8,
        (bo * 255.0).round().clamp(0.0, 255.0) as u8,
    )
}

fn resolve_fg_color(e: &BytesStart<'_>, theme_colors: &[Option<(u8, u8, u8)>; 12]) -> Option<(u8, u8, u8)> {
    let raw = if let Some(rgb_str) = attr_value(e, "rgb") {
        parse_argb_rgb_allow_white(&rgb_str)?
    } else if let Some(theme_str) = attr_value(e, "theme") {
        let idx = theme_str.parse::<usize>().ok()?;
        let base = (*theme_colors.get(idx)?)?;
        if let Some(tint_str) = attr_value(e, "tint")
            && let Ok(tint) = tint_str.parse::<f64>()
            && tint.is_finite()
        {
            apply_tint(base, tint)
        } else {
            base
        }
    } else {
        let idx_str = attr_value(e, "indexed")?;
        let idx = idx_str.parse::<usize>().ok()?;
        *INDEXED_PALETTE.get(idx)?
    };

    // Treat solid white as default/no-fill so dark terminals stay readable.
    if raw == (255, 255, 255) {
        return None;
    }
    Some(raw)
}

fn parse_cell_styles(
    xml: &str,
    theme_colors: &[Option<(u8, u8, u8)>; 12],
) -> Result<HashMap<usize, CellStyle>> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(true);

    let mut custom_fmts: HashMap<u32, String> = HashMap::new();
    let mut fills: Vec<Option<(u8, u8, u8)>> = Vec::new();
    let mut xf_styles: HashMap<usize, CellStyle> = HashMap::new();

    let mut in_num_fmts = false;
    let mut in_fills = false;
    let mut in_fill = false;
    let mut in_pattern_fill = false;
    let mut cur_fill_solid = false;
    let mut cur_fill_rgb: Option<(u8, u8, u8)> = None;

    let mut in_cell_xfs = false;
    let mut xf_index = 0usize;

    loop {
        match reader.read_event()? {
            Event::Start(e) => match e.local_name().as_ref() {
                "numFmts" => in_num_fmts = true,
                "fills" => in_fills = true,
                "fill" if in_fills => {
                    in_fill = true;
                    in_pattern_fill = false;
                    cur_fill_solid = false;
                    cur_fill_rgb = None;
                }
                "patternFill" if in_fill => {
                    in_pattern_fill = true;
                    cur_fill_solid =
                        attr_value(&e, "patternType").as_deref() == Some("solid");
                }
                "fgColor" if in_pattern_fill && cur_fill_solid => {
                    cur_fill_rgb = resolve_fg_color(&e, theme_colors);
                }
                "cellXfs" => {
                    in_cell_xfs = true;
                    xf_index = 0;
                }
                "xf" if in_cell_xfs => {
                    let style = parse_xf_style(&e, &custom_fmts, &fills);
                    if style.num_fmt.is_some() || style.fill.is_some() {
                        xf_styles.insert(xf_index, style);
                    }
                    xf_index += 1;
                }
                "numFmt" if in_num_fmts => record_num_fmt(&e, &mut custom_fmts),
                _ => {}
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "fill" if in_fills => {
                    fills.push(None);
                }
                "patternFill" if in_fill => {
                    cur_fill_solid = false;
                }
                "fgColor" if in_pattern_fill && cur_fill_solid => {
                    cur_fill_rgb = resolve_fg_color(&e, theme_colors);
                }
                "xf" if in_cell_xfs => {
                    let style = parse_xf_style(&e, &custom_fmts, &fills);
                    if style.num_fmt.is_some() || style.fill.is_some() {
                        xf_styles.insert(xf_index, style);
                    }
                    xf_index += 1;
                }
                "numFmt" if in_num_fmts => record_num_fmt(&e, &mut custom_fmts),
                _ => {}
            },
            Event::End(e) => match e.local_name().as_ref() {
                "patternFill" => in_pattern_fill = false,
                "fill" if in_fill => {
                    in_fill = false;
                    in_pattern_fill = false;
                    let color = if cur_fill_solid { cur_fill_rgb } else { None };
                    fills.push(color);
                }
                "numFmts" => in_num_fmts = false,
                "fills" => in_fills = false,
                "cellXfs" => in_cell_xfs = false,
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(xf_styles)
}

fn parse_xf_style(
    e: &BytesStart<'_>,
    custom_fmts: &HashMap<u32, String>,
    fills: &[Option<(u8, u8, u8)>],
) -> CellStyle {
    let num_fmt = attr_value(e, "numFmtId")
        .and_then(|s| s.parse::<u32>().ok())
        .and_then(|id| classify_num_fmt(id, custom_fmts));
    let apply_fill = attr_value(e, "applyFill")
        .map(|v| v != "0" && !v.eq_ignore_ascii_case("false"))
        .unwrap_or(true);
    let fill = if apply_fill {
        attr_value(e, "fillId")
            .and_then(|s| s.parse::<usize>().ok())
            .and_then(|id| fills.get(id).copied().flatten())
    } else {
        None
    };
    CellStyle { num_fmt, fill }
}

fn parse_rgb_hex_allow_white(raw: &str) -> Option<(u8, u8, u8)> {
    let hex = raw.trim().trim_start_matches('#');
    if hex.len() != 6 {
        return None;
    }
    let r = u8::from_str_radix(&hex[0..2], 16).ok()?;
    let g = u8::from_str_radix(&hex[2..4], 16).ok()?;
    let b = u8::from_str_radix(&hex[4..6], 16).ok()?;
    Some((r, g, b))
}

fn parse_argb_rgb_allow_white(raw: &str) -> Option<(u8, u8, u8)> {
    let hex = raw.trim().trim_start_matches('#');
    let rgb = match hex.len() {
        8 => {
            let alpha = u8::from_str_radix(&hex[0..2], 16).ok()?;
            if alpha == 0 {
                return None;
            }
            &hex[2..8]
        }
        6 => hex,
        _ => return None,
    };
    parse_rgb_hex_allow_white(rgb)
}

fn record_num_fmt(e: &BytesStart<'_>, custom_fmts: &mut HashMap<u32, String>) {
    if let (Some(id_str), Some(code)) = (attr_value(e, "numFmtId"), attr_value(e, "formatCode"))
        && let Ok(id) = id_str.parse::<u32>()
    {
        custom_fmts.insert(id, code);
    }
}

fn classify_num_fmt(id: u32, custom_fmts: &HashMap<u32, String>) -> Option<NumFmtKind> {
    match id {
        14..=17 | 27..=31 | 36 | 50..=51 | 57..=58 => return Some(NumFmtKind::Date),
        46 => return Some(NumFmtKind::Duration),
        18..=21 | 32..=33 | 45 | 47 => return Some(NumFmtKind::Time),
        34..=35 | 52..=56 => return Some(NumFmtKind::DateOrTime),
        22 => return Some(NumFmtKind::DateTime),
        _ => {}
    }

    let code = custom_fmts.get(&id)?;
    let mut cleaned = String::new();
    let mut has_elapsed_bracket = false;
    let mut chars = code.chars().peekable();
    let mut in_quotes = false;
    while let Some(c) = chars.next() {
        match c {
            '"' => in_quotes = !in_quotes,
            '[' if !in_quotes => {
                let mut bracket = String::new();
                for bc in chars.by_ref() {
                    if bc == ']' {
                        break;
                    }
                    bracket.push(bc.to_ascii_lowercase());
                }
                // Keep elapsed time tokens like [h], [m], [s]; strip colors/locales like [Red], [$-409].
                if !bracket.is_empty() && bracket.chars().all(|bc| bc == 'h' || bc == 'm' || bc == 's')
                {
                    has_elapsed_bracket = true;
                    cleaned.push_str(&bracket);
                }
            }
            '\\' if !in_quotes => {
                let _ = chars.next();
            }
            _ if !in_quotes => cleaned.push(c.to_ascii_lowercase()),
            _ => {}
        }
    }

    let has_y = cleaned.contains('y');
    let has_d = cleaned.contains('d');
    let has_h = cleaned.contains('h');
    let has_s = cleaned.contains('s');
    let has_m = cleaned.contains('m');

    if has_elapsed_bracket && !has_y && !has_d {
        return Some(NumFmtKind::Duration);
    }

    let has_time = has_h || has_s;
    let has_date = has_y || has_d || (has_m && !has_time && !cleaned.contains(':'));

    match (has_date, has_time) {
        (true, true) => Some(NumFmtKind::DateTime),
        (false, true) => Some(NumFmtKind::Time),
        (true, false) => Some(NumFmtKind::Date),
        (false, false) if has_m => Some(NumFmtKind::Time),
        (false, false) => None,
    }
}

fn format_excel_serial(serial: f64, kind: NumFmtKind, use_date_1904: bool) -> Option<String> {
    if !serial.is_finite() || !(0.0..=2_958_465.0).contains(&serial) {
        return None;
    }

    match kind {
        NumFmtKind::Time => {
            let total_secs = ((serial.fract()) * 86_400.0).round() as u32 % 86_400;
            let h = total_secs / 3600;
            let m = (total_secs % 3600) / 60;
            let s = total_secs % 60;
            Some(format!("{h:02}:{m:02}:{s:02}"))
        }
        NumFmtKind::Duration => {
            let total_secs = (serial * 86_400.0).round() as i64;
            let h = total_secs / 3600;
            let m = (total_secs % 3600) / 60;
            let s = total_secs % 60;
            Some(format!("{h}:{m:02}:{s:02}"))
        }
        NumFmtKind::DateOrTime => {
            let min_date = if use_date_1904 { 0.0 } else { 1.0 };
            if serial < min_date {
                let total_secs = ((serial.fract()) * 86_400.0).round() as u32 % 86_400;
                let h = total_secs / 3600;
                let m = (total_secs % 3600) / 60;
                let s = total_secs % 60;
                Some(format!("{h:02}:{m:02}:{s:02}"))
            } else {
                format_excel_serial_date(serial, use_date_1904)
            }
        }
        NumFmtKind::Date | NumFmtKind::DateTime => format_excel_serial_date(serial, use_date_1904),
    }
}

fn format_excel_serial_date(serial: f64, use_date_1904: bool) -> Option<String> {
    let min_serial = if use_date_1904 { 0.0 } else { 1.0 };
    if !serial.is_finite() || serial < min_serial || serial > 2_958_465.0 {
        return None;
    }

    let mut days = serial.floor() as i64;
    let frac = serial - serial.floor();
    let total_secs = (frac * 86_400.0).round() as i64;
    let carry_days = total_secs / 86_400;
    let secs_of_day = total_secs % 86_400;
    days += carry_days;

    let date_str = if use_date_1904 {
        // 1904 epoch (Mac Excel / date1904="1") starts at 1904-01-01.
        let base = NaiveDate::from_ymd_opt(1904, 1, 1)?;
        base.checked_add_signed(Duration::days(days))?
            .format("%Y-%m-%d")
            .to_string()
    } else if days == 60 {
        // Excel's 1900 system preserves the fictitious Lotus 1-2-3 leap day 1900-02-29.
        "1900-02-29".to_string()
    } else {
        // Serials 1..=59 map relative to 1899-12-31 (1 = 1900-01-01, 59 = 1900-02-28).
        // Serials >= 61 map relative to 1899-12-30 (61 = 1900-03-01).
        let base = if days < 60 {
            NaiveDate::from_ymd_opt(1899, 12, 31)?
        } else {
            NaiveDate::from_ymd_opt(1899, 12, 30)?
        };
        base.checked_add_signed(Duration::days(days))?
            .format("%Y-%m-%d")
            .to_string()
    };

    if frac < 1e-6 {
        Some(date_str)
    } else {
        let h = secs_of_day / 3600;
        let m = (secs_of_day % 3600) / 60;
        let s = secs_of_day % 60;
        Some(format!("{date_str} {h:02}:{m:02}:{s:02}"))
    }
}

/// Resolves a relationship target relative to `base_dir`, collapsing `.` and `..` segments.
fn normalize_zip_path(base_dir: &str, target: &str) -> String {
    let norm = target.replace('\\', "/");
    let combined = if norm.starts_with('/') || base_dir.is_empty() {
        norm
    } else {
        format!("{base_dir}/{norm}")
    };

    let mut stack: Vec<&str> = Vec::new();
    for seg in combined.split('/') {
        match seg {
            "" | "." => {}
            ".." => {
                let _ = stack.pop();
            }
            s => stack.push(s),
        }
    }
    stack.join("/")
}

fn resolve_workbook_meta(
    archive: &mut ZipArchive<Cursor<&[u8]>>,
    total_bytes: &mut u64,
) -> Result<(Vec<(String, String)>, bool)> {
    let wb_xml = read_zip_text(archive, "xl/workbook.xml", total_bytes)?;
    let rels_xml = read_zip_text(archive, "xl/_rels/workbook.xml.rels", total_bytes)?;

    if let (Some(wb_xml), Some(rels_xml)) = (wb_xml, rels_xml) {
        let rels = parse_rels(&rels_xml)?;
        let (sheets, use_date_1904) = parse_workbook_meta(&wb_xml)?;
        let mut resolved = Vec::new();
        for (name, rid) in sheets {
            if let Some(target) = rels.get(&rid) {
                let path = normalize_zip_path("xl", target);
                resolved.push((name, path));
            }
        }
        if !resolved.is_empty() {
            return Ok((resolved, use_date_1904));
        }
        return Ok((
            vec![("Sheet1".to_string(), "xl/worksheets/sheet1.xml".to_string())],
            use_date_1904,
        ));
    }

    Ok((
        vec![("Sheet1".to_string(), "xl/worksheets/sheet1.xml".to_string())],
        false,
    ))
}

fn parse_rels(xml: &str) -> Result<HashMap<String, String>> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(true);
    let mut map = HashMap::new();

    loop {
        match reader.read_event()? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "Relationship" => {
                if let (Some(id), Some(target)) = (attr_value(&e, "Id"), attr_value(&e, "Target")) {
                    map.insert(id, target);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }

    Ok(map)
}

fn parse_workbook_meta(xml: &str) -> Result<(Vec<(String, String)>, bool)> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(true);
    let mut sheets = Vec::new();
    let mut use_date_1904 = false;

    loop {
        match reader.read_event()? {
            Event::Start(e) | Event::Empty(e) => match e.local_name().as_ref() {
                "workbookPr" => {
                    if let Some(v) = attr_value(&e, "date1904") {
                        use_date_1904 = v == "1" || v.eq_ignore_ascii_case("true");
                    }
                }
                "sheet" => {
                    if let (Some(name), Some(rid)) = (attr_value(&e, "name"), attr_value(&e, "id")) {
                        sheets.push((name, rid));
                    }
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }

    Ok((sheets, use_date_1904))
}

fn parse_worksheet(
    name: &str,
    xml: &str,
    shared_strings: &[String],
    cell_styles: &HashMap<usize, CellStyle>,
    use_date_1904: bool,
) -> Result<Sheet> {
    let mut reader = Reader::from_str(xml);
    reader.config_mut().trim_text(false);

    let mut cells: BTreeMap<(u32, u32), Cell> = BTreeMap::new();
    let mut merges: Vec<MergeRange> = Vec::new();
    let mut fills: HashMap<(u32, u32), (u8, u8, u8)> = HashMap::new();
    let mut max_row = 0u32;
    let mut max_col = 0u32;

    let mut in_cell = false;
    let mut in_v = false;
    let mut in_f = false;
    let mut in_is = false;
    let mut in_rph = false;
    let mut in_t = false;

    let mut cur_row = 0u32;
    let mut next_col = 1u32;
    let mut cell_ref = String::new();
    let mut cell_type = String::new();
    let mut cell_style: Option<usize> = None;
    let mut v_buf = String::new();
    let mut f_buf = String::new();
    let mut is_buf = String::new();
    let mut has_formula = false;

    loop {
        match reader.read_event()? {
            Event::Start(e) => match e.local_name().as_ref() {
                "row" => {
                    cur_row = attr_value(&e, "r")
                        .and_then(|s| s.parse::<u32>().ok())
                        .unwrap_or(cur_row + 1);
                    next_col = 1;
                }
                "c" => {
                    in_cell = true;
                    cell_ref = attr_value(&e, "r").unwrap_or_default().to_ascii_uppercase();
                    if cell_ref.is_empty() && cur_row > 0 {
                        cell_ref = format!("{}{cur_row}", col_to_letters(next_col));
                    }
                    if let Some((_, col)) = parse_cell_ref(&cell_ref) {
                        next_col = col + 1;
                    } else {
                        next_col += 1;
                    }
                    cell_type = attr_value(&e, "t").unwrap_or_default();
                    cell_style = attr_value(&e, "s").and_then(|s| s.parse::<usize>().ok());
                    v_buf.clear();
                    f_buf.clear();
                    is_buf.clear();
                    has_formula = false;
                }
                "v" if in_cell => in_v = true,
                "f" if in_cell => {
                    in_f = true;
                    has_formula = true;
                }
                "mergeCell" => {
                    if let Some(r) = attr_value(&e, "ref")
                        && let Some(m) = parse_merge_ref(&r)
                    {
                        merges.push(m);
                    }
                }
                "is" if in_cell => in_is = true,
                "rPh" if in_is => in_rph = true,
                "t" if in_is && !in_rph => in_t = true,
                _ => {}
            },
            Event::Empty(e) => match e.local_name().as_ref() {
                "row" => {
                    cur_row = attr_value(&e, "r")
                        .and_then(|s| s.parse::<u32>().ok())
                        .unwrap_or(cur_row + 1);
                    next_col = 1;
                }
                "c" => {
                    // Self-closing empty cell (may carry fill styling for an empty banner anchor)
                    let r = attr_value(&e, "r").unwrap_or_else(|| {
                        if cur_row > 0 {
                            format!("{}{cur_row}", col_to_letters(next_col))
                        } else {
                            String::new()
                        }
                    });
                    if let Some((row, col)) = parse_cell_ref(&r) {
                        if let Some(style_idx) = attr_value(&e, "s").and_then(|s| s.parse::<usize>().ok())
                            && let Some(fill) = cell_styles.get(&style_idx).and_then(|st| st.fill)
                        {
                            fills.insert((row, col), fill);
                        }
                        max_row = max_row.max(row);
                        max_col = max_col.max(col);
                        next_col = col + 1;
                    } else {
                        next_col += 1;
                    }
                }
                "f" if in_cell => {
                    has_formula = true;
                }
                "mergeCell" => {
                    if let Some(r) = attr_value(&e, "ref")
                        && let Some(m) = parse_merge_ref(&r)
                    {
                        merges.push(m);
                    }
                }
                _ => {}
            },
            Event::Text(e) => {
                let s = e.as_ref();
                if in_v {
                    v_buf.push_str(s);
                } else if in_f {
                    f_buf.push_str(s);
                } else if in_t {
                    is_buf.push_str(s);
                }
            }
            Event::CData(e) => {
                let s = e.as_ref();
                if in_v {
                    v_buf.push_str(s);
                } else if in_f {
                    f_buf.push_str(s);
                } else if in_t {
                    is_buf.push_str(s);
                }
            }
            Event::GeneralRef(e) => {
                if let Some(decoded) = decode_entity(e.as_ref()) {
                    if in_v {
                        v_buf.push_str(&decoded);
                    } else if in_f {
                        f_buf.push_str(&decoded);
                    } else if in_t {
                        is_buf.push_str(&decoded);
                    }
                }
            }
            Event::End(e) => match e.local_name().as_ref() {
                "v" => in_v = false,
                "f" => in_f = false,
                "t" => in_t = false,
                "rPh" => in_rph = false,
                "is" => in_is = false,
                "c" if in_cell => {
                    in_cell = false;
                    if let Some((row, col)) = parse_cell_ref(&cell_ref) {
                        max_row = max_row.max(row);
                        max_col = max_col.max(col);

                        let value = match cell_type.as_str() {
                            "s" => v_buf
                                .trim()
                                .parse::<usize>()
                                .ok()
                                .and_then(|idx| shared_strings.get(idx))
                                .cloned()
                                .unwrap_or_default(),
                            "inlineStr" => is_buf.clone(),
                            "b" => match v_buf.trim() {
                                "1" => "TRUE".to_string(),
                                "0" => "FALSE".to_string(),
                                other => other.to_string(),
                            },
                            "str" | "e" => v_buf.clone(),
                            _ => {
                                if let Some(style_idx) = cell_style
                                    && let Some(style) = cell_styles.get(&style_idx)
                                    && let Some(kind) = style.num_fmt
                                    && let Ok(serial) = v_buf.trim().parse::<f64>()
                                    && let Some(formatted) =
                                        format_excel_serial(serial, kind, use_date_1904)
                                {
                                    formatted
                                } else {
                                    v_buf.clone()
                                }
                            }
                        };

                        if let Some(fill) = cell_style
                            .and_then(|idx| cell_styles.get(&idx))
                            .and_then(|s| s.fill)
                        {
                            fills.insert((row, col), fill);
                        }

                        let formula = if has_formula && !f_buf.trim().is_empty() {
                            Some(sanitize_single_line(f_buf.trim()))
                        } else if has_formula {
                            Some(String::new())
                        } else {
                            None
                        };

                        if !value.is_empty() || formula.is_some() {
                            cells.insert(
                                (row, col),
                                Cell {
                                    col,
                                    row,
                                    reference: cell_ref.clone(),
                                    value: sanitize_single_line(&value),
                                    formula,
                                },
                            );
                        }
                    }
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }

    merges.sort_unstable_by_key(|m| (m.start_row, m.start_col));
    // Expand sheet bounds only for reasonable layout merges; guard against full-sheet merges
    // like A1:XFD1048576 inflating snapshots and End navigation.
    let base_max_row = max_row.max(1);
    let base_max_col = max_col.max(1);
    for m in &merges {
        let row_span = m.end_row.saturating_sub(m.start_row);
        let col_span = m.end_col.saturating_sub(m.start_col);
        if row_span <= 100
            && col_span <= 50
            && m.end_row <= base_max_row.saturating_add(500)
            && m.end_col <= base_max_col.saturating_add(100)
        {
            max_row = max_row.max(m.end_row);
            max_col = max_col.max(m.end_col);
        }
    }

    Ok(Sheet {
        name: name.to_string(),
        cells,
        merges,
        fills,
        max_row,
        max_col,
    })
}

pub fn parse_merge_ref(reference: &str) -> Option<MergeRange> {
    let (start_s, end_s) = reference.split_once(':')?;
    let start_clean = start_s.trim().replace('$', "");
    let end_clean = end_s.trim().replace('$', "");
    let (r1, c1) = parse_cell_ref(&start_clean)?;
    let (r2, c2) = parse_cell_ref(&end_clean)?;
    let start_row = r1.min(r2);
    let end_row = r1.max(r2);
    let start_col = c1.min(c2);
    let end_col = c1.max(c2);
    if start_row == end_row && start_col == end_col {
        return None;
    }
    Some(MergeRange {
        start_row,
        start_col,
        end_row,
        end_col,
    })
}

fn sanitize_single_line(s: &str) -> String {
    s.replace(['\r', '\n', '\t'], " ")
}

pub fn parse_cell_ref(reference: &str) -> Option<(u32, u32)> {
    let mut col = 0u32;
    let mut row_start = 0usize;
    for (idx, b) in reference.bytes().enumerate() {
        if b.is_ascii_alphabetic() {
            col = col
                .checked_mul(26)?
                .checked_add(u32::from(b.to_ascii_uppercase() - b'A') + 1)?;
            row_start = idx + 1;
        } else {
            break;
        }
    }
    if col == 0 || row_start >= reference.len() {
        return None;
    }
    let row = reference[row_start..].parse::<u32>().ok()?;
    if row == 0 {
        return None;
    }
    Some((row, col))
}

pub fn col_to_letters(mut col: u32) -> String {
    let mut out = String::new();
    while col > 0 {
        let rem = ((col - 1) % 26) as u8;
        out.insert(0, (b'A' + rem) as char);
        col = (col - 1) / 26;
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn col_conversion_roundtrip() {
        assert_eq!(col_to_letters(1), "A");
        assert_eq!(col_to_letters(26), "Z");
        assert_eq!(col_to_letters(27), "AA");
        assert_eq!(parse_cell_ref("AA12"), Some((12, 27)));
        assert_eq!(parse_cell_ref("b2"), Some((2, 2)));
    }

    #[test]
    fn excel_date_formatting() {
        // 1900 date system (including pre-March 1900 and fictitious 1900-02-29)
        assert_eq!(
            format_excel_serial_date(1.0, false).as_deref(),
            Some("1900-01-01")
        );
        assert_eq!(
            format_excel_serial_date(59.0, false).as_deref(),
            Some("1900-02-28")
        );
        assert_eq!(
            format_excel_serial_date(60.0, false).as_deref(),
            Some("1900-02-29")
        );
        assert_eq!(
            format_excel_serial_date(61.0, false).as_deref(),
            Some("1900-03-01")
        );
        assert_eq!(
            format_excel_serial_date(45365.0, false).as_deref(),
            Some("2024-03-14")
        );
        // 1904 date system (shifted by 1,462 days)
        assert_eq!(
            format_excel_serial_date(0.0, true).as_deref(),
            Some("1904-01-01")
        );
        assert_eq!(
            format_excel_serial_date(43903.0, true).as_deref(),
            Some("2024-03-14")
        );
        // Midnight rollover when rounding fractional seconds reaches 86,400
        assert_eq!(
            format_excel_serial_date(45365.999999, false).as_deref(),
            Some("2024-03-15 00:00:00")
        );
        assert_eq!(
            format_excel_serial_date(59.999999, false).as_deref(),
            Some("1900-02-29 00:00:00")
        );
        assert_eq!(
            format_excel_serial_date(60.999999, false).as_deref(),
            Some("1900-03-01 00:00:00")
        );
        // Time-only formatting (including 1900-system serials < 1.0)
        assert_eq!(
            format_excel_serial(0.5, NumFmtKind::Time, false).as_deref(),
            Some("12:00:00")
        );
        assert_eq!(
            format_excel_serial(0.0, NumFmtKind::Time, false).as_deref(),
            Some("00:00:00")
        );
        assert_eq!(
            format_excel_serial(0.75, NumFmtKind::Time, false).as_deref(),
            Some("18:00:00")
        );
        // Elapsed duration formatting ([h]:mm:ss) does not wrap modulo 24h
        assert_eq!(
            format_excel_serial(1.5, NumFmtKind::Duration, false).as_deref(),
            Some("36:00:00")
        );
        assert_eq!(
            format_excel_serial(0.5, NumFmtKind::Duration, false).as_deref(),
            Some("12:00:00")
        );
    }

    #[test]
    fn num_fmt_classification() {
        let mut custom = HashMap::new();
        custom.insert(164, "yyyy-mm-dd".to_string());
        custom.insert(165, "hh:mm:ss".to_string());
        custom.insert(166, "yyyy-mm-dd hh:mm".to_string());
        custom.insert(167, "[h]:mm:ss".to_string());
        assert_eq!(classify_num_fmt(14, &custom), Some(NumFmtKind::Date));
        assert_eq!(classify_num_fmt(27, &custom), Some(NumFmtKind::Date));
        assert_eq!(classify_num_fmt(32, &custom), Some(NumFmtKind::Time));
        assert_eq!(classify_num_fmt(34, &custom), Some(NumFmtKind::DateOrTime));
        assert_eq!(classify_num_fmt(35, &custom), Some(NumFmtKind::DateOrTime));
        assert_eq!(classify_num_fmt(55, &custom), Some(NumFmtKind::DateOrTime));
        assert_eq!(classify_num_fmt(56, &custom), Some(NumFmtKind::DateOrTime));
        assert_eq!(classify_num_fmt(57, &custom), Some(NumFmtKind::Date));
        assert_eq!(
            format_excel_serial(0.5, NumFmtKind::DateOrTime, false).as_deref(),
            Some("12:00:00")
        );
        assert_eq!(
            format_excel_serial(45365.0, NumFmtKind::DateOrTime, false).as_deref(),
            Some("2024-03-14")
        );
        assert_eq!(
            format_excel_serial(45365.5, NumFmtKind::DateOrTime, false).as_deref(),
            Some("2024-03-14 12:00:00")
        );
        assert_eq!(
            format_excel_serial(0.5, NumFmtKind::Time, false).as_deref(),
            Some("12:00:00")
        );
        assert_eq!(
            format_excel_serial(45365.5, NumFmtKind::Time, false).as_deref(),
            Some("12:00:00")
        );
        assert_eq!(classify_num_fmt(20, &custom), Some(NumFmtKind::Time));
        assert_eq!(classify_num_fmt(46, &custom), Some(NumFmtKind::Duration));
        assert_eq!(classify_num_fmt(22, &custom), Some(NumFmtKind::DateTime));
        assert_eq!(classify_num_fmt(164, &custom), Some(NumFmtKind::Date));
        assert_eq!(classify_num_fmt(165, &custom), Some(NumFmtKind::Time));
        assert_eq!(classify_num_fmt(166, &custom), Some(NumFmtKind::DateTime));
        assert_eq!(classify_num_fmt(167, &custom), Some(NumFmtKind::Duration));
        assert_eq!(classify_num_fmt(0, &custom), None);
    }

    #[test]
    fn parses_real_multisheet_xlsx_fixture() {
        use std::io::Write;
        use zip::ZipWriter;
        use zip::write::SimpleFileOptions;

        let mut buf = Vec::new();
        {
            let mut zip = ZipWriter::new(Cursor::new(&mut buf));
            let opts = SimpleFileOptions::default();

            let entries = [
                (
                    "xl/workbook.xml",
                    r#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr date1904="1"/>
  <sheets>
    <sheet name="Users" sheetId="1" r:id="rId1"/>
    <sheet name="Summary" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"#,
                ),
                (
                    "xl/_rels/workbook.xml.rels",
                    r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="../xl/worksheets/sheet2.xml"/>
</Relationships>"#,
                ),
                (
                    "xl/sharedStrings.xml",
                    r#"<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1" uniqueCount="1">
  <si><t>Alice</t><rPh sb="0" eb="1"><t>ignored</t></rPh></si>
</sst>"#,
                ),
                (
                    "xl/styles.xml",
                    r#"<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="[h]:mm:ss"/>
  </numFmts>
  <cellXfs count="4">
    <xf numFmtId="0"/>
    <xf numFmtId="14"/>
    <xf numFmtId="20"/>
    <xf numFmtId="164"/>
  </cellXfs>
</styleSheet>"#,
                ),
                (
                    "xl/worksheets/sheet1.xml",
                    r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1" s="1"><v>0</v></c>
      <c r="C1" s="2"><v>0.5</v></c>
      <c r="D1" s="3"><v>1.5</v></c>
    </row>
  </sheetData>
</worksheet>"#,
                ),
                (
                    "xl/worksheets/sheet2.xml",
                    r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>Total</t></is></c>
      <c r="B1"><f>COUNTA(Users!A1:A1)</f><v>1</v></c>
    </row>
  </sheetData>
</worksheet>"#,
                ),
            ];

            for (name, body) in entries {
                zip.start_file(name, opts).unwrap();
                zip.write_all(body.as_bytes()).unwrap();
            }
            zip.finish().unwrap();
        }

        let wb = parse_workbook_bytes(&buf).unwrap();
        assert_eq!(wb.sheets.len(), 2);

        let users = &wb.sheets[0];
        assert_eq!(users.name, "Users");
        assert_eq!(users.cell(1, 1).unwrap().value, "Alice");
        assert_eq!(users.cell(1, 2).unwrap().value, "1904-01-01");
        assert_eq!(users.cell(1, 3).unwrap().value, "12:00:00");
        assert_eq!(users.cell(1, 4).unwrap().value, "36:00:00");

        let summary = &wb.sheets[1];
        assert_eq!(summary.name, "Summary");
        assert_eq!(summary.cell(1, 1).unwrap().value, "Total");
        assert_eq!(summary.cell(1, 2).unwrap().value, "1");
        assert_eq!(
            summary.cell(1, 2).unwrap().formula.as_deref(),
            Some("COUNTA(Users!A1:A1)")
        );
    }

    #[test]
    fn infers_missing_cell_refs_and_skips_inline_rph() {
        let xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c t="inlineStr"><is><t>漢字</t><rPh sb="0" eb="2"><t>かんじ</t></rPh></is></c>
      <c><v>42</v></c>
    </row>
  </sheetData>
</worksheet>"#;
        let sheet = parse_worksheet("Data", xml, &[], &HashMap::new(), false).unwrap();
        assert_eq!(sheet.cell(1, 1).unwrap().reference, "A1");
        assert_eq!(sheet.cell(1, 1).unwrap().value, "漢字");
        assert_eq!(sheet.cell(1, 2).unwrap().reference, "B1");
        assert_eq!(sheet.cell(1, 2).unwrap().value, "42");
    }

    #[test]
    fn rejects_zip_entry_exceeding_size_cap() {
        use std::io::Write;
        use zip::ZipWriter;
        use zip::write::SimpleFileOptions;

        let mut buf = Vec::new();
        {
            let mut zip = ZipWriter::new(Cursor::new(&mut buf));
            zip.start_file("xl/test.xml", SimpleFileOptions::default())
                .unwrap();
            zip.write_all(&vec![b'a'; 256]).unwrap();
            zip.finish().unwrap();
        }

        let mut archive = ZipArchive::new(Cursor::new(buf.as_slice())).unwrap();
        let mut total = 0u64;
        let err = read_zip_text_limited(&mut archive, "xl/test.xml", &mut total, 64, 128)
            .unwrap_err();
        assert!(err.to_string().contains("exceeds decompressed size limit"));
    }

    #[test]
    fn workbook_meta_detects_date1904() {
        let xml = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr date1904="1"/><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"#;
        let (sheets, is_1904) = parse_workbook_meta(xml).unwrap();
        assert!(is_1904);
        assert_eq!(sheets, vec![("Data".to_string(), "rId1".to_string())]);
    }

    #[test]
    fn parses_merge_cells_and_solid_fill_rgb() {
        let theme_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F4E78"/></a:dk2>
      <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
      <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
    </a:clrScheme>
  </a:themeElements>
</a:theme>"#;
        let theme = parse_theme_colors(theme_xml).unwrap();

        let styles_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fills count="5">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFFFFF"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF87CEEB"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor theme="4" tint="0.5"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor indexed="44"/></patternFill></fill>
  </fills>
  <cellXfs count="6">
    <xf numFmtId="0" fillId="0"/>
    <xf numFmtId="0" fillId="1"/>
    <xf numFmtId="0" fillId="2"/>
    <xf numFmtId="0" fillId="2" applyFill="0"/>
    <xf numFmtId="0" fillId="3"/>
    <xf numFmtId="0" fillId="4"/>
  </cellXfs>
</styleSheet>"#;
        let styles = parse_cell_styles(styles_xml, &theme).unwrap();
        assert!(!styles.contains_key(&0));
        assert!(!styles.contains_key(&1)); // pure white ignored
        assert_eq!(styles.get(&2).unwrap().fill, Some((135, 206, 235)));
        assert!(!styles.contains_key(&3)); // applyFill="0" respected
        assert_eq!(styles.get(&4).unwrap().fill, Some(apply_tint((68, 114, 196), 0.5))); // theme="4" + tint
        assert_eq!(styles.get(&5).unwrap().fill, Some((153, 204, 255))); // indexed="44"

        let sheet_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" s="2" t="inlineStr"><is><t>Banner</t></is></c>
    </row>
    <row r="5">
      <c r="A5" s="4"/>
      <c r="B5" s="5"></c>
    </row>
  </sheetData>
  <mergeCells count="3">
    <mergeCell ref="$A$1:$L$3"/>
    <mergeCell ref="A5:C5"/>
    <mergeCell ref="A1:XFD1048576"/>
  </mergeCells>
</worksheet>"#;
        let sheet = parse_worksheet("Users", sheet_xml, &[], &styles, false).unwrap();
        assert_eq!(sheet.merges.len(), 3);
        assert_eq!(
            sheet.merge_at(2, 6),
            Some(MergeRange {
                start_row: 1,
                start_col: 1,
                end_row: 3,
                end_col: 12,
            })
        );
        // Empty filled anchors retain fill without polluting `cells`.
        assert!(sheet.cell(5, 1).is_none());
        assert!(sheet.cell(5, 2).is_none());
        assert!(sheet.fill_at(5, 1).is_some());
        assert_eq!(sheet.fill_at(5, 2), Some((153, 204, 255)));
        // Pathological full-sheet merge must not inflate sheet bounds.
        assert_eq!(sheet.max_row, 5);
        assert_eq!(sheet.max_col, 12);
        assert_eq!(sheet.fill_at(1, 1), Some((135, 206, 235)));
    }

    #[test]
    fn applies_theme_tint_in_hsl_space() {
        // #C00000 (192, 0, 0) with tint=0.5:
        //   HSL luminance tint -> (255, 96, 96)  (preserves full saturation)
        //   RGB channel tint   -> (224, 128, 128) (wrong)
        assert_eq!(apply_tint((192, 0, 0), 0.5), (255, 96, 96));
        assert_eq!(apply_tint((192, 0, 0), -0.5), (96, 0, 0));
        assert_eq!(apply_tint((68, 114, 196), 0.0), (68, 114, 196));
        assert_eq!(apply_tint((68, 114, 196), 1.0), (255, 255, 255));
        assert_eq!(apply_tint((68, 114, 196), -1.0), (0, 0, 0));
        assert_eq!(apply_tint((128, 128, 128), 0.5), (192, 192, 192));
    }

    #[test]
    fn sanitizes_multiline_formulas_and_ignores_dxf_num_fmts() {
        let styles_xml = r#"<?xml version="1.0" encoding="UTF-8"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="0.00"/>
  </numFmts>
  <dxfs count="1">
    <dxf>
      <numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>
    </dxf>
  </dxfs>
  <cellXfs count="1">
    <xf numFmtId="164"/>
  </cellXfs>
</styleSheet>"#;
        let styles = parse_cell_styles(styles_xml, &[None; 12]).unwrap();
        // `<dxf><numFmt>` must not overwrite the `<numFmts>` entry (164 stays numeric, not date).
        assert!(!styles.contains_key(&0));

        let sheet_xml = "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">\
<sheetData><row r=\"1\"><c r=\"A1\"><f>LET(\n\tx, 1,\n\tx + 2\n)</f><v>3</v></c></row></sheetData>\
</worksheet>";
        let sheet = parse_worksheet("Data", sheet_xml, &[], &styles, false).unwrap();
        assert_eq!(
            sheet.cell(1, 1).unwrap().formula.as_deref(),
            Some("LET(  x, 1,  x + 2 )")
        );
    }

    #[test]
    fn zip_target_path_normalization() {
        assert_eq!(
            normalize_zip_path("xl", "worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
        assert_eq!(
            normalize_zip_path("xl", "./worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
        assert_eq!(
            normalize_zip_path("xl", "../xl/worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
        assert_eq!(
            normalize_zip_path("xl", "../worksheets/sheet1.xml"),
            "worksheets/sheet1.xml"
        );
        assert_eq!(
            normalize_zip_path("xl", "/xl/worksheets/sheet1.xml"),
            "xl/worksheets/sheet1.xml"
        );
    }
}
