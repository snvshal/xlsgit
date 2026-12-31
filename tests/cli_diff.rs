use std::fs;
use std::io::Write;
use std::path::PathBuf;
use std::process::Command;
use std::time::{SystemTime, UNIX_EPOCH};
use zip::ZipWriter;
use zip::write::SimpleFileOptions;

fn write_mini_xlsx(path: &PathBuf, cell_val: &str) {
    let mut buf = Vec::new();
    {
        let mut zip = ZipWriter::new(std::io::Cursor::new(&mut buf));
        let opts = SimpleFileOptions::default();
        let entries = [
            (
                "xl/workbook.xml",
                r#"<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#
                    .to_string(),
            ),
            (
                "xl/_rels/workbook.xml.rels",
                r#"<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#
                    .to_string(),
            ),
            (
                "xl/worksheets/sheet1.xml",
                format!(
                    r#"<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{cell_val}</t></is></c></row></sheetData>
</worksheet>"#
                ),
            ),
        ];
        for (name, body) in entries {
            zip.start_file(name, opts).unwrap();
            zip.write_all(body.as_bytes()).unwrap();
        }
        zip.finish().unwrap();
    }
    fs::write(path, buf).unwrap();
}

#[test]
fn diff_cli_exit_codes_match_diff_convention() {
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap()
        .as_nanos();
    let dir = std::env::temp_dir().join(format!("xlsgit_cli_test_{}_{nanos}", std::process::id()));
    fs::create_dir_all(&dir).unwrap();

    let f1 = dir.join("a.xlsx");
    let f2 = dir.join("b.xlsx");
    let f3 = dir.join("c.xlsx");
    write_mini_xlsx(&f1, "hello");
    write_mini_xlsx(&f2, "hello");
    write_mini_xlsx(&f3, "world");

    let bin = env!("CARGO_BIN_EXE_xlsgit");

    let same = Command::new(bin)
        .args(["diff", "--no-color"])
        .arg(&f1)
        .arg(&f2)
        .output()
        .unwrap();
    assert_eq!(same.status.code(), Some(0));

    let changed = Command::new(bin)
        .args(["diff", "--no-color"])
        .arg(&f1)
        .arg(&f3)
        .output()
        .unwrap();
    assert_eq!(changed.status.code(), Some(1));

    let _ = fs::remove_dir_all(&dir);
}
