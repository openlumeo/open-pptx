//! set_chart_data: chart caches and the embedded workbook kept in agreement,
//! isolation of shared chart parts and workbooks, refusals; the chart reads.

mod common;
use common::*;
use lumeo_core::{Package, Session};
use serde_json::{json, Value};
use std::io::{Cursor, Write};

const CHART_DECK: &str = "pptx--chart-data-update-with-isolation--eval_fixture_03_objects.pptx";
const CT_CHART: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const CT_XLSX: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const SML: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const OREL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

/// A cell of the generated sheet: (ref, shared string index or number, style).
enum Cell {
    S(usize),
    N(f64),
    F(&'static str, f64),
}

fn sheet_xml(cells: &[(&str, Cell)]) -> String {
    let mut rows: std::collections::BTreeMap<u32, String> = Default::default();
    for (r, c) in cells {
        let row: u32 = r
            .trim_start_matches(|ch: char| ch.is_ascii_alphabetic())
            .parse()
            .unwrap();
        let x = match c {
            Cell::S(i) => format!(r#"<c r="{r}" s="1" t="s"><v>{i}</v></c>"#),
            Cell::N(v) => format!(r#"<c r="{r}" s="2"><v>{v}</v></c>"#),
            Cell::F(f, v) => format!(r#"<c r="{r}" s="2"><f>{f}</f><v>{v}</v></c>"#),
        };
        rows.entry(row).or_default().push_str(&x);
    }
    let data: String = rows
        .iter()
        .map(|(r, cs)| format!(r#"<row r="{r}">{cs}</row>"#))
        .collect();
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{SML}" xmlns:r="{OREL}"><dimension ref="A1:B3"/><sheetData>{data}</sheetData><tableParts count="0"/></worksheet>"#
    )
}

/// A minimal .xlsx: one sheet, shared strings, and optionally a table.
fn xlsx(strings: &[&str], cells: &[(&str, Cell)], table: Option<&str>) -> Vec<u8> {
    let mut files: Vec<(String, String)> = vec![];
    let mut ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>"#.to_string();
    if table.is_some() {
        ct.push_str(r#"<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>"#);
    }
    ct.push_str("</Types>");
    files.push(("[Content_Types].xml".into(), ct));
    files.push((
        "_rels/.rels".into(),
        format!(r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{OREL}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#),
    ));
    files.push((
        "xl/workbook.xml".into(),
        format!(r#"<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="{SML}" xmlns:r="{OREL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#),
    ));
    files.push((
        "xl/_rels/workbook.xml.rels".into(),
        format!(r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{OREL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{OREL}/sharedStrings" Target="sharedStrings.xml"/></Relationships>"#),
    ));
    let mut sheet = sheet_xml(cells);
    if let Some(t) = table {
        sheet = sheet.replace(
            r#"<tableParts count="0"/>"#,
            r#"<tableParts count="1"><tablePart r:id="rId1"/></tableParts>"#,
        );
        files.push((
            "xl/worksheets/_rels/sheet1.xml.rels".into(),
            format!(r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{OREL}/table" Target="../tables/table1.xml"/></Relationships>"#),
        ));
        files.push(("xl/tables/table1.xml".into(), t.to_string()));
    } else {
        sheet = sheet.replace(r#"<tableParts count="0"/>"#, "");
    }
    files.push(("xl/worksheets/sheet1.xml".into(), sheet));
    let si: String = strings
        .iter()
        .map(|s| format!("<si><t>{s}</t></si>"))
        .collect();
    files.push((
        "xl/sharedStrings.xml".into(),
        format!(
            r#"<?xml version="1.0" encoding="UTF-8"?><sst xmlns="{SML}" count="{n}" uniqueCount="{n}">{si}</sst>"#,
            n = strings.len()
        ),
    ));
    let mut w = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let opts = zip::write::SimpleFileOptions::default();
    for (n, b) in files {
        w.start_file(n.as_str(), opts).unwrap();
        w.write_all(b.as_bytes()).unwrap();
    }
    w.finish().unwrap().into_inner()
}

/// PowerPoint's layout: B1 the series name, A2.. the categories, B2.. the values.
fn one_series_book(table: bool) -> Vec<u8> {
    let t = r#"<?xml version="1.0" encoding="UTF-8"?><table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Table1" displayName="Table1" ref="A1:B3" totalsRowShown="0"><tableColumns count="2"><tableColumn id="1" name=" "/><tableColumn id="2" name="Ferries"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>"#;
    xlsx(
        &["Ferries", "Spring", "Summer"],
        &[
            ("B1", Cell::S(0)),
            ("A2", Cell::S(1)),
            ("B2", Cell::N(14.0)),
            ("A3", Cell::S(2)),
            ("B3", Cell::N(22.0)),
        ],
        table.then_some(t),
    )
}

const SER: &str = r#"<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Ferries</c:v></c:pt></c:strCache></c:strRef></c:tx><c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/><c:dPt><c:idx val="1"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></c:spPr></c:dPt><c:cat><c:strRef><c:f>Sheet1!$A$2:$A$3</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>Spring</c:v></c:pt><c:pt idx="1"><c:v>Summer</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f><c:numCache><c:formatCode>#,##0</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>14</c:v></c:pt><c:pt idx="1"><c:v>22</c:v></c:pt></c:numCache></c:numRef></c:val><c:extLst><c:ext uri="{C3380CC4-5D6E-409C-BE32-E72D297353CC}"><c16:uniqueId xmlns:c16="http://schemas.microsoft.com/office/drawing/2014/chart" val="{00000000-0001-0000-0000-000000000000}"/></c:ext></c:extLst></c:ser>"#;

fn chart_xml(kind: &str, series: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:plotArea><c:layout/><c:{kind}><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>{series}<c:gapWidth val="150"/><c:axId val="1"/><c:axId val="2"/></c:{kind}><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea><c:plotVisOnly val="1"/></c:chart><c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>"#
    )
}

/// One slide with one chart (shape 5) whose workbook is `book`.
fn chart_deck(chart: &str, book: Option<Vec<u8>>) -> Vec<u8> {
    let mut d = deck().slide_with(
        &format!(
            "{}{}",
            sp(2, "Title 1", &para("Harbor volumes")),
            chart_frame(5, "Volumes", "rId4")
        ),
        &[("rId4", "chart", "../charts/chart1.xml")],
    );
    match book {
        Some(b) => {
            d = d
                .part(
                    "ppt/charts/chart1.xml",
                    CT_CHART,
                    chart.as_bytes(),
                    &[(
                        "rId1",
                        "package",
                        "../embeddings/Microsoft_Excel_Worksheet1.xlsx",
                    )],
                )
                .part(
                    "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx",
                    CT_XLSX,
                    &b,
                    &[],
                );
        }
        None => {
            let no_ext = chart.replace(
                r#"<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>"#,
                "",
            );
            d = d.part("ppt/charts/chart1.xml", CT_CHART, no_ext.as_bytes(), &[]);
        }
    }
    d.build()
}

/// Every cell of Sheet1 of an embedded workbook, as text.
fn book_cells(s: &Session, part: &str) -> std::collections::BTreeMap<String, String> {
    let bytes = s.engine().package().part(part).unwrap();
    let pkg = Package::open_bytes(bytes.as_ref().clone()).unwrap();
    let sst = pkg.part_str("xl/sharedStrings.xml").unwrap_or_default();
    let strings: Vec<String> = sst
        .split("<si>")
        .skip(1)
        .map(|x| {
            let a = x.find("<t>").or_else(|| x.find("<t ")).unwrap();
            let a = a + x[a..].find('>').unwrap() + 1;
            let b = x.find("</t>").unwrap();
            x[a..b].to_string()
        })
        .collect();
    let sheet = pkg.part_str("xl/worksheets/sheet1.xml").unwrap();
    let mut out = std::collections::BTreeMap::new();
    for c in sheet.split("<c ").skip(1) {
        let r = c
            .split("r=\"")
            .nth(1)
            .unwrap()
            .split('"')
            .next()
            .unwrap()
            .to_string();
        let head = &c[..c.find('>').unwrap()];
        let v = c
            .split("<v>")
            .nth(1)
            .map(|x| x.split("</v>").next().unwrap().to_string())
            .filter(|_| !head.ends_with('/'));
        let Some(v) = v else { continue };
        let text = if head.contains(r#"t="s""#) {
            strings[v.parse::<usize>().unwrap()].clone()
        } else {
            v
        };
        out.insert(r, text);
    }
    out
}

fn check(s: &Session, name: &str) -> Value {
    let v = s.verify().unwrap();
    let j = serde_json::to_value(&v).unwrap();
    j["checks"]
        .as_array()
        .unwrap()
        .iter()
        .find(|c| c["name"] == name)
        .cloned()
        .unwrap_or(Value::Null)
}

#[test]
fn the_paper_charts_get_their_data_and_nothing_else_changes() {
    let mut s = open_corpus(CHART_DECK);
    let before = s.engine().to_bytes().unwrap();
    let ops: Vec<Value> = [
        ("s4", "Current forecast", 10, 20),
        ("s4", "North forecast", 11, 21),
        ("s5", "South forecast", 12, 22),
        ("s5", "Historical forecast", 3, 6),
    ]
    .iter()
    .map(|(sl, name, a, b)| {
        json!({"op": "set_chart_data", "target": {"slide": sl, "shape": name},
               "categories": ["Inland", "Coast"], "series": [{"name": "Next year", "values": [a, b]}]})
    })
    .collect();
    let r = commit(&mut s, json!(ops));
    assert_eq!(r.items.iter().filter(|i| i.what == "chart_data").count(), 4);
    let after = s.engine().to_bytes().unwrap();
    let mut changed = changed_parts(&before, &after);
    changed.sort();
    assert_eq!(
        changed,
        [
            "ppt/embeddings/independent-category.xlsx",
            "ppt/embeddings/shared-frame-a.xlsx",
            "ppt/embeddings/shared-workbook-a.xlsx",
            "ppt/slides/charts/chart1.xml",
            "ppt/slides/charts/chart2.xml",
            "ppt/slides/charts/chart4.xml",
            "ppt/slides/charts/chart6.xml",
        ]
    );
    let read = s.engine().read("s4/shape:8", 0, 0).unwrap();
    assert_eq!(read["series"][0]["values"], json!([10, 20]));
    assert_eq!(read["series"][0]["from"]["values"], "Sheet1!$B$2:$B$3");
    let cells = book_cells(&s, "ppt/embeddings/independent-category.xlsx");
    assert_eq!(cells["B1"], "Next year");
    assert_eq!(cells["A3"], "Coast");
    assert_eq!(cells["B3"], "20");
    assert!(
        !cells.contains_key("A4"),
        "the old fourth category is cleared"
    );
    // the chart without a workbook keeps its data in the chart
    let hist = s.engine().read("s5/shape:10", 0, 0).unwrap();
    assert_eq!(hist["workbook"], Value::Null);
    assert_eq!(hist["series"][0]["from"]["values"], "stored in the chart");
    assert_eq!(check(&s, "pptx.chart_caches")["status"], "pass");
    assert!(
        r.warnings
            .iter()
            .any(|w| w.contains("were left as they were")),
        "{:?}",
        r.warnings
    );
    reopen(&s);
}

#[test]
fn more_series_and_categories_grow_the_workbook_block_and_its_table() {
    let mut s = session(chart_deck(
        &chart_xml("barChart", SER),
        Some(one_series_book(true)),
    ));
    let r = commit(
        &mut s,
        json!({"op": "set_chart_data", "target": "s1/shape:5", "categories": ["Spring", "Summer", "Autumn"],
               "series": [{"name": "Ferries", "values": [14, 22, 9]}, {"name": "Barges", "values": [6, 8.5, null]}]}),
    );
    let cells = book_cells(&s, "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx");
    assert_eq!(cells["C1"], "Barges");
    assert_eq!(cells["A4"], "Autumn");
    assert_eq!(cells["B4"], "9");
    assert_eq!(cells["C3"], "8.5");
    assert!(!cells.contains_key("C4"), "a gap is an empty cell");
    let pkg = Package::open_bytes(
        s.engine()
            .package()
            .part("ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx")
            .unwrap()
            .as_ref()
            .clone(),
    )
    .unwrap();
    let table = pkg.part_str("xl/tables/table1.xml").unwrap();
    assert!(table.contains(r#"ref="A1:C4""#), "{table}");
    assert!(
        table.contains(r#"<tableColumns count="3">"#) && table.contains(r#"name="Barges""#),
        "{table}"
    );
    let sheet = pkg.part_str("xl/worksheets/sheet1.xml").unwrap();
    assert!(sheet.contains(r#"<dimension ref="A1:C4"/>"#), "{sheet}");
    assert!(
        sheet.contains(r#"<c r="C2" s="2">"#),
        "new values take the style of the series before: {sheet}"
    );
    let chart = part_text(&s, "ppt/charts/chart1.xml");
    assert!(
        chart.contains("<c:f>Sheet1!$C$1</c:f>") && chart.contains("<c:f>Sheet1!$C$2:$C$4</c:f>"),
        "{chart}"
    );
    assert!(chart.contains("<c:f>Sheet1!$A$2:$A$4</c:f>"));
    assert!(
        chart.contains(r#"<c:idx val="1"/><c:order val="1"/>"#),
        "{chart}"
    );
    assert!(
        chart.contains(r#"<a:schemeClr val="accent2"/>"#),
        "the new series takes the next accent"
    );
    assert_eq!(
        chart.matches("c16:uniqueId").count(),
        1,
        "the copy has no extension ids"
    );
    assert_eq!(
        chart.matches("<c:dPt>").count(),
        1,
        "the copy has no point formatting"
    );
    assert!(chart.contains("<c:formatCode>#,##0</c:formatCode>"));
    assert!(r.items.iter().any(|i| i.what == "series_added"));
    assert!(r.items.iter().any(|i| i.what == "table_resized"));
    let read = s.engine().read("s1/shape:5", 0, 0).unwrap();
    assert_eq!(read["series"][1]["values"], json!([6, 8.5, null]));
    assert_eq!(check(&s, "pptx.chart_caches")["status"], "pass");
    reopen(&s);
}

#[test]
fn fewer_series_and_categories_clear_the_old_cells_and_point_formatting() {
    let two = SER.to_string()
        + &SER
            .replace(
                r#"<c:idx val="0"/><c:order val="0"/>"#,
                r#"<c:idx val="1"/><c:order val="1"/>"#,
            )
            .replace("$B$", "$C$")
            .replace(">Ferries<", ">Barges<");
    let book = xlsx(
        &["Ferries", "Spring", "Summer", "Barges"],
        &[
            ("B1", Cell::S(0)),
            ("C1", Cell::S(3)),
            ("A2", Cell::S(1)),
            ("B2", Cell::N(14.0)),
            ("C2", Cell::N(3.0)),
            ("A3", Cell::S(2)),
            ("B3", Cell::N(22.0)),
            ("C3", Cell::N(4.0)),
        ],
        None,
    );
    let mut s = session(chart_deck(&chart_xml("barChart", &two), Some(book)));
    let r = commit(
        &mut s,
        json!({"op": "set_chart_data", "target": {"slide": "s1", "shape": "Volumes"}, "categories": ["Winter"],
               "series": [{"name": "Ferries", "values": [5]}]}),
    );
    let cells = book_cells(&s, "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx");
    assert_eq!(cells.get("A2").map(String::as_str), Some("Winter"));
    for gone in ["A3", "B3", "C1", "C2", "C3"] {
        assert!(!cells.contains_key(gone), "{gone} is cleared: {cells:?}");
    }
    let chart = part_text(&s, "ppt/charts/chart1.xml");
    assert_eq!(chart.matches("<c:ser>").count(), 1);
    assert!(
        !chart.contains("<c:dPt>"),
        "point 2's formatting went with point 2"
    );
    assert!(r.items.iter().any(|i| i.what == "series_removed"));
    assert!(r.items.iter().any(|i| i.what == "workbook_cells_cleared"));
    assert_eq!(check(&s, "pptx.chart_caches")["status"], "pass");
    reopen(&s);
}

#[test]
fn a_chart_two_frames_show_is_copied_for_the_one_edited() {
    let chart = chart_xml("barChart", SER);
    let bytes = deck()
        .slide_with(
            &chart_frame(5, "Volumes", "rId4"),
            &[("rId4", "chart", "../charts/chart1.xml")],
        )
        .slide_with(
            &chart_frame(6, "Volumes again", "rId4"),
            &[("rId4", "chart", "../charts/chart1.xml")],
        )
        .part(
            "ppt/charts/chart1.xml",
            CT_CHART,
            chart.as_bytes(),
            &[(
                "rId1",
                "package",
                "../embeddings/Microsoft_Excel_Worksheet1.xlsx",
            )],
        )
        .part(
            "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx",
            CT_XLSX,
            &one_series_book(false),
            &[],
        )
        .build();
    let mut s = session(bytes.clone());
    let r = commit(
        &mut s,
        json!({"op": "set_chart_data", "target": "s2/shape:6", "categories": ["Spring", "Summer"],
               "series": [{"name": "Ferries", "values": [1, 2]}]}),
    );
    assert!(
        r.items.iter().any(|i| i.what == "chart_unshared"),
        "{:?}",
        r.items
    );
    let first = s.engine().read("s1/shape:5", 0, 0).unwrap();
    let second = s.engine().read("s2/shape:6", 0, 0).unwrap();
    assert_eq!(
        first["series"][0]["values"],
        json!([14, 22]),
        "the other frame keeps its data"
    );
    assert_eq!(second["series"][0]["values"], json!([1, 2]));
    assert_ne!(first["chart_part"], second["chart_part"]);
    assert_ne!(
        first["workbook"], second["workbook"],
        "the copy has its own workbook"
    );
    let after = s.engine().to_bytes().unwrap();
    let changed = changed_parts(&bytes, &after);
    assert!(
        !changed.contains(&"ppt/charts/chart1.xml".to_string()),
        "{changed:?}"
    );
    assert!(
        !changed.contains(&"ppt/slides/slide1.xml".to_string()),
        "{changed:?}"
    );
    assert_eq!(check(&s, "pptx.chart_caches")["status"], "pass");
    reopen(&s);
}

#[test]
fn a_workbook_two_charts_share_is_copied_for_the_one_edited() {
    let chart = chart_xml("barChart", SER);
    let rels = [(
        "rId1",
        "package",
        "../embeddings/Microsoft_Excel_Worksheet1.xlsx",
    )];
    let bytes = deck()
        .slide_with(
            &format!(
                "{}{}",
                chart_frame(5, "Volumes", "rId4"),
                chart_frame(6, "Volumes copy", "rId5")
            ),
            &[
                ("rId4", "chart", "../charts/chart1.xml"),
                ("rId5", "chart", "../charts/chart2.xml"),
            ],
        )
        .part("ppt/charts/chart1.xml", CT_CHART, chart.as_bytes(), &rels)
        .part("ppt/charts/chart2.xml", CT_CHART, chart.as_bytes(), &rels)
        .part(
            "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx",
            CT_XLSX,
            &one_series_book(false),
            &[],
        )
        .build();
    let mut s = session(bytes);
    let r = commit(
        &mut s,
        json!({"op": "set_chart_data", "target": "s1/shape:6", "categories": ["Spring", "Summer"],
               "series": [{"name": "Ferries", "values": [7, 8]}]}),
    );
    assert!(r.items.iter().any(|i| i.what == "workbook_unshared"));
    let other = book_cells(&s, "ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx");
    assert_eq!(other["B2"], "14", "the first chart's workbook is untouched");
    let mine = s.engine().read("s1/shape:6", 0, 0).unwrap();
    let wb = mine["workbook"].as_str().unwrap().to_string();
    assert_eq!(book_cells(&s, &wb)["B2"], "7");
    let v = s.verify().unwrap();
    let j = serde_json::to_value(&v).unwrap();
    let shared = j["checks"]
        .as_array()
        .unwrap()
        .iter()
        .find(|c| c["name"] == "pptx.chart_workbooks")
        .unwrap();
    assert_eq!(
        shared["status"], "pass",
        "each chart owns its workbook now: {shared}"
    );
    reopen(&s);
}

#[test]
fn a_chart_without_a_workbook_keeps_its_values_in_the_chart() {
    let literal = SER
        .replace(
            r#"<c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Ferries</c:v></c:pt></c:strCache></c:strRef></c:tx>"#,
            "<c:tx><c:v>Ferries</c:v></c:tx>",
        )
        .replace(
            r#"<c:strRef><c:f>Sheet1!$A$2:$A$3</c:f><c:strCache>"#,
            "<c:strLit>",
        )
        .replace("</c:strCache></c:strRef></c:cat>", "</c:strLit></c:cat>")
        .replace(r#"<c:numRef><c:f>Sheet1!$B$2:$B$3</c:f><c:numCache>"#, "<c:numLit>")
        .replace("</c:numCache></c:numRef>", "</c:numLit>");
    let bytes = chart_deck(&chart_xml("lineChart", &literal), None);
    let mut s = session(bytes.clone());
    commit(
        &mut s,
        json!({"op": "set_chart_data", "target": "s1/shape:5", "categories": ["Dawn", "Noon", "Dusk"],
               "series": [{"name": "Tide", "values": [1.5, 3, 2]}]}),
    );
    let chart = part_text(&s, "ppt/charts/chart1.xml");
    assert!(chart.contains("<c:tx><c:v>Tide</c:v></c:tx>"), "{chart}");
    assert!(
        chart.contains("<c:strLit><c:ptCount val=\"3\"/>")
            && chart.contains("<c:numLit><c:formatCode>#,##0</c:formatCode>")
    );
    assert!(!chart.contains("<c:f>"));
    let after = s.engine().to_bytes().unwrap();
    assert_eq!(changed_parts(&bytes, &after), ["ppt/charts/chart1.xml"]);
    reopen(&s);
}

#[test]
fn chart_kinds_and_data_it_cannot_write_are_refused() {
    // scatter
    let scatter = chart_xml("scatterChart", SER);
    let s = session(chart_deck(&scatter, Some(one_series_book(false))));
    let r = refused(
        &s,
        json!({"op": "set_chart_data", "target": "s1/shape:5", "categories": ["a"], "series": [{"name": "x", "values": [1]}]}),
    );
    assert_eq!(r.kind, lumeo_core::RefusalKind::UnsupportedStructure);
    assert!(r.why.contains("x and y values"), "{}", r.why);
    // not a chart: the slide's charts are offered
    let s = session(chart_deck(
        &chart_xml("barChart", SER),
        Some(one_series_book(false)),
    ));
    let r = refused(
        &s,
        json!({"op": "set_chart_data", "target": "s1/shape:2", "categories": ["a"], "series": [{"name": "x", "values": [1]}]}),
    );
    assert!(r.why.contains("not a chart"), "{}", r.why);
    assert_eq!(r.options[0].ops[0]["target"], "s1/shape:5");
    // one value per category
    let r = refused(
        &s,
        json!({"op": "set_chart_data", "target": "s1/shape:5", "categories": ["a", "b"], "series": [{"name": "x", "values": [1]}]}),
    );
    assert!(r.why.contains("one value per category"), "{}", r.why);
    assert_eq!(r.location.as_deref(), Some("ops[0]: series[0].values"));
    // unknown series field
    let r = refused(
        &s,
        json!({"op": "set_chart_data", "target": "s1/shape:5", "categories": ["a"], "series": [{"name": "x", "values": [1], "color": "red"}]}),
    );
    assert!(r.why.contains("unknown field 'color'"), "{}", r.why);
    // a formula in the data cells
    let book = xlsx(
        &["Ferries", "Spring", "Summer"],
        &[
            ("B1", Cell::S(0)),
            ("A2", Cell::S(1)),
            ("B2", Cell::F("C2*2", 14.0)),
            ("A3", Cell::S(2)),
            ("B3", Cell::N(22.0)),
        ],
        None,
    );
    let s = session(chart_deck(&chart_xml("barChart", SER), Some(book)));
    let r = refused(
        &s,
        json!({"op": "set_chart_data", "target": "s1/shape:5", "categories": ["a", "b"], "series": [{"name": "x", "values": [1, 2]}]}),
    );
    assert!(r.why.contains("holds a formula (=C2*2)"), "{}", r.why);
    // a workbook outside the deck
    let linked = deck()
        .slide_with(
            &chart_frame(5, "Volumes", "rId4"),
            &[("rId4", "chart", "../charts/chart1.xml")],
        )
        .part(
            "ppt/charts/chart1.xml",
            CT_CHART,
            chart_xml("barChart", SER).as_bytes(),
            &[("rId1", "oleObject", "file:///C:/data/harbor.xlsx")],
        )
        .build();
    // the deck builder writes TargetMode only for http targets: mark it here
    let mut files = parts(&linked);
    let rels = String::from_utf8(files["ppt/charts/_rels/chart1.xml.rels"].clone()).unwrap();
    files.insert(
        "ppt/charts/_rels/chart1.xml.rels".into(),
        rels.replace(
            r#"Target="file:///C:/data/harbor.xlsx""#,
            r#"Target="file:///C:/data/harbor.xlsx" TargetMode="External""#,
        )
        .into_bytes(),
    );
    let mut w = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (n, b) in &files {
        w.start_file(n.as_str(), zip::write::SimpleFileOptions::default())
            .unwrap();
        w.write_all(b).unwrap();
    }
    let s = session(w.finish().unwrap().into_inner());
    let r = refused(
        &s,
        json!({"op": "set_chart_data", "target": "s1/shape:5", "categories": ["a"], "series": [{"name": "x", "values": [1]}]}),
    );
    assert!(r.why.contains("outside the deck"), "{}", r.why);
}

#[test]
fn the_chart_data_listing_names_where_each_series_comes_from() {
    let s = open_corpus(CHART_DECK);
    let v = s.engine().read("chart_data", 0, 0).unwrap();
    assert_eq!(v["total"], 7);
    let first = &v["chart_data"][0];
    assert_eq!(first["chart"], "s4/shape:8");
    assert_eq!(first["series"][0]["values"], json!([10, 12, 17, 21]));
    assert_eq!(first["series"][0]["from"]["values"], "stored in the chart");
    assert_eq!(check(&s, "pptx.chart_caches")["status"], "pass");
}
