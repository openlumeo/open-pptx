//! Table rows, columns and merges: insert_table_row, insert_table_column,
//! delete_table_row, delete_table_column, merge_table_cells.

mod common;
use common::*;
use serde_json::{json, Value};

const TABLE_DECK: &str = "pptx--merge-safe-table-expansion--eval_fixture_03_objects.pptx";

/// A table with formatted cells, a two-row label merge (r2/c1:r3/c1) and a
/// heading merged over all three columns.
fn merged_table() -> String {
    let cell = |text: &str, attrs: &str, fill: &str| {
        let body = if text.is_empty() {
            r#"<a:p><a:pPr algn="ctr"/><a:endParaRPr lang="en-US" sz="1400"/></a:p>"#.to_string()
        } else {
            format!(
                r#"<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1400" b="1"/><a:t>{text}</a:t></a:r></a:p>"#
            )
        };
        format!(
            r#"<a:tc{attrs}><a:txBody><a:bodyPr/><a:lstStyle/>{body}</a:txBody><a:tcPr marL="91440"><a:solidFill><a:srgbClr val="{fill}"/></a:solidFill></a:tcPr></a:tc>"#
        )
    };
    let row = |h: u32, cells: &[String]| format!(r#"<a:tr h="{h}">{}</a:tr>"#, cells.concat());
    let rows = [
        row(
            400000,
            &[
                cell("Harbor schedule", r#" gridSpan="3""#, "DDEEFF"),
                cell("", r#" hMerge="1""#, "DDEEFF"),
                cell("", r#" hMerge="1""#, "DDEEFF"),
            ],
        ),
        row(
            300000,
            &[
                cell("Pier", r#" rowSpan="2""#, "FFFFFF"),
                cell("07:10", "", "FFFFFF"),
                cell("09:40", "", "EEEEEE"),
            ],
        ),
        row(
            300000,
            &[
                cell("", r#" vMerge="1""#, "FFFFFF"),
                cell("11:30", "", "FFFFFF"),
                cell("13:05", "", "EEEEEE"),
            ],
        ),
        row(
            350000,
            &[
                cell("Dock", "", "F0F0F0"),
                cell("08:00", "", "F0F0F0"),
                cell("10:20", "", "E0E0E0"),
            ],
        ),
    ]
    .concat();
    format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Ferry timetable"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="914400"/><a:ext cx="3200000" cy="1350000"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid><a:gridCol w="1200000"><a:extLst><a:ext uri="{{9D8B030D-6E8A-4147-A177-3AD203B41FA5}}"><a16:colId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" val="1001"/></a:ext></a:extLst></a:gridCol><a:gridCol w="1000000"><a:extLst><a:ext uri="{{9D8B030D-6E8A-4147-A177-3AD203B41FA5}}"><a16:colId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" val="1002"/></a:ext></a:extLst></a:gridCol><a:gridCol w="1000000"><a:extLst><a:ext uri="{{9D8B030D-6E8A-4147-A177-3AD203B41FA5}}"><a16:colId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" val="1003"/></a:ext></a:extLst></a:gridCol></a:tblGrid>{rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#
    )
}

fn table_session() -> lumeo_core::Session {
    session(
        deck()
            .slide(&format!(
                "{}{}",
                sp(2, "Title 1", &para("Ferry times")),
                merged_table()
            ))
            .build(),
    )
}

fn rows_of(s: &lumeo_core::Session, at: &str) -> Vec<Value> {
    s.engine().read(at, 0, 0).unwrap()["rows"]
        .as_array()
        .unwrap()
        .clone()
}

fn texts(rows: &[Value]) -> Vec<Vec<String>> {
    rows.iter()
        .map(|r| {
            r["cells"]
                .as_array()
                .unwrap()
                .iter()
                .map(|c| match c {
                    Value::String(s) => s.clone(),
                    o => o["text"].as_str().unwrap().to_string(),
                })
                .collect()
        })
        .collect()
}

fn merge_of(rows: &[Value], r: usize, c: usize) -> Value {
    rows[r - 1]["cells"][c - 1]["merge"].clone()
}

fn slide_xml(s: &lumeo_core::Session) -> String {
    part_text(s, "ppt/slides/slide1.xml")
}

#[test]
fn the_paper_table_grows_a_column_and_a_row_with_merges_kept_and_only_the_slide_changed() {
    let mut s = open_corpus(TABLE_DECK);
    let before = s.engine().to_bytes().unwrap();
    let t = json!({"slide": "s1", "shape": "Regional forecast table"});
    let r = commit(
        &mut s,
        json!([
            {"op": "insert_table_column", "target": t, "after": 5, "values": ["", "Q-next", "1", "2", "3", "4"]},
            {"op": "merge_table_cells", "target": t, "from": "r1/c1", "to": "r1/c6"},
            {"op": "insert_table_row", "target": t, "after": 5, "values": ["Inland", "5", "6", "7", "8", "9"]},
        ]),
    );
    assert!(r.items.iter().any(|i| i.what == "cells_merged"));
    let rows = rows_of(&s, "s1/shape:3");
    assert_eq!(rows.len(), 7);
    let t = texts(&rows);
    assert_eq!(t[1][5], "Q-next");
    assert_eq!(t[5], ["Inland", "5", "6", "7", "8", "9"]);
    assert_eq!(merge_of(&rows, 1, 1), json!({"gridSpan": "6"}));
    for c in 2..=6 {
        assert_eq!(merge_of(&rows, 1, c), json!({"hMerge": "1"}));
    }
    assert_eq!(merge_of(&rows, 3, 1), json!({"rowSpan": "2"}));
    assert_eq!(merge_of(&rows, 4, 1), json!({"vMerge": "1"}));
    let xml = slide_xml(&s);
    assert_eq!(xml.matches(r#"<a:gridCol w="1828800"/>"#).count(), 6);
    assert_eq!(xml.matches(r#"<a:tr h="502920">"#).count(), 7);
    assert!(
        xml.contains(r#"<a:ext cx="10972800" cy="3520440"/>"#),
        "the frame is the grid's size"
    );
    // the new row copies the row above's fill and run formatting
    let inland = xml.find("Inland").unwrap();
    let cell_start = xml[..inland].rfind("<a:tc>").unwrap();
    let cell = &xml[cell_start..xml[inland..].find("</a:tc>").unwrap() + inland];
    assert!(
        cell.contains(r#"<a:srgbClr val="EEF2F6"/>"#)
            && cell.contains(r#"<a:defRPr sz="1600" b="0">"#),
        "{cell}"
    );
    let after = s.engine().to_bytes().unwrap();
    assert_eq!(changed_parts(&before, &after), ["ppt/slides/slide1.xml"]);
    reopen(&s);
}

#[test]
fn a_row_inserted_inside_a_vertical_merge_extends_it() {
    let mut s = table_session();
    let r = commit(
        &mut s,
        json!({"op": "insert_table_row", "target": "s1/shape:4", "after": 2, "values": ["", "12:00", "14:00"]}),
    );
    let rows = rows_of(&s, "s1/shape:4");
    assert_eq!(rows.len(), 5);
    assert_eq!(merge_of(&rows, 2, 1), json!({"rowSpan": "3"}));
    assert_eq!(merge_of(&rows, 3, 1), json!({"vMerge": "1"}));
    assert_eq!(merge_of(&rows, 4, 1), json!({"vMerge": "1"}));
    assert_eq!(texts(&rows)[2], ["", "12:00", "14:00"]);
    assert!(r
        .items
        .iter()
        .any(|i| i.what == "merge_extended" && i.location == "s1/shape:4/r2/c1"));
    assert!(r.items.iter().any(|i| i.what == "rows_renumbered"));
    // the new row is as tall as row 2 and the frame grew by it
    let xml = slide_xml(&s);
    assert_eq!(xml.matches(r#"<a:tr h="300000">"#).count(), 3);
    assert!(
        xml.contains(r#"<a:ext cx="3200000" cy="1650000"/>"#),
        "{xml}"
    );
    reopen(&s);
}

#[test]
fn text_for_a_cell_a_growing_merge_covers_is_refused() {
    let s = table_session();
    let r = refused(
        &s,
        json!({"op": "insert_table_row", "target": "s1/shape:4", "after": 2, "values": ["Pier B", "12:00", "14:00"]}),
    );
    assert!(
        r.why.contains("covered by the merged cell r2/c1"),
        "{}",
        r.why
    );
    assert_eq!(r.location.as_deref(), Some("ops[0]: values[0]"));
}

#[test]
fn a_column_inside_a_horizontal_merge_extends_it_and_one_beside_it_does_not() {
    let mut s = table_session();
    commit(
        &mut s,
        json!({"op": "insert_table_column", "target": "s1/shape:4", "before": 3, "values": ["", "", "", "09:00"], "width": "1cm"}),
    );
    let rows = rows_of(&s, "s1/shape:4");
    assert_eq!(merge_of(&rows, 1, 1), json!({"gridSpan": "4"}));
    assert_eq!(merge_of(&rows, 1, 3), json!({"hMerge": "1"}));
    assert_eq!(texts(&rows)[3], ["Dock", "08:00", "09:00", "10:20"]);
    let xml = slide_xml(&s);
    assert!(
        xml.contains(r#"<a:gridCol w="360000">"#),
        "the given width: {xml}"
    );
    // the copied column's a16:colId is fresh
    assert!(xml.contains(r#"val="1004""#), "{xml}");
    assert_eq!(xml.matches(r#"val="1003""#).count(), 1);

    let mut s = table_session();
    let r = commit(
        &mut s,
        json!({"op": "insert_table_column", "target": "s1/shape:4", "after": 3}),
    );
    let rows = rows_of(&s, "s1/shape:4");
    assert_eq!(merge_of(&rows, 1, 1), json!({"gridSpan": "3"}));
    assert_eq!(
        merge_of(&rows, 1, 4),
        Value::Null,
        "a plain cell beside the merge"
    );
    assert!(
        r.warnings.iter().any(|w| w.contains("merge_table_cells")),
        "{:?}",
        r.warnings
    );
    // the new column copies column 3's fill
    assert_eq!(
        slide_xml(&s)
            .matches(r#"<a:srgbClr val="EEEEEE"/>"#)
            .count(),
        4
    );
    reopen(&s);
}

#[test]
fn deleting_the_first_row_of_a_merge_moves_its_text_down() {
    let mut s = table_session();
    let r = commit(
        &mut s,
        json!({"op": "delete_table_row", "target": "s1/shape:4", "row": 2}),
    );
    let rows = rows_of(&s, "s1/shape:4");
    assert_eq!(rows.len(), 3);
    assert_eq!(texts(&rows)[1], ["Pier", "11:30", "13:05"]);
    assert_eq!(
        merge_of(&rows, 2, 1),
        Value::Null,
        "a one-row merge is a plain cell"
    );
    assert!(r.items.iter().any(|i| i.what == "merge_moved"));
    assert!(slide_xml(&s).contains(r#"cy="1050000""#));
    reopen(&s);

    let mut s = table_session();
    commit(
        &mut s,
        json!({"op": "delete_table_row", "target": "s1/shape:4", "row": 3}),
    );
    let rows = rows_of(&s, "s1/shape:4");
    assert_eq!(texts(&rows)[1], ["Pier", "07:10", "09:40"]);
    assert_eq!(merge_of(&rows, 2, 1), Value::Null);
    reopen(&s);
}

#[test]
fn deleting_columns_shrinks_or_moves_horizontal_merges() {
    let mut s = table_session();
    commit(
        &mut s,
        json!({"op": "delete_table_column", "target": "s1/shape:4", "column": 1}),
    );
    let rows = rows_of(&s, "s1/shape:4");
    assert_eq!(texts(&rows)[0], ["Harbor schedule", ""]);
    assert_eq!(merge_of(&rows, 1, 1), json!({"gridSpan": "2"}));
    assert_eq!(merge_of(&rows, 1, 2), json!({"hMerge": "1"}));
    assert_eq!(texts(&rows)[3], ["08:00", "10:20"]);
    assert!(slide_xml(&s).contains(r#"cx="2000000""#));
    reopen(&s);

    let mut s = table_session();
    commit(
        &mut s,
        json!({"op": "delete_table_column", "target": "s1/shape:4", "column": 3}),
    );
    let rows = rows_of(&s, "s1/shape:4");
    assert_eq!(merge_of(&rows, 1, 1), json!({"gridSpan": "2"}));
    reopen(&s);
}

#[test]
fn merging_moves_the_other_cells_text_in_as_paragraphs() {
    let mut s = table_session();
    let r = commit(
        &mut s,
        json!({"op": "merge_table_cells", "target": "s1/shape:4", "from": "r4/c3", "to": "r4/c2"}),
    );
    let rows = rows_of(&s, "s1/shape:4");
    assert_eq!(texts(&rows)[3], ["Dock", "08:00\n10:20", ""]);
    assert_eq!(merge_of(&rows, 4, 2), json!({"gridSpan": "2"}));
    assert_eq!(merge_of(&rows, 4, 3), json!({"hMerge": "1"}));
    assert!(r.items.iter().any(|i| i.what == "text_moved_into_merge"));
    reopen(&s);
}

#[test]
fn a_merge_that_cuts_through_another_is_refused_with_the_covering_rectangle() {
    let s = table_session();
    let r = refused(
        &s,
        json!({"op": "merge_table_cells", "target": "s1/shape:4", "from": "r3/c1", "to": "r4/c2"}),
    );
    assert!(
        r.why.contains("cuts through the merged cell r2/c1"),
        "{}",
        r.why
    );
    let fix = &r.options[0].ops[0];
    assert_eq!(fix["from"], "r2/c1");
    assert_eq!(fix["to"], "r4/c2");
    // the option runs
    let mut s = table_session();
    commit(&mut s, json!([fix.clone()]));
    let rows = rows_of(&s, "s1/shape:4");
    assert_eq!(
        merge_of(&rows, 2, 1),
        json!({"gridSpan": "2", "rowSpan": "3"})
    );
    assert_eq!(merge_of(&rows, 3, 2), json!({"hMerge": "1", "vMerge": "1"}));
    reopen(&s);
}

#[test]
fn table_refusals_say_what_to_do() {
    let s = table_session();
    // not a table: the tables of the slide are offered
    let r = refused(
        &s,
        json!({"op": "insert_table_row", "target": "s1/shape:2", "after": 1}),
    );
    assert!(r.why.contains("not a table"), "{}", r.why);
    assert_eq!(r.options[0].ops[0]["target"], "s1/shape:4");
    // a row that is not there: the rows are listed
    let r = refused(
        &s,
        json!({"op": "insert_table_row", "target": "s1/shape:4", "after": 9}),
    );
    assert!(
        r.why.contains("has 4 rows") && r.why.contains("4 'Dock'"),
        "{}",
        r.why
    );
    // after and before together, or neither
    let r = refused(
        &s,
        json!({"op": "insert_table_column", "target": "s1/shape:4", "after": 1, "before": 2}),
    );
    assert!(r.why.contains("exactly one of"), "{}", r.why);
    let r = refused(
        &s,
        json!({"op": "insert_table_column", "target": "s1/shape:4"}),
    );
    assert_eq!(r.options[0].ops[0]["after"], 3);
    // one value per column
    let r = refused(
        &s,
        json!({"op": "insert_table_row", "target": "s1/shape:4", "after": 4, "values": ["a", "b"]}),
    );
    assert!(r.why.contains("one per column"), "{}", r.why);
    // the last row of a table is deleted with the table
    let one = session(deck().slide(&table(5, "Tiny", &[&["only"]])).build());
    let r = refused(
        &one,
        json!({"op": "delete_table_row", "target": "s1/shape:5", "row": 1}),
    );
    assert_eq!(r.options[0].ops[0]["op"], "delete_shape");
}

#[test]
fn an_empty_value_keeps_the_template_formatting_in_end_para_properties() {
    let mut s = table_session();
    commit(
        &mut s,
        json!({"op": "insert_table_row", "target": "s1/shape:4", "after": 4}),
    );
    let xml = slide_xml(&s);
    let last_row = &xml[xml.rfind("<a:tr").unwrap()..];
    assert!(!last_row.contains("<a:t>"), "{last_row}");
    assert!(
        last_row.contains(r#"sz="1400""#) && last_row.contains(r#"val="F0F0F0""#),
        "{last_row}"
    );
    reopen(&s);
}
