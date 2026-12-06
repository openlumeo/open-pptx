//! replace_text, set_text and set_notes on generated decks.

mod common;
use common::*;
use lumeo_core::RefusalKind;
use serde_json::json;

fn two_slides() -> Vec<u8> {
    deck()
        .slide(&format!(
            "{}{}",
            ph(2, "Title 1", "title", None, &para("Harbor expansion")),
            sp(
                3,
                "Summary",
                r#"<a:p><a:r><a:rPr lang="en-US" b="1"/><a:t>Berths: </a:t></a:r><a:r><a:rPr lang="en-US"/><a:t>three new</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> in the third quarter</a:t></a:r></a:p>"#
            )
        ))
        .notes(&para("Mention the third quarter permit."))
        .slide(&format!(
            "{}{}{}",
            ph(2, "Title 1", "title", None, &para("Dredging plan")),
            grp(
                10,
                "Route diagram",
                914400,
                914400,
                3657600,
                1828800,
                &sp(11, "Route label", &para("North channel"))
            ),
            table(12, "Depths", &[&["Channel", "Depth"], &["North", "12 m"]])
        ))
        .build()
}

#[test]
fn a_replacement_spanning_runs_keeps_the_first_runs_formatting_and_nothing_else_changes() {
    let bytes = two_slides();
    let mut s = session(bytes.clone());
    let r = commit(
        &mut s,
        json!({"op": "replace_text", "target": {"text": "three new in the third", "slide": "Harbor expansion"}, "with": "four new in the fourth"}),
    );
    assert_eq!(r.items[0].location, "s1/shape:3/p1");
    let xml = part_text(&s, "ppt/slides/slide1.xml");
    assert!(
        xml.contains(r#"<a:r><a:rPr lang="en-US"/><a:t>four new in the fourth</a:t></a:r><a:r><a:rPr lang="en-US"/><a:t> quarter</a:t></a:r>"#),
        "{xml}"
    );
    assert!(xml.contains(r#"<a:rPr lang="en-US" b="1"/><a:t>Berths: </a:t>"#));
    let out = s.engine().to_bytes().unwrap();
    assert_eq!(changed_parts(&bytes, &out), ["ppt/slides/slide1.xml"]);
    reopen(&s);
}

#[test]
fn ambiguous_text_is_refused_with_runnable_options_and_all_replaces_every_one() {
    let mut s = session(two_slides());
    let r = refused(
        &s,
        json!({"op": "replace_text", "target": {"text": "third quarter"}, "with": "fourth quarter"}),
    );
    assert_eq!(r.kind, RefusalKind::AmbiguousTarget);
    assert_eq!(r.options.len(), 2, "{r:?}");
    // the notes are one of the places
    assert!(
        r.options.iter().any(|o| o.label.contains("s1/notes")),
        "{r:?}"
    );
    for o in &r.options {
        assert!(s.plan(&o.ops).is_ok(), "{}", o.label);
    }
    let rec = commit(
        &mut s,
        json!({"op": "replace_text", "target": {"text": "third quarter"}, "with": "fourth quarter", "all": true}),
    );
    assert_eq!(rec.items.len(), 2);
    assert!(part_text(&s, "ppt/notesSlides/notesSlide1.xml").contains("fourth quarter permit"));
}

#[test]
fn text_in_groups_and_table_cells_is_found_and_replaced() {
    let mut s = session(two_slides());
    commit(
        &mut s,
        json!([
            {"op": "replace_text", "target": {"text": "North channel"}, "with": "South channel"},
            {"op": "replace_text", "target": {"text": "12 m", "slide": 2, "shape": "Depths"}, "with": "14 m"}
        ]),
    );
    let xml = part_text(&s, "ppt/slides/slide2.xml");
    assert!(xml.contains("<a:t>South channel</a:t>"));
    assert!(xml.contains("<a:t>14 m</a:t>"));
    // an address targets a cell
    commit(
        &mut s,
        json!({"op": "set_text", "target": "s2/shape:12/r1/c2", "text": "Depth (m)"}),
    );
    assert!(part_text(&s, "ppt/slides/slide2.xml").contains("<a:t>Depth (m)</a:t>"));
    reopen(&s);
}

#[test]
fn not_found_offers_the_normalized_match() {
    let s = session(two_slides());
    let r = refused(
        &s,
        json!({"op": "replace_text", "target": {"text": "NORTH CHANNEL"}, "with": "x"}),
    );
    assert_eq!(r.kind, RefusalKind::TargetNotFound);
    assert!(r.why.contains("normalized"), "{}", r.why);
    assert!(s.plan(&r.options[0].ops).is_ok());
    let r = refused(
        &s,
        json!({"op": "replace_text", "target": {"text": "x", "slide": "No such slide"}, "with": "y"}),
    );
    assert_eq!(r.kind, RefusalKind::TargetNotFound);
    let r = refused(
        &s,
        json!({"op": "replace_text", "target": {"text": "zq", "all": true}, "with": "y"}),
    );
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    assert!(s.plan(&r.options[0].ops).is_err(), "zq is not in the deck");
    assert_eq!(r.options[0].ops[0]["all"], true);
}

#[test]
fn set_text_writes_paragraphs_and_runs_and_keeps_paragraph_properties() {
    let mut s = session(
        deck()
            .slide(&sp(
                4,
                "Plan",
                r#"<a:p><a:pPr lvl="1"/><a:r><a:rPr lang="en-US" sz="2000"/><a:t>old one</a:t></a:r></a:p><a:p><a:r><a:rPr lang="en-US"/><a:t>old two</a:t></a:r></a:p><a:p><a:r><a:t>old three</a:t></a:r></a:p>"#,
            ))
            .build(),
    );
    let r = commit(
        &mut s,
        json!({"op": "set_text", "target": {"slide": "s1", "shape": "Plan"}, "paragraphs": ["new one", {"runs": [{"text": "Bold ", "bold": true}, {"text": "red", "color": "C00000", "size": 18}]}]}),
    );
    assert_eq!(r.items.len(), 3, "{:?}", r.items);
    let xml = part_text(&s, "ppt/slides/slide1.xml");
    assert!(
        xml.contains(r#"<a:pPr lvl="1"/><a:r><a:rPr lang="en-US" sz="2000"/><a:t>new one</a:t>"#),
        "{xml}"
    );
    assert!(
        xml.contains(r#"<a:rPr lang="en-US" b="1"/><a:t>Bold </a:t>"#),
        "{xml}"
    );
    assert!(xml.contains(r#"<a:rPr lang="en-US" sz="1800"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:rPr><a:t>red</a:t>"#), "{xml}");
    assert!(!xml.contains("old three"));
    // text: one paragraph per line
    commit(
        &mut s,
        json!({"op": "set_text", "target": "s1/shape:4", "text": "a\nb\nc"}),
    );
    let v = s.engine().read("s1/shape:4", 0, 0).unwrap();
    assert_eq!(v["total"], 3);
    reopen(&s);
}

#[test]
fn set_text_gives_an_empty_shape_a_text_body() {
    let shape = r#"<p:sp><p:nvSpPr><p:cNvPr id="5" name="Badge"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></p:spPr></p:sp>"#;
    let mut s = session(deck().slide(shape).build());
    commit(
        &mut s,
        json!({"op": "set_text", "target": "s1/shape:5", "text": "New"}),
    );
    let xml = part_text(&s, "ppt/slides/slide1.xml");
    assert!(xml.contains("</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>New</a:t></a:r></a:p></p:txBody></p:sp>"), "{xml}");
    reopen(&s);
}

#[test]
fn set_notes_edits_existing_notes_in_place_and_creates_them_only_where_asked() {
    let bytes = two_slides();
    let mut s = session(bytes.clone());
    // reading the notes of a slide without notes creates nothing
    let v = s.engine().read("s2/notes", 0, 0).unwrap();
    assert_eq!(v["has_notes"], false);
    assert!(!s.engine().package().is_dirty());
    commit(
        &mut s,
        json!({"op": "set_notes", "slide": "s1", "text": "Mention the fourth quarter permit."}),
    );
    let out = s.engine().to_bytes().unwrap();
    assert_eq!(
        changed_parts(&bytes, &out),
        ["ppt/notesSlides/notesSlide1.xml"]
    );
    // a slide without notes gets a notes page; no other slide does
    let r = commit(
        &mut s,
        json!({"op": "set_notes", "slide": "Dredging plan", "paragraphs": ["First point", "Second point"]}),
    );
    assert!(r.items.iter().any(|i| i.what == "notes_page"));
    let out2 = s.engine().to_bytes().unwrap();
    assert_eq!(
        changed_parts(&out, &out2),
        [
            "[Content_Types].xml",
            "ppt/notesSlides/_rels/notesSlide2.xml.rels",
            "ppt/notesSlides/notesSlide2.xml",
            "ppt/slides/_rels/slide2.xml.rels",
        ]
    );
    let notes = part_text(&s, "ppt/notesSlides/notesSlide2.xml");
    assert!(notes.contains(r#"<p:ph type="body" idx="3"/>"#), "{notes}");
    assert!(notes.contains("<a:t>Second point</a:t>"));
    let rels = part_text(&s, "ppt/notesSlides/_rels/notesSlide2.xml.rels");
    assert!(
        rels.contains("../slides/slide2.xml") && rels.contains("../notesMasters/notesMaster1.xml"),
        "{rels}"
    );
    let again = reopen(&s);
    let v = again.engine().read("s2/notes", 0, 0).unwrap();
    assert_eq!(v["paragraphs"][1]["text"], "Second point");
}

#[test]
fn set_notes_in_a_deck_without_a_notes_master_makes_one() {
    let mut s = session(
        deck()
            .without_notes_master()
            .slide(&sp(2, "Box", &para("Hi")))
            .build(),
    );
    commit(
        &mut s,
        json!({"op": "set_notes", "slide": 1, "text": "Speak slowly."}),
    );
    let pres = part_text(&s, "ppt/presentation.xml");
    assert!(pres.contains(r#"</p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="rId11"/></p:notesMasterIdLst><p:sldIdLst>"#), "{pres}");
    let names = s.engine().package().part_names();
    assert!(names.contains(&"ppt/notesMasters/notesMaster1.xml".to_string()));
    assert!(
        names.contains(&"ppt/theme/theme2.xml".to_string()),
        "{names:?}"
    );
    let again = reopen(&s);
    assert_eq!(
        again.engine().read("s1/notes", 0, 0).unwrap()["paragraphs"][0]["text"],
        "Speak slowly."
    );
}

#[test]
fn replacing_never_crosses_a_field_or_a_line_break() {
    let mut s = session(
        deck()
            .slide(&sp(
                2,
                "Footer",
                r#"<a:p><a:r><a:t>Page </a:t></a:r><a:fld id="{5C0A8C6E-0000-4000-8000-000000000001}" type="slidenum"><a:t>1</a:t></a:fld><a:br/><a:r><a:t>Internal draft</a:t></a:r></a:p>"#,
            ))
            .build(),
    );
    let r = refused(
        &s,
        json!({"op": "replace_text", "target": {"text": "Page 1"}, "with": "Page 2"}),
    );
    assert_eq!(r.kind, RefusalKind::UnsupportedStructure);
    let r = refused(
        &s,
        json!({"op": "replace_text", "target": {"text": "1\nInternal"}, "with": "x"}),
    );
    assert_eq!(r.kind, RefusalKind::UnsupportedStructure);
    commit(
        &mut s,
        json!({"op": "replace_text", "target": {"text": "Internal draft"}, "with": "Final"}),
    );
    let xml = part_text(&s, "ppt/slides/slide1.xml");
    assert!(xml.contains(r#"<a:fld id="{5C0A8C6E-0000-4000-8000-000000000001}" type="slidenum"><a:t>1</a:t></a:fld><a:br/><a:r><a:t>Final</a:t></a:r>"#), "{xml}");
    // set_text over a paragraph with a field rewrites it from its first run
    commit(
        &mut s,
        json!({"op": "set_text", "target": "s1/shape:2", "text": "Plain"}),
    );
    assert!(
        part_text(&s, "ppt/slides/slide1.xml").contains("<a:p><a:r><a:t>Plain</a:t></a:r></a:p>")
    );
}

#[test]
fn op_fields_are_checked() {
    let s = session(two_slides());
    let r = refused(
        &s,
        json!({"op": "replace_text", "target": {"text": "x", "with": "y"}}),
    );
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    let r = refused(
        &s,
        json!({"op": "set_text", "target": "s1/shape:3", "text": "a", "paragraphs": ["b"]}),
    );
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    let r = refused(
        &s,
        json!({"op": "set_text", "target": "s1/shape:3", "text": "bad\u{1}char"}),
    );
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    assert!(s.plan(&r.options[0].ops).is_ok());
    let r = refused(&s, json!({"op": "set_notes", "slide": "s9", "text": "a"}));
    assert_eq!(r.kind, RefusalKind::TargetNotFound);
}
