//! Slide lifecycle: delete_slide, move_slide, add_slide, duplicate_slide,
//! sections, custom shows, apply_layout; the placeholders read and the
//! section order check.

mod common;
use common::*;
use lumeo_core::{Cause, FormatEngine, Receipt, RefusalKind, Session};
use lumeo_pptx::names::rel;
use serde_json::{json, Value};

const CT_CHART: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const CT_LAYOUT: &str =
    "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml";
const SECTIONS: &str = r#"<p14:section name="Opening" id="{6D3E1A10-0000-4000-8000-000000000001}"><p14:sldIdLst><p14:sldId id="256"/><p14:sldId id="257"/></p14:sldIdLst></p14:section><p14:section name="Crews" id="{6D3E1A10-0000-4000-8000-000000000002}"><p14:sldIdLst><p14:sldId id="258"/></p14:sldIdLst></p14:section><p14:section name="Close" id="{6D3E1A10-0000-4000-8000-000000000003}"><p14:sldIdLst><p14:sldId id="259"/></p14:sldIdLst></p14:section>"#;

fn title(text: &str) -> String {
    ph(2, "Title 1", "title", None, &para(text))
}

/// A text box whose cNvPr carries a creation id.
fn with_creation_id(id: u32, name: &str, text: &str, guid: &str) -> String {
    sp(id, name, &para(text)).replace(
        &format!(r#"<p:cNvPr id="{id}" name="{name}"/>"#),
        &format!(
            r#"<p:cNvPr id="{id}" name="{name}"><a:extLst><a:ext uri="{{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{guid}"/></a:ext></a:extLst></p:cNvPr>"#
        ),
    )
}

/// Four slides in three sections: s2 has a chart with its workbook, a
/// picture it shares with s3, notes and a link that jumps to s3.
fn harbor() -> Vec<u8> {
    deck()
        .slide(&format!("{}{}", title("Harbor plan"), sp(3, "Intro", &para("Three berths"))))
        .slide_with(
            &format!(
                "{}{}{}{}",
                title("Berth schedule"),
                chart_frame(4, "Berth chart", "rId4"),
                pic(5, "Crane photo", "rId2"),
                with_creation_id(6, "Jump", "See crews", "{0A0B0C0D-1111-4222-8333-444455556666}")
                    .replace("<a:rPr lang=\"en-US\"/>", "<a:rPr lang=\"en-US\"><a:hlinkClick r:id=\"rId6\" action=\"ppaction://hlinksldjump\"/></a:rPr>")
            ),
            &[
                ("rId2", "image", "../media/image1.png"),
                ("rId4", "chart", "../charts/chart1.xml"),
                ("rId5", "hyperlink", "https://example.com/berths"),
                ("rId6", "slide", "slide3.xml"),
            ],
        )
        .notes(&para("Mention the night shift."))
        .slide_with(
            &format!("{}{}", title("Tug crews"), pic(5, "Crane again", "rId2")),
            &[("rId2", "image", "../media/image1.png")],
        )
        .slide(&title("Questions"))
        .part("ppt/media/image1.png", "image/png", PNG, &[])
        .part(
            "ppt/charts/chart1.xml",
            CT_CHART,
            CHART.as_bytes(),
            &[("rId1", "package", "../embeddings/Book1.xlsx")],
        )
        .part(
            "ppt/embeddings/Book1.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            XLSX,
            &[],
        )
        .sections(SECTIONS)
        .build()
}

/// The deck with a second layout of the master.
fn with_layout(bytes: Vec<u8>, part: &str, name: &str, shapes: &str) -> Vec<u8> {
    let mut e = engine(bytes);
    let xml = format!(
        r#"{XML}<p:sldLayout {NS}><p:cSld name="{name}"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"#
    );
    e.add_part(part, xml.into_bytes(), CT_LAYOUT).unwrap();
    e.add_rel(
        part,
        rel::SLIDE_MASTER,
        "ppt/slideMasters/slideMaster1.xml",
        false,
    )
    .unwrap();
    e.add_rel(
        "ppt/slideMasters/slideMaster1.xml",
        rel::SLIDE_LAYOUT,
        part,
        false,
    )
    .unwrap();
    e.flush().unwrap();
    e.to_bytes().unwrap()
}

fn bytes(s: &Session) -> Vec<u8> {
    s.engine().to_bytes().unwrap()
}

fn outline(s: &Session) -> Value {
    s.engine().outline(4000).unwrap()
}

fn titles(s: &Session) -> Vec<String> {
    outline(s)["slides"]
        .as_array()
        .unwrap()
        .iter()
        .map(|x| x["title"].as_str().unwrap_or("").to_string())
        .collect()
}

fn sections(s: &Session) -> Vec<(String, Vec<String>)> {
    s.engine().read("sections", 0, 0).unwrap()["sections"]
        .as_array()
        .unwrap()
        .iter()
        .map(|x| {
            (
                x["name"].as_str().unwrap().to_string(),
                x["slides"]
                    .as_array()
                    .unwrap()
                    .iter()
                    .map(|v| v.as_str().unwrap().to_string())
                    .collect(),
            )
        })
        .collect()
}

fn items<'a>(r: &'a Receipt, what: &str) -> Vec<&'a lumeo_core::ItemChange> {
    r.items.iter().filter(|i| i.what == what).collect()
}

#[test]
fn deleting_a_slide_leaves_its_section_and_custom_shows_and_unlinks_jumps_to_it() {
    let before = harbor();
    let mut s = session(before.clone());
    commit(
        &mut s,
        json!({"op": "set_custom_show", "name": "Short", "slides": ["s3", "s1"]}),
    );
    let mid = bytes(&s);
    let r = commit(&mut s, json!({"op": "delete_slide", "slide": "Tug crews"}));
    assert_eq!(titles(&s), ["Harbor plan", "Berth schedule", "Questions"]);
    assert_eq!(
        sections(&s),
        [
            (
                "Opening".to_string(),
                vec!["s1".to_string(), "s2".to_string()]
            ),
            ("Crews".to_string(), vec![]),
            ("Close".to_string(), vec!["s3".to_string()]),
        ]
    );
    let shows = s.engine().read("custom_shows", 0, 0).unwrap();
    assert_eq!(shows["custom_shows"][0]["slides"], json!(["s1"]));
    assert_eq!(items(&r, "link_removed").len(), 1);
    assert!(r
        .warnings
        .iter()
        .any(|w| w.contains("section 'Crews' is empty")));
    let shifted = items(&r, "slide_position");
    assert_eq!(shifted.len(), 1);
    assert_eq!(shifted[0].cause, Cause::Shifted);
    assert_eq!(shifted[0].after, Some(json!("s3")));
    let s2 = part_text(&s, "ppt/slides/slide2.xml");
    assert!(!s2.contains("hlinkClick"), "{s2}");
    let rels = part_text(&s, "ppt/slides/_rels/slide2.xml.rels");
    assert!(!rels.contains("slide3.xml") && rels.contains("image1.png"));
    // the picture s2 still shows stays; only the edited parts changed
    let after = bytes(&s);
    assert_eq!(
        changed_parts(&mid, &after),
        [
            "[Content_Types].xml",
            "ppt/_rels/presentation.xml.rels",
            "ppt/presentation.xml",
            "ppt/slides/_rels/slide2.xml.rels",
            "ppt/slides/_rels/slide3.xml.rels",
            "ppt/slides/slide2.xml",
            "ppt/slides/slide3.xml",
        ]
    );
    reopen(&s);
}

#[test]
fn deleting_a_slide_prunes_its_notes_chart_and_workbook_but_not_a_shared_picture() {
    let mut s = session(harbor());
    let r = commit(&mut s, json!({"op": "delete_slide", "slide": 2}));
    let removed: Vec<String> = items(&r, "part_removed")
        .iter()
        .map(|i| i.location.clone())
        .collect();
    for p in [
        "ppt/charts/chart1.xml",
        "ppt/embeddings/Book1.xlsx",
        "ppt/notesSlides/notesSlide2.xml",
    ] {
        assert!(removed.contains(&p.to_string()), "{p} in {removed:?}");
    }
    assert!(s.engine().package().has_part("ppt/media/image1.png"));
    assert_eq!(sections(&s)[0].1, ["s1"]);
    reopen(&s);
}

#[test]
fn moving_a_slide_keeps_sections_contiguous_and_refuses_a_boundary_it_cannot_decide() {
    let mut s = session(harbor());
    // between two slides of one section: that section
    let r = commit(
        &mut s,
        json!({"op": "move_slide", "slide": "Questions", "after": "s1"}),
    );
    assert_eq!(
        titles(&s),
        ["Harbor plan", "Questions", "Berth schedule", "Tug crews"]
    );
    assert_eq!(sections(&s)[0].1, ["s1", "s2", "s3"]);
    assert_eq!(sections(&s)[2].1, Vec::<String>::new());
    assert_eq!(items(&r, "slide_moved")[0].after, Some(json!("s2")));
    assert_eq!(items(&r, "section")[0].after, Some(json!("Opening")));
    assert_eq!(items(&r, "slide_position").len(), 2);
    // the boundary between Opening and Crews, and the slide is in neither
    let mut s = session(harbor());
    let refusal = refused(
        &s,
        json!({"op": "move_slide", "slide": "s4", "before": "s3"}),
    );
    assert_eq!(refusal.kind, RefusalKind::AmbiguousTarget);
    assert_eq!(refusal.options.len(), 2);
    let pick = refusal.options[1].ops[0].clone();
    assert_eq!(pick["section"], "Crews");
    commit(&mut s, pick);
    assert_eq!(sections(&s)[1].1, ["s3", "s4"]);
    // a section that cannot take the slide where it is asked to go
    let refusal = refused(
        &s,
        json!({"op": "move_slide", "slide": "s1", "after": "s2", "section": "Close"}),
    );
    assert_eq!(refusal.kind, RefusalKind::InvalidOp);
    let fix = refusal.options[0].ops[0].clone();
    commit(&mut s, fix);
    assert_eq!(titles(&s).last().unwrap(), "Harbor plan");
    assert_eq!(sections(&s)[2].1, ["s4"]);
    // only a section: the slide at a section's edge changes section in place
    let r = refused(
        &s,
        json!({"op": "move_slide", "slide": "s3", "section": "Opening"}),
    );
    assert_eq!(r.options[0].ops[0]["after"], "s1");
    commit(
        &mut s,
        json!({"op": "move_slide", "slide": "s2", "section": "Opening"}),
    );
    assert_eq!(sections(&s)[0].1, ["s1", "s2"]);
    assert_eq!(sections(&s)[1].1, ["s3"]);
    let r = refused(&s, json!({"op": "move_slide", "slide": "s1"}));
    assert!(r.why.contains("say where"), "{}", r.why);
    let r = refused(
        &s,
        json!({"op": "move_slide", "slide": "s1", "position": 9}),
    );
    assert_eq!(r.options[0].ops[0]["position"], "end");
    reopen(&s);
}

#[test]
fn a_slide_added_from_a_layout_has_its_placeholders_and_text_in_place() {
    let base = with_layout(
        harbor(),
        "ppt/slideLayouts/slideLayout2.xml",
        "Title Only",
        &ph(2, "Title 1", "title", None, "<a:p/>"),
    );
    let mut s = session(base);
    let r = commit(
        &mut s,
        json!({"op": "add_slide", "layout": "Title and Content", "title": "Pilot berth", "body": ["Book the pilot", "Confirm the tugs"], "after": "s1"}),
    );
    assert_eq!(titles(&s)[1], "Pilot berth");
    assert_eq!(sections(&s)[0].1, ["s1", "s2", "s3"]);
    assert_eq!(items(&r, "slide_added")[0].location, "s2");
    let shape = s.engine().read("s2/shape:3", 0, 0).unwrap();
    let text: Vec<&str> = shape["paragraphs"]
        .as_array()
        .unwrap()
        .iter()
        .map(|p| p["text"].as_str().unwrap())
        .collect();
    assert_eq!(text, ["Book the pilot", "Confirm the tugs"]);
    let xml = part_text(&s, "ppt/slides/slide5.xml");
    assert!(xml.contains(r#"<p:ph type="body" idx="1"/>"#), "{xml}");
    assert!(xml.contains(r#"name="Title 1""#) && xml.contains(r#"name="Content Placeholder 2""#));
    assert!(
        !xml.contains("<a:xfrm><a:off x=\"838200\""),
        "positions stay inherited"
    );
    let rels = part_text(&s, "ppt/slides/_rels/slide5.xml.rels");
    assert!(rels.contains("../slideLayouts/slideLayout1.xml"));
    // no custom show gains it
    commit(
        &mut s,
        json!({"op": "set_custom_show", "name": "Short", "slides": ["s1"]}),
    );
    commit(
        &mut s,
        json!({"op": "add_slide", "layout": "Title Only", "title": "Thanks"}),
    );
    assert_eq!(titles(&s).last().unwrap(), "Thanks");
    assert_eq!(sections(&s)[2].1, ["s5", "s6"]);
    let shows = s.engine().read("custom_shows", 0, 0).unwrap();
    assert_eq!(shows["custom_shows"][0]["slides"], json!(["s1"]));
    // a body for a layout that has none is refused with the layouts that do
    let r = refused(
        &s,
        json!({"op": "add_slide", "layout": "Title Only", "body": "Notes"}),
    );
    assert_eq!(r.options[0].ops[0]["layout"], "Title and Content");
    let r = refused(&s, json!({"op": "add_slide", "layout": "Agenda"}));
    assert_eq!(r.kind, RefusalKind::TargetNotFound);
    reopen(&s);
}

#[test]
fn a_duplicated_slide_has_its_own_chart_workbook_and_notes_and_new_creation_ids() {
    let before = harbor();
    let mut s = session(before.clone());
    let r = commit(
        &mut s,
        json!({"op": "duplicate_slide", "slide": "Berth schedule"}),
    );
    assert_eq!(
        titles(&s),
        [
            "Harbor plan",
            "Berth schedule",
            "Berth schedule",
            "Tug crews",
            "Questions"
        ]
    );
    assert_eq!(sections(&s)[0].1, ["s1", "s2", "s3"]);
    assert_eq!(items(&r, "slide_added")[0].location, "s3");
    let copy = "ppt/slides/slide5.xml";
    let rels = part_text(&s, "ppt/slides/_rels/slide5.xml.rels");
    assert!(rels.contains("../charts/chart2.xml"), "{rels}");
    assert!(rels.contains("../media/image1.png"), "pictures are shared");
    assert!(rels.contains("https://example.com/berths"));
    assert!(rels.contains("../notesSlides/notesSlide"), "{rels}");
    let chart_rels = part_text(&s, "ppt/charts/_rels/chart2.xml.rels");
    assert!(chart_rels.contains("Book2.xlsx"), "{chart_rels}");
    let xml = part_text(&s, copy);
    assert!(
        !xml.contains("0A0B0C0D-1111-4222-8333-444455556666"),
        "creation id renewed"
    );
    assert!(part_text(&s, "ppt/slides/slide2.xml").contains("0A0B0C0D-1111-4222-8333-444455556666"));
    // editing the copy's notes leaves the original's
    commit(
        &mut s,
        json!({"op": "set_notes", "slide": "s3", "text": "Only on the copy."}),
    );
    let notes = s.engine().read("notes", 0, 0).unwrap();
    assert_eq!(notes["notes"][0]["text"], "Mention the night shift.");
    assert_eq!(notes["notes"][1]["text"], "Only on the copy.");
    // the original's parts are untouched
    let after = bytes(&s);
    let changed = changed_parts(&before, &after);
    for p in [
        "ppt/slides/slide2.xml",
        "ppt/slides/_rels/slide2.xml.rels",
        "ppt/charts/chart1.xml",
        "ppt/embeddings/Book1.xlsx",
        "ppt/notesSlides/notesSlide2.xml",
    ] {
        assert!(!changed.contains(&p.to_string()), "{p} changed");
    }
    let v = reopen(&s).verify().unwrap();
    assert!(v.passed);
    // elsewhere, with a section
    let mut s = session(harbor());
    commit(
        &mut s,
        json!({"op": "duplicate_slide", "slide": "s1", "position": "end", "section": "Close"}),
    );
    assert_eq!(sections(&s)[2].1, ["s4", "s5"]);
}

#[test]
fn sections_are_added_renamed_and_removed_without_losing_slides() {
    let mut s = session(
        deck()
            .slide(&title("One"))
            .slide(&title("Two"))
            .slide(&title("Three"))
            .build(),
    );
    let r = commit(
        &mut s,
        json!({"op": "add_section", "name": "Middle", "slide": "s2"}),
    );
    assert_eq!(
        sections(&s),
        [
            ("Default Section".to_string(), vec!["s1".to_string()]),
            (
                "Middle".to_string(),
                vec!["s2".to_string(), "s3".to_string()]
            ),
        ]
    );
    assert_eq!(items(&r, "section_added").len(), 2);
    let pres = part_text(&s, "ppt/presentation.xml");
    assert!(pres.contains("{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"));
    assert!(
        pres.trim_end().ends_with("</p:extLst></p:presentation>"),
        "{pres}"
    );
    commit(
        &mut s,
        json!({"op": "add_section", "name": "Last", "slide": "Three"}),
    );
    assert_eq!(sections(&s)[1].1, ["s2"]);
    assert_eq!(sections(&s)[2].1, ["s3"]);
    let r = refused(&s, json!({"op": "add_section", "name": "middle"}));
    assert!(r.why.contains("already named"), "{}", r.why);
    commit(
        &mut s,
        json!({"op": "rename_section", "section": 3, "name": "Wrap-up"}),
    );
    assert_eq!(sections(&s)[2].0, "Wrap-up");
    commit(&mut s, json!({"op": "add_section", "name": "Spare"}));
    assert_eq!(sections(&s)[3], ("Spare".to_string(), vec![]));
    commit(&mut s, json!({"op": "delete_section", "section": "Middle"}));
    assert_eq!(sections(&s)[0].1, ["s1", "s2"]);
    commit(
        &mut s,
        json!({"op": "delete_section", "section": "Default Section"}),
    );
    assert_eq!(
        sections(&s)[0],
        (
            "Wrap-up".to_string(),
            vec!["s1".into(), "s2".into(), "s3".into()]
        )
    );
    commit(&mut s, json!({"op": "delete_section", "section": "Spare"}));
    commit(
        &mut s,
        json!({"op": "delete_section", "section": "Wrap-up"}),
    );
    assert!(sections(&s).is_empty());
    let pres = part_text(&s, "ppt/presentation.xml");
    assert!(
        !pres.contains("sectionLst") && !pres.contains("extLst"),
        "{pres}"
    );
    let r = refused(
        &s,
        json!({"op": "rename_section", "section": "Any", "name": "X"}),
    );
    assert_eq!(r.kind, RefusalKind::TargetNotFound);
    reopen(&s);
}

#[test]
fn custom_shows_are_set_replaced_and_removed_in_schema_order() {
    let mut s = session(harbor());
    commit(
        &mut s,
        json!({"op": "set_custom_show", "name": "Board", "slides": ["Questions", "s1"]}),
    );
    let pres = part_text(&s, "ppt/presentation.xml");
    let at = |k: &str| pres.find(k).unwrap();
    assert!(at("<p:notesSz") < at("<p:custShowLst") && at("<p:custShowLst") < at("<p:extLst"));
    let shows = s.engine().read("custom_shows", 0, 0).unwrap();
    assert_eq!(shows["custom_shows"][0]["slides"], json!(["s4", "s1"]));
    commit(
        &mut s,
        json!({"op": "set_custom_show", "name": "Board", "slides": ["s2"]}),
    );
    commit(
        &mut s,
        json!({"op": "set_custom_show", "name": "Crew", "slides": ["s3"]}),
    );
    let shows = s.engine().read("custom_shows", 0, 0).unwrap();
    assert_eq!(shows["custom_shows"][0]["slides"], json!(["s2"]));
    assert_eq!(shows["custom_shows"][1]["id"], "1");
    commit(
        &mut s,
        json!({"op": "set_custom_show", "name": "Board", "slides": []}),
    );
    commit(
        &mut s,
        json!({"op": "set_custom_show", "name": "Crew", "slides": []}),
    );
    assert!(!part_text(&s, "ppt/presentation.xml").contains("custShow"));
    reopen(&s);
}

/// A slide on "Title and Content" with a body that has its own position
/// and direct formatting, and an empty picture placeholder.
fn rebind_deck(second: &str) -> Vec<u8> {
    let body = ph(3, "Content Placeholder 2", "body", Some(1), "<a:p><a:r><a:rPr lang=\"en-US\" sz=\"1800\" b=\"1\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:latin typeface=\"Georgia\"/></a:rPr><a:t>Night shift</a:t></a:r></a:p>")
        .replace("<p:spPr/>", "<p:spPr><a:xfrm><a:off x=\"914400\" y=\"1828800\"/><a:ext cx=\"4572000\" cy=\"1371600\"/></a:xfrm></p:spPr>");
    let photo = ph(4, "Picture Placeholder 3", "pic", Some(2), "")
        .replace("<p:txBody><a:bodyPr/><a:lstStyle/></p:txBody>", "");
    with_layout(
        deck()
            .slide(&format!("{}{}{}", title("Crew rota"), body, photo))
            .slide(&title("Other"))
            .build(),
        "ppt/slideLayouts/slideLayout2.xml",
        "Wide Text",
        second,
    )
}

#[test]
fn applying_a_layout_links_placeholders_keeps_explicit_positions_and_can_reset_formatting() {
    let wide = format!(
        "{}{}",
        ph(2, "Title 1", "title", None, "<a:p/>"),
        ph(3, "Wide text", "obj", Some(5), "<a:p/>").replace(
            "<a:lstStyle/>",
            "<a:lstStyle><a:lvl1pPr><a:defRPr sz=\"2200\"/></a:lvl1pPr></a:lstStyle>"
        )
    );
    let before = rebind_deck(&wide);
    let mut s = session(before.clone());
    let r = commit(
        &mut s,
        json!({"op": "apply_layout", "slide": "Crew rota", "layout": "Wide Text", "reset_formatting": ["Content Placeholder 2"]}),
    );
    let xml = part_text(&s, "ppt/slides/slide1.xml");
    assert!(xml.contains(r#"<p:ph type="obj" idx="5"/>"#), "{xml}");
    assert!(
        xml.contains("<a:off x=\"914400\" y=\"1828800\"/>"),
        "explicit position kept"
    );
    assert!(
        !xml.contains("Georgia") && !xml.contains("sz=\"1800\"") && !xml.contains("FF0000"),
        "{xml}"
    );
    assert!(xml.contains("<a:rPr lang=\"en-US\">"), "{xml}");
    assert!(
        !xml.contains("Picture Placeholder"),
        "the empty picture placeholder goes"
    );
    assert!(xml.contains(r#"<p:ph type="title"/>"#));
    assert_eq!(items(&r, "empty_placeholder_removed").len(), 1);
    assert_eq!(items(&r, "formatting_reset").len(), 1);
    assert_eq!(items(&r, "layout")[0].after, Some(json!("Wide Text")));
    let rels = part_text(&s, "ppt/slides/_rels/slide1.xml.rels");
    assert!(rels.contains("slideLayout2.xml"), "{rels}");
    assert_eq!(
        changed_parts(&before, &bytes(&s)),
        ["ppt/slides/_rels/slide1.xml.rels", "ppt/slides/slide1.xml"]
    );
    let out = outline(&s);
    assert_eq!(out["slides"][0]["layout"], "Wide Text");
    let r = refused(
        &s,
        json!({"op": "apply_layout", "slide": "s1", "layout": "Wide Text"}),
    );
    assert!(r.why.contains("nothing to change"));
    reopen(&s);
}

#[test]
fn a_placeholder_with_content_and_no_counterpart_is_refused_until_mapped() {
    let before = rebind_deck(&ph(2, "Title 1", "title", None, "<a:p/>"));
    let mut s = session(before);
    let r = refused(
        &s,
        json!({"op": "apply_layout", "slide": "s1", "layout": "Wide Text"}),
    );
    assert_eq!(r.kind, RefusalKind::WouldBreakReferences);
    assert!(r.why.contains("Content Placeholder 2"), "{}", r.why);
    let keep = r.options[0].ops[0].clone();
    assert_eq!(keep["placeholders"]["3"], Value::Null);
    let receipt = commit(&mut s, keep);
    assert_eq!(items(&receipt, "placeholder_unlinked").len(), 1);
    let xml = part_text(&s, "ppt/slides/slide1.xml");
    assert!(xml.contains("Night shift") && xml.contains("<a:off x=\"914400\" y=\"1828800\"/>"));
    reopen(&s);
}

#[test]
fn a_placeholder_that_fits_two_slots_is_refused_with_each() {
    let two = format!(
        "{}{}{}",
        ph(2, "Title 1", "title", None, "<a:p/>"),
        ph(3, "Left", "obj", Some(5), "<a:p/>"),
        ph(4, "Right", "obj", Some(6), "<a:p/>")
    );
    let mut s = session(rebind_deck(&two));
    let r = refused(
        &s,
        json!({"op": "apply_layout", "slide": "s1", "layout": "Wide Text"}),
    );
    assert_eq!(r.kind, RefusalKind::AmbiguousTarget);
    assert_eq!(r.options.len(), 2);
    let right = r.options[1].ops[0].clone();
    assert_eq!(right["placeholders"]["3"], 6);
    commit(&mut s, right);
    assert!(part_text(&s, "ppt/slides/slide1.xml").contains(r#"<p:ph type="obj" idx="6"/>"#));
    // an explicit map to a slot the layout lacks names the slots it has
    let mut s = session(rebind_deck(&two));
    let r = refused(
        &s,
        json!({"op": "apply_layout", "slide": "s1", "layout": "Wide Text", "placeholders": {"Content Placeholder 2": 9}}),
    );
    assert!(
        r.why.contains("'Left'") && r.why.contains("'Right'"),
        "{}",
        r.why
    );
    commit(
        &mut s,
        json!({"op": "apply_layout", "slide": "s1", "layout": "Wide Text", "placeholders": {"Content Placeholder 2": "Left"}}),
    );
    reopen(&s);
}

#[test]
fn the_placeholders_read_lists_every_layout_slot_and_the_section_check_runs() {
    let s = session(harbor());
    let v = s.engine().read("placeholders", 0, 0).unwrap();
    let first = &v["placeholders"][0];
    assert_eq!(first["layout"], "layout:Title and Content");
    assert_eq!(
        first["placeholders"][1],
        json!({"type": "body", "name": "Content Placeholder 2", "idx": 1})
    );
    let report = s.verify().unwrap();
    let check = serde_json::to_value(&report).unwrap();
    assert!(check.to_string().contains("pptx.section_order"), "{check}");
    // a deck whose sections disagree with the slide order fails the check
    let swapped = SECTIONS
        .replace(r#"<p14:sldId id="258"/>"#, "X")
        .replace(r#"<p14:sldId id="259"/>"#, r#"<p14:sldId id="258"/>"#)
        .replace("X", r#"<p14:sldId id="259"/>"#);
    let bad = session(
        deck()
            .slide("")
            .slide("")
            .slide("")
            .slide("")
            .sections(&swapped)
            .build(),
    );
    let v = serde_json::to_value(bad.verify().unwrap()).unwrap();
    let c = v["checks"]
        .as_array()
        .unwrap()
        .iter()
        .find(|c| c["name"] == "pptx.section_order")
        .unwrap()
        .clone();
    assert_ne!(c["status"], "pass", "{c}");
}

#[test]
fn the_lifecycle_of_a_real_deck_keeps_every_surviving_part() {
    let name = "pptx--section-aware-slide-lifecycle--eval_fixture_04_structure.pptx";
    let before = std::fs::read(corpus(name)).unwrap();
    let mut s = session(before.clone());
    commit(
        &mut s,
        json!([
            {"op": "delete_slide", "slide": "s3"},
            {"op": "move_slide", "slide": "s3", "after": "s1", "section": "Review"},
            {"op": "duplicate_slide", "slide": "s1", "position": "end", "section": "Close"},
            {"op": "set_text", "target": {"slide": "s5", "shape": "Title 1"}, "text": "Spare slide"}
        ]),
    );
    let out = outline(&s);
    assert_eq!(out["custom_shows"][0]["slides"], json!(["s3", "s4"]));
    assert_eq!(
        out["sections"],
        json!([{"name": "Opening", "slides": ["s1"]}, {"name": "Review", "slides": ["s2", "s3"]}, {"name": "Close", "slides": ["s4", "s5"]}])
    );
    let changed = changed_parts(&before, &bytes(&s));
    for p in &changed {
        assert!(
            matches!(
                p.as_str(),
                "[Content_Types].xml"
                    | "ppt/presentation.xml"
                    | "ppt/_rels/presentation.xml.rels"
                    | "ppt/slides/slide3.xml"
                    | "ppt/slides/_rels/slide3.xml.rels"
                    | "ppt/notesSlides/notesSlide2.xml"
                    | "ppt/notesSlides/_rels/notesSlide2.xml.rels"
                    | "ppt/slides/slide4.xml"
                    | "ppt/slides/_rels/slide4.xml.rels"
            ),
            "{p} changed"
        );
    }
    reopen(&s);
}

#[test]
fn duplicating_a_real_slide_isolates_its_chart_and_notes() {
    let name = "pptx--clone-slide-with-independent-graphs--eval_fixture_04_structure.pptx";
    let before = std::fs::read(corpus(name)).unwrap();
    let mut s = session(before.clone());
    let r = commit(
        &mut s,
        json!({"op": "duplicate_slide", "slide": "Quarterly forecast"}),
    );
    assert_eq!(items(&r, "slide_added")[0].location, "s3");
    let out = outline(&s);
    assert_eq!(
        out["sections"][1]["slides"],
        json!(["s2", "s3", "s4", "s5", "s6"])
    );
    assert_eq!(out["custom_shows"][0]["slides"], json!(["s2", "s5", "s6"]));
    let charts = s.engine().read("charts", 0, 0).unwrap();
    let chart_parts: Vec<&str> = charts["charts"]
        .as_array()
        .unwrap()
        .iter()
        .filter_map(|c| c["part"].as_str())
        .collect();
    assert_eq!(chart_parts.len(), 2, "{charts}");
    assert_ne!(chart_parts[0], chart_parts[1]);
    let original = parts(&before);
    for p in changed_parts(&before, &bytes(&s)) {
        assert!(
            matches!(
                p.as_str(),
                "[Content_Types].xml" | "ppt/presentation.xml" | "ppt/_rels/presentation.xml.rels"
            ) || !original.contains_key(&p),
            "{p} of the original deck changed"
        );
    }
    let v = reopen(&s).verify().unwrap();
    assert!(v.passed);
}

#[test]
fn a_real_slide_whose_body_would_lose_its_slot_is_refused() {
    let name = "pptx--layout-rebind-with-style-preservation--eval_fixture_01_perception.pptx";
    let s = open_corpus(name);
    let r = refused(
        &s,
        json!({"op": "apply_layout", "slide": "Regional outlook", "layout": "Perception Blue Body"}),
    );
    assert_eq!(r.kind, RefusalKind::WouldBreakReferences);
    assert!(r.why.contains("Orphan Subtitle Field"), "{}", r.why);
    let r = refused(
        &s,
        json!({"op": "apply_layout", "slide": "s4", "layout": "House Blue"}),
    );
    assert!(r.why.contains("already uses"), "{}", r.why);
    let mut s = open_corpus(name);
    let receipt = commit(
        &mut s,
        json!({"op": "apply_layout", "slide": "Market outlook", "layout": "House Blue"}),
    );
    assert_eq!(
        items(&receipt, "placeholder")[0].after.as_ref().unwrap()["idx"],
        "4"
    );
}
