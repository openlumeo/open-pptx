//! Shape structure (agent C): arrange_shape, copy_shape, replace_image, the
//! pictures read and the shape-tree order check.

mod common;
use common::*;
use lumeo_core::RefusalKind;
use serde_json::{json, Value};

const CT_CHART: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
const CT_XLSX: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

/// A PNG signature and IHDR header for a picture of w x h pixels (enough
/// for the engine to recognise it and read its size).
fn png(w: u32, h: u32, tag: u8) -> Vec<u8> {
    let mut b = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR".to_vec();
    b.extend_from_slice(&w.to_be_bytes());
    b.extend_from_slice(&h.to_be_bytes());
    b.extend_from_slice(&[8, 2, 0, 0, 0, tag]);
    b
}

/// A JPEG start with a frame header for w x h pixels.
fn jpeg(w: u16, h: u16) -> Vec<u8> {
    let mut b = vec![0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x04, 0x4A, 0x46];
    b.extend_from_slice(&[0xFF, 0xC0, 0x00, 0x11, 0x08]);
    b.extend_from_slice(&h.to_be_bytes());
    b.extend_from_slice(&w.to_be_bytes());
    b.extend_from_slice(&[3, 1, 0x22, 0, 2, 0x11, 1, 3, 0x11, 1, 0xFF, 0xD9]);
    b
}

fn slide_xml(s: &lumeo_core::Session, n: usize) -> String {
    part_text(s, &format!("ppt/slides/slide{n}.xml"))
}

fn order(s: &lumeo_core::Session, slide: &str) -> Vec<(Value, Value)> {
    let v = s.engine().read(slide, 0, 0).unwrap();
    v["shapes"]
        .as_array()
        .unwrap()
        .iter()
        .filter(|x| x.get("group").is_none())
        .map(|x| (x["id"].clone(), x["z"].clone()))
        .collect()
}

fn ids(s: &lumeo_core::Session, slide: &str) -> Vec<u64> {
    order(s, slide)
        .into_iter()
        .map(|(id, _)| id.as_u64().unwrap())
        .collect()
}

// ---------------------------------------------------------------- arrange

fn four_boxes() -> Vec<u8> {
    let inner = format!(
        "{}{}",
        sp(11, "Pier", &para("pier")),
        sp(12, "Jetty", &para("jetty"))
    );
    deck()
        .slide(&format!(
            "{}{}{}{}",
            sp(2, "Sky", &para("sky")),
            sp(3, "Sea", &para("sea")),
            grp(10, "Harbor", 0, 0, 9144000, 6000000, &inner),
            sp(4, "Boat", &para("boat")),
        ))
        .slide(&sp(2, "Elsewhere", &para("other slide")))
        .build()
}

#[test]
fn arrange_moves_one_shape_and_changes_only_the_slide_part() {
    let before = four_boxes();
    let mut s = session(before.clone());
    let r = commit(
        &mut s,
        json!({"op": "arrange_shape", "target": {"slide": 1, "shape": "Boat"}, "to": "back"}),
    );
    assert_eq!(ids(&s, "s1"), [4, 2, 3, 10]);
    assert_eq!(r.items[0].what, "z_order");
    assert_eq!(r.items[0].before.as_ref().unwrap()["z"], 3);
    assert_eq!(r.items[0].after.as_ref().unwrap()["z"], 0);
    assert_eq!(
        changed_parts(&before, &s.engine().to_bytes().unwrap()),
        ["ppt/slides/slide1.xml"]
    );
    commit(
        &mut s,
        json!({"op": "arrange_shape", "target": "s1/shape:4", "to": "forward"}),
    );
    assert_eq!(ids(&s, "s1"), [2, 4, 3, 10]);
    commit(
        &mut s,
        json!({"op": "arrange_shape", "target": "s1/shape:2", "to": "front"}),
    );
    assert_eq!(ids(&s, "s1"), [4, 3, 10, 2]);
    commit(
        &mut s,
        json!({"op": "arrange_shape", "target": "s1/shape:2", "to": "backward"}),
    );
    assert_eq!(ids(&s, "s1"), [4, 3, 2, 10]);
    commit(
        &mut s,
        json!({"op": "arrange_shape", "target": "s1/shape:4", "z": 2}),
    );
    assert_eq!(ids(&s, "s1"), [3, 2, 4, 10]);
    // the moved shape is unchanged, byte for byte
    let xml = slide_xml(&s, 1);
    assert!(xml.contains(&sp(4, "Boat", &para("boat"))));
    reopen(&s);
}

#[test]
fn arrange_relative_to_another_shape_by_id_name_or_anchor() {
    let mut s = session(four_boxes());
    commit(
        &mut s,
        json!({"op": "arrange_shape", "target": "s1/shape:4", "behind": "Sea"}),
    );
    assert_eq!(ids(&s, "s1"), [2, 4, 3, 10]);
    commit(
        &mut s,
        json!({"op": "arrange_shape", "target": "s1/shape:2", "in_front_of": 10}),
    );
    assert_eq!(ids(&s, "s1"), [4, 3, 10, 2]);
    commit(
        &mut s,
        json!({"op": "arrange_shape", "target": "s1/shape:2", "behind": {"slide": "s1", "shape": "Boat"}}),
    );
    assert_eq!(ids(&s, "s1"), [2, 4, 3, 10]);
    // a shape on another slide is not a stacking neighbour
    let r = refused(
        &s,
        json!({"op": "arrange_shape", "target": "s1/shape:2", "behind": "s2/shape:2"}),
    );
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    assert!(r.why.contains("per slide"), "{}", r.why);
}

#[test]
fn inside_a_group_a_shape_is_stacked_among_its_group_members() {
    let mut s = session(four_boxes());
    commit(
        &mut s,
        json!({"op": "arrange_shape", "target": {"slide": 1, "shape": "Pier"}, "to": "front"}),
    );
    let xml = slide_xml(&s, 1);
    assert!(xml.find("Jetty").unwrap() < xml.find("Pier").unwrap());
    // the group itself did not move
    assert_eq!(ids(&s, "s1"), [2, 3, 10, 4]);
    // a reference outside the group is refused with the group as the fix
    let r = refused(
        &s,
        json!({"op": "arrange_shape", "target": "s1/shape:11", "behind": "s1/shape:2"}),
    );
    assert!(r.why.contains("its own group"), "{}", r.why);
    assert_eq!(r.options[0].ops[0]["target"], "s1/shape:10");
    // a top-level shape placed behind a group member goes behind the group
    let r = commit(
        &mut s,
        json!({"op": "arrange_shape", "target": "s1/shape:4", "behind": "s1/shape:12"}),
    );
    assert!(r.warnings.iter().any(|w| w.contains("whole group")));
    assert_eq!(ids(&s, "s1"), [2, 3, 4, 10]);
    reopen(&s);
}

#[test]
fn arrange_refuses_unclear_or_empty_moves_with_ready_options() {
    let s = session(four_boxes());
    let r = refused(
        &s,
        json!({"op": "arrange_shape", "target": "s1/shape:4", "to": "front", "z": 1}),
    );
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    // shape 4 is in front already, so "to": "front" alone would change
    // nothing: only the z move is offered
    assert_eq!(r.options.len(), 1);
    assert!(r.options[0].ops[0].get("to").is_none());
    assert_eq!(r.options[0].ops[0]["z"], 1);
    let r = refused(&s, json!({"op": "arrange_shape", "target": "s1/shape:4"}));
    // shape 4 is in front: only the moves that change something are offered
    assert!(r.options.iter().all(|o| o.ops[0]["to"] != "front"));
    assert_eq!(r.options[0].ops[0]["to"], "back");
    let r = refused(
        &s,
        json!({"op": "arrange_shape", "target": "s1/shape:4", "to": "top"}),
    );
    // "back" and "backward"; "front" and "forward" would change nothing
    assert_eq!(r.options.len(), 2);
    let r = refused(
        &s,
        json!({"op": "arrange_shape", "target": "s1/shape:4", "to": "front"}),
    );
    assert!(r.why.contains("nothing to change"), "{}", r.why);
    let r = refused(
        &s,
        json!({"op": "arrange_shape", "target": "s1/shape:4", "z": 9}),
    );
    // the last place, z 3, is where shape 4 already is: no option
    assert!(r.why.contains("z"), "{}", r.why);
    assert!(
        r.options.iter().all(|o| o.ops.is_empty()),
        "{:?}",
        r.options
    );
    let r = refused(
        &s,
        json!({"op": "arrange_shape", "target": "s1/shape:10", "behind": "s1/shape:11"}),
    );
    assert!(r.why.contains("itself"), "{}", r.why);
}

#[test]
fn a_shape_in_alternate_content_moves_with_its_fallback() {
    let alt = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:sp><p:nvSpPr><p:cNvPr id="7" name="Wave"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></mc:Choice><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="7" name="Wave"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp></mc:Fallback></mc:AlternateContent>"#;
    let mut s = session(
        deck()
            .slide(&format!(
                "{}{alt}{}",
                sp(2, "Sky", &para("sky")),
                sp(3, "Sea", &para("sea"))
            ))
            .build(),
    );
    commit(
        &mut s,
        json!({"op": "arrange_shape", "target": "s1/shape:7", "to": "back"}),
    );
    let xml = slide_xml(&s, 1);
    let ac = xml.find("<mc:AlternateContent").unwrap();
    assert!(ac < xml.find("Sky").unwrap(), "{xml}");
    assert!(xml.contains("</mc:Fallback></mc:AlternateContent>"));
    commit(
        &mut s,
        json!({"op": "arrange_shape", "target": "s1/shape:3", "behind": "s1/shape:7"}),
    );
    let xml = slide_xml(&s, 1);
    assert!(xml.find("Sea").unwrap() < xml.find("<mc:AlternateContent").unwrap());
    reopen(&s);
}

// ---------------------------------------------------------------- copy
#[test]
fn a_shape_in_alternate_content_is_copied_with_its_fallback_under_one_new_id() {
    let alt = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:sp><p:nvSpPr><p:cNvPr id="7" name="Wave"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr></p:sp></mc:Choice><mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="7" name="Wave"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr></p:sp></mc:Fallback></mc:AlternateContent>"#;
    let mut s = session(
        deck()
            .slide(&format!("{}{alt}", sp(2, "Sky", &para("sky"))))
            .slide(&sp(2, "Other", &para("other")))
            .build(),
    );
    commit(
        &mut s,
        json!({"op": "copy_shape", "target": "s1/shape:7", "to": "s2", "name": "Wave 2", "left": 1}),
    );
    let xml = slide_xml(&s, 2);
    assert_eq!(
        xml.matches(r#"<p:cNvPr id="3" name="Wave 2"/>"#).count(),
        2,
        "{xml}"
    );
    assert_eq!(
        xml.matches(r#"<a:off x="914400" y="0"/>"#).count(),
        2,
        "{xml}"
    );
    assert!(xml.contains("<mc:AlternateContent xmlns:mc="), "{xml}");
    reopen(&s);
}

fn objects() -> Vec<u8> {
    let link = r#"<p:sp><p:nvSpPr><p:cNvPr id="5" name="Source link"><a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{11111111-2222-4333-8444-555555555555}"/></a:ext></a:extLst></p:cNvPr><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId5"/></a:rPr><a:t>Tide tables</a:t></a:r></a:p></p:txBody></p:sp>"#;
    let cropped = pic(4, "Lighthouse", "rId2").replace(
        r#"<a:blip r:embed="rId2"/>"#,
        r#"<a:blip r:embed="rId2"/><a:srcRect t="10000" b="10000"/>"#,
    );
    deck()
        .slide(&sp(2, "Cover title", &para("Summary")))
        .slide_with(
            &format!(
                "{cropped}{}{link}",
                chart_frame(6, "Catch by month", "rId4")
            ),
            &[
                ("rId2", "image", "../media/image1.png"),
                ("rId4", "chart", "../charts/chart1.xml"),
                ("rId5", "hyperlink", "https://example.org/tides"),
            ],
        )
        .part("ppt/media/image1.png", "image/png", &png(400, 300, 1), &[])
        .part(
            "ppt/charts/chart1.xml",
            CT_CHART,
            CHART.as_bytes(),
            &[("rId1", "package", "../embeddings/Book1.xlsx")],
        )
        .part("ppt/embeddings/Book1.xlsx", CT_XLSX, XLSX, &[])
        .build()
}

#[test]
fn copying_a_chart_gives_the_copy_its_own_chart_and_workbook() {
    let before = objects();
    let mut s = session(before.clone());
    let r = commit(
        &mut s,
        json!({"op": "copy_shape", "target": {"slide": 2, "shape": "Catch by month"}, "to": "s1",
               "name": "Catch (summary)", "left": 0.5, "top": "2in", "width": 6, "height": 4}),
    );
    assert_eq!(r.items[0].what, "shape_copied");
    assert_eq!(r.items[0].location, "s1/shape:3");
    let pkg = s.engine().package();
    assert!(pkg.has_part("ppt/charts/chart2.xml"));
    assert!(pkg.has_part("ppt/embeddings/Book2.xlsx"));
    let rels = part_text(&s, "ppt/charts/_rels/chart2.xml.rels");
    assert!(rels.contains("../embeddings/Book2.xlsx"), "{rels}");
    let xml = slide_xml(&s, 1);
    assert!(
        xml.contains(r#"<p:cNvPr id="3" name="Catch (summary)"/>"#),
        "{xml}"
    );
    assert!(xml.contains(r#"<a:off x="457200" y="1828800"/><a:ext cx="5486400" cy="3657600"/>"#));
    let srels = part_text(&s, "ppt/slides/_rels/slide1.xml.rels");
    assert!(srels.contains("../charts/chart2.xml"), "{srels}");
    // the original and its slide are untouched
    let changed = changed_parts(&before, &s.engine().to_bytes().unwrap());
    assert!(
        !changed.contains(&"ppt/slides/slide2.xml".to_string()),
        "{changed:?}"
    );
    assert!(!changed.contains(&"ppt/charts/chart1.xml".to_string()));
    assert!(!changed.contains(&"ppt/embeddings/Book1.xlsx".to_string()));
    assert!(s.verify().unwrap().passed);
    // the workbook check has nothing to say: each chart has its own
    let v = s.engine().verify().unwrap();
    let wb = v.iter().find(|c| c.name == "pptx.chart_workbooks").unwrap();
    assert!(wb.locations.is_empty(), "{:?}", wb.locations);
    reopen(&s);
}

#[test]
fn copying_a_picture_shares_its_image_and_keeps_crop_rotation_and_links() {
    let before = objects();
    let mut s = session(before.clone());
    commit(
        &mut s,
        json!([
            {"op": "copy_shape", "target": "s2/shape:4", "to": 1, "left": 7, "top": 1},
            {"op": "copy_shape", "target": {"slide": 2, "shape": "Source link"}, "to": "s1", "name": "Tides link"},
        ]),
    );
    let xml = slide_xml(&s, 1);
    assert!(xml.contains(r#"<a:srcRect t="10000" b="10000"/>"#), "{xml}");
    assert!(xml.contains(r#"<a:off x="6400800" y="914400"/><a:ext cx="914400" cy="914400"/>"#));
    assert!(xml.contains(r#"name="Lighthouse""#) && xml.contains(r#"name="Tides link""#));
    // a fresh creation id, not the original's
    assert!(xml.contains("a16:creationId"));
    assert!(!xml.contains("{11111111-2222-4333-8444-555555555555}"));
    let rels = part_text(&s, "ppt/slides/_rels/slide1.xml.rels");
    assert!(rels.contains(r#"Target="../media/image1.png""#), "{rels}");
    assert!(rels.contains(r#"Target="https://example.org/tides" TargetMode="External""#));
    // no new picture part
    assert!(!s.engine().package().has_part("ppt/media/image2.png"));
    let v = s.engine().read("images", 0, 0).unwrap();
    assert_eq!(v["images"][0]["used_by"].as_array().unwrap().len(), 2);
    reopen(&s);
}

#[test]
fn a_copy_on_the_same_slide_gets_fresh_ids_and_a_warning() {
    let mut s = session(objects());
    let r = commit(&mut s, json!({"op": "copy_shape", "target": "s2/shape:5"}));
    assert_eq!(r.items[0].location, "s2/shape:7");
    assert!(
        r.warnings.iter().any(|w| w.contains("on top of")),
        "{:?}",
        r.warnings
    );
    assert!(
        r.warnings.iter().any(|w| w.contains("ambiguous")),
        "{:?}",
        r.warnings
    );
    assert_eq!(ids(&s, "s2"), [4, 6, 5, 7]);
    reopen(&s);
}

#[test]
fn a_group_is_copied_whole_and_a_member_is_copied_out_in_slide_coordinates() {
    let connector = r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="13" name="Rope"/><p:cNvCxnSpPr><a:stCxn id="11" idx="1"/><a:endCxn id="4" idx="3"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="1" y="1"/><a:ext cx="10" cy="10"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>"#;
    let inner = format!("{}{connector}", sp(11, "Pier", &para("pier")));
    // the group at (1in, 1in), child space at (0, 0) and half its size
    let group = r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="Harbor"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="1828800"/><a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm></p:grpSpPr>INNER</p:grpSp>"#
        .replace("INNER", &inner);
    let mut s = session(
        deck()
            .slide(&format!("{group}{}", sp(4, "Boat", &para("boat"))))
            .slide(&sp(2, "Empty", &para("empty")))
            .build(),
    );
    let r = commit(
        &mut s,
        json!([
            {"op": "copy_shape", "target": "s1/shape:10", "to": "s2", "left": 3},
            {"op": "copy_shape", "target": {"slide": "s1", "shape": "Pier"}, "to": "s2"},
        ]),
    );
    // the group copy: ids 3, 4, 5 for the group, the pier and the rope; the
    // rope's end on the pier follows the copy, its end on the boat comes loose
    let xml = slide_xml(&s, 2);
    assert!(xml.contains(r#"<p:cNvPr id="3" name="Harbor"/>"#), "{xml}");
    assert!(xml.contains(r#"<p:cNvPr id="4" name="Pier"/>"#));
    assert!(xml.contains(r#"<a:stCxn id="4" idx="1"/>"#), "{xml}");
    assert!(!xml.contains("endCxn"));
    assert!(r.items.iter().any(|i| i.what == "connector_unglued"));
    assert!(
        r.warnings.iter().any(|w| w.contains("past the edge")),
        "{:?}",
        r.warnings
    );
    assert!(xml.contains(
        r#"<a:off x="2743200" y="914400"/><a:ext cx="1828800" cy="1828800"/><a:chOff x="0" y="0"/>"#
    ));
    // the member copied out: child (1in, 5.5in) 3in x 0.5in -> slide (3in, 12in) 6in x 1in
    assert!(xml.contains(r#"<p:cNvPr id="6" name="Pier"/>"#), "{xml}");
    assert!(
        xml.contains(r#"<a:off x="2743200" y="10972800"/><a:ext cx="5486400" cy="914400"/>"#),
        "{xml}"
    );
    reopen(&s);
}

#[test]
fn copy_refuses_what_it_cannot_copy_faithfully() {
    let s = session(objects());
    let r = refused(
        &s,
        json!({"op": "copy_shape", "target": "s2/shape:4", "to": "s9"}),
    );
    assert_eq!(r.kind, RefusalKind::TargetNotFound);
    let r = refused(
        &s,
        json!({"op": "copy_shape", "target": "s2/shape:4", "width": 0}),
    );
    assert!(r.why.contains("larger than 0"));
    let r = refused(
        &s,
        json!({"op": "copy_shape", "target": "s2/shape:4", "name": ""}),
    );
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    let smart = r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Process"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="10" cy="10"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rId7" r:lo="rId7" r:qs="rId7" r:cs="rId7"/></a:graphicData></a:graphic></p:graphicFrame>"#;
    let s = session(deck().slide(smart).build());
    let r = refused(&s, json!({"op": "copy_shape", "target": "s1/shape:4"}));
    assert_eq!(r.kind, RefusalKind::UnsupportedStructure);
    assert!(r.why.contains("SmartArt"));
}

// ---------------------------------------------------------------- images

fn shared_logos() -> Vec<u8> {
    deck()
        .slide_with(
            &format!(
                "{}{}",
                pic(4, "Main logo", "rId2"),
                pic(5, "Small logo", "rId3")
            ),
            &[
                ("rId2", "image", "../media/image1.png"),
                ("rId3", "image", "../media/image1.png"),
            ],
        )
        .slide_with(
            &format!(
                "{}{}",
                pic(4, "Left logo", "rId2"),
                pic(5, "Right logo", "rId2")
            ),
            &[("rId2", "image", "../media/image1.png")],
        )
        .part("ppt/media/image1.png", "image/png", &png(400, 200, 1), &[])
        .build()
}

#[test]
fn replacing_a_shared_image_gives_only_the_target_a_new_part() {
    let dir = tempfile::tempdir().unwrap();
    let path = dir.path().join("new-logo.jpg");
    std::fs::write(&path, jpeg(800, 400)).unwrap();
    let before = shared_logos();
    let mut s = session(before.clone());
    let r = commit(
        &mut s,
        json!({"op": "replace_image", "target": {"slide": 1, "shape": "Main logo"}, "path": path.display().to_string()}),
    );
    assert_eq!(r.items[0].what, "image");
    assert_eq!(
        r.items[0].after.as_ref().unwrap()["part"],
        "ppt/media/image1.jpeg"
    );
    assert!(r.items.iter().any(|i| i.what == "image_unshared"));
    // its own relationship was retargeted: the slide XML did not change
    let changed = changed_parts(&before, &s.engine().to_bytes().unwrap());
    assert_eq!(
        changed,
        [
            "[Content_Types].xml",
            "ppt/media/image1.jpeg",
            "ppt/slides/_rels/slide1.xml.rels"
        ]
    );
    assert!(part_text(&s, "[Content_Types].xml")
        .contains(r#"<Default Extension="jpeg" ContentType="image/jpeg"/>"#));
    let rels = part_text(&s, "ppt/slides/_rels/slide1.xml.rels");
    assert!(rels.contains(r#"Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.jpeg""#), "{rels}");
    assert!(rels.contains(r#"Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png""#));
    assert_eq!(
        s.engine()
            .package()
            .part("ppt/media/image1.jpeg")
            .unwrap()
            .as_slice(),
        jpeg(800, 400).as_slice()
    );
    reopen(&s);
}

#[test]
fn two_pictures_on_one_relationship_are_split_and_a_last_user_frees_the_old_part() {
    let mut s = session(shared_logos());
    let new = png(400, 200, 2);
    let b64 = base64(&new);
    commit(
        &mut s,
        json!({"op": "replace_image", "target": "s2/shape:4", "data": b64}),
    );
    let xml = slide_xml(&s, 2);
    assert!(xml.contains(&pic(5, "Right logo", "rId2")), "{xml}");
    assert!(xml.contains(&pic(4, "Left logo", "rId3")), "{xml}");
    let rels = part_text(&s, "ppt/slides/_rels/slide2.xml.rels");
    assert!(rels.contains(r#"Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.png""#), "{rels}");
    // the same new file for the other three: the existing part is reused and
    // the old image, shown by nothing any more, is removed
    let r = commit(
        &mut s,
        json!([
            {"op": "replace_image", "target": "s2/shape:5", "data": b64},
            {"op": "replace_image", "target": "s1/shape:4", "data": b64},
            {"op": "replace_image", "target": "s1/shape:5", "data": b64},
        ]),
    );
    assert!(r
        .warnings
        .iter()
        .any(|w| w.contains("already had this image")));
    assert!(r
        .items
        .iter()
        .any(|i| i.what == "part_removed" && i.location == "ppt/media/image1.png"));
    assert!(!s.engine().package().has_part("ppt/media/image1.png"));
    assert!(!s.engine().package().has_part("ppt/media/image3.png"));
    reopen(&s);
}

#[test]
fn replace_image_refuses_non_pictures_unknown_files_and_no_change() {
    let s = session(shared_logos());
    let r = refused(
        &s,
        json!({"op": "replace_image", "target": "s1/shape:4", "data": base64(b"just some text")}),
    );
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    assert!(r.why.contains("not a PNG"), "{}", r.why);
    let r = refused(
        &s,
        json!({"op": "replace_image", "target": "s1/shape:4", "data": base64(&png(400, 200, 1))}),
    );
    assert!(r.why.contains("nothing to change"), "{}", r.why);
    let r = refused(
        &s,
        json!({"op": "replace_image", "target": "s1/shape:4", "path": "/no/such/file.png"}),
    );
    assert_eq!(r.kind, RefusalKind::IoError);
    let r = refused(&s, json!({"op": "replace_image", "target": "s1/shape:4"}));
    assert!(r.why.contains("missing"));
    let r = refused(
        &s,
        json!({"op": "replace_image", "target": "s1/shape:4", "data": base64(b"<svg xmlns='http://www.w3.org/2000/svg'/>")}),
    );
    assert_eq!(r.kind, RefusalKind::UnsupportedStructure);
    let s = session(
        deck()
            .slide_with(
                &grp(6, "Badge", 0, 0, 914400, 914400, &pic(4, "Seal", "rId2")),
                &[("rId2", "image", "../media/image1.png")],
            )
            .part("ppt/media/image1.png", "image/png", &png(10, 10, 1), &[])
            .build(),
    );
    let r = refused(
        &s,
        json!({"op": "replace_image", "target": "s1/shape:6", "data": base64(&png(10, 10, 2))}),
    );
    assert!(r.why.contains("group"));
    assert_eq!(r.options[0].ops[0]["target"], "s1/shape:4");
}

#[test]
fn an_svg_version_of_the_old_image_is_removed_and_a_stretch_is_warned() {
    let svg_pic = pic(4, "Emblem", "rId2").replace(
        r#"<a:blip r:embed="rId2"/>"#,
        r#"<a:blip r:embed="rId2"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId3"/></a:ext></a:extLst></a:blip>"#,
    );
    let mut s = session(
        deck()
            .slide_with(
                &svg_pic,
                &[
                    ("rId2", "image", "../media/image1.png"),
                    ("rId3", "image", "../media/image2.svg"),
                ],
            )
            .part("ppt/media/image1.png", "image/png", &png(100, 100, 1), &[])
            .part("ppt/media/image2.svg", "image/svg+xml", b"<svg/>", &[])
            .build(),
    );
    let r = commit(
        &mut s,
        json!({"op": "replace_image", "target": "s1/shape:4", "data": base64(&png(300, 100, 2))}),
    );
    assert!(r.items.iter().any(|i| i.what == "svg_version_removed"));
    assert!(
        r.warnings.iter().any(|w| w.contains("stretched")),
        "{:?}",
        r.warnings
    );
    assert!(!slide_xml(&s, 1).contains("svgBlip"));
    let pkg = s.engine().package();
    assert!(!pkg.has_part("ppt/media/image2.svg"));
    assert!(!pkg.has_part("ppt/media/image1.png"));
    reopen(&s);
}

// ---------------------------------------------------------------- reads, checks

#[test]
fn pictures_lists_image_crop_and_sharing() {
    let s = session(objects());
    let v = s.engine().read("pictures", 0, 0).unwrap();
    let p = &v["pictures"][0];
    assert_eq!(p["picture"], "s2/shape:4");
    assert_eq!(p["image"], "ppt/media/image1.png");
    assert_eq!(p["format"], "PNG");
    assert_eq!(p["pixels"], json!([400, 300]));
    assert_eq!(p["crop_percent"], json!({"top": 10.0, "bottom": 10.0}));
    let s = session(shared_logos());
    let v = s.engine().read("pictures", 0, 0).unwrap();
    assert_eq!(v["total"], 4);
    assert_eq!(v["pictures"][0]["shared_with"].as_array().unwrap().len(), 3);
}

#[test]
fn a_shape_tree_out_of_order_is_reported() {
    let s = session(
        deck()
            .slide(&format!(
                "{}<p:extLst/>{}",
                sp(2, "One", &para("one")),
                sp(3, "Two", &para("two"))
            ))
            .build(),
    );
    let v = s.engine().verify().unwrap();
    let c = v
        .iter()
        .find(|c| c.name == "pptx.shape_tree_order")
        .unwrap();
    assert_eq!(c.locations.len(), 1, "{:?}", c.locations);
    assert!(c.locations[0].contains("s1"));
}

// ---------------------------------------------------------------- corpus

#[test]
fn on_the_perception_deck_a_picture_goes_behind_two_same_named_text_boxes() {
    let mut s = open_corpus("group-aware-shape-targeting--eval_fixture_01_perception.pptx");
    let before = s.engine().to_bytes().unwrap();
    let r = refused(
        &s,
        json!({"op": "arrange_shape", "target": {"slide": 5, "shape": "Route label"}, "to": "back"}),
    );
    assert_eq!(r.kind, RefusalKind::AmbiguousTarget);
    commit(
        &mut s,
        json!({"op": "arrange_shape", "target": "s5/shape:10", "behind": "s5/shape:3"}),
    );
    assert_eq!(ids(&s, "s5"), [1, 2, 10, 3, 4]);
    assert_eq!(
        changed_parts(&before, &s.engine().to_bytes().unwrap()),
        ["ppt/slides/slide5.xml"]
    );
    reopen(&s);
}

#[test]
fn on_the_objects_deck_one_of_two_logos_on_one_relationship_gets_a_new_image() {
    let mut s = open_corpus("isolate-shared-image-replacement--eval_fixture_03_objects.pptx");
    let r = commit(
        &mut s,
        json!({"op": "replace_image", "target": {"slide": "s7", "shape": "Regional partner logo"}, "data": base64(&jpeg(600, 300))}),
    );
    assert!(
        r.warnings.iter().all(|w| !w.contains("stretched")),
        "{:?}",
        r.warnings
    );
    let v = s.engine().read("pictures", 0, 0).unwrap();
    let all = v["pictures"].as_array().unwrap();
    let left = all.iter().find(|p| p["picture"] == "s7/shape:4").unwrap();
    let right = all.iter().find(|p| p["picture"] == "s7/shape:5").unwrap();
    assert_eq!(left["format"], "JPEG");
    assert_eq!(right["image"], "ppt/media/image.png");
    assert_eq!(left["crop_percent"], right["crop_percent"]);
    reopen(&s);
}

fn base64(b: &[u8]) -> String {
    const T: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut out = String::new();
    for c in b.chunks(3) {
        let n = (u32::from(c[0]) << 16)
            | (u32::from(*c.get(1).unwrap_or(&0)) << 8)
            | u32::from(*c.get(2).unwrap_or(&0));
        for i in 0..4 {
            if i <= c.len() {
                out.push(T[(n >> (18 - 6 * i) & 63) as usize] as char);
            } else {
                out.push('=');
            }
        }
    }
    out
}
