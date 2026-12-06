//! delete_shape, rename_shape and set_geometry.

mod common;
use common::*;
use lumeo_core::RefusalKind;
use serde_json::json;

const CT_CHART: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

fn pictures_and_chart() -> Vec<u8> {
    deck()
        .slide_with(
            &format!(
                "{}{}{}",
                pic(4, "Logo", "rId2"),
                pic(5, "Photo", "rId3"),
                chart_frame(6, "Volumes", "rId4")
            ),
            &[
                ("rId2", "image", "../media/image1.png"),
                ("rId3", "image", "../media/image2.png"),
                ("rId4", "chart", "../charts/chart1.xml"),
            ],
        )
        .slide_with(
            &pic(4, "Logo again", "rId2"),
            &[("rId2", "image", "../media/image1.png")],
        )
        .part("ppt/media/image1.png", "image/png", PNG, &[])
        .part("ppt/media/image2.png", "image/png", PNG2, &[])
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
        .build()
}

#[test]
fn deleting_a_picture_keeps_a_file_another_slide_shows_and_drops_one_nothing_shows() {
    let mut s = session(pictures_and_chart());
    let r = commit(
        &mut s,
        json!({"op": "delete_shape", "target": {"slide": 1, "shape": "Logo"}}),
    );
    assert!(
        r.warnings
            .iter()
            .any(|w| w.contains("ppt/media/image1.png stays")),
        "{:?}",
        r.warnings
    );
    assert!(s.engine().package().has_part("ppt/media/image1.png"));
    assert!(!part_text(&s, "ppt/slides/_rels/slide1.xml.rels").contains("image1.png"));
    commit(
        &mut s,
        json!({"op": "delete_shape", "target": "s1/shape:5"}),
    );
    assert!(!s.engine().package().has_part("ppt/media/image2.png"));
    reopen(&s);
}

#[test]
fn deleting_a_chart_drops_the_chart_and_its_workbook() {
    let mut s = session(pictures_and_chart());
    let r = commit(
        &mut s,
        json!({"op": "delete_shape", "target": {"slide": "s1", "shape": "Volumes"}}),
    );
    let removed: Vec<&str> = r
        .items
        .iter()
        .filter(|i| i.what == "part_removed")
        .map(|i| i.location.as_str())
        .collect();
    assert_eq!(
        removed,
        ["ppt/charts/chart1.xml", "ppt/embeddings/Book1.xlsx"]
    );
    let pkg = s.engine().package();
    assert!(!pkg.has_part("ppt/charts/_rels/chart1.xml.rels"));
    assert!(!part_text(&s, "[Content_Types].xml").contains("chart1.xml"));
    reopen(&s);
}

#[test]
fn deleting_the_last_member_of_a_group_removes_the_group_and_connectors_come_unglued() {
    let connector = r#"<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="9" name="Link"/><p:cNvCxnSpPr><a:stCxn id="7" idx="1"/><a:endCxn id="3" idx="3"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm><a:off x="1" y="1"/><a:ext cx="10" cy="10"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom></p:spPr></p:cxnSp>"#;
    let shapes = format!(
        "{}{}{connector}",
        sp(3, "Start", &para("A")),
        grp(
            6,
            "Holder",
            0,
            0,
            914400,
            914400,
            &sp(7, "Lone", &para("B"))
        )
    );
    let mut s = session(deck().slide(&shapes).build());
    let r = commit(
        &mut s,
        json!({"op": "delete_shape", "target": {"slide": 1, "shape": "Lone"}}),
    );
    assert!(r.items.iter().any(|i| i.what == "group_removed"));
    assert!(r.items.iter().any(|i| i.what == "connector_unglued"));
    let xml = part_text(&s, "ppt/slides/slide1.xml");
    assert!(!xml.contains("Holder") && !xml.contains("stCxn"));
    assert!(xml.contains(r#"<a:endCxn id="3" idx="3"/>"#));
    reopen(&s);
}

#[test]
fn deleting_an_animated_shape_removes_its_animation() {
    let timing = r#"<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="3"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="3" grpId="0"/></p:bldLst></p:timing>"#;
    let mut s = session(
        deck()
            .slide(&format!(
                "{}{}",
                sp(3, "Fades in", &para("A")),
                sp(4, "Stays", &para("B"))
            ))
            .after_tree(timing)
            .build(),
    );
    let r = commit(
        &mut s,
        json!({"op": "delete_shape", "target": "s1/shape:3"}),
    );
    assert!(r.items.iter().any(|i| i.what == "animation_removed"));
    let xml = part_text(&s, "ppt/slides/slide1.xml");
    assert!(!xml.contains("p:timing"), "{xml}");
    reopen(&s);
}

#[test]
fn names_that_repeat_are_refused_with_each_shape_as_an_option() {
    let mut s = session(
        deck()
            .slide(&format!(
                "{}{}",
                sp(3, "Label", &para("one")),
                sp(4, "Label", &para("two"))
            ))
            .build(),
    );
    let r = refused(
        &s,
        json!({"op": "delete_shape", "target": {"slide": 1, "shape": "Label"}}),
    );
    assert_eq!(r.kind, RefusalKind::AmbiguousTarget);
    assert_eq!(r.options.len(), 2);
    assert_eq!(r.options[1].ops[0]["target"]["shape"], 4);
    // a shape is also found by its text
    commit(
        &mut s,
        json!({"op": "rename_shape", "target": {"slide": 1, "shape": "two"}, "name": "Second label"}),
    );
    assert!(
        part_text(&s, "ppt/slides/slide1.xml").contains(r#"<p:cNvPr id="4" name="Second label"/>"#)
    );
    let r = commit(
        &mut s,
        json!({"op": "rename_shape", "target": "s1/shape:3", "name": "Second label"}),
    );
    assert!(r.warnings.iter().any(|w| w.contains("ambiguous")));
}

#[test]
fn geometry_is_set_in_slide_coordinates_inside_groups_and_for_inherited_placeholders() {
    // a group at (1in, 1in) whose child space is its own size: offsets shift
    let child = sp(7, "Inner", &para("x")); // stored at (1in, 3.5in) in child space
    let shapes = format!(
        "{}{}",
        ph(2, "Body", "body", Some(1), &para("inherits its place")),
        grp(6, "Holder", 914400, 914400, 9144000, 6000000, &child)
    );
    let mut s = session(deck().slide(&shapes).build());
    let v = s.engine().read("s1", 0, 0).unwrap();
    let inner = v["shapes"]
        .as_array()
        .unwrap()
        .iter()
        .find(|x| x["name"] == "Inner")
        .unwrap()
        .clone();
    assert_eq!(inner["geometry"]["left"], 2.0, "{inner}");
    assert_eq!(inner["group"][0], "Holder");
    let body = &v["shapes"][0];
    assert_eq!(body["geometry"]["inherited_from"], "layout", "{body}");
    commit(
        &mut s,
        json!({"op": "set_geometry", "target": {"slide": 1, "shape": "Inner"}, "left": 3, "top": "2.54cm"}),
    );
    let xml = part_text(&s, "ppt/slides/slide1.xml");
    // 3in on the slide is 2in inside a group placed at 1in
    assert!(xml.contains(r#"<a:off x="1828800" y="0"/>"#), "{xml}");
    commit(
        &mut s,
        json!({"op": "set_geometry", "target": "s1/shape:2", "width": "6in"}),
    );
    let xml = part_text(&s, "ppt/slides/slide1.xml");
    assert!(xml.contains(r#"<p:spPr><a:xfrm><a:off x="838200" y="2000000"/><a:ext cx="5486400" cy="4000000"/></a:xfrm></p:spPr>"#), "{xml}");
    let r = refused(&s, json!({"op": "set_geometry", "target": "s1/shape:2"}));
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    let r = refused(
        &s,
        json!({"op": "set_geometry", "target": "s1/shape:2", "width": -1}),
    );
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    reopen(&s);
}
