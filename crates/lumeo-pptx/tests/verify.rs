//! verify: problems a deck arrives with are warnings; problems an edit
//! introduces fail.

mod common;
use common::*;
use lumeo_core::CheckStatus;
use lumeo_pptx::PptxEngine;
use serde_json::json;

fn status(s: &lumeo_core::Session, name: &str) -> CheckStatus {
    s.verify()
        .unwrap()
        .checks
        .into_iter()
        .find(|c| c.name == name)
        .unwrap_or_else(|| panic!("no check {name}"))
        .status
}

#[test]
fn a_deck_that_arrives_with_repeated_shape_ids_warns_and_an_edit_that_breaks_a_reference_fails() {
    let mut s = session(
        deck()
            .slide(&format!(
                "{}{}",
                sp(3, "One", &para("a")),
                sp(3, "Two", &para("b"))
            ))
            .build(),
    );
    assert_eq!(status(&s, "pptx.shape_ids"), CheckStatus::Warn);
    assert!(s.verify().unwrap().passed);
    commit(
        &mut s,
        json!({"op": "rename_shape", "target": {"slide": 1, "shape": "Two"}, "name": "Second"}),
    );
    let v = s.verify().unwrap();
    assert!(v.passed, "{v:?}");
    assert_eq!(status(&s, "pptx.shape_ids"), CheckStatus::Warn);
    // a reference to a relationship the slide does not have
    s.amend(|e, _| {
        let e = (e as &mut dyn std::any::Any)
            .downcast_mut::<PptxEngine>()
            .unwrap();
        let doc = e.doc_mut("ppt/slides/slide1.xml").unwrap();
        let tree = lumeo_pptx::shapes::sp_tree(doc).unwrap();
        let x = doc.new_element(tree, lumeo_pptx::names::P, "custDataLst", "p");
        let t = doc.new_element(tree, lumeo_pptx::names::P, "tags", "p");
        doc.set_attr(t, lumeo_pptx::names::R, "id", "r", "rId77");
        doc.append(x, t);
        doc.append(tree, x);
        e.flush()
    })
    .unwrap();
    assert_eq!(status(&s, "pptx.relationship_ids"), CheckStatus::Fail);
    assert!(!s.verify().unwrap().passed);
    let _ = s.engine().outline(500).unwrap();
}

#[test]
fn shared_chart_workbooks_are_a_warning() {
    let ct = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
    let s = session(
        deck()
            .slide_with(
                &format!(
                    "{}{}",
                    chart_frame(4, "A", "rId2"),
                    chart_frame(5, "B", "rId3")
                ),
                &[
                    ("rId2", "chart", "../charts/chart1.xml"),
                    ("rId3", "chart", "../charts/chart2.xml"),
                ],
            )
            .part(
                "ppt/charts/chart1.xml",
                ct,
                CHART.as_bytes(),
                &[("rId1", "package", "../embeddings/Book1.xlsx")],
            )
            .part(
                "ppt/charts/chart2.xml",
                ct,
                CHART.as_bytes(),
                &[("rId1", "package", "../embeddings/Book1.xlsx")],
            )
            .part("ppt/embeddings/Book1.xlsx", "x", XLSX, &[])
            .build(),
    );
    assert_eq!(status(&s, "pptx.chart_workbooks"), CheckStatus::Warn);
    assert!(s.verify().unwrap().passed);
}
