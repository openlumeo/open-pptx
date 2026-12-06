//! The MIT eval fixtures in tests/corpus/paper-evals: reads, outline,
//! find, verify, and edits that must leave everything else byte-identical.

mod common;
use common::*;
use lumeo_core::RefusalKind;
use serde_json::{json, Value};

const TEXT: &str = "freeze-autofit-with-explicit-sizing--eval_fixture_02_text.pptx";
const PERCEPTION: &str = "group-aware-shape-targeting--eval_fixture_01_perception.pptx";
const OBJECTS: &str = "pptx--relationship-safe-shape-copy--eval_fixture_03_objects.pptx";
const STRUCTURE: &str = "pptx--section-aware-slide-lifecycle--eval_fixture_04_structure.pptx";

fn decks() -> Vec<std::path::PathBuf> {
    let mut v: Vec<_> = std::fs::read_dir(corpus(""))
        .unwrap()
        .flatten()
        .map(|e| e.path())
        .filter(|p| p.extension().is_some_and(|e| e == "pptx"))
        .collect();
    v.sort();
    assert!(v.len() >= 6);
    v
}

fn tokens(v: &Value) -> usize {
    serde_json::to_string(v).unwrap().len().div_ceil(4)
}

#[test]
fn every_deck_outlines_within_budget_reads_every_slide_and_verifies() {
    for p in decks() {
        let s = session(std::fs::read(&p).unwrap());
        let e = s.engine();
        for budget in [200, 600, 2000, 20_000] {
            let o = e
                .outline(budget)
                .unwrap_or_else(|r| panic!("{}: {r}", p.display()));
            assert!(tokens(&o) <= budget, "{} @{budget}", p.display());
        }
        let n = e.outline(50_000).unwrap()["slide_count"].as_u64().unwrap();
        for i in 1..=n {
            let v = e.read(&format!("s{i}"), 0, 0).unwrap();
            for shape in v["shapes"].as_array().unwrap() {
                let addr = shape["address"].as_str().unwrap();
                e.read(addr, 0, 0).unwrap_or_else(|r| panic!("{addr}: {r}"));
                e.explain(addr).unwrap();
            }
            e.read(&format!("s{i}/notes"), 0, 0).unwrap();
        }
        for list in [
            "slides",
            "sections",
            "layouts",
            "masters",
            "custom_shows",
            "notes",
            "charts",
            "images",
            "tables",
            "parts",
        ] {
            e.read(list, 0, 0).unwrap();
        }
        assert!(s.verify().unwrap().passed, "{}", p.display());
        // nothing was created by reading
        assert!(!e.package().is_dirty());
    }
}

#[test]
fn speaker_notes_change_in_place_and_no_other_slide_gains_notes() {
    let bytes = std::fs::read(corpus(TEXT)).unwrap();
    let mut s = session(bytes.clone());
    let r = commit(
        &mut s,
        json!({"op": "set_notes", "slide": "Internal review", "text": "Internal review: next quarter only"}),
    );
    assert_eq!(r.items.len(), 1);
    let out = s.engine().to_bytes().unwrap();
    assert_eq!(
        changed_parts(&bytes, &out),
        ["ppt/notesSlides/notesSlide5.xml"]
    );
    let xml = part_text(&s, "ppt/notesSlides/notesSlide5.xml");
    // the bold teal prefix keeps its run; the new words take the plain run
    assert!(xml.contains(r#"<a:r><a:rPr sz="1800" b="1"><a:solidFill><a:srgbClr val="0F766E"/></a:solidFill></a:rPr><a:t>Internal review: </a:t></a:r><a:r><a:t>next quarter only</a:t></a:r>"#), "{xml}");
    // the same through replace_text on the notes
    let mut s2 = session(bytes);
    commit(
        &mut s2,
        json!({"op": "replace_text", "target": {"text": "Internal review: ", "slide": "Internal review", "shape": "notes"}, "with": "Internal review - "}),
    );
    assert!(
        part_text(&s2, "ppt/notesSlides/notesSlide5.xml").contains("<a:t>Internal review - </a:t>")
    );
    // the slide without notes is still without
    let v = s2.engine().read("slides", 0, 0).unwrap();
    assert_eq!(v["slides"][5]["notes"], false);
}

#[test]
fn text_inside_nested_groups_is_edited_and_a_shape_is_deleted_without_touching_anything_else() {
    let bytes = std::fs::read(corpus(PERCEPTION)).unwrap();
    let mut s = session(bytes.clone());
    // the label is two runs: bold "ACME " and plain "ARR"
    commit(
        &mut s,
        json!([
            {"op": "replace_text", "target": {"text": "ACME ARR", "slide": 2}, "with": "NORTHSTAR ARR"},
            {"op": "delete_shape", "target": {"slide": "s2", "shape": "Old account caption"}}
        ]),
    );
    let out = s.engine().to_bytes().unwrap();
    assert_eq!(changed_parts(&bytes, &out), ["ppt/slides/slide2.xml"]);
    let xml = part_text(&s, "ppt/slides/slide2.xml");
    assert!(
        xml.contains(r#"<a:rPr sz="2250" b="1">"#) && xml.contains("<a:t>NORTHSTAR </a:t>"),
        "{xml}"
    );
    assert!(!xml.contains("Old account caption"));
    let v = s.engine().read("s2/shape:4", 0, 0).unwrap();
    assert_eq!(
        v["group"],
        json!(["Account diagram", "Inner Inspection Group"])
    );
    assert_eq!(v["paragraphs"][0]["runs"][0]["format"]["bold"], true);
}

#[test]
fn duplicate_names_are_refused_with_each_shape() {
    let s = open_corpus(PERCEPTION);
    let r = refused(
        &s,
        json!({"op": "rename_shape", "target": {"slide": 5, "shape": "Route label"}, "name": "x"}),
    );
    assert_eq!(r.kind, RefusalKind::AmbiguousTarget);
    assert_eq!(r.options.len(), 3, "{r:?}");
    for o in &r.options {
        assert!(s.plan(&o.ops).is_ok(), "{}", o.label);
    }
}

#[test]
fn find_counts_exact_hits_and_lists_variants_apart() {
    let s = open_corpus(PERCEPTION);
    let v = s.engine().find("acme", &json!({})).unwrap();
    assert_eq!(v["count"], 0);
    assert!(v["variants"].as_array().unwrap().len() >= 5);
    let v = s.engine().find("ACME", &json!({"slide": 2})).unwrap();
    assert_eq!(v["count"], 3, "{v}");
    let v = s
        .engine()
        .find("ACME", &json!({"slide": 2, "shape": "Perception Table"}))
        .unwrap();
    assert_eq!(v["matches"][0]["at"], "s2/shape:13/r2/c3/p1");
    assert!(s
        .engine()
        .find("x", &json!({"story": 1, "bogus": 1}))
        .is_err());
}

#[test]
fn sections_custom_shows_charts_images_and_tables_are_listed() {
    let s = open_corpus(STRUCTURE);
    let o = s.engine().outline(4000).unwrap();
    assert_eq!(o["sections"][1]["name"], "Review");
    assert_eq!(o["custom_shows"][0]["slides"], json!(["s2", "s3", "s5"]));
    let s = open_corpus(OBJECTS);
    let charts = s.engine().read("charts", 0, 0).unwrap();
    assert_eq!(charts["total"], 7);
    assert!(charts["charts"]
        .as_array()
        .unwrap()
        .iter()
        .any(|c| c["workbook"].is_null()));
    let images = s.engine().read("images", 0, 0).unwrap();
    assert_eq!(images["images"][0]["shared"], true);
    let t = s.engine().read("tables", 0, 0).unwrap();
    let addr = t["tables"][0]["table"].as_str().unwrap().to_string();
    let grid = s.engine().read(&addr, 0, 0).unwrap();
    assert!(grid["rows"].as_array().unwrap().len() >= 2, "{grid}");
    let cell = s.engine().read(&format!("{addr}/r2/c1"), 0, 0).unwrap();
    assert!(cell["paragraphs"].is_array());
}

#[test]
fn bad_addresses_and_targets_say_what_exists() {
    let s = open_corpus(TEXT);
    let e = s.engine();
    assert_eq!(
        e.read("s99", 0, 0).unwrap_err().kind,
        RefusalKind::TargetNotFound
    );
    assert_eq!(
        e.read("s2/shape:999", 0, 0).unwrap_err().kind,
        RefusalKind::TargetNotFound
    );
    assert_eq!(
        e.read("nonsense", 0, 0).unwrap_err().kind,
        RefusalKind::TargetNotFound
    );
    // a title reads as its slide
    assert_eq!(e.read("Next steps", 0, 0).unwrap()["slide"], "s6");
    let r = refused(
        &s,
        json!({"op": "set_text", "target": {"slide": "Next stepz", "shape": 2}, "text": "x"}),
    );
    assert_eq!(r.kind, RefusalKind::TargetNotFound);
    assert!(r.options.iter().any(|o| o.label.contains("s6")), "{r:?}");
}
