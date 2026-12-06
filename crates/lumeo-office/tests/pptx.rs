//! .pptx files open with the PowerPoint engine: editable, verified, saved.

#![cfg(feature = "pptx")]
use lumeo_office::{op_schema, open, open_bytes, Limits, RefusalKind};
use serde_json::json;
use std::path::PathBuf;

fn corpus(name: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../tests/corpus/paper-evals")
        .join(name)
}

const TEXT: &str = "freeze-autofit-with-explicit-sizing--eval_fixture_02_text.pptx";

#[test]
fn a_deck_opens_with_the_pptx_engine_and_saves_an_edit() {
    let dir = tempfile::tempdir().unwrap();
    let src = dir.path().join("deck.pptx");
    std::fs::copy(corpus(TEXT), &src).unwrap();
    let mut s = open(&src, Limits::default()).unwrap();
    assert_eq!(s.engine().format(), "pptx");
    assert_eq!(s.engine().op_schema()["editable"], true);
    let o = s.engine().outline(1000).unwrap();
    assert_eq!(o["slide_count"], 6);
    let rev = s.revision();
    let r = lumeo_office::commit(
        &mut s,
        &[json!({"op": "replace_text", "target": {"text": "Next steps", "slide": "s6"}, "with": "Follow-up"})],
        Some(&rev),
    )
    .unwrap();
    assert_eq!(r.items[0].location, "s6/shape:1/p1");
    assert!(s.verify().unwrap().passed);
    let out = dir.path().join("out.pptx");
    s.save(Some(&out)).unwrap();
    let again = open(&out, Limits::default()).unwrap();
    assert_eq!(
        again.engine().read("s6", 0, 0).unwrap()["title"],
        "Follow-up"
    );
    // the source is untouched
    assert_eq!(
        std::fs::read(&src).unwrap(),
        std::fs::read(corpus(TEXT)).unwrap()
    );
}

#[test]
fn the_schema_and_a_sniffed_package_use_the_engine() {
    let s = op_schema("pptx").unwrap();
    assert_eq!(s["format"], "pptx");
    assert_eq!(s["editable"], true);
    let names: Vec<&str> = s["ops"]
        .as_array()
        .unwrap()
        .iter()
        .filter_map(|o| o["op"].as_str())
        .collect();
    for op in [
        "replace_text",
        "set_text",
        "set_notes",
        "delete_shape",
        "rename_shape",
        "set_geometry",
    ] {
        assert!(names.contains(&op), "{op}");
    }
    let bytes = std::fs::read(corpus(TEXT)).unwrap();
    let s = open_bytes(bytes, "").unwrap();
    assert_eq!(s.engine().format(), "pptx");
    let r = s
        .plan(&[json!({"op": "set_value", "target": "A1", "value": 1})])
        .unwrap_err();
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    assert!(r.why.contains("pptx ops"), "{}", r.why);
}
