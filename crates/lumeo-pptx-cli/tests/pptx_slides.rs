//! The CLI on the slide lifecycle ops: apply, plan refusals with ready
//! options, schema, and the placeholders read.

#![cfg(feature = "pptx")]

use serde_json::{json, Value};
use std::path::PathBuf;
use std::process::Command;

fn corpus(name: &str) -> String {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../tests/corpus/paper-evals")
        .join(name)
        .display()
        .to_string()
}

const STRUCTURE: &str = "pptx--section-aware-slide-lifecycle--eval_fixture_04_structure.pptx";
const PERCEPTION: &str =
    "pptx--layout-rebind-with-style-preservation--eval_fixture_01_perception.pptx";

fn run(args: &[&str]) -> (i32, Value) {
    let out = Command::new(env!("CARGO_BIN_EXE_lumeo-pptx"))
        .args(args)
        .output()
        .unwrap();
    let stdout = String::from_utf8(out.stdout).unwrap();
    (
        out.status.code().unwrap(),
        serde_json::from_str(stdout.trim()).unwrap_or(Value::Null),
    )
}

#[test]
fn slides_are_deleted_moved_and_duplicated_through_the_cli() {
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("out.pptx").display().to_string();
    let ops = json!([
        {"op": "delete_slide", "slide": "s3"},
        {"op": "move_slide", "slide": "s3", "after": "s1", "section": "Review"},
        {"op": "duplicate_slide", "slide": "s4"}
    ])
    .to_string();
    let (code, v) = run(&["apply", &corpus(STRUCTURE), &ops, "--out", &out]);
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["verify"], "passed", "{v}");
    let (code, o) = run(&["outline", &out]);
    assert_eq!(code, 0);
    assert_eq!(o["slide_count"], 5);
    assert_eq!(
        o["sections"],
        json!([{"name": "Opening", "slides": ["s1"]}, {"name": "Review", "slides": ["s2", "s3"]}, {"name": "Close", "slides": ["s4", "s5"]}])
    );
    assert_eq!(o["custom_shows"][0]["slides"], json!(["s3", "s4"]));
}

#[test]
fn a_boundary_move_is_refused_with_each_section_as_a_ready_op() {
    let ops = json!([{"op": "move_slide", "slide": "s5", "after": "s1"}]).to_string();
    let (code, v) = run(&["plan", &corpus(STRUCTURE), &ops]);
    assert_eq!(code, 2, "{v}");
    assert_eq!(v["refusal"]["kind"], "ambiguous_target");
    let options = v["refusal"]["options"].as_array().unwrap();
    assert_eq!(options.len(), 2);
    assert_eq!(options[1]["ops"][0]["section"], "Review");
    let fixed = Value::Array(vec![options[1]["ops"][0].clone()]).to_string();
    let (code, v) = run(&["plan", &corpus(STRUCTURE), &fixed]);
    assert_eq!(code, 0, "{v}");
}

#[test]
fn schema_and_the_placeholders_read_describe_the_layouts() {
    let (code, v) = run(&["schema", "pptx", "apply_layout"]);
    assert_eq!(code, 0);
    assert_eq!(v["op"], "apply_layout");
    assert!(v["optional"]
        .as_array()
        .unwrap()
        .contains(&json!("placeholders")));
    let (code, v) = run(&["read", &corpus(PERCEPTION), "placeholders"]);
    assert_eq!(code, 0, "{v}");
    let house = v["placeholders"]
        .as_array()
        .unwrap()
        .iter()
        .find(|l| l["layout"].as_str().unwrap().ends_with("layout:House Blue"))
        .cloned()
        .unwrap();
    assert_eq!(house["placeholders"][0]["idx"], 4);
    assert_eq!(house["placeholders"][0]["type"], "subTitle");
}
