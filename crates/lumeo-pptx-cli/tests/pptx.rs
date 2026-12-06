//! The CLI on PowerPoint decks: outline, read, find, plan, apply, schema.

#![cfg(feature = "pptx")]

use serde_json::{json, Value};
use std::io::Write;
use std::path::PathBuf;
use std::process::{Command, Stdio};

fn corpus(name: &str) -> String {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../tests/corpus/paper-evals")
        .join(name)
        .display()
        .to_string()
}

const TEXT: &str = "freeze-autofit-with-explicit-sizing--eval_fixture_02_text.pptx";
const PERCEPTION: &str = "group-aware-shape-targeting--eval_fixture_01_perception.pptx";

fn run(args: &[&str], stdin: Option<&str>) -> (i32, Value) {
    let mut child = Command::new(env!("CARGO_BIN_EXE_lumeo-pptx"))
        .args(args)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .unwrap();
    if let Some(s) = stdin {
        child.stdin.take().unwrap().write_all(s.as_bytes()).unwrap();
    } else {
        drop(child.stdin.take());
    }
    let out = child.wait_with_output().unwrap();
    let stdout = String::from_utf8(out.stdout).unwrap();
    (
        out.status.code().unwrap(),
        serde_json::from_str(stdout.trim()).unwrap_or(Value::Null),
    )
}

#[test]
fn outline_read_and_find_on_a_deck() {
    let (code, v) = run(&["outline", &corpus(TEXT)], None);
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["format"], "pptx");
    assert_eq!(v["slides"][4]["title"], "Internal review");
    let (code, v) = run(&["read", &corpus(PERCEPTION), "s2/shape:16"], None);
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["kind"], "group");
    assert_eq!(v["total"], 2);
    let (code, v) = run(&["find", &corpus(PERCEPTION), "ACME", "--slide", "5"], None);
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["count"], 2);
}

#[test]
fn apply_edits_notes_and_a_refusal_offers_commands_and_ops() {
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("out.pptx").display().to_string();
    let ops = json!([{"op": "set_notes", "slide": "Internal review", "text": "Internal review: updated"}]);
    let (code, v) = run(
        &["apply", &corpus(TEXT), "-", "--out", &out],
        Some(&ops.to_string()),
    );
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["verify"], "passed");
    assert_eq!(
        v["changed"]["requested"]["text"][0]
            .as_str()
            .map(|s| s.contains("s5/notes/p1")),
        Some(true),
        "{v}"
    );
    let (_, notes) = run(&["read", &out, "s5/notes"], None);
    assert_eq!(notes["paragraphs"][0]["text"], "Internal review: updated");
    // ambiguous: every candidate is an op to run
    let ops = json!([{"op": "rename_shape", "target": {"slide": 5, "shape": "Route label"}, "name": "x"}]);
    let (code, v) = run(&["plan", &corpus(PERCEPTION), "-"], Some(&ops.to_string()));
    assert_eq!(code, 2);
    assert_eq!(v["refusal"]["kind"], "ambiguous_target");
    assert_eq!(v["refusal"]["options"].as_array().unwrap().len(), 3);
}

#[test]
fn schema_lists_the_pptx_ops_and_shows_one() {
    let (code, v) = run(&["schema", "pptx"], None);
    assert_eq!(code, 0);
    let ops = v["ops"].as_array().unwrap();
    assert!(
        ops.iter().any(|o| o
            .as_str()
            .unwrap()
            .starts_with("set_notes {slide, text?, paragraphs?}")),
        "{v}"
    );
    let (code, v) = run(&["schema", "set_notes"], None);
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["op"], "set_notes");
    assert_eq!(v["required"], json!(["slide"]));
    let (_, help) = {
        let out = Command::new(env!("CARGO_BIN_EXE_lumeo-pptx"))
            .arg("--help")
            .output()
            .unwrap();
        (0, String::from_utf8(out.stdout).unwrap())
    };
    for (op, _, _) in lumeo_pptx::op_fields() {
        assert!(help.split_whitespace().any(|w| w == op), "{op} in --help");
    }
}

#[test]
fn find_shape_digits_name_a_shape_id() {
    // `--shape 1` is the shape with PowerPoint id 1, as `"shape": 1` is in an op.
    let f = corpus("pptx--relationship-safe-shape-copy--eval_fixture_03_objects.pptx");
    let (code, v) = run(
        &["find", &f, "forecast", "--slide", "s4", "--shape", "1"],
        None,
    );
    assert_eq!(code, 0, "{v}");
    assert!(v["count"].as_u64().unwrap() >= 1, "{v}");
}

#[test]
fn add_slide_on_a_layout_no_slide_uses_warns_that_it_may_not_match() {
    let f = corpus("pptx--section-aware-slide-lifecycle--eval_fixture_04_structure.pptx");
    let unused = r#"[{"op":"add_slide","layout":"Title and Content","title":"Tide log"}]"#;
    let (code, v) = run(&["plan", &f, unused], None);
    assert_eq!(code, 0, "{v}");
    let w = v["warnings"].to_string();
    assert!(
        w.contains("no other slide uses layout 'Title and Content'"),
        "{v}"
    );
    assert!(w.contains("duplicate_slide"), "{v}");
    let used = r#"[{"op":"add_slide","layout":"Title Only","title":"Tide log"}]"#;
    let (code, v) = run(&["plan", &f, used], None);
    assert_eq!(code, 0, "{v}");
    assert!(
        !v["warnings"].to_string().contains("no other slide uses"),
        "{v}"
    );
}
