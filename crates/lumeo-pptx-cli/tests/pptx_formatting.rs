//! The CLI on agent E's area: `read FILE format:ADDRESS`, `freeze_autofit`,
//! and `diff BEFORE.pptx AFTER.pptx` with its content comparison.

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

const TEXT: &str = "freeze-autofit-with-explicit-sizing--eval_fixture_02_text.pptx";

#[test]
fn read_format_shows_effective_values() {
    let (code, v) = run(&[
        "read",
        &corpus("pptx--template-format-audit--account-template.pptx"),
        "format:s1/shape:3/p2",
    ]);
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["font"], "Aptos");
    assert_eq!(v["size_pt"], 18.0);
    assert_eq!(v["color_rgb"], "7A2455");
    assert_eq!(v["bullet"]["marker"], "3.");
    let (code, v) = run(&["read", &corpus(TEXT), "format:s4/shape:3"]);
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["text_fit"]["mode"], "shrink");
    assert_eq!(v["text_fit"]["font_scale_percent"], 62.5);
    assert_eq!(v["paragraphs"][0]["displayed_size_pt"], 14.06);
    let (code, v) = run(&["read", &corpus(TEXT), "format:nowhere"]);
    assert_eq!(code, 2, "{v}");
}

#[test]
fn freeze_autofit_applies_and_verifies() {
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("out.pptx").display().to_string();
    let ops = json!([{"op": "freeze_autofit", "target": {"slide": "s4", "shape": "Delivery assumptions"}, "min_size": 14}]).to_string();
    let (code, v) = run(&["apply", &corpus(TEXT), &ops, "--out", &out]);
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["verify"], "passed");
    let (code, v) = run(&["read", &out, "format:s4/shape:4/p1"]);
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["size_pt"], 14.0);
    assert_eq!(v["line_spacing"]["percent"], 96.8);
    let (code, v) = run(&["schema", "pptx", "freeze_autofit"]);
    assert_eq!(code, 0, "{v}");
}

#[test]
fn diff_of_two_decks_adds_the_content_comparison() {
    let (code, v) = run(&[
        "diff",
        &corpus("pptx--revision-review--brand-before.pptx"),
        &corpus("pptx--revision-review--brand-after.pptx"),
        "--full",
    ]);
    assert_eq!(code, 0, "{v}");
    let changes = v["content"]["changes"].as_array().unwrap();
    assert_eq!(changes.len(), 2, "{v:#}");
    assert!(changes.iter().all(|c| c["kind"] == "list"));
    assert_eq!(changes[1]["after"][0]["font"], "Arial");
    assert_eq!(changes[1]["after"][0]["size_pt"], 16.0);
    // compact output keeps it too
    let (_, v) = run(&[
        "diff",
        &corpus("pptx--revision-review--handoff-before.pptx"),
        &corpus("pptx--revision-review--handoff-after.pptx"),
    ]);
    assert_eq!(v["content"]["same_content"], true, "{v}");
}
