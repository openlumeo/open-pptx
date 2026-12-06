//! The CLI importing slides between decks: import_slide, append_deck.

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

const ALPHA: &str = "pptx--whole-deck-append-template-dedup--template_alpha.pptx";
const BETA: &str = "pptx--whole-deck-append-template-dedup--template_beta.pptx";
const PAIR_SRC: &str = "cross-deck-slide-import--eval_fixture_pair_source.pptx";
const PAIR_DST: &str = "cross-deck-slide-import--eval_fixture_pair_destination.pptx";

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
fn append_deck_saves_a_verified_deck_and_leaves_the_source_alone() {
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("combined.pptx").display().to_string();
    let before = std::fs::read(corpus(BETA)).unwrap();
    let ops =
        json!([{"op": "append_deck", "source": corpus(BETA), "appearance": "source_template"}]);
    let (code, v) = run(&[
        "apply",
        &corpus(ALPHA),
        "--ops",
        &ops.to_string(),
        "--out",
        &out,
    ]);
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["verify"], "passed", "{v}");
    let imported = v["changed"]["requested"]["slide_imported"]
        .as_array()
        .unwrap();
    assert_eq!(imported.len(), 4, "{v}");
    let (code, o) = run(&["outline", &out]);
    assert_eq!(code, 0);
    assert_eq!(o["slide_count"], 7, "{o}");
    assert_eq!(std::fs::read(corpus(BETA)).unwrap(), before);
}

#[test]
fn an_ambiguous_placeholder_is_refused_with_ops_that_run_as_they_are() {
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("out.pptx").display().to_string();
    let ops = json!([{"op": "import_slide", "source": corpus(PAIR_SRC), "slide": "Partner growth plan", "appearance": "destination_layout", "layout": {"slide": "s4"}}]);
    let (code, v) = run(&["plan", &corpus(PAIR_DST), "--ops", &ops.to_string()]);
    assert_eq!(code, 2, "{v}");
    assert_eq!(v["refusal"]["kind"], "ambiguous_target", "{v}");
    let fix = &v["refusal"]["options"][0]["ops"];
    let (code, v) = run(&[
        "apply",
        &corpus(PAIR_DST),
        "--ops",
        &fix.to_string(),
        "--out",
        &out,
    ]);
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["verify"], "passed", "{v}");
}

#[test]
fn schema_shows_the_compose_ops() {
    for op in ["import_slide", "append_deck"] {
        let (code, v) = run(&["schema", "pptx", op]);
        assert_eq!(code, 0, "{v}");
        assert!(v.to_string().contains("appearance"), "{v}");
    }
}
