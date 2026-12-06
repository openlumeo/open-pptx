//! The CLI on the shape-structure ops: schema, plan and apply of
//! arrange_shape, copy_shape and replace_image, and the pictures read.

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

const PERCEPTION: &str = "group-aware-shape-targeting--eval_fixture_01_perception.pptx";
const OBJECTS: &str = "isolate-shared-image-replacement--eval_fixture_03_objects.pptx";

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
fn schema_lists_the_shape_ops_with_examples() {
    for op in ["arrange_shape", "copy_shape", "replace_image"] {
        let (code, v) = run(&["schema", "pptx", op]);
        assert_eq!(code, 0, "{v}");
        assert!(v.to_string().contains(op), "{v}");
    }
}

#[test]
fn arrange_on_a_deck_and_a_refusal_lists_the_same_named_shapes() {
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("out.pptx").display().to_string();
    let ops = json!([{"op": "arrange_shape", "target": {"slide": "s5", "shape": "Route label"}, "behind": "s5/shape:3"}]).to_string();
    let (code, v) = run(&["plan", &corpus(PERCEPTION), &ops]);
    assert_eq!(code, 2, "{v}");
    assert_eq!(v["refusal"]["kind"], "ambiguous_target");
    // three shapes share the name; shape 3 cannot go behind itself, so the
    // refusal offers the other two
    assert_eq!(v["refusal"]["options"].as_array().unwrap().len(), 2);
    let ops = json!([{"op": "arrange_shape", "target": "s5/shape:10", "behind": "s5/shape:3"}])
        .to_string();
    let (code, v) = run(&["apply", &corpus(PERCEPTION), &ops, "--out", &out]);
    assert_eq!(code, 0, "{v}");
    let (code, v) = run(&["read", &out, "s5"]);
    assert_eq!(code, 0, "{v}");
    let order: Vec<u64> = v["shapes"]
        .as_array()
        .unwrap()
        .iter()
        .map(|s| s["id"].as_u64().unwrap())
        .collect();
    assert_eq!(order, [1, 2, 10, 3, 4]);
}

#[test]
fn copy_and_replace_on_the_objects_deck() {
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("out.pptx").display().to_string();
    // a JPEG start with a 600 x 300 frame header
    let mut jpeg = vec![0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x04, 0x4A, 0x46];
    jpeg.extend_from_slice(&[0xFF, 0xC0, 0x00, 0x11, 0x08, 0x01, 0x2C, 0x02, 0x58]);
    jpeg.extend_from_slice(&[3, 1, 0x22, 0, 2, 0x11, 1, 3, 0x11, 1, 0xFF, 0xD9]);
    let img = dir.path().join("badge.jpg");
    std::fs::write(&img, &jpeg).unwrap();
    let ops = json!([
        {"op": "copy_shape", "target": {"slide": "s2", "shape": "Primary partner logo"}, "to": "s1", "name": "Cover badge", "left": 9, "top": 0.4, "width": 2, "height": 1},
        {"op": "replace_image", "target": {"slide": "s1", "shape": "Cover badge"}, "path": img.display().to_string()},
    ])
    .to_string();
    let (code, v) = run(&["apply", &corpus(OBJECTS), &ops, "--out", &out]);
    assert_eq!(code, 0, "{v}");
    let (code, v) = run(&["read", &out, "pictures"]);
    assert_eq!(code, 0, "{v}");
    let all = v["pictures"].as_array().unwrap();
    let badge = all.iter().find(|p| p["name"] == "Cover badge").unwrap();
    assert_eq!(badge["format"], "JPEG");
    assert!(badge.get("shared_with").is_none(), "{badge}");
    let logo = all
        .iter()
        .find(|p| p["name"] == "Primary partner logo")
        .unwrap();
    assert_eq!(logo["image"], "ppt/media/image.png");
    assert_eq!(badge["crop_percent"], logo["crop_percent"]);
    let (code, v) = run(&["verify", &out]);
    assert_eq!(code, 0, "{v}");
}
