//! The CLI on PowerPoint tables and charts: schema, apply, read, refusals.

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

const TABLES: &str = "pptx--merge-safe-table-expansion--eval_fixture_03_objects.pptx";
const CHARTS: &str = "pptx--chart-data-update-with-isolation--eval_fixture_03_objects.pptx";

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
fn schema_shows_the_table_and_chart_ops_with_examples() {
    for op in [
        "insert_table_row",
        "insert_table_column",
        "delete_table_row",
        "delete_table_column",
        "merge_table_cells",
        "set_chart_data",
    ] {
        let (code, v) = run(&["schema", "pptx", op], None);
        assert_eq!(code, 0, "{op}: {v}");
        assert_eq!(v["example"]["op"], op);
        assert!(!v["note"].as_str().unwrap().is_empty());
    }
}

#[test]
fn a_table_grows_and_a_chart_gets_new_data_through_apply() {
    let dir = tempfile::tempdir().unwrap();
    let out = dir.path().join("table.pptx").display().to_string();
    let ops = json!([
        {"op": "insert_table_row", "target": {"slide": 1, "shape": "Regional forecast table"}, "before": 3,
         "values": ["Upland", "1", "2", "3", "4"]},
        {"op": "delete_table_column", "target": {"slide": 1, "shape": "Regional forecast table"}, "column": 2}
    ]);
    let (code, v) = run(
        &["apply", &corpus(TABLES), "-", "--out", &out],
        Some(&ops.to_string()),
    );
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["verify"], "passed");
    let (_, t) = run(&["read", &out, "s1/shape:3"], None);
    assert_eq!(t["total"], 7);
    assert_eq!(t["rows"][2]["cells"], json!(["Upland", "2", "3", "4"]));
    assert_eq!(t["rows"][0]["cells"][0]["merge"]["gridSpan"], "4");

    let out = dir.path().join("chart.pptx").display().to_string();
    let ops = json!([{"op": "set_chart_data", "target": {"slide": 4, "shape": "North forecast"},
        "categories": ["Hills", "Plains", "Shore"],
        "series": [{"name": "Plan", "values": [4, 5, 6]}, {"name": "Actual", "values": [3, 5, 7]}]}]);
    let (code, v) = run(
        &["apply", &corpus(CHARTS), "-", "--out", &out],
        Some(&ops.to_string()),
    );
    assert_eq!(code, 0, "{v}");
    assert_eq!(v["verify"], "passed");
    let (_, c) = run(&["read", &out, "s4/shape:9"], None);
    assert_eq!(c["series"][1]["name"], "Actual");
    assert_eq!(c["series"][1]["values"], json!([3, 5, 7]));
    assert_eq!(c["series"][1]["from"]["values"], "Sheet1!$C$2:$C$4");
}

#[test]
fn a_chart_op_on_a_table_is_refused_with_the_slides_charts() {
    let ops = json!([{"op": "set_chart_data", "target": {"slide": 4, "shape": "Page 4"},
        "categories": ["a"], "series": [{"name": "b", "values": [1]}]}]);
    let (code, v) = run(&["plan", &corpus(CHARTS), "-"], Some(&ops.to_string()));
    assert_eq!(code, 2, "{v}");
    assert_eq!(v["refusal"]["kind"], "invalid_op");
    assert_eq!(v["refusal"]["options"].as_array().unwrap().len(), 3, "{v}");
}
