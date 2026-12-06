//! The op table.
//!
//! Every op is an [`OpSpec`] in the `OPS` list of one feature file. To add an
//! op: write its function in the file of its feature area and add its
//! `OpSpec` to that file's `OPS`. Nothing else needs to change: the
//! dispatcher, `schema`, the field check and the CLI help read [`GROUPS`].
//!
//! | file          | feature area                                             |
//! |---------------|----------------------------------------------------------|
//! | `text.rs`     | `replace_text`, `set_text` (formatting ops join here)     |
//! | `notes.rs`    | `set_notes`                                              |
//! | `edit.rs`     | `delete_shape`, `rename_shape`, `set_geometry`           |
//! | `slides.rs`   | slide lifecycle: delete, move, add, sections, custom shows, clone, apply layout |
//! | `compose.rs`  | import a slide from another deck, append a deck          |
//! | `shapes.rs`   | z-order, copy shape, replace image                       |
//! | `tables.rs`   | table rows, columns, merges                              |
//! | `charts.rs`   | chart data with its embedded workbook and cache          |
//! | `autofit.rs`  | `freeze_autofit` (text sizing of shrink-to-fit text)     |
//!
//! What the dispatcher does for every op, so an op function does not:
//! - rejects unknown and missing fields (`invalid_op`), and op fields put
//!   inside an anchor;
//! - refuses strings with characters XML cannot hold;
//! - writes edited parts back to the package (in `PptxEngine::apply`).

mod autofit;
mod charts;
mod compose;
mod edit;
mod notes;
mod shapes;
mod slides;
mod tables;
mod text;

use crate::address::ANCHOR_FIELDS;
use crate::normalize::distance;
use crate::{invalid, PptxEngine};
use lumeo_core::{Cause, FixOption, ItemChange, Receipt, Result};
use serde_json::{json, Value};

pub struct OpSpec {
    pub name: &'static str,
    pub required: &'static [&'static str],
    pub optional: &'static [&'static str],
    pub run: fn(&mut PptxEngine, &Value, &mut OpCtx) -> Result<()>,
    /// One example op as JSON text (shown by `schema`). Invented text only.
    pub example: &'static str,
    /// The op's rules in a sentence or two, written for a model.
    pub note: &'static str,
}

/// Every op group. Each feature file owns one entry.
const GROUPS: &[&[OpSpec]] = &[
    text::OPS,
    notes::OPS,
    edit::OPS,
    slides::OPS,
    compose::OPS,
    shapes::OPS,
    tables::OPS,
    charts::OPS,
    autofit::OPS,
];

/// Fields every op takes besides its own.
const COMMON: &[&str] = &["op", "id"];

fn specs() -> impl Iterator<Item = &'static OpSpec> {
    GROUPS.iter().flat_map(|g| g.iter())
}

/// What an op function reports through.
pub struct OpCtx<'a> {
    /// Index of the op in the submitted list.
    pub index: usize,
    pub receipt: &'a mut Receipt,
}

impl OpCtx<'_> {
    fn item(
        &mut self,
        location: String,
        what: &str,
        before: Option<Value>,
        after: Option<Value>,
        cause: Cause,
    ) {
        self.receipt.items.push(ItemChange {
            location,
            what: what.to_string(),
            before,
            after,
            cause,
            op: Some(self.index),
        });
    }
    /// A change the op was asked to make.
    pub fn requested(
        &mut self,
        location: impl Into<String>,
        what: &str,
        before: Option<Value>,
        after: Option<Value>,
    ) {
        self.item(location.into(), what, before, after, Cause::Requested);
    }
    /// A change that follows from the requested one and deserves a look.
    pub fn side_effect(
        &mut self,
        location: impl Into<String>,
        what: &str,
        before: Option<Value>,
        after: Option<Value>,
    ) {
        self.item(location.into(), what, before, after, Cause::SideEffect);
    }
    /// Addresses that now name something else (slides after a move).
    pub fn shifted(
        &mut self,
        location: impl Into<String>,
        what: &str,
        before: Option<Value>,
        after: Option<Value>,
    ) {
        self.item(location.into(), what, before, after, Cause::Shifted);
    }
    /// Rewritten so it keeps pointing at the same thing.
    pub fn repaired(
        &mut self,
        location: impl Into<String>,
        what: &str,
        before: Option<Value>,
        after: Option<Value>,
    ) {
        self.item(location.into(), what, before, after, Cause::Repaired);
    }
    pub fn warn(&mut self, message: impl Into<String>) {
        let m = message.into();
        if !self.receipt.warnings.contains(&m) {
            self.receipt.warnings.push(m);
        }
    }
}

fn example_of(spec: &OpSpec) -> Value {
    serde_json::from_str(spec.example).unwrap_or_else(|_| json!({"op": spec.name}))
}

fn check_fields(op: &Value) -> Result<&'static OpSpec> {
    let names = || specs().map(|s| s.name).collect::<Vec<_>>().join(", ");
    let obj = op.as_object().ok_or_else(|| {
        invalid("each op must be a JSON object like {\"op\": \"replace_text\", ...}")
    })?;
    let name = obj
        .get("op")
        .and_then(Value::as_str)
        .ok_or_else(|| invalid(format!("missing \"op\"; pptx ops: {}", names())))?;
    let Some(spec) = specs().find(|s| s.name == name) else {
        let typed = name.to_ascii_lowercase().replace('-', "_");
        let near = specs()
            .map(|s| (distance(&typed, s.name), s))
            .filter(|(d, s)| *d <= 3 && d * 3 <= s.name.len())
            .min_by_key(|(d, _)| *d);
        return Err(match near {
            Some((_, s)) => {
                let fits = obj.keys().all(|k| {
                    COMMON.contains(&k.as_str())
                        || s.required.contains(&k.as_str())
                        || s.optional.contains(&k.as_str())
                });
                let mut r = invalid(format!("unknown op '{name}'. Did you mean '{}'?", s.name));
                if fits {
                    let mut fixed = op.clone();
                    fixed["op"] = json!(s.name);
                    r = r.with_option(FixOption::ops(format!("Use op '{}'", s.name), vec![fixed]));
                }
                r
            }
            None => invalid(format!("unknown op '{name}'. pptx ops: {}", names())),
        }
        .at("op"));
    };
    let fields = || {
        spec.required
            .iter()
            .map(|f| f.to_string())
            .chain(spec.optional.iter().map(|f| format!("{f}?")))
            .collect::<Vec<_>>()
            .join(", ")
    };
    for k in obj.keys() {
        let k = k.as_str();
        if !(COMMON.contains(&k) || spec.required.contains(&k) || spec.optional.contains(&k)) {
            return Err(invalid(format!(
                "unknown field '{k}' for op '{name}'. Its fields: {}",
                fields()
            ))
            .at(k.to_string())
            .with_option(FixOption::call(
                format!("See op '{name}' with an example"),
                json!({"tool": "schema", "op": name}),
            )));
        }
    }
    for r in spec.required {
        if obj.get(*r).is_none_or(Value::is_null) {
            return Err(invalid(format!(
                "op '{name}' needs \"{r}\". Its fields: {}. Example: {}",
                fields(),
                example_of(spec)
            ))
            .at(r.to_string()));
        }
    }
    Ok(spec)
}

/// A character XML 1.0 cannot hold: C0 controls other than TAB, LF, CR and
/// the vertical tab (which ops read as a line break), and U+FFFE / U+FFFF.
fn not_xml_char(c: char) -> bool {
    (c < ' ' && !matches!(c, '\t' | '\n' | '\r' | '\u{b}')) || matches!(c, '\u{fffe}' | '\u{ffff}')
}

fn find_not_xml(v: &Value, path: &str) -> Option<String> {
    match v {
        Value::String(s) => s.chars().any(not_xml_char).then(|| path.to_string()),
        Value::Array(a) => a
            .iter()
            .enumerate()
            .find_map(|(i, x)| find_not_xml(x, &format!("{path}[{i}]"))),
        Value::Object(m) => m.iter().find_map(|(k, x)| {
            let p = if path.is_empty() {
                k.clone()
            } else {
                format!("{path}.{k}")
            };
            find_not_xml(x, &p)
        }),
        _ => None,
    }
}

fn strip_not_xml(v: &Value) -> Value {
    match v {
        Value::String(s) => Value::String(s.chars().filter(|&c| !not_xml_char(c)).collect()),
        Value::Array(a) => Value::Array(a.iter().map(strip_not_xml).collect()),
        Value::Object(m) => Value::Object(
            m.iter()
                .map(|(k, x)| (k.clone(), strip_not_xml(x)))
                .collect(),
        ),
        other => other.clone(),
    }
}

fn check_xml_chars(op: &Value) -> Result<()> {
    let Some(path) = find_not_xml(op, "") else {
        return Ok(());
    };
    Err(invalid(format!(
        "\"{path}\" holds a control character (or U+FFFE / U+FFFF) that a PowerPoint file cannot store: XML allows only TAB, line feed and carriage return below U+0020. Remove it; for a line break use \\n"
    ))
    .at(path)
    .with_option(FixOption::ops(
        "The same op without those characters",
        vec![strip_not_xml(op)],
    )))
}

/// An op field written inside an anchor (`"target": {"text": "x", "all":
/// true}`) is refused with the op that has it in its place, ready to run.
fn misplaced_fields(op: &Value, spec: &OpSpec) -> Result<()> {
    for field in ["target", "slide"] {
        let Some(Value::Object(m)) = op.get(field) else {
            continue;
        };
        let moved: Vec<&String> = m
            .keys()
            .filter(|k| {
                !ANCHOR_FIELDS.contains(&k.as_str())
                    && (spec.optional.contains(&k.as_str()) || spec.required.contains(&k.as_str()))
                    && op.get(k.as_str()).is_none()
            })
            .collect();
        if moved.is_empty() {
            continue;
        }
        let mut fixed = op.clone();
        let mut anchor = m.clone();
        for k in &moved {
            if let Some(v) = anchor.remove(k.as_str()) {
                fixed[k.as_str()] = v;
            }
        }
        fixed[field] = Value::Object(anchor);
        let names: Vec<String> = moved.iter().map(|k| format!("\"{k}\"")).collect();
        return Err(invalid(format!(
            "{} belongs to the op, not inside \"{field}\" (an anchor takes {})",
            names.join(", "),
            ANCHOR_FIELDS.join(", ")
        ))
        .at(format!("{field}.{}", moved[0]))
        .with_option(FixOption::ops(
            "The same op with it in its place",
            vec![fixed],
        )));
    }
    Ok(())
}

pub(crate) fn apply_op(
    engine: &mut PptxEngine,
    op: &Value,
    index: usize,
    receipt: &mut Receipt,
) -> Result<()> {
    let spec = check_fields(op)?;
    misplaced_fields(op, spec)?;
    check_xml_chars(op)?;
    let mut ctx = OpCtx { index, receipt };
    (spec.run)(engine, op, &mut ctx)
}

/// Every op with its required and optional field names (besides `op` and
/// `id`).
pub fn op_fields() -> Vec<(&'static str, Vec<&'static str>, Vec<&'static str>)> {
    specs()
        .map(|s| (s.name, s.required.to_vec(), s.optional.to_vec()))
        .collect()
}

pub fn op_schema() -> Value {
    let ops: Vec<Value> = specs()
        .map(|s| {
            let mut e = example_of(s);
            e["note"] = json!(s.note);
            e
        })
        .collect();
    let lists: serde_json::Map<String, Value> = crate::read::targets()
        .map(|t| (t.name.to_string(), json!(t.about)))
        .collect();
    json!({
        "format": "pptx",
        "editable": true,
        "ops": ops,
        "targets": {
            "address": ["s3", "s3/shape:7", "s3/shape:7/p2", "s3/shape:9/r2/c3", "s3/shape:9/r2/c3/p1", "s3/notes", "s3/notes/p1", "layout:NAME", "layout:NAME/shape:2", "master:1", "master:2/layout:NAME"],
            "anchor": {"slide": "s3 | 3 | the slide's title", "shape": "7 | shape:7 | the shape's name | its text | notes", "text": "words to find", "in": "an address to search in (s3, s3/shape:7, s3/notes)", "occurrence": 2, "match": "exact | normalized"},
            "read": {
                "content": ["s3 (a slide and its shapes)", "s3/shape:7 (a shape's paragraphs and runs)", "s3/shape:7/p2", "s3/shape:9 (a table)", "s3/shape:9/r2/c3", "s3/notes", "layout:NAME", "master:N", "part:NAME", "format:s3/shape:7 (effective formatting: font, size, color as RGB, list markers, spacing, fill and outline, each with where it comes from; also format:s3, format:s3/shape:7/p2)"],
                "lists": lists,
                "compare": ([lumeo_core::program(), " diff BEFORE.pptx AFTER.pptx: under content, what a reviewer sees change (slide order, text, tables, notes, list markers, run formatting, position and size, stacking of overlapping shapes), slides matched by slide id and shapes by id"].concat()),
            },
        },
        "common": {
            "id": "optional string; a retry with the same id is skipped",
        },
        "notes": (["? = optional. Every op takes id?. Slides are s1, s2... in show order; a shape's address is s3/shape:ID where ID is its PowerPoint id (read s3 lists them; shapes inside groups have their own ids). An anchor is {\"slide\": \"s3\" or the slide title, \"shape\": id or name or \"notes\", \"text\"?: words, \"in\"?: address, \"occurrence\"?: n, \"match\"?: \"exact\"|\"normalized\"} or an address string; it must name exactly one place, else the refusal lists the candidates as ready-to-run ops. Lengths are inches (2.5) or strings with a unit (\"6cm\", \"40pt\", \"914400emu\"). In text, \\n inside a paragraph is a line break; set_text's \"text\" starts a new paragraph at each \\n. One op with an example and its rules: ", lumeo_core::program(), " schema pptx OP"].concat()),
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn every_op_has_a_valid_example_that_passes_its_own_field_check() {
        let mut seen = std::collections::BTreeSet::new();
        for s in specs() {
            assert!(seen.insert(s.name), "duplicate op {}", s.name);
            let e: Value = serde_json::from_str(s.example)
                .unwrap_or_else(|err| panic!("{}: example is not JSON: {err}", s.name));
            assert_eq!(e["op"], s.name);
            assert!(std::ptr::eq(check_fields(&e).unwrap(), s), "{}", s.name);
            assert!(!s.note.is_empty());
            for f in s.required.iter().chain(s.optional) {
                assert!(!COMMON.contains(f), "{}: {f} is a common field", s.name);
            }
        }
    }

    #[test]
    fn unknown_ops_and_fields_are_refused_with_help() {
        let r = check_fields(&json!({"op": "replace_txt", "target": "a", "with": "b"}))
            .err()
            .unwrap();
        assert!(r.why.contains("replace_text"), "{}", r.why);
        assert_eq!(r.options[0].ops[0]["op"], "replace_text");
        let r =
            check_fields(&json!({"op": "replace_text", "target": "a", "with": "b", "colour": 1}))
                .err()
                .unwrap();
        assert!(r.why.contains("unknown field 'colour'"));
        let r = check_fields(&json!({"op": "replace_text", "target": "a"}))
            .err()
            .unwrap();
        assert!(r.why.contains("needs \"with\""));
        assert!(check_fields(&json!("x")).is_err());
    }
}
