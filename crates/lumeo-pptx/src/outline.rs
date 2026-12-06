//! The outline: a map of the deck that fits a token budget.
//!
//! It holds the slide size, the notes master, and, for every read target
//! that has a `summary` (see `read/mod.rs`), that target's summary under
//! its name: slides (with titles, layouts, sections), sections, custom
//! shows, and object counts. A new listing target therefore shows up here
//! without touching this file. When the whole outline does not fit, the
//! longest lists are cut first (each cut says how many entries it left
//! out), then whole sections.

use crate::read::{targets, ReadCtx};
use crate::units::inches;
use crate::{invalid, PptxEngine};
use lumeo_core::{FixOption, Result};
use serde_json::{json, Map, Value};

fn tokens(v: &Value) -> usize {
    serde_json::to_string(v).map_or(0, |s| s.len()).div_ceil(4)
}

fn longest_list(o: &Map<String, Value>) -> Option<(String, usize)> {
    o.iter()
        .filter_map(|(k, v)| {
            v.as_array()
                .filter(|a| a.len() > 1)
                .map(|a| (k.clone(), serde_json::to_string(a).map_or(0, |s| s.len())))
        })
        .max_by_key(|x| x.1)
}

pub(crate) fn outline(engine: &PptxEngine, budget_tokens: usize) -> Result<Value> {
    let ctx = ReadCtx::new(engine)?;
    let mut o = Map::new();
    o.insert("format".into(), json!("pptx"));
    o.insert("slide_count".into(), json!(ctx.pres.slides.len()));
    if let Some((cx, cy)) = ctx.pres.slide_size {
        o.insert(
            "slide_size".into(),
            json!({"width": inches(cx), "height": inches(cy)}),
        );
    }
    for t in targets() {
        let Some(summary) = t.summary else { continue };
        let items = (t.list)(&ctx)?;
        if !items.is_empty() {
            o.insert(t.name.into(), summary(&items));
        }
    }
    if ctx.pres.masters.len() > 1 {
        o.insert("masters".into(), json!(ctx.pres.masters.len()));
    }
    o.insert(
        "hint".into(),
        json!("read FILE s3 (a slide's shapes with ids) | s3/shape:7 (paragraphs and runs) | s3/notes | layouts | sections | charts | images | tables; find FILE TEXT; a shape's address is s3/shape:ID"),
    );
    let fits = |o: &Map<String, Value>| tokens(&Value::Object(o.clone())) <= budget_tokens;
    while !fits(&o) {
        let Some((key, _)) = longest_list(&o) else {
            break;
        };
        let list = o[&key].as_array_mut().expect("longest_list returns arrays");
        let keep = list.len() / 2;
        let dropped = list.len() - keep;
        list.truncate(keep);
        let more = format!("{key}_omitted");
        let before = o.get(&more).and_then(Value::as_u64).unwrap_or(0);
        o.insert(more, json!(before + dropped as u64));
        o.insert("truncated".into(), json!(true));
    }
    let droppable: Vec<String> = o
        .keys()
        .filter(|k| !matches!(k.as_str(), "format" | "slide_count" | "truncated"))
        .cloned()
        .collect();
    for k in droppable.iter().rev() {
        if fits(&o) {
            break;
        }
        o.remove(k);
        o.insert("truncated".into(), json!(true));
    }
    if !fits(&o) {
        let minimal = json!({"format": "pptx", "truncated": true});
        if tokens(&minimal) > budget_tokens {
            return Err(invalid(format!(
                "a budget of {budget_tokens} tokens is too small for any outline; use at least 200"
            ))
            .at("budget")
            .with_option(FixOption::call(
                "Ask again with a larger budget",
                json!({"tool": "outline", "budget": 2000}),
            )));
        }
        return Ok(minimal);
    }
    Ok(Value::Object(o))
}
