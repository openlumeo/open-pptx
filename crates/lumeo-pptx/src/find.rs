//! `find`: where a text occurs, on every slide (shapes, shapes in groups,
//! table cells) and in the speaker notes unless told otherwise.
//!
//! Options (all optional):
//! - `slide`: one slide (`s3`, 3, or its title); `shape`: one shape on it
//!   (id, name, or `notes`); `in`: an address to search in (`s3/shape:7`);
//! - `match`: `normalized` (default: case, spacing, dash and quote variants
//!   are found too, but listed apart under `variants`; `count` and `matches`
//!   hold only the hits spelled exactly like the query, which is what an op
//!   with this text changes) or `exact`; `case_sensitive: true` is `exact`;
//! - `limit`: hits to return (default 50).

use crate::address::{clip, snippet, Anchor};
use crate::normalize::MatchMode;
use crate::{invalid, PptxEngine};
use lumeo_core::Result;
use serde_json::{json, Map, Value};

const KNOWN: [&str; 7] = [
    "slide",
    "shape",
    "in",
    "match",
    "limit",
    "case_sensitive",
    "story",
];

pub(crate) fn find(engine: &PptxEngine, query: &str, options: &Value) -> Result<Value> {
    if query.is_empty() {
        return Err(invalid("the search query is empty").at("query"));
    }
    let empty = Map::new();
    let opts = match options {
        Value::Null => &empty,
        Value::Object(m) => m,
        _ => return Err(invalid("find options must be a JSON object").at("options")),
    };
    if let Some(k) = opts.keys().find(|k| !KNOWN.contains(&k.as_str())) {
        return Err(invalid(format!(
            "unknown find option '{k}'; pptx options: slide, shape, in, match, limit, case_sensitive"
        ))
        .at(format!("options.{k}")));
    }
    let mut mode = match opts.get("match").and_then(Value::as_str) {
        None => MatchMode::Normalized,
        Some(m) => MatchMode::parse(m).ok_or_else(|| {
            invalid(format!(
                "options.match must be \"exact\" or \"normalized\", not \"{m}\""
            ))
            .at("options.match")
        })?,
    };
    if opts.get("case_sensitive") == Some(&json!(true)) {
        mode = MatchMode::Exact;
    }
    // `in` is also the workbook option values|formulas|both: it means nothing here
    let within = opts
        .get("in")
        .and_then(Value::as_str)
        .filter(|s| !matches!(*s, "values" | "formulas" | "both"))
        .map(str::to_string);
    let limit = opts
        .get("limit")
        .and_then(Value::as_u64)
        .map_or(50, |n| n as usize)
        .max(1);
    let mut anchor_json = json!({"text": query, "match": mode.as_str()});
    if let Some(w) = &within {
        anchor_json["in"] = json!(w);
    }
    for k in ["slide", "shape"] {
        if let Some(v) = opts.get(k).filter(|v| !v.is_null()) {
            // The CLI passes `--shape 7` as the string "7": digits are a shape id, as in an op.
            anchor_json[k] = match v.as_str().and_then(|s| s.parse::<u64>().ok()) {
                Some(id) if k == "shape" => json!(id),
                _ => v.clone(),
            };
        }
    }
    if let Some(v) = opts.get("story").and_then(Value::as_str) {
        // a Word habit: a story name; slides are the stories of a deck
        anchor_json["slide"] = json!(v);
    }
    let anchor = Anchor::parse(&anchor_json, "options")?;
    let op = json!({"op": "find", "options": anchor_json});
    let s = engine.search(&anchor, &op, "options")?;
    let spelled = |h: &crate::address::Hit| s.para_text(h)[h.start..h.end] == *query;
    let (exact, near): (Vec<_>, Vec<_>) = if mode == MatchMode::Normalized {
        s.hits.iter().partition(|h| spelled(h))
    } else {
        (s.hits.iter().collect(), vec![])
    };
    let pres = engine.pres()?;
    let titles = engine.titles(&pres)?;
    let render = |h: &crate::address::Hit| {
        let spot = &s.spots[h.spot];
        let mut m = Map::new();
        m.insert("at".into(), json!(s.address(h)));
        if let Some(t) = spot
            .slide
            .and_then(|n| titles.get(n - 1).cloned().flatten())
        {
            m.insert("slide_title".into(), json!(clip(&t, 50)));
        }
        if spot.notes {
            m.insert("in".into(), json!("speaker notes"));
        } else {
            m.insert("shape".into(), json!(spot.shape_name));
        }
        m.insert(
            "context".into(),
            json!(snippet(&s.para_text(h), h.start, h.end, 40)),
        );
        Value::Object(m)
    };
    let matches: Vec<Value> = exact.iter().take(limit).map(|h| render(h)).collect();
    let mut out = json!({"count": exact.len(), "matches": matches});
    if !near.is_empty() {
        let variants: Vec<Value> = near.iter().take(limit).map(|h| render(h)).collect();
        out["variants"] = json!(variants);
        out["variants_note"] = json!(
            "spelled differently (case, spacing, dashes or quotes): an op with this text leaves them as they are; it changes one only with \"match\": \"normalized\""
        );
    }
    if exact.len() > limit || near.len() > limit {
        out["truncated"] = json!(true);
    }
    Ok(out)
}
