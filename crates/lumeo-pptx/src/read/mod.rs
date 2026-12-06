//! Read targets, outline summaries and verify checks, one file per feature
//! area. Each area file exports
//! - `TARGETS`: listing targets for `read` ([`ReadTarget`]); a target with a
//!   `summary` also appears in the outline under its name;
//! - `CHECKS`: verify checks ([`CheckSpec`]).
//!
//! To add either, write the function in the area's file and add an entry to
//! that file's list. [`TARGET_GROUPS`] and [`CHECK_GROUPS`] already name
//! every area file.
//!
//! | file          | targets                                              | checks |
//! |---------------|------------------------------------------------------|--------|
//! | `deck.rs`     | slides, layouts, masters, sections, custom_shows, notes | slide ids, presentation rIds, shape ids, notes back-pointers, sections |
//! | `objects.rs`  | charts, images, tables                               | chart workbooks |
//! | `package.rs`  | parts                                                | reachability, relationship ids in XML |
//! | `content.rs`  | (addresses: s3, s3/shape:7, s3/notes, layout:NAME...) | |
//! | `slides.rs`, `shapes.rs`, `charts.rs`, `format.rs`, `diff.rs` | feature areas (empty in the foundation) | |

pub(crate) mod charts;
pub(crate) mod content;
pub(crate) mod deck;
pub(crate) mod diff;
pub(crate) mod format;
pub(crate) mod objects;
pub(crate) mod package;
pub(crate) mod shapes;
pub(crate) mod slides;

use crate::address::parse_address;
use crate::pres::Pres;
use crate::{invalid, refuse, PptxEngine};
use lumeo_core::{FixOption, RefusalKind, Result};
use serde_json::{json, Value};

/// Everything a listing or a check may look at.
pub(crate) struct ReadCtx<'a> {
    pub engine: &'a PptxEngine,
    pub pres: Pres,
}

impl<'a> ReadCtx<'a> {
    pub fn new(engine: &'a PptxEngine) -> Result<ReadCtx<'a>> {
        Ok(ReadCtx {
            engine,
            pres: engine.pres()?,
        })
    }
}

/// A listing target of `read`.
pub(crate) struct ReadTarget {
    pub name: &'static str,
    /// What the list holds, for the "no such target" message and `schema`.
    pub about: &'static str,
    /// Every entry, in deck order. `read` pages them.
    pub list: fn(&ReadCtx) -> Result<Vec<Value>>,
    /// The outline's entry for a non-empty list. `None`: not in the outline.
    pub summary: Option<fn(&[Value]) -> Value>,
}

/// A verify check: `run` returns one line per problem found.
pub(crate) struct CheckSpec {
    pub name: &'static str,
    /// The detail shown when the check passes.
    pub ok: &'static str,
    /// The detail shown when it fails (the lines follow as locations).
    pub failed: &'static str,
    /// A problem that does not make PowerPoint repair the file: a warning.
    pub warn_only: bool,
    pub run: fn(&ReadCtx) -> Vec<String>,
}

pub(crate) const TARGET_GROUPS: &[&[ReadTarget]] = &[
    deck::TARGETS,
    objects::TARGETS,
    package::TARGETS,
    slides::TARGETS,
    shapes::TARGETS,
    charts::TARGETS,
    format::TARGETS,
    diff::TARGETS,
];

pub(crate) const CHECK_GROUPS: &[&[CheckSpec]] = &[
    package::CHECKS,
    deck::CHECKS,
    objects::CHECKS,
    slides::CHECKS,
    shapes::CHECKS,
    charts::CHECKS,
    format::CHECKS,
    diff::CHECKS,
];

pub(crate) fn targets() -> impl Iterator<Item = &'static ReadTarget> {
    TARGET_GROUPS.iter().flat_map(|g| g.iter())
}

pub(crate) fn checks() -> impl Iterator<Item = &'static CheckSpec> {
    CHECK_GROUPS.iter().flat_map(|g| g.iter())
}

pub(crate) const DEFAULT_ITEMS: usize = 50;
/// A read never returns more than this many characters of JSON (about 4000 tokens).
pub(crate) const MAX_CHARS: usize = 16_000;

/// Page a list: entries `offset..offset+limit`, stopping early at the
/// character budget.
pub(crate) fn page(
    key: &str,
    entries: Vec<Value>,
    offset: usize,
    limit: usize,
    head: Value,
) -> Value {
    let total = entries.len();
    let limit = if limit == 0 { DEFAULT_ITEMS } else { limit };
    let mut out = vec![];
    let mut used = 0usize;
    for e in entries.into_iter().skip(offset).take(limit) {
        let len = serde_json::to_string(&e).map_or(0, |s| s.len());
        if !out.is_empty() && used + len > MAX_CHARS {
            break;
        }
        used += len;
        out.push(e);
    }
    let mut v = head;
    v["total"] = json!(total);
    if offset > 0 {
        v["offset"] = json!(offset);
    }
    let next = offset + out.len();
    v[key] = Value::Array(out);
    if next < total {
        v["next_offset"] = json!(next);
    }
    v
}

fn part_read(engine: &PptxEngine, name: &str, offset: usize, limit: usize) -> Result<Value> {
    let canon = engine
        .pkg
        .resolve(name)
        .ok_or_else(|| {
            refuse(
                RefusalKind::TargetNotFound,
                format!("no part named '{name}'; read parts lists them"),
            )
            .at(name.to_string())
            .with_option(FixOption::call(
                "List the parts",
                json!({"tool": "read", "target": "parts"}),
            ))
        })?
        .to_string();
    let bytes = engine.pkg.part(&canon)?;
    let Ok(text) = std::str::from_utf8(&bytes) else {
        return Ok(
            json!({"part": canon, "bytes": bytes.len(), "binary": true, "note": "binary part; it has no text to read"}),
        );
    };
    let total = text.chars().count();
    let limit = if limit == 0 {
        4000
    } else {
        limit.min(MAX_CHARS * 4)
    };
    let start = offset.min(total);
    let end = start.saturating_add(limit).min(total);
    let slice: String = text.chars().skip(start).take(end - start).collect();
    Ok(json!({
        "part": canon,
        "total_chars": total,
        "offset": start,
        "returned_chars": end - start,
        "next_offset": if end < total { Some(end) } else { None },
        "text": slice,
    }))
}

pub(crate) fn read(
    engine: &PptxEngine,
    target: &str,
    offset: usize,
    limit: usize,
) -> Result<Value> {
    let t = target.trim();
    if t.is_empty() {
        return Err(invalid("the read target is empty").at("target"));
    }
    if let Some(name) = t.strip_prefix("part:") {
        return part_read(engine, name.trim(), offset, limit);
    }
    if let Some(addr) = t.strip_prefix("format:") {
        return format::read_format(engine, addr.trim(), offset, limit);
    }
    if let Some(spec) = targets().find(|s| s.name.eq_ignore_ascii_case(t)) {
        let ctx = ReadCtx::new(engine)?;
        let entries = (spec.list)(&ctx)?;
        return Ok(page(
            spec.name,
            entries,
            offset,
            limit,
            json!({"target": spec.name}),
        ));
    }
    if let Some(addr) = parse_address(t) {
        return content::read_address(engine, &addr, t, offset, limit);
    }
    if engine.pkg.resolve(t).is_some() {
        return part_read(engine, t, offset, limit);
    }
    // a slide title
    let pres = engine.pres()?;
    let titles = engine.titles(&pres)?;
    let hits: Vec<usize> = (0..titles.len())
        .filter(|&i| {
            titles[i]
                .as_deref()
                .is_some_and(|x| crate::normalize::same_folded(x, t))
        })
        .collect();
    if let [one] = hits.as_slice() {
        let addr = parse_address(&format!("s{}", one + 1)).expect("a slide address");
        return content::read_address(engine, &addr, t, offset, limit);
    }
    let lists: Vec<String> = targets().map(|s| s.name.to_string()).collect();
    Err(refuse(
        RefusalKind::TargetNotFound,
        format!(
            "'{t}' is not a read target. Use an address (s3, s3/shape:7, s3/shape:7/p2, s3/shape:9/r2/c3, s3/notes, layout:NAME, master:1), a slide's title, a list ({}), part:NAME or format:ADDRESS (effective formatting)",
            lists.join(", ")
        ),
    )
    .at(t.to_string())
    .with_option(FixOption::call("List the slides", json!({"tool": "read", "target": "slides"})))
    .with_option(FixOption::call("See the outline", json!({"tool": "outline"}))))
}

pub(crate) fn explain(engine: &PptxEngine, target: &str) -> Result<Value> {
    let t = target.trim();
    let part = t.strip_prefix("part:").unwrap_or(t);
    if part == "/" || part.is_empty() {
        return package::explain_part(engine, "");
    }
    if let Some(canon) = engine.pkg.resolve(part) {
        return package::explain_part(engine, canon);
    }
    match parse_address(t) {
        Some(addr) => content::explain_address(engine, &addr, t),
        None => Err(refuse(
            RefusalKind::TargetNotFound,
            format!("'{target}' is neither an address (s3, s3/shape:7) nor a part name"),
        )
        .at(target.to_string())
        .with_option(FixOption::call(
            "See the outline",
            json!({"tool": "outline"}),
        ))),
    }
}
