//! Deck comparison (agent E): what changed between two versions of a deck,
//! as a reviewer sees it. `lumeo-pptx diff BEFORE.pptx AFTER.pptx` adds it
//! under `content`.
//!
//! Slides are matched by their permanent slide id (`p:sldId/@id`), shapes by
//! their PowerPoint id inside a matched slide. Reported (`changes`):
//! - `slide_order`: the common slides are in another order (the titles of
//!   every slide of each deck, in show order);
//! - `slide_added`, `slide_removed`;
//! - `text`: the paragraphs of a shape's text (whitespace kept);
//! - `table`: a table's rows of cell texts;
//! - `notes`: the speaker notes' whole text;
//! - `list`: list markers (kind, marker, font, size, color, level) of a shape
//!   whose paragraph text is unchanged;
//! - `formatting`: effective run formatting (font, size, color, bold, italic,
//!   underline, strike, baseline) of a shape whose text and lists are
//!   unchanged;
//! - `geometry`: position or size;
//! - `stacking`: shapes that overlap changed their front-to-back order;
//! - `shape_added`, `shape_removed`.
//!
//! Changes that do not change what is shown are listed apart (`not_shown`):
//! renamed shapes, stacking changes between shapes that do not overlap, and
//! text re-split into runs with the same formatting. Byte-level
//! re-serialization never shows up at all: everything is compared by
//! content. Not compared: charts, pictures, paragraph alignment and
//! indentation, animations, transitions.

use super::format::body_paragraphs;
use super::{CheckSpec, ReadTarget};
use crate::address::{notes_body, table_cells};
use crate::names::A;
use crate::pres::Pres;
use crate::shapes::{self, Kind, Tree};
use crate::text::{paragraphs, ItemKind};
use crate::PptxEngine;
use lumeo_core::xmltree::XmlDoc;
use lumeo_core::Result;
use serde_json::{json, Map, Value};
use std::collections::BTreeMap;

pub(crate) const TARGETS: &[ReadTarget] = &[];
pub(crate) const CHECKS: &[CheckSpec] = &[];

/// One slide of one deck, as compared.
struct SlideView {
    id: u32,
    address: String,
    title: Option<String>,
    shapes: Vec<ShapeView>,
    notes: Option<String>,
}

/// One shape, as compared.
struct ShapeView {
    id: Option<u32>,
    /// n-th shape with this id on the slide (ids should be unique; files
    /// from other tools repeat them).
    nth: usize,
    name: String,
    kind: &'static str,
    paragraphs: Option<Vec<String>>,
    table: Option<Vec<Vec<String>>>,
    /// Per paragraph: the list descriptor.
    lists: Vec<Value>,
    /// Per paragraph: runs with their effective formatting.
    runs: Vec<Value>,
    /// Number of `a:r` / `a:fld` elements (to tell a re-split).
    raw_runs: usize,
    rect: Option<(i64, i64, i64, i64)>,
    /// Position in the slide's flattened tree (back to front).
    order: usize,
}

impl ShapeView {
    fn key(&self) -> (Option<u32>, usize) {
        (self.id, self.nth)
    }
}

fn notes_text(engine: &PptxEngine, slide_part: &str) -> Result<Option<String>> {
    let Some(np) = engine.notes_of(slide_part)? else {
        return Ok(None);
    };
    let d = engine.doc(&np)?;
    Ok(notes_body(&d).map(|(_, b)| {
        paragraphs(&d, b)
            .into_iter()
            .map(|p| p.text)
            .collect::<Vec<_>>()
            .join("\n")
    }))
}

fn table_grid(doc: &XmlDoc, node: lumeo_core::xmltree::NodeId) -> Vec<Vec<String>> {
    let cells = table_cells(doc, node);
    let rows = cells.iter().map(|c| c.0).max().unwrap_or(0);
    (1..=rows)
        .map(|r| {
            cells
                .iter()
                .filter(|c| c.0 == r)
                .map(|&(_, _, tc)| {
                    doc.child(tc, A, "txBody")
                        .map(|b| {
                            paragraphs(doc, b)
                                .into_iter()
                                .map(|p| p.text)
                                .collect::<Vec<_>>()
                                .join("\n")
                        })
                        .unwrap_or_default()
                })
                .collect()
        })
        .collect()
}

fn shape_view(
    engine: &PptxEngine,
    pres: &Pres,
    part: &str,
    doc: &XmlDoc,
    tree: &Tree,
    i: usize,
    nth: usize,
) -> Result<ShapeView> {
    let s = &tree.shapes[i];
    let mut v = ShapeView {
        id: s.id,
        nth,
        name: s.name.clone(),
        kind: s.kind.as_str(),
        paragraphs: None,
        table: None,
        lists: vec![],
        runs: vec![],
        raw_runs: 0,
        rect: None,
        order: i,
    };
    if let Some((x, from)) = engine.effective_xfrm(part, tree, i)? {
        let mut approx = false;
        v.rect = x.rect().and_then(|r| {
            if from == "own" {
                tree.to_slide_space(i, r, &mut approx)
            } else {
                Some(r)
            }
        });
    }
    if s.kind == Kind::Table {
        v.table = Some(table_grid(doc, s.node));
    }
    if let Some(body) = s.txbody {
        let st = engine.shape_style(pres, part, s.node)?;
        let paras = body_paragraphs(&st, doc, body);
        v.paragraphs = Some(paras.iter().map(|p| p.text.clone()).collect());
        for p in &paras {
            let mut l = p.bullet.json(false);
            l["level"] = json!(p.level + 1);
            if let Some(m) = l.as_object_mut() {
                if p.bullet.kind != "numbered" {
                    m.remove("label");
                }
            }
            v.lists.push(l);
            let runs: Vec<Value> = p
                .runs
                .iter()
                .map(|(t, f)| {
                    let mut o = Map::new();
                    o.insert("text".into(), json!(t));
                    let mut fm = f.json(false);
                    fm.remove("color");
                    o.append(&mut fm);
                    Value::Object(o)
                })
                .collect();
            v.runs.push(json!(runs));
        }
        v.raw_runs = paragraphs(doc, body)
            .iter()
            .map(|p| {
                p.items
                    .iter()
                    .filter(|it| matches!(it.kind, ItemKind::Run | ItemKind::Field))
                    .count()
            })
            .sum();
    }
    Ok(v)
}

fn slide_views(engine: &PptxEngine) -> Result<Vec<SlideView>> {
    let pres = engine.pres()?;
    let mut out = vec![];
    for s in &pres.slides {
        let doc = engine.doc(&s.part)?;
        let mut shapes_out = vec![];
        if let Some(tree) = shapes::tree(&doc) {
            let mut seen: BTreeMap<Option<u32>, usize> = BTreeMap::new();
            for i in 0..tree.shapes.len() {
                let nth = seen.entry(tree.shapes[i].id).or_insert(0);
                let n = *nth;
                *nth += 1;
                shapes_out.push(shape_view(engine, &pres, &s.part, &doc, &tree, i, n)?);
            }
        }
        out.push(SlideView {
            id: s.id,
            address: s.address(),
            title: engine.slide_title(&s.part)?.map(|t| t.text),
            shapes: shapes_out,
            notes: notes_text(engine, &s.part)?,
        });
    }
    Ok(out)
}

fn overlap(a: (i64, i64, i64, i64), b: (i64, i64, i64, i64)) -> bool {
    a.0 < b.0 + b.2 && b.0 < a.0 + a.2 && a.1 < b.1 + b.3 && b.1 < a.1 + a.3
}

fn rect_json(r: Option<(i64, i64, i64, i64)>) -> Value {
    match r {
        Some((x, y, cx, cy)) => crate::units::rect_json(x, y, cx, cy),
        None => Value::Null,
    }
}

/// A change entry: kind, the slide (title, address in the deck after, id),
/// the shape, before and after.
fn change(
    kind: &str,
    slide: Option<&SlideView>,
    shape: Option<&ShapeView>,
    before: Value,
    after: Value,
) -> Value {
    let mut m = Map::new();
    m.insert("kind".into(), json!(kind));
    m.insert(
        "slide_title".into(),
        json!(slide.and_then(|s| s.title.clone())),
    );
    m.insert("slide".into(), json!(slide.map(|s| s.address.clone())));
    m.insert("slide_id".into(), json!(slide.map(|s| s.id)));
    m.insert("shape_id".into(), json!(shape.and_then(|s| s.id)));
    if let Some(s) = shape {
        m.insert("shape_name".into(), json!(s.name));
        m.insert(
            "shape".into(),
            json!(slide.map(|sl| format!(
                "{}/shape:{}",
                sl.address,
                s.id.map_or("?".into(), |i| i.to_string())
            ))),
        );
    }
    m.insert("before".into(), before);
    m.insert("after".into(), after);
    Value::Object(m)
}

fn titles(v: &[SlideView]) -> Value {
    json!(v.iter().map(|s| s.title.clone()).collect::<Vec<_>>())
}

/// Compare two decks. `before` and `after` are engines over the two files.
pub fn compare_decks(before: &PptxEngine, after: &PptxEngine) -> Result<Value> {
    let a = slide_views(before)?;
    let b = slide_views(after)?;
    let mut changes = vec![];
    let mut not_shown = vec![];

    let a_ids: Vec<u32> = a.iter().map(|s| s.id).collect();
    let b_ids: Vec<u32> = b.iter().map(|s| s.id).collect();
    let common_a: Vec<u32> = a_ids
        .iter()
        .copied()
        .filter(|i| b_ids.contains(i))
        .collect();
    let common_b: Vec<u32> = b_ids
        .iter()
        .copied()
        .filter(|i| a_ids.contains(i))
        .collect();
    if common_a != common_b {
        let mut c = change("slide_order", None, None, titles(&a), titles(&b));
        c["slide_ids_before"] = json!(a_ids);
        c["slide_ids_after"] = json!(b_ids);
        changes.push(c);
    }
    for s in a.iter().filter(|s| !b_ids.contains(&s.id)) {
        let mut c = change("slide_removed", Some(s), None, json!(s.title), Value::Null);
        c["slide"] = json!(null);
        c["slide_before"] = json!(s.address);
        changes.push(c);
    }
    for s in b.iter().filter(|s| !a_ids.contains(&s.id)) {
        changes.push(change(
            "slide_added",
            Some(s),
            None,
            Value::Null,
            json!(s.title),
        ));
    }
    for sb in &b {
        let Some(sa) = a.iter().find(|s| s.id == sb.id) else {
            continue;
        };
        if sa.notes.clone().unwrap_or_default() != sb.notes.clone().unwrap_or_default() {
            changes.push(change(
                "notes",
                Some(sb),
                None,
                json!(sa.notes.clone().unwrap_or_default()),
                json!(sb.notes.clone().unwrap_or_default()),
            ));
        }
        let find = |list: &'_ [ShapeView], k: (Option<u32>, usize)| -> Option<usize> {
            list.iter().position(|x| x.key() == k)
        };
        for x in &sa.shapes {
            if find(&sb.shapes, x.key()).is_none() {
                let text = x
                    .paragraphs
                    .clone()
                    .map(|p| json!(p))
                    .unwrap_or(json!(x.kind));
                changes.push(change(
                    "shape_removed",
                    Some(sb),
                    Some(x),
                    text,
                    Value::Null,
                ));
            }
        }
        for y in &sb.shapes {
            let Some(xi) = find(&sa.shapes, y.key()) else {
                let text = y
                    .paragraphs
                    .clone()
                    .map(|p| json!(p))
                    .unwrap_or(json!(y.kind));
                changes.push(change("shape_added", Some(sb), Some(y), Value::Null, text));
                continue;
            };
            let x = &sa.shapes[xi];
            if x.name != y.name {
                not_shown.push(change(
                    "renamed",
                    Some(sb),
                    Some(y),
                    json!(x.name),
                    json!(y.name),
                ));
            }
            if x.table != y.table {
                changes.push(change(
                    "table",
                    Some(sb),
                    Some(y),
                    json!(x.table),
                    json!(y.table),
                ));
            }
            let text_changed = x.paragraphs != y.paragraphs;
            if text_changed {
                changes.push(change(
                    "text",
                    Some(sb),
                    Some(y),
                    json!(x.paragraphs.clone().unwrap_or_default()),
                    json!(y.paragraphs.clone().unwrap_or_default()),
                ));
            } else if x.lists != y.lists {
                changes.push(change(
                    "list",
                    Some(sb),
                    Some(y),
                    json!(x.lists),
                    json!(y.lists),
                ));
            } else if x.runs != y.runs {
                changes.push(change(
                    "formatting",
                    Some(sb),
                    Some(y),
                    json!(x.runs),
                    json!(y.runs),
                ));
            } else if x.raw_runs != y.raw_runs {
                not_shown.push(change(
                    "runs_resplit",
                    Some(sb),
                    Some(y),
                    json!(x.raw_runs),
                    json!(y.raw_runs),
                ));
            }
            if x.rect != y.rect {
                changes.push(change(
                    "geometry",
                    Some(sb),
                    Some(y),
                    rect_json(x.rect),
                    rect_json(y.rect),
                ));
            }
        }
        // stacking: pairs present in both decks whose order flipped
        let pairs: Vec<(usize, usize)> = sb
            .shapes
            .iter()
            .enumerate()
            .filter_map(|(j, y)| find(&sa.shapes, y.key()).map(|i| (i, j)))
            .collect();
        let mut seen_visible = vec![];
        let mut seen_hidden = vec![];
        for (p, &(i1, j1)) in pairs.iter().enumerate() {
            for &(i2, j2) in &pairs[p + 1..] {
                let (x1, x2) = (&sa.shapes[i1], &sa.shapes[i2]);
                let (y1, y2) = (&sb.shapes[j1], &sb.shapes[j2]);
                if (x1.order < x2.order) == (y1.order < y2.order) {
                    continue;
                }
                let visible = match (y1.rect, y2.rect) {
                    (Some(r1), Some(r2)) => overlap(r1, r2),
                    _ => true,
                };
                let ids = json!([y1.id, y2.id]);
                if visible {
                    seen_visible.push(ids);
                } else {
                    seen_hidden.push(ids);
                }
            }
        }
        let order =
            |list: &[ShapeView]| -> Value { json!(list.iter().map(|s| s.id).collect::<Vec<_>>()) };
        if !seen_visible.is_empty() {
            let mut c = change(
                "stacking",
                Some(sb),
                None,
                order(&sa.shapes),
                order(&sb.shapes),
            );
            c["overlapping_pairs"] = json!(seen_visible);
            changes.push(c);
        }
        if !seen_hidden.is_empty() {
            let mut c = change(
                "stacking",
                Some(sb),
                None,
                order(&sa.shapes),
                order(&sb.shapes),
            );
            c["why"] = json!("the shapes that changed order do not overlap");
            c["pairs"] = json!(seen_hidden);
            not_shown.push(c);
        }
    }
    Ok(json!({
        "slides_before": a.iter().map(|s| json!({"slide": s.address, "slide_id": s.id, "title": s.title})).collect::<Vec<_>>(),
        "slides_after": b.iter().map(|s| json!({"slide": s.address, "slide_id": s.id, "title": s.title})).collect::<Vec<_>>(),
        "same_content": changes.is_empty(),
        "changes": changes,
        "not_shown": not_shown,
        "compared": "slides by slide id; per shape (by id): text, tables, list markers, run formatting, position and size, stacking of overlapping shapes; speaker notes. Not compared: charts, pictures, paragraph alignment and indentation, animations, transitions",
    }))
}
