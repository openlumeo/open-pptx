//! `"appearance": "destination_layout"`: the imported slide's placeholders
//! move to the placeholders of this deck's layout, the way PowerPoint maps
//! them when a slide takes another layout:
//!
//! 1. `placeholders` in the op, when given (`"none"` makes the shape an
//!    ordinary shape where it was);
//! 2. a title goes to the layout's title;
//! 3. a placeholder goes to the layout placeholder with the same `idx` (and
//!    a compatible kind);
//! 4. else to the one layout placeholder of the same type, then of the same
//!    family (body, content, picture, chart and table placeholders are one
//!    family).
//!
//! Two or more candidates are refused with one ready-to-run option each; a
//! content placeholder the layout has no slot for is refused with the free
//! slots and `"none"`. Date, footer, slide number and header placeholders
//! without a slot become ordinary shapes where they were.
//!
//! A text placeholder that moves takes the layout placeholder's position
//! (its own stored position is removed: that is what using the house layout
//! means); pictures, tables and charts in placeholders keep theirs.
//! Direct text formatting stays; what was inherited now comes from this
//! deck's layout, master and theme.

use super::xml::{ensure_geometry, write_xfrm};
use super::OpCtx;
use crate::address::clip;
use crate::inherit::master_type;
use crate::names::{A, NS_NONE, P};
use crate::shapes::{self, Placeholder, Tree};
use crate::units::inches;
use crate::{invalid, not_found, refuse, PptxEngine};
use lumeo_core::{FixOption, RefusalKind, Result};
use serde_json::{json, Value};
use std::collections::{BTreeMap, BTreeSet};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Target {
    /// Index of a placeholder in the layout's tree.
    Layout(usize),
    /// An ordinary shape.
    Plain,
}

fn is_title(ty: &str) -> bool {
    matches!(ty, "title" | "ctrTitle")
}

fn is_furniture(ty: &str) -> bool {
    matches!(ty, "dt" | "ftr" | "sldNum" | "hdr")
}

fn ph_json(ph: &Placeholder) -> Value {
    let mut v = json!({"type": ph.ty});
    if ph.has_idx {
        v["idx"] = json!(ph.idx);
    }
    v
}

/// A key naming a source shape in `placeholders`: its name when unique,
/// else its id.
fn source_key(tree: &Tree, i: usize) -> String {
    let s = &tree.shapes[i];
    let same = tree.shapes.iter().filter(|o| o.name == s.name).count();
    match (same, s.id) {
        (1, _) | (_, None) => s.name.clone(),
        (_, Some(id)) => id.to_string(),
    }
}

fn layout_value(tree: &Tree, i: usize) -> Value {
    let s = &tree.shapes[i];
    let same = tree.shapes.iter().filter(|o| o.name == s.name).count();
    match (same, s.id) {
        (1, _) | (_, None) => json!(s.name),
        (_, Some(id)) => json!(id),
    }
}

/// A shape of `tree` by id (`7`, `"7"`, `"shape:7"`) or exact name.
fn find(tree: &Tree, v: &Value) -> Vec<usize> {
    let id = match v {
        Value::Number(n) => n.as_u64().map(|n| n as u32),
        Value::String(s) => {
            let t = s.trim();
            t.strip_prefix("shape:").unwrap_or(t).trim().parse().ok()
        }
        _ => None,
    };
    if let Some(id) = id {
        let hits = tree.by_id(id);
        if !hits.is_empty() {
            return hits;
        }
    }
    let Some(name) = v.as_str() else {
        return vec![];
    };
    let exact: Vec<usize> = (0..tree.shapes.len())
        .filter(|&i| tree.shapes[i].name == name)
        .collect();
    if !exact.is_empty() {
        return exact;
    }
    (0..tree.shapes.len())
        .filter(|&i| tree.shapes[i].name.trim().eq_ignore_ascii_case(name.trim()))
        .collect()
}

fn describe(engine: &PptxEngine, layout: &str, ltree: &Tree, i: usize) -> String {
    let s = &ltree.shapes[i];
    let ph = s.ph.as_ref().map(ph_json).unwrap_or(Value::Null);
    let at = engine
        .effective_xfrm(layout, ltree, i)
        .ok()
        .flatten()
        .and_then(|(x, _)| x.rect())
        .map(|(x, y, cx, cy)| {
            format!(
                ", at {:.2}, {:.2} in, {:.2} x {:.2} in",
                inches(x),
                inches(y),
                inches(cx),
                inches(cy)
            )
        })
        .unwrap_or_default();
    format!("'{}' (id {}, {ph}{at})", s.name, s.id.unwrap_or(0))
}

fn with_choice(op: &Value, key: &str, value: Value) -> Value {
    let mut o = op.clone();
    if !o["placeholders"].is_object() {
        o["placeholders"] = json!({});
    }
    o["placeholders"][key] = value;
    o
}

#[allow(clippy::too_many_arguments)]
pub(super) fn rebind(
    engine: &mut PptxEngine,
    src: &PptxEngine,
    src_part: &str,
    new_part: &str,
    layout: &str,
    op: &Value,
    label: &str,
    ctx: &mut OpCtx,
) -> Result<()> {
    let sdoc = src.doc(src_part)?;
    let Some(stree) = shapes::tree(&sdoc) else {
        return Ok(());
    };
    let ldoc = engine.doc(layout)?;
    let ltree = shapes::tree(&ldoc).unwrap_or(Tree {
        root: ldoc.root(),
        shapes: vec![],
    });
    let lname = engine.layout_name(layout)?;
    let phs: Vec<usize> = (0..stree.shapes.len())
        .filter(|&i| stree.shapes[i].ph.is_some())
        .collect();
    let lphs: Vec<usize> = (0..ltree.shapes.len())
        .filter(|&i| ltree.shapes[i].ph.is_some())
        .collect();
    let lph = |i: usize| ltree.shapes[i].ph.as_ref().expect("a placeholder");
    let sph = |i: usize| stree.shapes[i].ph.as_ref().expect("a placeholder");
    let mut decided: BTreeMap<usize, Target> = BTreeMap::new();
    let mut taken: BTreeSet<usize> = BTreeSet::new();

    if let Some(Value::Object(m)) = op.get("placeholders") {
        for (k, v) in m {
            let field = format!("placeholders.{k}");
            let hits = find(&stree, &json!(k));
            let si = match hits.as_slice() {
                [one] => *one,
                [] => {
                    return Err(not_found(format!(
                        "the source slide has no shape '{}'; its placeholders: {}",
                        clip(k, 60),
                        phs.iter()
                            .map(|&i| format!(
                                "'{}' (id {}, {})",
                                stree.shapes[i].name,
                                stree.shapes[i].id.unwrap_or(0),
                                ph_json(sph(i))
                            ))
                            .collect::<Vec<_>>()
                            .join(", ")
                    ))
                    .at(field))
                }
                _ => {
                    return Err(refuse(
                        RefusalKind::AmbiguousTarget,
                        format!(
                            "several shapes of the source slide are named '{}'; name it by its id",
                            clip(k, 60)
                        ),
                    )
                    .at(field))
                }
            };
            if stree.shapes[si].ph.is_none() {
                return Err(invalid(format!(
                    "'{}' on the source slide is not a placeholder; it keeps its own position and needs no mapping",
                    stree.shapes[si].name
                ))
                .at(field));
            }
            let t = if v.as_str().map(str::trim) == Some("none") {
                Target::Plain
            } else {
                let hits: Vec<usize> = find(&ltree, v)
                    .into_iter()
                    .filter(|i| ltree.shapes[*i].ph.is_some())
                    .collect();
                match hits.as_slice() {
                    [one] => Target::Layout(*one),
                    _ => {
                        let mut r = not_found(format!(
                            "layout '{lname}' has {} placeholder {v}; its placeholders: {}",
                            if hits.is_empty() {
                                "no"
                            } else {
                                "more than one"
                            },
                            lphs.iter()
                                .map(|&i| describe(engine, layout, &ltree, i))
                                .collect::<Vec<_>>()
                                .join("; ")
                        ))
                        .at(field);
                        for &i in &lphs {
                            r = r.with_option(FixOption::ops(
                                format!("Use {}", describe(engine, layout, &ltree, i)),
                                vec![with_choice(op, k, layout_value(&ltree, i))],
                            ));
                        }
                        return Err(r);
                    }
                }
            };
            if let Target::Layout(li) = t {
                if !taken.insert(li) {
                    return Err(invalid(format!(
                        "two source placeholders are mapped to layout placeholder {}; each layout placeholder takes one",
                        describe(engine, layout, &ltree, li)
                    ))
                    .at(field));
                }
            }
            decided.insert(si, t);
        }
    }

    type Pass<'a> = Box<dyn Fn(&Placeholder, &Placeholder) -> bool + 'a>;
    let passes: Vec<(&str, Pass)> = vec![
        ("title", Box::new(|s, l| is_title(&s.ty) && is_title(&l.ty))),
        (
            "idx",
            Box::new(|s, l| {
                !is_title(&s.ty)
                    && (s.has_idx || s.idx != 0)
                    && (l.has_idx || l.idx != 0)
                    && s.idx == l.idx
                    && master_type(&s.ty) == master_type(&l.ty)
            }),
        ),
        ("type", Box::new(|s, l| s.ty == l.ty)),
        (
            "family",
            Box::new(|s, l| master_type(&s.ty) == "body" && master_type(&l.ty) == "body"),
        ),
    ];
    for (_, fits) in &passes {
        for &si in &phs {
            if decided.contains_key(&si) {
                continue;
            }
            let cands: Vec<usize> = lphs
                .iter()
                .copied()
                .filter(|li| !taken.contains(li) && fits(sph(si), lph(*li)))
                .collect();
            match cands.as_slice() {
                [] => {}
                [one] => {
                    taken.insert(*one);
                    decided.insert(si, Target::Layout(*one));
                }
                many => {
                    let key = source_key(&stree, si);
                    let mut r = refuse(
                        RefusalKind::AmbiguousTarget,
                        format!(
                            "the source placeholder '{}' ({}) fits {} placeholders of layout '{lname}' ({}); say which with \"placeholders\": {{\"{key}\": ...}}, or \"none\" to keep it as an ordinary shape",
                            stree.shapes[si].name,
                            ph_json(sph(si)),
                            many.len(),
                            many.iter()
                                .map(|&i| describe(engine, layout, &ltree, i))
                                .collect::<Vec<_>>()
                                .join("; ")
                        ),
                    )
                    .at("placeholders");
                    for &li in many {
                        r = r.with_option(FixOption::ops(
                            format!(
                                "Put '{}' into {}",
                                stree.shapes[si].name,
                                describe(engine, layout, &ltree, li)
                            ),
                            vec![with_choice(op, &key, layout_value(&ltree, li))],
                        ));
                    }
                    r = r.with_option(FixOption::ops(
                        format!(
                            "Keep '{}' as an ordinary shape where it is",
                            stree.shapes[si].name
                        ),
                        vec![with_choice(op, &key, json!("none"))],
                    ));
                    return Err(r);
                }
            }
        }
    }
    for &si in &phs {
        if decided.contains_key(&si) {
            continue;
        }
        if is_furniture(&sph(si).ty) {
            decided.insert(si, Target::Plain);
            continue;
        }
        let key = source_key(&stree, si);
        let free: Vec<usize> = lphs
            .iter()
            .copied()
            .filter(|li| !taken.contains(li))
            .collect();
        let mut r = not_found(format!(
            "layout '{lname}' has no placeholder for the source placeholder '{}' ({}); put it into one of the free ones with \"placeholders\": {{\"{key}\": ...}}, or \"none\" to keep it as an ordinary shape",
            stree.shapes[si].name,
            ph_json(sph(si))
        ))
        .at("placeholders");
        for &li in free.iter().take(8) {
            r = r.with_option(FixOption::ops(
                format!(
                    "Put '{}' into {}",
                    stree.shapes[si].name,
                    describe(engine, layout, &ltree, li)
                ),
                vec![with_choice(op, &key, layout_value(&ltree, li))],
            ));
        }
        r = r.with_option(FixOption::ops(
            format!(
                "Keep '{}' as an ordinary shape where it is",
                stree.shapes[si].name
            ),
            vec![with_choice(op, &key, json!("none"))],
        ));
        return Err(r);
    }

    // effective positions for shapes that become ordinary shapes, read
    // from the source chain before anything changes
    let mut keep_at = BTreeMap::new();
    for (&si, t) in &decided {
        if *t == Target::Plain {
            if let Some((x, _)) = src.effective_xfrm(src_part, &stree, si)? {
                keep_at.insert(si, x);
            }
        }
    }
    let lattrs: BTreeMap<usize, Vec<(&str, Option<String>)>> = decided
        .values()
        .filter_map(|t| match t {
            Target::Layout(li) => Some(*li),
            Target::Plain => None,
        })
        .map(|li| {
            let n = lph(li).node;
            (
                li,
                ["type", "idx", "sz", "orient"]
                    .into_iter()
                    .map(|a| (a, ldoc.attr(n, NS_NONE, a)))
                    .collect(),
            )
        })
        .collect();
    let ldescr: BTreeMap<usize, (String, Value)> = lattrs
        .keys()
        .map(|&li| (li, (ltree.shapes[li].name.clone(), ph_json(lph(li)))))
        .collect();
    drop(ldoc);
    let doc = engine.doc_mut(new_part)?;
    let Some(ntree) = shapes::tree(doc) else {
        return Ok(());
    };
    let mut notes = vec![];
    for (&si, t) in &decided {
        let s = &ntree.shapes[si];
        let Some(ph) = &s.ph else { continue };
        let at = format!("{label}/{}", s.key());
        let before = ph_json(ph);
        match t {
            Target::Layout(li) => {
                for (a, v) in &lattrs[li] {
                    match v {
                        Some(v) => doc.set_attr(ph.node, NS_NONE, a, "", v),
                        None => {
                            doc.remove_attr(ph.node, NS_NONE, a);
                        }
                    }
                }
                let mut moved = None;
                if doc.local(s.node) == "sp" {
                    if let Some(sppr) = doc.child(s.node, P, "spPr") {
                        if let Some(x) = doc.child(sppr, A, "xfrm") {
                            moved = s.xfrm.and_then(|x| x.rect());
                            doc.detach(x);
                        }
                    }
                }
                let (name, ph_after) = &ldescr[li];
                let mut after = json!({"layout_placeholder": name, "placeholder": ph_after});
                if let Some((x, y, cx, cy)) = moved {
                    after["position"] = json!("the layout's");
                    after["position_before"] = crate::units::rect_json(x, y, cx, cy);
                }
                notes.push((at, "placeholder_moved", before, after));
            }
            Target::Plain => {
                doc.detach(ph.node);
                if doc.local(s.node) == "sp" {
                    if let Some(sppr) = doc.child(s.node, P, "spPr") {
                        if s.xfrm.and_then(|x| x.rect()).is_none() {
                            if let Some(x) = keep_at.get(&si) {
                                write_xfrm(doc, sppr, x);
                            }
                        }
                        ensure_geometry(doc, sppr);
                    }
                }
                notes.push((
                    at,
                    "placeholder_released",
                    before,
                    json!({"ordinary_shape": true, "position": "where it was"}),
                ));
            }
        }
    }
    for (at, what, before, after) in notes {
        ctx.side_effect(at, what, Some(before), Some(after));
    }
    Ok(())
}
