//! `copy_shape`: a copy of a shape (a picture, a chart with its own
//! workbook, a text box with its links, a group with everything in it) on
//! this slide or another one.

use super::{import, insert_front, stable_guid, unit_of, write_rect};
use crate::address::Place;
use crate::copy::{copy_rels_for, default_policy, CopyOptions, Edge};
use crate::names::{A, A16, NS_NONE, P};
use crate::ops::{OpCtx, OpSpec};
use crate::pkg::{remap_rids, rids_in};
use crate::shapes::{self, Kind};
use crate::units::{parse_length, rect_json};
use crate::{invalid, unsupported, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{FixOption, Result};
use serde_json::{json, Value};
use std::collections::BTreeMap;

pub(super) const SPEC: OpSpec = OpSpec {
    name: "copy_shape",
    required: &["target"],
    optional: &["to", "name", "left", "top", "width", "height"],
    run: copy_shape,
    example: r#"{"op":"copy_shape","target":{"slide":"s4","shape":"Tide chart"},"to":"s1","name":"Tide chart (summary)","left":0.5,"top":1.5,"width":6,"height":4}"#,
    note: "Copies one shape onto slide \"to\" (default: its own slide), in front of the shapes there. A picture shares its image file; a chart gets its own chart part and its own embedded workbook, so editing one never changes the other; hyperlinks keep their targets. \"name\" names the copy (default: the original's name). left/top/width/height place it (inches or a unit string); omitted ones keep the original's slide position and size. A shape inside a group is copied out to the slide's top level; a group is copied with everything in it. The copy gets fresh shape ids; animations are not copied.",
};

const FIELDS: [&str; 4] = ["left", "top", "width", "height"];

fn copy_shape(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let mut want: [Option<i64>; 4] = [None; 4];
    for (i, k) in FIELDS.iter().enumerate() {
        if let Some(v) = op.get(*k).filter(|v| !v.is_null()) {
            want[i] = Some(parse_length(v, k)?);
        }
    }
    for (i, k) in [(2, "width"), (3, "height")] {
        if want[i].is_some_and(|v| v <= 0) {
            return Err(invalid(format!("{k} must be larger than 0")).at(k));
        }
    }
    let name =
        match op.get("name").filter(|v| !v.is_null()) {
            Some(Value::String(s)) if !s.trim().is_empty() => Some(s.clone()),
            Some(_) => return Err(invalid(
                "\"name\" is the copy's name as a non-empty string (what the Selection Pane shows)",
            )
            .at("name")),
            None => None,
        };
    let t = engine.resolve_shape_target(&op["target"], op, "target")?;
    let label = t.label();
    let s = t.shape().clone();
    // what the copy holds
    let mut inside = vec![t.index];
    inside.extend(t.tree.descendants(t.index));
    for &i in &inside {
        let k = t.tree.shapes[i].kind;
        if k == Kind::Diagram {
            return Err(unsupported(format!(
                "{} is SmartArt: its drawing is tied to the slide by a relationship the SmartArt data names, which a shape copy does not carry. Copy the slide instead, or copy the shapes it is drawn with",
                if i == t.index { label.clone() } else { format!("{label} holds a SmartArt graphic that") }
            ))
            .at("target"));
        }
    }
    // destination
    let pres = engine.pres()?;
    let dest: Place = match op.get("to").filter(|v| !v.is_null()) {
        Some(v) => {
            let sl = engine.resolve_slide(&pres, v, op, "to")?;
            Place {
                part: sl.part.clone(),
                label: sl.address(),
                slide: Some(sl),
                notes: false,
            }
        }
        None => t.place.clone(),
    };
    let same_part = dest.part == t.place.part;
    // the slide-space rectangle of the original
    let mut approx = false;
    let current = match engine.effective_xfrm(&t.place.part, &t.tree, t.index)? {
        Some((x, "own")) => x
            .rect()
            .and_then(|r| t.tree.to_slide_space(t.index, r, &mut approx)),
        Some((x, _)) => x.rect(),
        None => None,
    };
    if approx {
        let mut r = unsupported(format!(
            "{label} is inside a rotated or flipped group: out of the group it would not look the same"
        ))
        .at("target");
        if let Some(top) = t.tree.shapes[t.index].groups.first() {
            let mut o = op.clone();
            o["target"] = json!(format!("{}/shape:{top}", t.place.label));
            if name.is_some() {
                if let Some(m) = o.as_object_mut() {
                    m.remove("name");
                }
            }
            r = r.with_option(FixOption::ops("Copy the whole group instead", vec![o]));
        }
        return Err(r);
    }
    let rect = match (current, want) {
        (Some(c), w) => (
            w[0].unwrap_or(c.0),
            w[1].unwrap_or(c.1),
            w[2].unwrap_or(c.2),
            w[3].unwrap_or(c.3),
        ),
        (None, [Some(x), Some(y), Some(cx), Some(cy)]) => (x, y, cx, cy),
        (None, _) => {
            let mut fixed = op.clone();
            for k in FIELDS {
                if fixed.get(k).is_none() {
                    fixed[k] = json!(1);
                }
            }
            return Err(invalid(format!(
                "{label} has no position of its own and none to inherit, so the copy needs all of left, top, width and height"
            ))
            .at("target")
            .with_option(FixOption::ops("Give all four (put your values in)", vec![fixed])));
        }
    };
    // the relationships the shape uses, copied per the same-deck policy:
    // pictures and media shared, charts with their workbooks copied
    let src = engine.snapshot()?;
    let src_doc = engine.doc(&t.place.part)?;
    let unit = unit_of(&src_doc, s.node);
    let rids = rids_in(&src_doc, unit);
    let src_ids: std::collections::BTreeSet<u32> =
        inside.iter().filter_map(|&i| t.tree.shapes[i].id).collect();
    let animated = engine.animated_ids(&t.place.part)?;
    let policy = |e: &Edge| default_policy(e, true);
    let opts = CopyOptions {
        policy: &policy,
        dedup_binaries: false,
    };
    let (map, copied) = copy_rels_for(engine, &dest.part, &src, &t.place.part, &rids, &opts)?;
    // the XML
    let doc = engine.doc_mut(&dest.part)?;
    let tree = shapes::sp_tree(doc)
        .ok_or_else(|| unsupported(format!("{} has no shape tree", dest.label)))?;
    let copy = if same_part {
        doc.deep_clone(unit)
    } else {
        import(doc, tree, &src_doc, unit)?
    };
    drop(src_doc);
    remap_rids(doc, copy, &map);
    let new_ids = renumber(doc, copy, &dest.part);
    let unglued = connections(doc, copy, &new_ids, same_part);
    // the shape (and its fallback twin) that stands for the copy
    let old_id = s.id;
    let tops: Vec<NodeId> = top_shapes(doc, copy, old_id.and_then(|i| new_ids.get(&i).copied()));
    for &n in &tops {
        if let Some(nm) = &name {
            if let Some(c) = shapes::c_nv_pr(doc, n) {
                doc.set_attr(c, NS_NONE, "name", "", nm);
            }
        }
        write_rect(doc, n, rect, &label)?;
    }
    insert_front(doc, tree, copy);
    let new_id = old_id.and_then(|i| new_ids.get(&i).copied());
    let new_label = match new_id {
        Some(i) => format!("{}/shape:{i}", dest.label),
        None => format!("{}/shape:?", dest.label),
    };
    let shown = name.clone().unwrap_or_else(|| s.name.clone());
    ctx.requested(
        new_label.clone(),
        "shape_copied",
        Some(json!(label)),
        Some(json!({"name": shown, "geometry": rect_json(rect.0, rect.1, rect.2, rect.3)})),
    );
    for (from, to) in &copied.parts {
        ctx.side_effect(
            to.clone(),
            "part_added",
            None,
            Some(json!(format!("copy of {from}"))),
        );
    }
    if !map.is_empty() {
        let mut ids: Vec<&String> = map.values().collect();
        ids.sort();
        ctx.side_effect(
            format!("{}: relationships", dest.label),
            "relationships_added",
            None,
            Some(json!(ids)),
        );
    }
    for (connector, end) in unglued {
        ctx.side_effect(
            format!("{}/shape:{connector}", dest.label),
            "connector_unglued",
            Some(json!(format!("{end} glued to a shape that was not copied"))),
            Some(json!("free end")),
        );
    }
    // what the reader should know
    let names_there: usize = {
        let d = engine.doc(&dest.part)?;
        shapes::tree(&d)
            .map(|tr| tr.shapes.iter().filter(|x| x.name == shown).count())
            .unwrap_or(0)
    };
    if names_there > 1 {
        ctx.warn(format!(
            "{new_label} is named '{shown}' like {} other shape(s) on {}: an anchor by that name is ambiguous there; use its id or give \"name\"",
            names_there - 1,
            dest.label
        ));
    }
    if same_part && want.iter().take(2).all(Option::is_none) {
        ctx.warn(format!(
            "{new_label} sits exactly on top of {label}; give left/top to move it"
        ));
    }
    if src_ids.iter().any(|i| animated.contains(i)) {
        ctx.warn(format!(
            "{label} has animations on {}; the copy has none",
            t.place.label
        ));
    }
    let has_ph = inside.iter().any(|&i| t.tree.shapes[i].ph.is_some());
    if has_ph && !same_part {
        ctx.warn(format!(
            "{new_label} is a placeholder: text it does not format itself takes the look of {}'s layout",
            dest.label
        ));
    }
    let size = pres.slide_size;
    if let Some((w, h)) = size {
        if rect.0 < 0 || rect.1 < 0 || rect.0 + rect.2 > w || rect.1 + rect.3 > h {
            ctx.warn(format!(
                "{new_label} reaches past the edge of the slide ({} x {} in)",
                crate::units::inches(w),
                crate::units::inches(h)
            ));
        }
    }
    Ok(())
}

/// Give every shape in the copy a fresh id (the same old id gets the same
/// new one, so an `mc:Choice` and its fallback stay twins) and a fresh
/// creation id. Returns old -> new.
fn renumber(doc: &mut XmlDoc, copy: NodeId, part: &str) -> BTreeMap<u32, u32> {
    let mut ids = crate::alloc::ShapeIds::of(doc);
    let mut map: BTreeMap<u32, u32> = BTreeMap::new();
    let mut nodes = vec![copy];
    nodes.extend(doc.descendants(copy));
    for &n in &nodes {
        if doc.ns(n) == P && doc.local(n) == "cNvPr" {
            let old = doc
                .attr(n, NS_NONE, "id")
                .and_then(|v| v.trim().parse::<u32>().ok());
            let new = match old {
                Some(o) => *map.entry(o).or_insert_with(|| ids.take()),
                None => ids.take(),
            };
            doc.set_attr(n, NS_NONE, "id", "", &new.to_string());
        }
    }
    for &n in &nodes {
        if doc.ns(n) == A16 && doc.local(n) == "creationId" {
            let old = doc.attr(n, NS_NONE, "id").unwrap_or_default();
            let owner = doc
                .ancestors(n)
                .into_iter()
                .find(|&a| doc.ns(a) == P && doc.local(a) == "cNvPr")
                .and_then(|c| doc.attr(c, NS_NONE, "id"))
                .unwrap_or_default();
            doc.set_attr(
                n,
                NS_NONE,
                "id",
                "",
                &stable_guid(&format!("{part}|{owner}|{old}")),
            );
        }
    }
    map
}

/// Connector ends (`a:stCxn`, `a:endCxn`) in the copy: glued to a copied
/// shape, they follow it; glued to one that was not copied, they stay glued
/// on the same slide and come loose on another. Returns the loosened ones.
fn connections(
    doc: &mut XmlDoc,
    copy: NodeId,
    ids: &BTreeMap<u32, u32>,
    same_part: bool,
) -> Vec<(String, String)> {
    let ends: Vec<NodeId> = doc
        .descendants(copy)
        .into_iter()
        .filter(|&n| doc.ns(n) == A && matches!(doc.local(n), "stCxn" | "endCxn"))
        .collect();
    let mut loose = vec![];
    for e in ends {
        let old = doc
            .attr(e, NS_NONE, "id")
            .and_then(|v| v.parse::<u32>().ok());
        match old.and_then(|o| ids.get(&o)) {
            Some(new) => doc.set_attr(e, NS_NONE, "id", "", &new.to_string()),
            None if same_part => {}
            None => {
                let owner = doc
                    .ancestor(e, P, "cxnSp")
                    .and_then(|o| shapes::c_nv_pr(doc, o))
                    .and_then(|c| doc.attr(c, NS_NONE, "id"))
                    .unwrap_or_default();
                let which = if doc.local(e) == "stCxn" {
                    "start"
                } else {
                    "end"
                };
                doc.detach(e);
                loose.push((owner, which.to_string()));
            }
        }
    }
    loose
}

/// The shape elements in the copy whose id is `id`: the copied shape, and
/// its fallback twin when it came in an `mc:AlternateContent` block.
fn top_shapes(doc: &XmlDoc, copy: NodeId, id: Option<u32>) -> Vec<NodeId> {
    if shapes::is_shape_element(doc, copy) {
        return vec![copy];
    }
    // mc:AlternateContent: its choice and fallback shapes (not their members)
    let mut out = vec![];
    for branch in doc.elements(copy) {
        for s in doc.elements(branch) {
            if !shapes::is_shape_element(doc, s) {
                continue;
            }
            let sid = shapes::c_nv_pr(doc, s)
                .and_then(|c| doc.attr(c, NS_NONE, "id"))
                .and_then(|v| v.parse::<u32>().ok());
            if id.is_none() || sid == id {
                out.push(s);
            }
        }
    }
    out
}
