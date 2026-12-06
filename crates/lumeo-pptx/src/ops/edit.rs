//! Shape basics: `delete_shape`, `rename_shape`, `set_geometry`.

use super::{OpCtx, OpSpec};
use crate::address::ShapeTarget;
use crate::names::{A, NS_NONE, P};
use crate::pkg::rids_in;
use crate::shapes::{self, Kind};
use crate::units::{parse_length, rect_json};
use crate::{invalid, unsupported, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{FixOption, Result};
use serde_json::{json, Value};
use std::collections::BTreeSet;

pub(super) const OPS: &[OpSpec] = &[
    OpSpec {
        name: "delete_shape",
        required: &["target"],
        optional: &[],
        run: delete_shape,
        example: r#"{"op":"delete_shape","target":{"slide":"s4","shape":"Draft stamp"}}"#,
        note: "Removes one shape (a group with everything in it; a shape inside a group leaves the rest of the group). The relationships only it used (its picture, chart, link) are removed from the slide, and a part nothing in the deck uses any more (the picture file, the chart and its workbook) is removed from the package; a picture another slide still shows stays. Connectors glued to it are unglued, and its animations are removed. A group left empty is removed too.",
    },
    OpSpec {
        name: "rename_shape",
        required: &["target", "name"],
        optional: &[],
        run: rename_shape,
        example: r#"{"op":"rename_shape","target":"s2/shape:5","name":"Harbor map"}"#,
        note: "Sets the shape's name (what PowerPoint's Selection Pane shows). Its id, and so its address s3/shape:ID, does not change. A name another shape on the slide already has is written, with a warning, because anchors by that name become ambiguous.",
    },
    OpSpec {
        name: "set_geometry",
        required: &["target"],
        optional: &["left", "top", "width", "height"],
        run: set_geometry,
        example: r#"{"op":"set_geometry","target":{"slide":"s2","shape":"Harbor map"},"left":1,"top":"3cm","width":"5.5in","height":240}"#,
        note: "Moves and/or resizes a shape. Values are slide positions from the top-left corner: inches as numbers, or strings with a unit (\"3cm\", \"40mm\", \"72pt\", \"914400emu\"); omitted ones keep their current value. A shape inside a group is placed in slide coordinates (converted into the group's space); moving a group moves everything in it. A placeholder that inherits its position from the layout gets its own position (the inherited one for omitted values).",
    },
];

fn delete_shape(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let t = engine.resolve_shape_target(&op["target"], op, "target")?;
    let label = t.label();
    let part = t.place.part.clone();
    let s = t.shape().clone();
    // the group a deletion empties goes too
    let mut victim = t.index;
    while let Some(g) = t.tree.shapes[victim].parent {
        let members = t.tree.shapes.iter().filter(|x| x.parent == Some(g)).count();
        if members > 1 {
            break;
        }
        victim = g;
    }
    let mut ids: BTreeSet<u32> = t.tree.shapes[victim].id.into_iter().collect();
    for d in t.tree.descendants(victim) {
        ids.extend(t.tree.shapes[d].id);
    }
    let node = t.tree.shapes[victim].node;
    let doc = engine.doc_mut(&part)?;
    // an mc:AlternateContent block that holds only this shape goes with it
    let mut remove = node;
    if let Some(choice) = doc.parent(node).filter(|&p| doc.local(p) == "Choice") {
        let only = doc.elements(choice).count() == 1;
        if let Some(ac) = doc.parent(choice).filter(|_| only) {
            remove = ac;
        }
    }
    // the relationships of everything removed (a fallback copy has its own)
    let rids = rids_in(doc, remove);
    doc.detach(remove);
    if victim != t.index {
        ctx.side_effect(
            format!("{}/{}", t.place.label, t.tree.shapes[victim].key()),
            "group_removed",
            Some(json!(t.tree.shapes[victim].name)),
            None,
        );
    }
    ctx.requested(label.clone(), "shape", Some(json!(s.name)), None);
    unglue(doc, &ids, &t, ctx);
    drop_animations(doc, &ids, &t, ctx)?;
    // relationships only this shape used, and parts nothing uses any more
    let had: BTreeSet<String> = engine.rels(&part)?.into_iter().map(|r| r.id).collect();
    let targets = engine.drop_unused_rels(&part, &rids)?;
    for rid in rids.iter().filter(|r| had.contains(*r)) {
        if engine.rel(&part, rid)?.is_none() {
            ctx.side_effect(
                format!("{}: relationship {rid}", t.place.label),
                "relationship_removed",
                Some(json!(rid)),
                None,
            );
        }
    }
    let shared: Vec<String> = targets.clone();
    for p in engine.prune(&targets)? {
        ctx.side_effect(p.clone(), "part_removed", Some(json!(p)), None);
    }
    for p in shared {
        if engine.package_ref().has_part(&p) {
            ctx.warn(format!(
                "{p} stays in the deck: something else still uses it"
            ));
        }
    }
    Ok(())
}

/// Connectors glued to a deleted shape keep their line, unglued.
fn unglue(doc: &mut XmlDoc, ids: &BTreeSet<u32>, t: &ShapeTarget, ctx: &mut OpCtx) {
    let Some(tree) = shapes::sp_tree(doc) else {
        return;
    };
    let ends: Vec<NodeId> = doc
        .descendants(tree)
        .into_iter()
        .filter(|&n| doc.ns(n) == A && matches!(doc.local(n), "stCxn" | "endCxn"))
        .filter(|&n| {
            doc.attr(n, NS_NONE, "id")
                .and_then(|v| v.parse::<u32>().ok())
                .is_some_and(|id| ids.contains(&id))
        })
        .collect();
    for e in ends {
        let owner = doc.ancestor(e, P, "cxnSp");
        let name = owner
            .and_then(|o| shapes::c_nv_pr(doc, o))
            .and_then(|c| doc.attr(c, NS_NONE, "name"))
            .unwrap_or_default();
        doc.detach(e);
        ctx.side_effect(
            format!("{}: connector '{name}'", t.place.label),
            "connector_unglued",
            Some(json!("glued to the deleted shape")),
            Some(json!("free end")),
        );
    }
}

/// Remove the animation effects of deleted shapes (`p:timing`): the effect
/// (`p:par` whose time node has a preset class) that targets one, then the
/// containers left empty, and the build entries (`p:bldP`). A timing tree
/// with no effect left is removed.
fn drop_animations(
    doc: &mut XmlDoc,
    ids: &BTreeSet<u32>,
    t: &ShapeTarget,
    ctx: &mut OpCtx,
) -> Result<()> {
    drop_animations_of(doc, ids, &t.label(), &t.place.label, ctx)
}

/// [`drop_animations`] for shapes another op removes: `what` names them in
/// a refusal, `place` is the slide's label in the receipt.
pub(super) fn drop_animations_of(
    doc: &mut XmlDoc,
    ids: &BTreeSet<u32>,
    what: &str,
    place: &str,
    ctx: &mut OpCtx,
) -> Result<()> {
    let root = doc.root();
    let Some(timing) = doc.child(root, P, "timing") else {
        return Ok(());
    };
    let hits = |doc: &XmlDoc, local: &str| -> Vec<NodeId> {
        doc.descendants(timing)
            .into_iter()
            .filter(|&n| doc.is(n, P, local))
            .filter(|&n| {
                doc.attr(n, NS_NONE, "spid")
                    .and_then(|v| v.parse::<u32>().ok())
                    .is_some_and(|id| ids.contains(&id))
            })
            .collect()
    };
    let targets = hits(doc, "spTgt");
    let mut removed = 0;
    for tg in targets {
        if !doc.is_ancestor_or_self(timing, tg) {
            continue; // already gone with an earlier effect
        }
        let effect = doc.ancestors(tg).into_iter().find(|&a| {
            doc.is(a, P, "par")
                && doc
                    .child(a, P, "cTn")
                    .is_some_and(|c| doc.attr(c, NS_NONE, "presetClass").is_some())
        });
        let Some(effect) = effect else {
            return Err(unsupported(format!(
                "{what} is the target of an animation whose structure the engine does not recognize; remove the animation in PowerPoint first"
            ))
            .at("target"));
        };
        doc.detach(effect);
        removed += 1;
    }
    for b in hits(doc, "bldP") {
        doc.detach(b);
    }
    // containers left empty
    loop {
        let empty: Vec<NodeId> = doc
            .descendants(timing)
            .into_iter()
            .filter(|&n| doc.is(n, P, "childTnLst") && doc.elements(n).next().is_none())
            .collect();
        if empty.is_empty() {
            break;
        }
        for e in empty {
            // the time node holding the list, and its p:par / p:seq wrapper
            let ctn = doc.parent(e);
            let wrapper = ctn.and_then(|c| doc.parent(c));
            match wrapper {
                Some(w) if doc.is(w, P, "par") || doc.is(w, P, "seq") => doc.detach(w),
                _ => doc.detach(e),
            }
        }
    }
    let effects_left = doc
        .descendants(timing)
        .into_iter()
        .any(|n| doc.is(n, P, "spTgt"));
    if !effects_left {
        doc.detach(timing);
    } else if let Some(bl) = doc.child(timing, P, "bldLst") {
        if doc.elements(bl).next().is_none() {
            doc.detach(bl);
        }
    }
    if removed > 0 {
        ctx.side_effect(
            format!("{place}: animations"),
            "animation_removed",
            Some(json!(removed)),
            None,
        );
    }
    Ok(())
}

fn rename_shape(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let name = op["name"]
        .as_str()
        .ok_or_else(|| invalid("\"name\" must be a string").at("name"))?;
    if name.trim().is_empty() {
        return Err(invalid(
            "\"name\" is empty; a shape name is the label the Selection Pane shows",
        )
        .at("name"));
    }
    let t = engine.resolve_shape_target(&op["target"], op, "target")?;
    let s = t.shape().clone();
    if s.name == name {
        return Err(invalid(format!(
            "nothing to change: {} is already named '{name}'",
            t.label()
        ))
        .at("name"));
    }
    let nv =
        s.nv.ok_or_else(|| unsupported(format!("{} has no p:cNvPr to name", t.label())))?;
    let clash: Vec<String> = t
        .tree
        .shapes
        .iter()
        .filter(|x| x.name == name && x.node != s.node)
        .map(|x| x.key())
        .collect();
    let doc = engine.doc_mut(&t.place.part)?;
    doc.set_attr(nv, NS_NONE, "name", "", name);
    ctx.requested(t.label(), "name", Some(json!(s.name)), Some(json!(name)));
    if !clash.is_empty() {
        ctx.warn(format!(
            "{} now shares the name '{name}' with {}: an anchor by this name is ambiguous there; use the shape's id",
            t.label(),
            clash.join(", ")
        ));
    }
    Ok(())
}

fn set_attr_num(doc: &mut XmlDoc, n: NodeId, k: &str, v: i64) {
    doc.set_attr(n, NS_NONE, k, "", &v.to_string());
}

/// The `off`/`ext` child of a transform, created when missing.
fn xfrm_child(doc: &mut XmlDoc, x: NodeId, local: &str) -> NodeId {
    if let Some(c) = doc.elements(x).find(|&c| doc.local(c) == local) {
        return c;
    }
    let ns = doc.ns(x);
    let c = doc.new_element(x, ns, local, "a");
    if local == "off" {
        doc.insert(x, 0, c);
    } else {
        let after_off = doc.elements(x).find(|&c| doc.local(c) == "off");
        match after_off {
            Some(o) => doc.insert_after(o, c),
            None => doc.insert(x, 0, c),
        }
    }
    c
}

fn set_geometry(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let mut want: [Option<i64>; 4] = [None; 4];
    for (i, k) in ["left", "top", "width", "height"].iter().enumerate() {
        if let Some(v) = op.get(*k).filter(|v| !v.is_null()) {
            want[i] = Some(parse_length(v, k)?);
        }
    }
    if want.iter().all(Option::is_none) {
        return Err(invalid(
            "give at least one of left, top, width, height (inches, or a string with a unit such as \"3cm\")",
        )
        .at("left"));
    }
    for (i, k) in [(2, "width"), (3, "height")] {
        if want[i].is_some_and(|v| v <= 0) {
            return Err(invalid(format!("{k} must be larger than 0")).at(k));
        }
    }
    let t = engine.resolve_shape_target(&op["target"], op, "target")?;
    let label = t.label();
    let s = t.shape().clone();
    if s.kind == Kind::Ink {
        return Err(
            unsupported(format!("{label} is ink; it cannot be placed by an op")).at("target"),
        );
    }
    let mut approx = false;
    // current slide-space rectangle
    let current = match engine.effective_xfrm(&t.place.part, &t.tree, t.index)? {
        Some((x, "own")) => x
            .rect()
            .and_then(|r| t.tree.to_slide_space(t.index, r, &mut approx)),
        Some((x, _inherited)) => x.rect(),
        None => None,
    };
    if approx {
        return Err(unsupported(format!(
            "{label} is inside a rotated or flipped group, where a slide position does not map to one rectangle; place the group instead"
        ))
        .at("target"));
    }
    let new = match (current, want) {
        (Some(c), w) => (
            w[0].unwrap_or(c.0),
            w[1].unwrap_or(c.1),
            w[2].unwrap_or(c.2),
            w[3].unwrap_or(c.3),
        ),
        (None, [Some(x), Some(y), Some(cx), Some(cy)]) => (x, y, cx, cy),
        (None, _) => {
            let mut fixed = op.clone();
            for k in ["left", "top", "width", "height"] {
                if fixed.get(k).is_none() {
                    fixed[k] = json!(1);
                }
            }
            return Err(invalid(format!(
                "{label} has no position of its own and none to inherit, so every one of left, top, width and height is needed"
            ))
            .at("target")
            .with_option(FixOption::ops("Give all four (put your values in)", vec![fixed])));
        }
    };
    if Some(new) == current {
        return Err(invalid(format!("nothing to change: {label} is already there")).at("left"));
    }
    let stored = t
        .tree
        .from_slide_space(t.index, new)
        .ok_or_else(|| unsupported(format!("the group around {label} has no usable transform")))?;
    let doc = engine.doc_mut(&t.place.part)?;
    let x = match shapes::xfrm_node(doc, s.node) {
        Some(x) => x,
        None => {
            let (holder, ns, prefix) = match doc.local(s.node) {
                "graphicFrame" => (s.node, P, "p"),
                "grpSp" => (
                    doc.child(s.node, P, "grpSpPr")
                        .ok_or_else(|| unsupported(format!("{label} has no p:grpSpPr")))?,
                    A,
                    "a",
                ),
                _ => (
                    doc.child(s.node, P, "spPr")
                        .ok_or_else(|| unsupported(format!("{label} has no p:spPr")))?,
                    A,
                    "a",
                ),
            };
            let x = doc.new_element(holder, ns, "xfrm", prefix);
            if ns == A && doc.prefix_for(holder, A).is_none() {
                doc.set_attr_q(x, "xmlns:a", NS_NONE, crate::names::uri::A);
            }
            if doc.local(s.node) == "graphicFrame" {
                // after p:nvGraphicFramePr
                match doc.child(s.node, P, "nvGraphicFramePr") {
                    Some(nv) => doc.insert_after(nv, x),
                    None => doc.insert(s.node, 0, x),
                }
            } else {
                doc.insert(holder, 0, x);
            }
            x
        }
    };
    let off = xfrm_child(doc, x, "off");
    set_attr_num(doc, off, "x", stored.0);
    set_attr_num(doc, off, "y", stored.1);
    let ext = xfrm_child(doc, x, "ext");
    set_attr_num(doc, ext, "cx", stored.2);
    set_attr_num(doc, ext, "cy", stored.3);
    let as_json = |r: (i64, i64, i64, i64)| rect_json(r.0, r.1, r.2, r.3);
    ctx.requested(
        label.clone(),
        "geometry",
        current.map(as_json),
        Some(as_json(new)),
    );
    if s.kind == Kind::Group {
        let n = t.tree.descendants(t.index).len();
        if current.is_some_and(|c| (c.2, c.3) != (new.2, new.3)) {
            ctx.side_effect(
                label,
                "group_members_scaled",
                None,
                Some(json!(format!("{n} shape(s) inside scale with the group"))),
            );
        }
    }
    Ok(())
}
