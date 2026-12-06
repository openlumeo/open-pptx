//! `arrange_shape`: stacking order (PowerPoint's Arrange > Order).

use super::{unit_of, unit_shape, units};
use crate::address::{parse_address, ShapeTarget};
use crate::ops::{OpCtx, OpSpec};
use crate::shapes::c_nv_pr;
use crate::{invalid, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{FixOption, Result};
use serde_json::{json, Value};

pub(super) const SPEC: OpSpec = OpSpec {
    name: "arrange_shape",
    required: &["target"],
    optional: &["to", "behind", "in_front_of", "z"],
    run: arrange_shape,
    example: r#"{"op":"arrange_shape","target":{"slide":"s3","shape":"Harbor photo"},"behind":{"slide":"s3","shape":"Tide caption"}}"#,
    note: "Changes the stacking order of one shape. Give exactly one of: \"to\": \"front\" | \"back\" | \"forward\" | \"backward\" (one place), \"behind\" or \"in_front_of\": another shape (an id, a name or an anchor; on the same slide), or \"z\": its position, 0 = furthest back (read s3 lists each shape's z). Only the order changes: position, crop, id and everything else stay. A shape inside a group moves among the members of its group; a group moves with everything in it.",
};

const TO: [&str; 4] = ["front", "back", "forward", "backward"];

fn shape_key(doc: &XmlDoc, unit: NodeId) -> String {
    let s = unit_shape(doc, unit);
    let id = c_nv_pr(doc, s)
        .and_then(|c| doc.attr(c, crate::names::NS_NONE, "id"))
        .unwrap_or_else(|| "?".into());
    format!("shape:{id}")
}

fn shape_name(doc: &XmlDoc, unit: NodeId) -> String {
    let s = unit_shape(doc, unit);
    c_nv_pr(doc, s)
        .and_then(|c| doc.attr(c, crate::names::NS_NONE, "name"))
        .unwrap_or_default()
}

/// The other shape of `behind` / `in_front_of`: on the target's slide
/// unless the value names another place (which is then refused).
fn reference(
    engine: &PptxEngine,
    t: &ShapeTarget,
    v: &Value,
    op: &Value,
    field: &str,
) -> Result<ShapeTarget> {
    let r = match v {
        Value::Number(_) => engine.resolve_shape_in(&t.place, v, op, field)?,
        Value::String(s) if parse_address(s).is_some() => {
            engine.resolve_shape_target(v, op, field)?
        }
        Value::String(_) => engine.resolve_shape_in(&t.place, v, op, field)?,
        Value::Object(m) if !m.contains_key("slide") && !m.contains_key("in") => {
            match m.get("shape") {
                Some(s) if !m.contains_key("text") => {
                    engine.resolve_shape_in(&t.place, s, op, &format!("{field}.shape"))?
                }
                _ => {
                    let mut anchored = v.clone();
                    anchored["in"] = json!(t.place.label);
                    engine.resolve_shape_target(&anchored, op, field)?
                }
            }
        }
        _ => engine.resolve_shape_target(v, op, field)?,
    };
    if r.place.part != t.place.part {
        return Err(invalid(format!(
            "\"{field}\" names {}, which is not on {} where {} is; stacking order is per slide",
            r.label(),
            t.place.label,
            t.label()
        ))
        .at(field.to_string()));
    }
    Ok(r)
}

/// The unit among `members` (children of `container`) that holds `node`,
/// if `node` is inside `container` at any depth.
fn holder_in(doc: &XmlDoc, container: NodeId, node: NodeId) -> Option<NodeId> {
    let mut cur = unit_of(doc, node);
    loop {
        let p = doc.parent(cur)?;
        if p == container {
            return Some(cur);
        }
        cur = unit_of(doc, p);
    }
}

fn arrange_shape(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let given: Vec<&str> = ["to", "behind", "in_front_of", "z"]
        .into_iter()
        .filter(|k| op.get(*k).is_some_and(|v| !v.is_null()))
        .collect();
    if given.len() != 1 {
        let mut base = op.clone();
        for k in ["to", "behind", "in_front_of", "z"] {
            if let Some(o) = base.as_object_mut() {
                o.remove(k);
            }
        }
        let mut r = invalid(if given.is_empty() {
            "say where the shape goes: \"to\" (front, back, forward, backward), \"behind\" or \"in_front_of\" another shape, or \"z\" (0 = furthest back)".to_string()
        } else {
            format!(
                "give one of \"to\", \"behind\", \"in_front_of\", \"z\", not {}",
                given.join(" and ")
            )
        })
        .at(given.get(1).copied().unwrap_or("to"));
        for k in given.iter().copied() {
            let mut o = base.clone();
            o[k] = op[k].clone();
            r = r.with_option(FixOption::ops(format!("Use only \"{k}\""), vec![o]));
        }
        if given.is_empty() {
            for to in ["front", "back"] {
                let mut o = base.clone();
                o["to"] = json!(to);
                r = r.with_option(FixOption::ops(format!("Bring it to the {to}"), vec![o]));
            }
        }
        return Err(r);
    }
    let how = given[0];
    if how == "to" {
        let ok = op["to"].as_str().is_some_and(|s| TO.contains(&s));
        if !ok {
            let mut r = invalid(format!(
                "\"to\" is one of {}, got {}",
                TO.join(", "),
                op["to"]
            ))
            .at("to");
            for to in TO {
                let mut o = op.clone();
                o["to"] = json!(to);
                r = r.with_option(FixOption::ops(format!("\"to\": \"{to}\""), vec![o]));
            }
            return Err(r);
        }
    }
    if how == "z" && op["z"].as_u64().is_none() {
        return Err(invalid(format!(
            "\"z\" is a position among the shape's siblings, 0 = furthest back; got {}",
            op["z"]
        ))
        .at("z"));
    }
    let t = engine.resolve_shape_target(&op["target"], op, "target")?;
    let label = t.label();
    let r = match how {
        "behind" | "in_front_of" => Some(reference(engine, &t, &op[how], op, how)?),
        _ => None,
    };
    let part = t.place.part.clone();
    let doc = engine.doc(&part)?;
    let me = unit_of(&doc, t.shape().node);
    let container = doc
        .parent(me)
        .ok_or_else(|| invalid(format!("{label} is not in a shape tree")))?;
    let members = units(&doc, container);
    let n = members.len();
    let cur = members
        .iter()
        .position(|&u| u == me)
        .ok_or_else(|| invalid(format!("{label} is not among its siblings")))?;
    let where_ = if container == t.tree.root {
        t.place.label.clone()
    } else {
        format!("its group '{}'", shape_name(&doc, unit_of(&doc, container)))
    };
    // position in the list without the shape
    let rest: Vec<NodeId> = members.iter().copied().filter(|&u| u != me).collect();
    let new = match how {
        "to" => match op["to"].as_str().unwrap_or_default() {
            "front" => n - 1,
            "back" => 0,
            "forward" => (cur + 1).min(n - 1),
            _ => cur.saturating_sub(1),
        },
        "z" => {
            let z = op["z"].as_u64().unwrap_or(0) as usize;
            if z >= n {
                let mut o = op.clone();
                o["z"] = json!(n - 1);
                return Err(invalid(format!(
                    "{label} has {n} sibling position(s) in {where_} (z 0 to {}); {z} is past the front",
                    n - 1
                ))
                .at("z")
                .with_option(FixOption::ops("Put it in front", vec![o])));
            }
            z
        }
        _ => {
            let r = r.as_ref().expect("resolved above");
            let other = r.shape().node;
            if unit_of(&doc, other) == me || doc.is_ancestor_or_self(me, other) {
                return Err(invalid(format!(
                    "\"{how}\" names {} itself (or a shape inside it)",
                    label
                ))
                .at(how));
            }
            let Some(h) = holder_in(&doc, container, other) else {
                // the other shape is in another group: offer the group that
                // holds the target at the other shape's level
                let them = unit_of(&doc, other);
                let their = doc.parent(them).expect("in a tree");
                let mut rr = invalid(format!(
                    "{} is in {}, {label} in {where_}: a shape is stacked only among the members of its own group",
                    r.label(),
                    if their == t.tree.root {
                        format!("the top level of {}", t.place.label)
                    } else {
                        format!("the group '{}'", shape_name(&doc, unit_of(&doc, their)))
                    }
                ))
                .at(how);
                if let Some(g) = holder_in(&doc, their, t.shape().node) {
                    let gs = unit_shape(&doc, g);
                    if let Some(gi) = t.tree.index_of(gs) {
                        let mut o = op.clone();
                        o["target"] =
                            json!(format!("{}/{}", t.place.label, t.tree.shapes[gi].key()));
                        rr = rr.with_option(FixOption::ops(
                            format!(
                                "Move the whole group '{}' that holds {label}",
                                t.tree.shapes[gi].name
                            ),
                            vec![o],
                        ));
                    }
                }
                return Err(rr);
            };
            let at = rest.iter().position(|&u| u == h).expect("a sibling");
            if h != unit_of(&doc, other) {
                ctx.warn(format!(
                    "{} is inside the group '{}'; {label} goes {} the whole group",
                    r.label(),
                    shape_name(&doc, h),
                    if how == "behind" {
                        "behind"
                    } else {
                        "in front of"
                    }
                ));
            }
            if how == "behind" {
                at
            } else {
                at + 1
            }
        }
    };
    if new == cur {
        return Err(invalid(format!(
            "nothing to change: {label} is already at z {cur} of {n} in {where_}{}",
            match (cur, n) {
                (_, 1) => " (it is the only shape there)".to_string(),
                (0, _) => " (furthest back)".to_string(),
                (c, n) if c + 1 == n => " (in front)".to_string(),
                _ => String::new(),
            }
        ))
        .at(how));
    }
    let before_keys: Vec<String> = members.iter().map(|&u| shape_key(&doc, u)).collect();
    drop(doc);
    let doc = engine.doc_mut(&part)?;
    doc.detach(me);
    if new < rest.len() {
        doc.insert_before(rest[new], me);
    } else {
        doc.insert_after(*rest.last().expect("more than one sibling"), me);
    }
    let after = units(doc, container);
    let after_keys: Vec<String> = after.iter().map(|&u| shape_key(doc, u)).collect();
    let mut b = json!({"z": cur, "of": n});
    let mut a = json!({"z": new, "of": n});
    if n <= 30 {
        b["order"] = json!(before_keys);
        a["order"] = json!(after_keys);
    }
    ctx.requested(label, "z_order", Some(b), Some(a));
    Ok(())
}
