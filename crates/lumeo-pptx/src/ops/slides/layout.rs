//! `apply_layout`: give a slide another layout of the deck.
//!
//! What PowerPoint does when a layout is changed, and so what this does:
//! the slide's relationship to its layout is pointed at the new one, and
//! each placeholder on the slide is linked to a placeholder of the new
//! layout by taking its `idx` (and type), so it inherits that placeholder's
//! position (when it has none of its own) and text styles. Shapes that are
//! not placeholders, text and explicit positions do not change. An empty
//! placeholder with no counterpart is removed (PowerPoint drops it too); a
//! placeholder with content and no counterpart is refused until the op maps
//! it, so nothing is silently cut loose.

use super::lifecycle::layout_arg;
use super::slide_arg;
use crate::address::clip;
use crate::inherit::master_type;
use crate::names::{A, NS_NONE, P};
use crate::shapes::{self, Kind, Tree};
use crate::{invalid, refuse, unsupported, OpCtx, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{FixOption, RefusalKind, Result};
use serde_json::{json, Map, Value};
use std::collections::{BTreeMap, BTreeSet};

/// A placeholder of the new layout.
#[derive(Debug, Clone)]
struct Target {
    ty: String,
    /// `type` as the layout writes it (None: absent, which means obj).
    ty_attr: Option<String>,
    idx_attr: Option<String>,
    name: String,
}

impl Target {
    fn label(&self) -> String {
        match &self.idx_attr {
            Some(i) => format!("'{}' ({}, idx {i})", self.name, self.ty),
            None => format!("'{}' ({})", self.name, self.ty),
        }
    }
}

fn is_title(ty: &str) -> bool {
    matches!(ty, "title" | "ctrTitle")
}

fn is_footer(ty: &str) -> bool {
    matches!(ty, "dt" | "ftr" | "sldNum" | "hdr")
}

/// What becomes of one slide placeholder.
#[derive(Debug, Clone)]
enum Fate {
    Link(usize),
    /// Mapped to null: stays, unlinked, with its position made its own.
    Keep,
}

fn targets_of(doc: &XmlDoc, tree: &Tree) -> Vec<Target> {
    tree.shapes
        .iter()
        .filter(|s| s.parent.is_none())
        .filter_map(|s| {
            let ph = s.ph.as_ref()?;
            Some(Target {
                ty: ph.ty.clone(),
                ty_attr: doc.attr(ph.node, NS_NONE, "type"),
                idx_attr: doc.attr(ph.node, NS_NONE, "idx"),
                name: s.name.clone(),
            })
        })
        .collect()
}

/// The slide shape a "placeholders"/"reset_formatting" entry names: its id
/// or its name.
fn slide_shape(tree: &Tree, key: &str, field: &str) -> Result<usize> {
    let key = key.trim();
    let key = key.strip_prefix("shape:").unwrap_or(key);
    if let Ok(id) = key.parse::<u32>() {
        if let Some(i) = tree.shapes.iter().position(|s| s.id == Some(id)) {
            return Ok(i);
        }
    }
    let hits: Vec<usize> = (0..tree.shapes.len())
        .filter(|&i| tree.shapes[i].name.trim() == key)
        .collect();
    match hits.as_slice() {
        [one] => Ok(*one),
        [] => Err(refuse(
            RefusalKind::TargetNotFound,
            format!(
                "the slide has no shape named or numbered '{}'; its placeholders: {}",
                clip(key, 60),
                tree.shapes
                    .iter()
                    .filter(|s| s.ph.is_some())
                    .map(|s| format!("{} '{}'", s.key(), s.name))
                    .collect::<Vec<_>>()
                    .join(", ")
            ),
        )
        .at(field.to_string())),
        many => Err(refuse(
            RefusalKind::AmbiguousTarget,
            format!(
                "{} shapes on the slide are named '{}' ({}); use the id",
                many.len(),
                clip(key, 60),
                many.iter()
                    .map(|&i| tree.shapes[i].key())
                    .collect::<Vec<_>>()
                    .join(", ")
            ),
        )
        .at(field.to_string())),
    }
}

/// The layout placeholder a "placeholders" value names: its idx (a number)
/// or its name.
fn layout_target(targets: &[Target], v: &Value, field: &str, layout: &str) -> Result<usize> {
    let list = || {
        targets
            .iter()
            .map(Target::label)
            .collect::<Vec<_>>()
            .join(", ")
    };
    let hit = match v {
        Value::Number(n) => {
            let want = n.to_string();
            targets
                .iter()
                .position(|t| t.idx_attr.as_deref().map(str::trim) == Some(want.as_str()))
        }
        Value::String(s) => {
            let s = s.trim();
            targets.iter().position(|t| t.name.trim() == s).or_else(|| {
                targets
                    .iter()
                    .position(|t| t.idx_attr.as_deref().map(str::trim) == Some(s))
            })
        }
        _ => None,
    };
    hit.ok_or_else(|| {
        refuse(
            RefusalKind::TargetNotFound,
            format!(
                "layout '{layout}' has no placeholder {v}; its placeholders: {}",
                list()
            ),
        )
        .at(field.to_string())
    })
}

/// Remove direct character formatting from a text body: every `a:rPr`,
/// `a:endParaRPr` and paragraph `a:defRPr` keeps only its language and
/// proofing attributes and its hyperlinks; the shape's own list styles go.
/// Returns how many elements changed.
fn reset_body(doc: &mut XmlDoc, body: NodeId) -> usize {
    const KEEP_ATTRS: &[&str] = &[
        "lang", "altLang", "dirty", "err", "noProof", "smtClean", "smtId", "bmk",
    ];
    const KEEP_KIDS: &[&str] = &["hlinkClick", "hlinkMouseOver", "rtl", "extLst"];
    let mut n = 0;
    if let Some(ls) = doc.child(body, A, "lstStyle") {
        let kids: Vec<NodeId> = doc.elements(ls).collect();
        if !kids.is_empty() {
            for k in kids {
                doc.detach(k);
            }
            n += 1;
        }
    }
    let props: Vec<NodeId> = doc
        .descendants(body)
        .into_iter()
        .filter(|&e| {
            doc.ns(e) == A
                && (matches!(doc.local(e), "rPr" | "endParaRPr")
                    || (doc.local(e) == "defRPr"
                        && doc.parent(e).is_some_and(|p| doc.is(p, A, "pPr"))))
        })
        .collect();
    for p in props {
        let mut changed = false;
        let drop_attrs: Vec<(u8, String)> = doc
            .try_el(p)
            .map(|e| {
                e.attrs
                    .iter()
                    .filter(|a| !a.name.starts_with("xmlns") && !KEEP_ATTRS.contains(&a.local()))
                    .map(|a| (a.ns, a.local().to_string()))
                    .collect()
            })
            .unwrap_or_default();
        for (ns, local) in drop_attrs {
            changed |= doc.remove_attr(p, ns, &local);
        }
        let kids: Vec<NodeId> = doc
            .elements(p)
            .filter(|&k| !KEEP_KIDS.contains(&doc.local(k)))
            .collect();
        for k in kids {
            doc.detach(k);
            changed = true;
        }
        if changed {
            n += 1;
        }
    }
    n
}

/// Give a shape its own transform (`a:xfrm` in `p:spPr`, `p:xfrm` in a
/// graphic frame) with this slide-space rectangle.
fn bake_xfrm(doc: &mut XmlDoc, node: NodeId, r: (i64, i64, i64, i64)) -> Result<()> {
    let (holder, ns, prefix, first) = match doc.local(node) {
        "graphicFrame" => (node, P, "p", false),
        _ => (
            doc.child(node, P, "spPr")
                .ok_or_else(|| unsupported("the placeholder has no p:spPr"))?,
            A,
            "a",
            true,
        ),
    };
    let x = doc.new_element(holder, ns, "xfrm", prefix);
    if ns == A && doc.prefix_for(holder, A).is_none() {
        doc.set_attr_q(x, "xmlns:a", NS_NONE, crate::names::uri::A);
    }
    let off = doc.new_element(holder, A, "off", "a");
    doc.set_attr(off, NS_NONE, "x", "", &r.0.to_string());
    doc.set_attr(off, NS_NONE, "y", "", &r.1.to_string());
    let ext = doc.new_element(holder, A, "ext", "a");
    doc.set_attr(ext, NS_NONE, "cx", "", &r.2.to_string());
    doc.set_attr(ext, NS_NONE, "cy", "", &r.3.to_string());
    doc.append(x, off);
    doc.append(x, ext);
    if first {
        doc.insert(holder, 0, x);
    } else {
        match doc.child(node, P, "nvGraphicFramePr") {
            Some(nv) => doc.insert_after(nv, x),
            None => doc.insert(node, 0, x),
        }
    }
    Ok(())
}

fn ph_json(doc: &XmlDoc, ph: NodeId) -> Value {
    let mut m = Map::new();
    for k in ["type", "idx"] {
        if let Some(v) = doc.attr(ph, NS_NONE, k) {
            m.insert(k.to_string(), json!(v));
        }
    }
    Value::Object(m)
}

pub(in crate::ops) fn apply_layout(
    engine: &mut PptxEngine,
    op: &Value,
    ctx: &mut OpCtx,
) -> Result<()> {
    let pres = engine.pres()?;
    let slide = slide_arg(engine, &pres, op, "slide")?;
    let layout = layout_arg(engine, &pres, op)?;
    let lname = layout.name.clone();
    let addr = slide.address();
    let old_layout = engine.layout_of(&slide.part)?;
    let old_name = match &old_layout {
        Some(l) => Some(engine.layout_name(l)?),
        None => None,
    };
    let same = old_layout
        .as_deref()
        .is_some_and(|l| l.eq_ignore_ascii_case(&layout.part));
    let reset = op.get("reset_formatting").filter(|v| !v.is_null());
    if same && reset.is_none() {
        return Err(invalid(format!(
            "nothing to change: {addr} already uses layout '{lname}'"
        ))
        .at("layout"));
    }
    let ldoc = engine.doc(&layout.part)?;
    let ltree = shapes::tree(&ldoc)
        .ok_or_else(|| unsupported(format!("layout '{lname}' has no shape tree")))?;
    let targets = targets_of(&ldoc, &ltree);
    drop(ldoc);
    let sdoc = engine.doc(&slide.part)?;
    let tree =
        shapes::tree(&sdoc).ok_or_else(|| unsupported(format!("{addr} has no shape tree")))?;
    let phs: Vec<usize> = (0..tree.shapes.len())
        .filter(|&i| tree.shapes[i].ph.is_some())
        .collect();
    let mut fate: BTreeMap<usize, Fate> = BTreeMap::new();
    let mut taken: BTreeSet<usize> = BTreeSet::new();
    // explicit map
    if let Some(m) = op.get("placeholders").filter(|v| !v.is_null()) {
        let m = m.as_object().ok_or_else(|| {
            invalid("\"placeholders\" maps slide shapes to layout placeholders: {\"Shape name or id\": layout idx or name, or null}")
                .at("placeholders")
        })?;
        for (k, v) in m {
            let field = format!("placeholders.{k}");
            let i = slide_shape(&tree, k, &field)?;
            if tree.shapes[i].ph.is_none() {
                return Err(invalid(format!(
                    "{addr}/{} '{}' is not a placeholder; a shape that is not a placeholder keeps its place and look under any layout, so leave it out",
                    tree.shapes[i].key(),
                    tree.shapes[i].name
                ))
                .at(field));
            }
            if v.is_null() {
                fate.insert(i, Fate::Keep);
                continue;
            }
            let t = layout_target(&targets, v, &field, &lname)?;
            if !taken.insert(t) {
                return Err(invalid(format!(
                    "two slide shapes are mapped to layout placeholder {}; each takes one",
                    targets[t].label()
                ))
                .at(field));
            }
            fate.insert(i, Fate::Link(t));
        }
    }
    // automatic links, strictest rule first
    type Rule = fn(&crate::shapes::Placeholder, &Target) -> bool;
    let rules: [Rule; 4] = [
        |p, t| is_title(&p.ty) && is_title(&t.ty),
        |p, t| {
            p.ty == t.ty
                && (p.has_idx || p.idx != 0)
                && t.idx_attr
                    .as_deref()
                    .and_then(|v| v.trim().parse::<u32>().ok())
                    == Some(p.idx)
        },
        |p, t| p.ty == t.ty,
        |p, t| {
            !is_title(&p.ty)
                && !is_title(&t.ty)
                && !is_footer(&p.ty)
                && master_type(&p.ty) == master_type(&t.ty)
        },
    ];
    for (r, rule) in rules.iter().enumerate() {
        for &i in &phs {
            if fate.contains_key(&i) {
                continue;
            }
            let p = tree.shapes[i].ph.as_ref().expect("a placeholder");
            let cands: Vec<usize> = (0..targets.len())
                .filter(|t| !taken.contains(t) && rule(p, &targets[*t]))
                .collect();
            let pick = match cands.as_slice() {
                [] => continue,
                [one] => *one,
                many if r == 0 => many[0],
                many => {
                    let s = &tree.shapes[i];
                    let mut e = refuse(
                        RefusalKind::AmbiguousTarget,
                        format!(
                            "{addr}/{} '{}' ({}) could take any of {} placeholders of layout '{lname}' ({}); say which in \"placeholders\"",
                            s.key(),
                            s.name,
                            p.ty,
                            many.len(),
                            many.iter().map(|&t| targets[t].label()).collect::<Vec<_>>().join(", ")
                        ),
                    )
                    .at("placeholders");
                    for &t in many.iter().take(6) {
                        let mut f = op.clone();
                        let key = s.id.map_or(s.name.clone(), |id| id.to_string());
                        f["placeholders"][key] = match &targets[t].idx_attr {
                            Some(x) => x.trim().parse::<u64>().map_or(json!(x), |n| json!(n)),
                            None => json!(targets[t].name),
                        };
                        e = e.with_option(FixOption::ops(
                            format!("Link it to {}", targets[t].label()),
                            vec![f],
                        ));
                    }
                    return Err(e);
                }
            };
            taken.insert(pick);
            fate.insert(i, Fate::Link(pick));
        }
    }
    // placeholders left without a counterpart
    let mut remove: Vec<usize> = vec![];
    for &i in &phs {
        if fate.contains_key(&i) {
            continue;
        }
        let s = &tree.shapes[i];
        let p = s.ph.as_ref().expect("a placeholder");
        if is_footer(&p.ty) {
            continue; // date, footer, slide number: inherited from the master as before
        }
        let empty = s.kind == Kind::Shape && shapes::shape_text(&sdoc, s.node).trim().is_empty();
        if empty {
            remove.push(i);
            continue;
        }
        let key = s.id.map_or(s.name.clone(), |id| id.to_string());
        let mut e = refuse(
            RefusalKind::WouldBreakReferences,
            format!(
                "{addr}/{} '{}' ({} placeholder{}) has content and layout '{lname}' has no free placeholder of its kind{}; map it in \"placeholders\": to a layout placeholder, or to null to keep it where it is without a link",
                s.key(),
                s.name,
                p.ty,
                if p.has_idx { format!(", idx {}", p.idx) } else { String::new() },
                {
                    let used: Vec<String> = taken
                        .iter()
                        .filter(|t| master_type(&targets[**t].ty) == master_type(&p.ty))
                        .map(|&t| targets[t].label())
                        .collect();
                    if used.is_empty() { String::new() } else { format!(" ({} is taken)", used.join(", ")) }
                }
            ),
        )
        .at("placeholders");
        let mut keep = op.clone();
        keep["placeholders"][key.clone()] = Value::Null;
        e = e.with_option(FixOption::ops("Keep it where it is, unlinked", vec![keep]));
        for t in (0..targets.len())
            .filter(|t| !taken.contains(t) && !is_footer(&targets[*t].ty))
            .take(4)
        {
            let mut f = op.clone();
            f["placeholders"][key.clone()] = match &targets[t].idx_attr {
                Some(x) => x.trim().parse::<u64>().map_or(json!(x), |n| json!(n)),
                None => json!(targets[t].name),
            };
            e = e.with_option(FixOption::ops(
                format!("Link it to {}", targets[t].label()),
                vec![f],
            ));
        }
        return Err(e);
    }
    // the shapes to reset
    let mut resets: BTreeSet<usize> = BTreeSet::new();
    match reset {
        None => {}
        Some(Value::Bool(true)) => {
            resets.extend(
                fate.iter()
                    .filter(|(_, f)| matches!(f, Fate::Link(_)))
                    .map(|(i, _)| *i),
            );
        }
        Some(Value::Bool(false)) => {}
        Some(Value::Array(a)) => {
            for (n, v) in a.iter().enumerate() {
                let field = format!("reset_formatting[{n}]");
                let key = match v {
                    Value::String(s) => s.clone(),
                    Value::Number(x) => x.to_string(),
                    _ => return Err(invalid("\"reset_formatting\" lists shapes by name or id").at(field)),
                };
                let i = slide_shape(&tree, &key, &field)?;
                if tree.shapes[i].ph.is_none() {
                    return Err(invalid(format!(
                        "{addr}/{} '{}' is not a placeholder, so it has no layout style to follow; set its formatting directly",
                        tree.shapes[i].key(),
                        tree.shapes[i].name
                    ))
                    .at(field));
                }
                resets.insert(i);
            }
        }
        Some(other) => {
            return Err(invalid(format!(
                "\"reset_formatting\" is true (every linked placeholder) or a list of shapes, got {other}"
            ))
            .at("reset_formatting"))
        }
    }
    // positions to make explicit: unlinked placeholders keep where they are
    let mut bake: Vec<(usize, (i64, i64, i64, i64))> = vec![];
    for (&i, f) in &fate {
        let own = tree.shapes[i].xfrm.and_then(|x| x.rect()).is_some();
        if matches!(f, Fate::Keep) && !own {
            if let Some((x, _)) = engine.effective_xfrm(&slide.part, &tree, i)? {
                if let Some(r) = x.rect() {
                    bake.push((i, r));
                }
            }
        }
    }
    drop(sdoc);
    // write
    let doc = engine.doc_mut(&slide.part)?;
    for (&i, f) in &fate {
        let s = &tree.shapes[i];
        let ph = s.ph.as_ref().expect("a placeholder").node;
        let before = ph_json(doc, ph);
        match f {
            Fate::Link(t) => {
                let t = &targets[*t];
                for (k, v) in [("type", &t.ty_attr), ("idx", &t.idx_attr)] {
                    match v {
                        Some(v) => {
                            if doc.attr(ph, NS_NONE, k).as_deref() != Some(v.as_str()) {
                                doc.set_attr(ph, NS_NONE, k, "", v);
                            }
                        }
                        None => {
                            doc.remove_attr(ph, NS_NONE, k);
                        }
                    }
                }
                let after = ph_json(doc, ph);
                if before != after || !same {
                    let mut a = after.clone();
                    a["layout_placeholder"] = json!(t.name);
                    ctx.requested(
                        format!("{addr}/{}", s.key()),
                        "placeholder",
                        Some(before),
                        Some(a),
                    );
                }
                if s.xfrm.and_then(|x| x.rect()).is_none() && !same {
                    ctx.side_effect(
                        format!("{addr}/{}", s.key()),
                        "position_from_layout",
                        None,
                        Some(json!(format!("follows {} of layout '{lname}'", t.label()))),
                    );
                }
            }
            Fate::Keep => {
                ctx.requested(
                    format!("{addr}/{}", s.key()),
                    "placeholder_unlinked",
                    Some(before),
                    None,
                );
            }
        }
    }
    for (i, r) in &bake {
        bake_xfrm(doc, tree.shapes[*i].node, *r)?;
        ctx.side_effect(
            format!("{addr}/{}", tree.shapes[*i].key()),
            "position_made_explicit",
            None,
            Some(crate::units::rect_json(r.0, r.1, r.2, r.3)),
        );
    }
    for &i in &resets {
        let s = &tree.shapes[i];
        let Some(body) = s.txbody else { continue };
        let n = reset_body(doc, body);
        if n > 0 {
            ctx.requested(
                format!("{addr}/{}", s.key()),
                "formatting_reset",
                Some(json!(format!(
                    "{n} formatting element(s) with direct formatting"
                ))),
                Some(json!("follows the layout's text styles")),
            );
        } else {
            ctx.warn(format!(
                "{addr}/{} '{}' had no direct character formatting: it already follows the layout's styles",
                s.key(),
                s.name
            ));
        }
    }
    for &i in &remove {
        let s = &tree.shapes[i];
        doc.detach(s.node);
        ctx.side_effect(
            format!("{addr}/{}", s.key()),
            "empty_placeholder_removed",
            Some(json!(s.name)),
            None,
        );
    }
    // their animations go with them
    let gone: BTreeSet<u32> = remove.iter().filter_map(|&i| tree.shapes[i].id).collect();
    if !gone.is_empty() {
        crate::ops::edit::drop_animations_of(
            doc,
            &gone,
            &format!("an empty placeholder of {addr}"),
            &addr,
            ctx,
        )
        .map_err(|r| r.at("layout"))?;
    }
    if !same {
        let rel = engine
            .rels(&slide.part)?
            .into_iter()
            .find(|r| r.short_type() == "slideLayout" && !r.external);
        match rel {
            Some(r) => engine.retarget_rel(&slide.part, &r.id, &layout.part)?,
            None => {
                engine.add_rel(
                    &slide.part,
                    crate::names::rel::SLIDE_LAYOUT,
                    &layout.part,
                    false,
                )?;
            }
        }
        ctx.requested(
            addr,
            "layout",
            old_name.map(|n| json!(n)),
            Some(json!(lname)),
        );
    } else if resets.is_empty() {
        return Err(invalid(format!(
            "nothing to change: {addr} already uses layout '{lname}'"
        ))
        .at("layout"));
    }
    Ok(())
}
