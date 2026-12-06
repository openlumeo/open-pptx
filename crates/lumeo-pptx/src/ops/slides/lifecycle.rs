//! `delete_slide`, `move_slide`, `add_slide`, `duplicate_slide`.

use super::lookalike::{self, Advice};
use super::{
    choose_section, new_slide_entry, placement, renew_ids, report_moves, resolve_section,
    section_lists, section_of, slide_arg, write_sections, write_slide_order,
};
use crate::address::clip;
use crate::alloc::free_partname;
use crate::copy::{copy_graph, default_policy, CopyOptions, Edge};
use crate::inherit::master_type;
use crate::names::{ct, rel, uri, NS_NONE, P, R};
use crate::pres::{Pres, SlideRef};
use crate::shapes::{self, Kind};
use crate::text::{self, NewPara};
use crate::{invalid, refuse, unsupported, OpCtx, PptxEngine};
use lumeo_core::xml::escape_attr;
use lumeo_core::xmltree::NodeId;
use lumeo_core::{FixOption, Result};
use serde_json::{json, Value};
use std::collections::BTreeMap;

fn ids(pres: &Pres) -> Vec<u32> {
    pres.slides.iter().map(|s| s.id).collect()
}

fn title_of(engine: &PptxEngine, slide: &SlideRef) -> Result<Value> {
    Ok(engine
        .slide_title(&slide.part)?
        .map_or(Value::Null, |t| json!(t.text)))
}

/// The label of a part in receipts: a slide's address, its notes, else
/// the part name.
fn part_label(pres: &Pres, engine: &PptxEngine, part: &str) -> String {
    for s in &pres.slides {
        if s.part.eq_ignore_ascii_case(part) {
            return s.address();
        }
        if engine
            .notes_of(&s.part)
            .ok()
            .flatten()
            .is_some_and(|n| n.eq_ignore_ascii_case(part))
        {
            return format!("{}/notes", s.address());
        }
    }
    part.to_string()
}

pub(in crate::ops) fn delete_slide(
    engine: &mut PptxEngine,
    op: &Value,
    ctx: &mut OpCtx,
) -> Result<()> {
    let pres = engine.pres()?;
    let slide = slide_arg(engine, &pres, op, "slide")?;
    let title = title_of(engine, &slide)?;
    let main = engine.main_part().to_string();
    let own_notes = engine.notes_of(&slide.part)?;
    // links to the slide from other slides and notes pages
    for (src, r) in engine.incoming(&slide.part)? {
        if src.eq_ignore_ascii_case(&main)
            || src.eq_ignore_ascii_case(&slide.part)
            || own_notes
                .as_deref()
                .is_some_and(|n| n.eq_ignore_ascii_case(&src))
        {
            continue;
        }
        let label = part_label(&pres, engine, &src);
        let doc = engine.doc_mut(&src)?;
        let users: Vec<NodeId> = doc
            .descendants(doc.root())
            .into_iter()
            .filter(|&n| {
                doc.try_el(n).is_some_and(|e| {
                    e.attrs
                        .iter()
                        .any(|a| a.ns == R && !a.name.starts_with("xmlns") && a.value() == r.id)
                })
            })
            .collect();
        for &n in &users {
            if !matches!(doc.local(n), "hlinkClick" | "hlinkMouseOver" | "hlinkHover") {
                return Err(unsupported(format!(
                    "{label} uses {} in a <{}> element through relationship {}; the engine removes only hyperlinks to a deleted slide",
                    slide.address(),
                    doc.local(n),
                    r.id
                ))
                .at("slide"));
            }
        }
        for n in users {
            doc.detach(n);
        }
        engine.remove_rel(&src, &r.id)?;
        ctx.side_effect(
            label,
            "link_removed",
            Some(json!(format!("link to {}", slide.address()))),
            None,
        );
    }
    let doc = engine.doc_mut(&main)?;
    // custom shows
    let root = doc.root();
    if let Some(lst) = doc.child(root, P, "custShowLst") {
        for show in doc.elements(lst).collect::<Vec<_>>() {
            let name = doc.attr(show, NS_NONE, "name").unwrap_or_default();
            let Some(sl) = doc.child(show, P, "sldLst") else {
                continue;
            };
            let hits: Vec<NodeId> = doc
                .elements(sl)
                .filter(|&s| doc.attr(s, R, "id").as_deref() == Some(slide.rid.as_str()))
                .collect();
            if hits.is_empty() {
                continue;
            }
            for h in hits {
                doc.detach(h);
            }
            let left = doc.elements(sl).count();
            ctx.side_effect(
                format!("custom show '{name}'"),
                "slide_removed",
                Some(json!(slide.address())),
                None,
            );
            if left == 0 {
                ctx.warn(format!(
                    "custom show '{name}' has no slides left; set_custom_show with \"slides\": [] removes it"
                ));
            }
        }
    }
    // sections
    let before = ids(&pres);
    let order: Vec<u32> = before.iter().copied().filter(|&i| i != slide.id).collect();
    if let Some(k) = section_of(&pres, slide.id) {
        let lists = section_lists(&pres, &order, &BTreeMap::new());
        write_sections(doc, &lists);
        ctx.side_effect(
            format!("section '{}'", pres.sections[k].name),
            "slide_removed",
            Some(json!(slide.address())),
            None,
        );
        if lists[k].is_empty() {
            ctx.warn(format!(
                "section '{}' is empty now; delete_section removes it",
                pres.sections[k].name
            ));
        }
    }
    let doc = engine.doc_mut(&main)?;
    doc.detach(slide.node);
    engine.remove_rel(&main, &slide.rid)?;
    ctx.requested(slide.address(), "slide", Some(title), None);
    for p in engine.prune(std::slice::from_ref(&slide.part))? {
        if !p.eq_ignore_ascii_case(&slide.part) {
            ctx.side_effect(p.clone(), "part_removed", Some(json!(p)), None);
        }
    }
    report_moves(ctx, &pres, &before, &order, None, &[slide.id]);
    Ok(())
}

pub(in crate::ops) fn move_slide(
    engine: &mut PptxEngine,
    op: &Value,
    ctx: &mut OpCtx,
) -> Result<()> {
    let pres = engine.pres()?;
    let slide = slide_arg(engine, &pres, op, "slide")?;
    let before = ids(&pres);
    let others: Vec<u32> = before.iter().copied().filter(|&i| i != slide.id).collect();
    let (index, given) = placement(engine, &pres, op, Some(&slide), slide.index - 1)?;
    let requested = match op.get("section").filter(|v| !v.is_null()) {
        Some(v) => Some(resolve_section(&pres, v, op, "section")?),
        None => None,
    };
    if !given && requested.is_none() {
        return Err(invalid(
            "say where the slide goes: \"position\" (its new number, \"start\" or \"end\"), \"after\" or \"before\" another slide, and/or \"section\"",
        )
        .at("position"));
    }
    let current = section_of(&pres, slide.id);
    let sec = choose_section(&pres, &others, index, requested, current, op)?;
    let mut order = others.clone();
    order.insert(index, slide.id);
    if order == before && sec == current {
        return Err(invalid(format!(
            "nothing to change: {} is already there{}",
            slide.address(),
            current
                .map(|k| format!(", in section '{}'", pres.sections[k].name))
                .unwrap_or_default()
        ))
        .at("position"));
    }
    let main = engine.main_part().to_string();
    let doc = engine.doc_mut(&main)?;
    write_slide_order(doc, &order);
    let lists = sec.map(|k| {
        let assign = BTreeMap::from([(slide.id, k)]);
        section_lists(&pres, &order, &assign)
    });
    if let Some(l) = &lists {
        write_sections(doc, l);
    }
    if order != before {
        ctx.requested(
            slide.address(),
            "slide_moved",
            Some(json!(slide.address())),
            Some(json!(format!("s{}", index + 1))),
        );
    }
    report_moves(ctx, &pres, &before, &order, lists.as_deref(), &[slide.id]);
    Ok(())
}

/// Register a new slide part: presentation relationship, `p:sldId` at
/// `index` of the current show order, its section. Returns the new
/// 1-based position.
fn register_slide(
    engine: &mut PptxEngine,
    pres: &Pres,
    part: &str,
    index: usize,
    section: Option<usize>,
) -> Result<(usize, u32)> {
    let main = engine.main_part().to_string();
    let rid = engine.add_rel(&main, rel::SLIDE, part, false)?;
    let doc = engine.doc_mut(&main)?;
    let id = new_slide_entry(doc, &rid)?;
    let mut order = ids(pres);
    order.insert(index, id);
    write_slide_order(doc, &order);
    if let Some(k) = section {
        let assign = BTreeMap::from([(id, k)]);
        write_sections(doc, &section_lists(pres, &order, &assign));
    }
    Ok((index + 1, id))
}

/// Where a new slide goes and its section.
fn new_slide_place(
    engine: &PptxEngine,
    pres: &Pres,
    op: &Value,
    default: usize,
    prefer: Option<usize>,
) -> Result<(usize, Option<usize>)> {
    let (index, _) = placement(engine, pres, op, None, default)?;
    let requested = match op.get("section").filter(|v| !v.is_null()) {
        Some(v) => Some(resolve_section(pres, v, op, "section")?),
        None => None,
    };
    let all = ids(pres);
    let sec = choose_section(pres, &all, index, requested, prefer, op)?;
    Ok((index, sec))
}

/// Paragraphs of a "title"/"body" value: a string (\n between paragraphs)
/// or a list of strings.
fn paras_of(v: &Value, field: &str) -> Result<Vec<NewPara>> {
    match v {
        Value::String(s) => Ok(s
            .replace("\r\n", "\n")
            .split('\n')
            .map(|l| NewPara::Text(l.to_string()))
            .collect()),
        Value::Array(a) => a
            .iter()
            .enumerate()
            .map(|(i, x)| text::parse_para(x, &format!("{field}[{i}]")))
            .collect(),
        other => Err(invalid(format!(
            "\"{field}\" is a string (\\n between paragraphs) or a list of paragraphs, got {other}"
        ))
        .at(field.to_string())),
    }
}

/// `layout` value: "NAME", "layout:NAME" or "master:N/layout:NAME".
pub(super) fn layout_arg(
    engine: &PptxEngine,
    pres: &Pres,
    op: &Value,
) -> Result<crate::pres::LayoutRef> {
    let s = op["layout"].as_str().ok_or_else(|| {
        invalid(
            "\"layout\" is a layout's name, e.g. \"Title and Content\" (read layouts lists them)",
        )
        .at("layout")
    })?;
    let s = s.trim();
    let (master, name) = match s.strip_prefix("master:") {
        Some(rest) => match rest.split_once('/') {
            Some((n, l)) => (
                n.trim().parse::<usize>().ok(),
                l.trim().strip_prefix("layout:").unwrap_or(l.trim()),
            ),
            None => (None, rest),
        },
        None => (None, s.strip_prefix("layout:").unwrap_or(s)),
    };
    engine.resolve_layout(pres, master, name, "layout")
}

/// A layout placeholder a new slide takes.
struct NewPh {
    attrs: String,
    ty: String,
    name: String,
    text: bool,
}

/// "Title 1" -> "Title".
fn base_name(name: &str) -> String {
    let t = name
        .trim_end_matches(|c: char| c.is_ascii_digit())
        .trim_end();
    if t.is_empty() {
        "Placeholder".to_string()
    } else {
        t.to_string()
    }
}

pub(in crate::ops) fn add_slide(
    engine: &mut PptxEngine,
    op: &Value,
    ctx: &mut OpCtx,
) -> Result<()> {
    let pres = engine.pres()?;
    let layout = layout_arg(engine, &pres, op)?;
    let title = match op.get("title").filter(|v| !v.is_null()) {
        Some(v) => Some(paras_of(v, "title")?),
        None => None,
    };
    let body = match op.get("body").filter(|v| !v.is_null()) {
        Some(v) => Some(paras_of(v, "body")?),
        None => None,
    };
    let (index, sec) = new_slide_place(engine, &pres, op, pres.slides.len(), None)?;
    // the layout's placeholders
    let ld = engine.doc(&layout.part)?;
    let tree = shapes::tree(&ld);
    let mut phs: Vec<NewPh> = vec![];
    if let Some(t) = &tree {
        for s in &t.shapes {
            let Some(ph) = &s.ph else { continue };
            if s.kind != Kind::Shape
                || s.parent.is_some()
                || matches!(ph.ty.as_str(), "dt" | "ftr" | "sldNum" | "hdr")
            {
                continue;
            }
            let mut attrs = String::new();
            for k in ["type", "orient", "sz", "idx"] {
                if let Some(v) = ld.attr(ph.node, NS_NONE, k) {
                    attrs.push_str(&format!(" {k}=\"{}\"", escape_attr(&v)));
                }
            }
            phs.push(NewPh {
                attrs,
                ty: ph.ty.clone(),
                name: base_name(&s.name),
                text: !matches!(
                    ph.ty.as_str(),
                    "pic" | "tbl" | "chart" | "clipArt" | "dgm" | "media"
                ),
            });
        }
    }
    drop(ld);
    let lname = layout.name.clone();
    let title_ph = phs
        .iter()
        .position(|p| matches!(p.ty.as_str(), "title" | "ctrTitle"));
    let body_cands: Vec<usize> = (0..phs.len())
        .filter(|&i| {
            phs[i].text
                && master_type(&phs[i].ty) == "body"
                && !matches!(phs[i].ty.as_str(), "title" | "ctrTitle")
        })
        .collect();
    let all_layouts = engine.layouts(&pres)?;
    let other_layouts = |want: &str| -> Vec<Value> {
        all_layouts
            .iter()
            .filter(|l| l.part != layout.part)
            .filter(|l| {
                let Ok(d) = engine.doc(&l.part) else {
                    return false;
                };
                shapes::tree(&d).is_some_and(|t| {
                    t.shapes.iter().any(|s| {
                        s.ph.as_ref().is_some_and(|p| match want {
                            "title" => matches!(p.ty.as_str(), "title" | "ctrTitle"),
                            _ => {
                                master_type(&p.ty) == "body"
                                    && !matches!(p.ty.as_str(), "title" | "ctrTitle")
                            }
                        })
                    })
                })
            })
            .take(4)
            .map(|l| {
                let mut f = op.clone();
                f["layout"] = json!(l.name);
                f
            })
            .collect()
    };
    if title.is_some() && title_ph.is_none() {
        let mut r = invalid(format!(
            "layout '{lname}' has no title placeholder, so \"title\" has nowhere to go"
        ))
        .at("title");
        for f in other_layouts("title") {
            let label = format!("Use layout '{}'", f["layout"].as_str().unwrap_or(""));
            r = r.with_option(FixOption::ops(label, vec![f]));
        }
        return Err(r);
    }
    // shape ids: 2, 3... in layout order
    let new_ids: Vec<u32> = (0..phs.len()).map(|i| i as u32 + 2).collect();
    let body_at = match (&body, body_cands.as_slice()) {
        (None, _) => None,
        (Some(_), [one]) => Some(*one),
        (Some(_), []) => {
            let mut r = invalid(format!(
                "layout '{lname}' has no body placeholder, so \"body\" has nowhere to go"
            ))
            .at("body");
            for f in other_layouts("body") {
                let label = format!("Use layout '{}'", f["layout"].as_str().unwrap_or(""));
                r = r.with_option(FixOption::ops(label, vec![f]));
            }
            return Err(r);
        }
        (Some(b), many) => {
            let mut r = refuse(
                lumeo_core::RefusalKind::AmbiguousTarget,
                format!(
                    "layout '{lname}' has {} body placeholders ({}); add the slide without \"body\" and fill the one you mean with set_text",
                    many.len(),
                    many.iter()
                        .map(|&i| format!("'{} {}'", phs[i].name, new_ids[i] - 1))
                        .collect::<Vec<_>>()
                        .join(", ")
                ),
            )
            .at("body");
            let text: Vec<Value> = b.iter().map(|p| json!(p.text())).collect();
            for &i in many {
                let mut add = op.clone();
                if let Some(m) = add.as_object_mut() {
                    m.remove("body");
                }
                let set = json!({"op": "set_text", "target": format!("s{}/shape:{}", index + 1, new_ids[i]), "paragraphs": text});
                r = r.with_option(FixOption::ops(
                    format!("Put it in '{} {}'", phs[i].name, new_ids[i] - 1),
                    vec![add, set],
                ));
            }
            return Err(r);
        }
    };
    // A layout no slide uses gives the new slide the template's default look, which is
    // often not the look of the deck's own slides (their formatting may be their own).
    let mut used: Vec<String> = vec![];
    for s in &pres.slides {
        if let Some(l) = engine.layout_of(&s.part)? {
            if let Some(found) = all_layouts.iter().find(|x| x.part == l) {
                used.push(found.name.clone());
            }
        }
    }
    let unused_layout = (!used.is_empty() && !used.contains(&lname)).then(|| {
        let mut names: Vec<String> = vec![];
        for n in used {
            if !names.contains(&n) {
                names.push(n);
            }
        }
        let shown: Vec<String> = names.iter().take(3).map(|n| format!("'{n}'")).collect();
        format!(
            "no other slide uses layout '{lname}' (they use {}), so this slide takes the template's default look and may not match them; to copy an existing slide's look, duplicate_slide it and set_text its title and body",
            shown.join(", ")
        )
    });
    let mut xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="{}" xmlns:r="{}" xmlns:p="{}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>"#,
        uri::A,
        uri::R,
        uri::P
    );
    for (i, p) in phs.iter().enumerate() {
        let id = new_ids[i];
        xml.push_str(&format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="{} {}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph{}/></p:nvPr></p:nvSpPr><p:spPr/>{}</p:sp>"#,
            escape_attr(&p.name),
            id - 1,
            p.attrs,
            if p.text {
                "<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>"
            } else {
                ""
            }
        ));
    }
    xml.push_str("</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>");
    let part = free_partname(&engine.pkg, "ppt/slides", "slide", "xml");
    engine.add_part(&part, xml.into_bytes(), ct::SLIDE)?;
    engine.add_rel(&part, rel::SLIDE_LAYOUT, &layout.part, false)?;
    let (pos, _) = register_slide(engine, &pres, &part, index, sec)?;
    let addr = format!("s{pos}");
    ctx.requested(
        addr.clone(),
        "slide_added",
        None,
        Some(json!({"layout": lname, "part": part})),
    );
    for (which, at, paras) in [("title", title_ph, &title), ("body", body_at, &body)] {
        let (Some(i), Some(paras)) = (at, paras) else {
            continue;
        };
        let doc = engine.doc_mut(&part)?;
        let tree =
            shapes::tree(doc).ok_or_else(|| unsupported("the new slide has no shape tree"))?;
        let Some(tb) = tree
            .shapes
            .iter()
            .find(|s| s.id == Some(new_ids[i]))
            .and_then(|s| s.txbody)
        else {
            continue;
        };
        text::set_paragraphs(doc, tb, paras)?;
        let t: Vec<String> = paras.iter().map(NewPara::text).collect();
        ctx.requested(
            format!("{addr}/shape:{}", new_ids[i]),
            which,
            None,
            Some(json!(clip(&t.join("\n"), 200))),
        );
    }
    if let Some(general) = unused_layout {
        // compare with the deck's own slides; the general warning when there is no reference
        let filled = |at: Option<usize>, given: bool| at.filter(|_| given).map(|i| new_ids[i]);
        match lookalike::advise(
            engine,
            &pres,
            &lname,
            &part,
            filled(title_ph, title.is_some()),
            filled(body_at, body.is_some()),
            op,
            index,
            sec,
        )? {
            Advice::NoReference => ctx.warn(general),
            Advice::Same => {}
            Advice::Differs(warnings) => {
                for w in warnings {
                    ctx.warn(w);
                }
            }
        }
    }
    let fresh = engine.pres()?;
    report_moves(ctx, &pres, &ids(&pres), &ids(&fresh), None, &[]);
    if let Some(k) = sec {
        ctx.side_effect(addr, "section", None, Some(json!(pres.sections[k].name)));
    }
    Ok(())
}

pub(in crate::ops) fn duplicate_slide(
    engine: &mut PptxEngine,
    op: &Value,
    ctx: &mut OpCtx,
) -> Result<()> {
    let pres = engine.pres()?;
    let slide = slide_arg(engine, &pres, op, "slide")?;
    let own = section_of(&pres, slide.id);
    let (index, sec) = new_slide_place(engine, &pres, op, slide.index, own)?;
    let src_notes = engine.notes_of(&slide.part)?;
    let src = engine.snapshot()?;
    let policy = |e: &Edge| default_policy(e, true);
    let copied = copy_graph(
        engine,
        &src,
        &slide.part,
        &CopyOptions {
            policy: &policy,
            dedup_binaries: false,
        },
    )?;
    let root = copied.root.clone();
    let mut renewed = 0;
    let doc = engine.doc_mut(&root)?;
    renewed += renew_ids(doc, &root);
    let notes = src_notes
        .as_ref()
        .and_then(|n| copied.parts.get(n))
        .cloned();
    if let Some(n) = &notes {
        let d = engine.doc_mut(n)?;
        renewed += renew_ids(d, n);
    }
    let (pos, _) = register_slide(engine, &pres, &root, index, sec)?;
    let addr = format!("s{pos}");
    ctx.requested(
        addr.clone(),
        "slide_added",
        None,
        Some(json!({"copy_of": slide.address(), "part": root})),
    );
    let added: Vec<&String> = copied.added().into_iter().filter(|p| **p != root).collect();
    if !added.is_empty() {
        ctx.side_effect(addr.clone(), "parts_copied", None, Some(json!(added)));
    }
    let shared: Vec<&String> = copied
        .linked
        .iter()
        .map(|(_, d)| d)
        .filter(|d| !d.eq_ignore_ascii_case(&slide.part))
        .collect();
    if !shared.is_empty() {
        ctx.side_effect(addr.clone(), "parts_shared", None, Some(json!(shared)));
    }
    if renewed > 0 {
        ctx.side_effect(
            addr.clone(),
            "ids_renewed",
            None,
            Some(json!(format!(
                "{renewed} creation/field id(s) made new so the copy is its own slide"
            ))),
        );
    }
    let fresh = engine.pres()?;
    report_moves(ctx, &pres, &ids(&pres), &ids(&fresh), None, &[]);
    if let Some(k) = sec {
        ctx.side_effect(addr, "section", None, Some(json!(pres.sections[k].name)));
    }
    Ok(())
}
