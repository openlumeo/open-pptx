//! Reads of addresses: a slide with its shapes, a shape with its paragraphs
//! and runs, one paragraph, a table or a cell, the notes, a layout, a master;
//! and `explain` for them (relationships, inheritance).

use super::page;
use crate::address::{
    clip, notes_body, parse_address, table_cells, Address, Container, Place, Sub,
};
use crate::names::A;
use crate::pres::Pres;
use crate::shapes::{self, geometry_json, Kind, Tree};
use crate::text::{para_json, paragraphs};
use crate::{not_found, PptxEngine};
use lumeo_core::xmltree::XmlDoc;
use lumeo_core::Result;
use serde_json::{json, Map, Value};

/// The JSON of one shape for listings.
pub(crate) fn shape_entry(
    engine: &PptxEngine,
    place: &Place,
    doc: &XmlDoc,
    tree: &Tree,
    i: usize,
) -> Result<Value> {
    let s = &tree.shapes[i];
    let mut m = Map::new();
    m.insert(
        "address".into(),
        json!(format!("{}/{}", place.label, s.key())),
    );
    m.insert("id".into(), json!(s.id));
    m.insert("name".into(), json!(s.name));
    m.insert("kind".into(), json!(s.kind.as_str()));
    if s.text_box {
        m.insert("text_box".into(), json!(true));
    }
    let groups = tree.group_names(i);
    if !groups.is_empty() {
        m.insert("group".into(), json!(groups));
        let ids: Vec<u32> = s.groups.clone();
        m.insert("group_ids".into(), json!(ids));
    }
    if let Some(ph) = &s.ph {
        let mut p = json!({"type": ph.ty});
        if ph.has_idx {
            p["idx"] = json!(ph.idx);
        }
        m.insert("placeholder".into(), p);
    }
    let mut approx = false;
    if let Some((x, from)) = engine.effective_xfrm(&place.part, tree, i)? {
        {
            let rect = x.rect().and_then(|r| {
                if from == "own" {
                    tree.to_slide_space(i, r, &mut approx)
                } else {
                    Some(r)
                }
            });
            if let Some(r) = rect {
                let mut g = geometry_json(r, x.rot);
                if from != "own" {
                    g["inherited_from"] = json!(from);
                }
                if approx {
                    g["approximate"] = json!("inside a rotated or flipped group");
                }
                m.insert("geometry".into(), g);
            }
        }
    }
    m.insert("z".into(), json!(s.z));
    if s.hidden {
        m.insert("hidden".into(), json!(true));
    }
    if s.alternate {
        m.insert("alternate_content".into(), json!(true));
    }
    if let Some(d) = &s.descr {
        m.insert("alt_text".into(), json!(clip(d, 80)));
    }
    if s.kind != Kind::Group {
        let t = shapes::shape_text(doc, s.node);
        if !t.is_empty() {
            m.insert("text".into(), json!(clip(&t, 120)));
        }
    } else {
        let n = tree.shapes.iter().filter(|x| x.parent == Some(i)).count();
        m.insert("members".into(), json!(n));
    }
    Ok(Value::Object(m))
}

fn shapes_of(engine: &PptxEngine, place: &Place) -> Result<Vec<Value>> {
    let doc = engine.doc(&place.part)?;
    let Some(tree) = shapes::tree(&doc) else {
        return Ok(vec![]);
    };
    (0..tree.shapes.len())
        .map(|i| shape_entry(engine, place, &doc, &tree, i))
        .collect()
}

fn notes_text(engine: &PptxEngine, slide_part: &str) -> Result<Option<String>> {
    let Some(np) = engine.notes_of(slide_part)? else {
        return Ok(None);
    };
    let d = engine.doc(&np)?;
    Ok(Some(
        notes_body(&d)
            .map(|(_, b)| {
                paragraphs(&d, b)
                    .into_iter()
                    .map(|p| p.text)
                    .collect::<Vec<_>>()
                    .join("\n")
            })
            .unwrap_or_default(),
    ))
}

fn slide_read(
    engine: &PptxEngine,
    pres: &Pres,
    place: &Place,
    offset: usize,
    limit: usize,
) -> Result<Value> {
    let s = place.slide.as_ref().expect("a slide place");
    let layout = engine.layout_of(&s.part)?;
    let master = match &layout {
        Some(l) => engine.master_of(l)?,
        None => None,
    };
    let title = engine.slide_title(&s.part)?;
    let mut head = json!({
        "slide": s.address(),
        "slide_id": s.id,
        "title": title.as_ref().map(|t| t.text.clone()),
        "part": s.part,
    });
    if let Some(t) = &title {
        if t.source != "placeholder" {
            head["title_from"] = json!("a shape named like a title (no title placeholder)");
        }
    }
    if let Some(l) = &layout {
        head["layout"] = json!(engine.layout_name(l)?);
    }
    if let Some(m) = master {
        if let Some(mr) = pres.masters.iter().find(|x| x.part == m) {
            head["master"] = json!(format!("master:{}", mr.index));
        }
    }
    if let Some(sec) = pres.section_of(s.id) {
        head["section"] = json!(sec.name);
    }
    if engine.slide_hidden(&s.part)? {
        head["hidden"] = json!(true);
    }
    head["notes"] = match notes_text(engine, &s.part)? {
        Some(t) => json!(clip(&t, 200)),
        None => Value::Null,
    };
    Ok(page(
        "shapes",
        shapes_of(engine, place)?,
        offset,
        limit,
        head,
    ))
}

fn relationships_json(engine: &PptxEngine, part: &str, rids: &[String]) -> Result<Vec<Value>> {
    let mut out = vec![];
    for rid in rids {
        let Some(r) = engine.rel(part, rid)? else {
            out.push(json!({"rid": rid, "missing": true}));
            continue;
        };
        let mut v = json!({"rid": rid, "type": r.short_type()});
        if r.external {
            v["target"] = json!(r.target);
            v["external"] = json!(true);
        } else if let Some(t) = &r.target_part {
            v["target"] = json!(t);
            let users: Vec<String> = engine
                .incoming(t)?
                .into_iter()
                .filter(|(src, _)| src != part)
                .map(|(src, _)| src)
                .collect();
            if !users.is_empty() {
                v["also_used_by"] = json!(users);
            }
        }
        out.push(v);
    }
    Ok(out)
}

fn shape_read(
    engine: &PptxEngine,
    place: &Place,
    id: u32,
    sub: Sub,
    at: &str,
    offset: usize,
    limit: usize,
) -> Result<Value> {
    let t = engine.shape_by_id(place, id, at)?;
    let doc = engine.doc(&place.part)?;
    let s = t.shape().clone();
    let label = t.label();
    let mut head = shape_entry(engine, place, &doc, &t.tree, t.index)?;
    head["text"] = Value::Null;
    if let Some(m) = head.as_object_mut() {
        m.remove("text");
        m.remove("address");
        let mut first = Map::new();
        first.insert("shape".into(), json!(label));
        first.extend(std::mem::take(m));
        *m = first;
    }
    let rids: Vec<String> = crate::pkg::rids_in(&doc, s.node).into_iter().collect();
    if !rids.is_empty() {
        head["relationships"] = json!(relationships_json(engine, &place.part, &rids)?);
    }
    match (s.kind, sub) {
        (Kind::Group, _) => {
            let members: Vec<Value> = t
                .tree
                .shapes
                .iter()
                .enumerate()
                .filter(|(_, x)| x.parent == Some(t.index))
                .map(|(i, _)| shape_entry(engine, place, &doc, &t.tree, i))
                .collect::<Result<_>>()?;
            Ok(page("members", members, offset, limit, head))
        }
        (Kind::Table, Sub::None) => {
            let cells = table_cells(&doc, s.node);
            let rows = cells.iter().map(|c| c.0).max().unwrap_or(0);
            let mut grid: Vec<Value> = vec![];
            for r in 1..=rows {
                let row: Vec<Value> = cells
                    .iter()
                    .filter(|c| c.0 == r)
                    .map(|&(_, _, tc)| {
                        let text = doc
                            .child(tc, A, "txBody")
                            .map(|b| {
                                paragraphs(&doc, b)
                                    .into_iter()
                                    .map(|p| p.text)
                                    .collect::<Vec<_>>()
                                    .join("\n")
                            })
                            .unwrap_or_default();
                        let mut merged = Map::new();
                        for k in ["gridSpan", "rowSpan", "hMerge", "vMerge"] {
                            if let Some(v) = doc.attr(tc, crate::names::NS_NONE, k) {
                                merged.insert(k.into(), json!(v));
                            }
                        }
                        if merged.is_empty() {
                            json!(text)
                        } else {
                            json!({"text": text, "merge": merged})
                        }
                    })
                    .collect();
                grid.push(json!({"row": r, "cells": row}));
            }
            head["cell_address"] = json!(format!("{label}/rR/cC"));
            Ok(page("rows", grid, offset, limit, head))
        }
        (Kind::Table, Sub::Cell(r, c)) | (Kind::Table, Sub::CellPara(r, c, _)) => {
            let tc = table_cells(&doc, s.node)
                .into_iter()
                .find(|x| x.0 == r && x.1 == c)
                .ok_or_else(|| {
                    not_found(format!("{label} has no cell r{r}/c{c}")).at(at.to_string())
                })?
                .2;
            let paras = doc
                .child(tc, A, "txBody")
                .map(|b| paragraphs(&doc, b))
                .unwrap_or_default();
            let cl = format!("{label}/r{r}/c{c}");
            para_page(&doc, &cl, paras, sub, head, at, offset, limit)
        }
        (Kind::Chart, Sub::None) => {
            super::charts::chart_details(engine, &t, &mut head).map(|()| head)
        }
        (_, Sub::Cell(..)) | (_, Sub::CellPara(..)) => Err(not_found(format!(
            "{label} is a {}, not a table",
            s.kind.as_str()
        ))
        .at(at.to_string())),
        (_, sub) => {
            let paras = s.txbody.map(|b| paragraphs(&doc, b)).unwrap_or_default();
            if let Some(ph) = &s.ph {
                let chain = engine.placeholder_chain(&place.part, ph)?;
                let mut c = Map::new();
                if let Some(l) = chain.layout {
                    c.insert(
                        "layout".into(),
                        json!({"part": l.part, "shape": l.id, "name": l.name}),
                    );
                }
                if let Some(m) = chain.master {
                    c.insert(
                        "master".into(),
                        json!({"part": m.part, "shape": m.id, "name": m.name}),
                    );
                }
                if !c.is_empty() {
                    head["inherits_from"] = Value::Object(c);
                }
            }
            para_page(&doc, &label, paras, sub, head, at, offset, limit)
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn para_page(
    doc: &XmlDoc,
    label: &str,
    paras: Vec<crate::text::Para>,
    sub: Sub,
    head: Value,
    at: &str,
    offset: usize,
    limit: usize,
) -> Result<Value> {
    let entries: Vec<Value> = paras
        .iter()
        .enumerate()
        .map(|(i, p)| {
            let mut v = json!({"p": format!("{label}/p{}", i + 1)});
            if let (Some(m), Value::Object(pj)) = (v.as_object_mut(), para_json(doc, p)) {
                m.extend(pj);
            }
            v
        })
        .collect();
    match sub {
        Sub::Para(n) | Sub::CellPara(_, _, n) => entries.get(n - 1).cloned().ok_or_else(|| {
            not_found(format!(
                "{label} has {} paragraph(s); there is no p{n}",
                entries.len()
            ))
            .at(at.to_string())
        }),
        _ => Ok(page("paragraphs", entries, offset, limit, head)),
    }
}

fn notes_read(
    engine: &PptxEngine,
    pres: &Pres,
    n: usize,
    sub: Sub,
    at: &str,
    offset: usize,
    limit: usize,
) -> Result<Value> {
    let s = engine.slide_at(pres, n, at)?;
    let label = format!("{}/notes", s.address());
    let Some(np) = engine.notes_of(&s.part)? else {
        return Ok(
            json!({"notes": label, "has_notes": false, "paragraphs": [], "note": "this slide has no speaker notes; set_notes writes them"}),
        );
    };
    let doc = engine.doc(&np)?;
    let paras = notes_body(&doc)
        .map(|(_, b)| paragraphs(&doc, b))
        .unwrap_or_default();
    let head = json!({"notes": label, "has_notes": true, "part": np});
    para_page(&doc, &label, paras, sub, head, at, offset, limit)
}

fn layout_read(
    engine: &PptxEngine,
    pres: &Pres,
    place: &Place,
    offset: usize,
    limit: usize,
) -> Result<Value> {
    let doc = engine.doc(&place.part)?;
    let root = doc.root();
    let used_by: Vec<String> = pres
        .slides
        .iter()
        .filter(|s| {
            engine
                .layout_of(&s.part)
                .ok()
                .flatten()
                .is_some_and(|l| l == place.part)
        })
        .map(|s| s.address())
        .collect();
    let mut head = json!({"target": place.label, "part": place.part});
    if doc.local(root) == "sldLayout" {
        head["name"] = json!(engine.layout_name(&place.part)?);
        if let Some(t) = doc.attr(root, crate::names::NS_NONE, "type") {
            head["type"] = json!(t);
        }
        head["used_by"] = json!(used_by);
        if let Some(m) = engine.master_of(&place.part)? {
            if let Some(mr) = pres.masters.iter().find(|x| x.part == m) {
                head["master"] = json!(format!("master:{}", mr.index));
            }
        }
    } else {
        let layouts: Vec<String> = engine
            .layouts(pres)?
            .into_iter()
            .filter(|l| l.master == place.part)
            .map(|l| l.name)
            .collect();
        head["layouts"] = json!(layouts);
        if let Some(t) = engine.theme_of(&place.part)? {
            head["theme"] = json!(t);
        }
    }
    drop(doc);
    Ok(page(
        "shapes",
        shapes_of(engine, place)?,
        offset,
        limit,
        head,
    ))
}

pub(crate) fn read_address(
    engine: &PptxEngine,
    addr: &Address,
    at: &str,
    offset: usize,
    limit: usize,
) -> Result<Value> {
    let pres = engine.pres()?;
    if let Container::Notes(n) = addr.container {
        return notes_read(engine, &pres, n, addr.sub, at, offset, limit);
    }
    let place = engine.resolve_container(&pres, &addr.container, at)?;
    match addr.shape {
        Some(id) => shape_read(engine, &place, id, addr.sub, at, offset, limit),
        None => match addr.container {
            Container::Slide(_) => slide_read(engine, &pres, &place, offset, limit),
            _ => layout_read(engine, &pres, &place, offset, limit),
        },
    }
}

pub(crate) fn explain_address(engine: &PptxEngine, addr: &Address, at: &str) -> Result<Value> {
    let pres = engine.pres()?;
    if let Container::Notes(n) = addr.container {
        let s = engine.slide_at(&pres, n, at)?;
        let np = engine.notes_of(&s.part)?;
        let master = match &np {
            Some(p) => engine.related(p, "notesMaster")?.into_iter().next(),
            None => None,
        };
        return Ok(
            json!({"notes": format!("{}/notes", s.address()), "part": np, "notes_master": master}),
        );
    }
    let place = engine.resolve_container(&pres, &addr.container, at)?;
    let rels: Vec<Value> = engine
        .rels(&place.part)?
        .into_iter()
        .map(|r| json!({"rid": r.id, "type": r.short_type(), "target": r.target_part.clone().unwrap_or(r.target.clone()), "external": r.external}))
        .collect();
    match addr.shape {
        None => {
            let layout = engine.layout_of(&place.part)?;
            let master = match &layout {
                Some(l) => engine.master_of(l)?,
                None => engine.master_of(&place.part)?,
            };
            let theme = match &master {
                Some(m) => engine.theme_of(m)?,
                None => engine.theme_of(&place.part)?,
            };
            Ok(json!({
                "target": place.label,
                "part": place.part,
                "layout": layout,
                "master": master,
                "theme": theme,
                "notes": engine.notes_of(&place.part)?,
                "relationships_out": rels,
                "relationships_in": engine.incoming(&place.part)?.into_iter().map(|(s, r)| json!({"from": s, "rid": r.id, "type": r.short_type()})).collect::<Vec<_>>(),
            }))
        }
        Some(id) => {
            let t = engine.shape_by_id(&place, id, at)?;
            let doc = engine.doc(&place.part)?;
            let s = t.shape().clone();
            let rids: Vec<String> = crate::pkg::rids_in(&doc, s.node).into_iter().collect();
            let mut v = json!({
                "shape": t.label(),
                "name": s.name,
                "kind": s.kind.as_str(),
                "part": place.part,
                "relationships": relationships_json(engine, &place.part, &rids)?,
            });
            if !s.groups.is_empty() {
                v["group_path"] = json!(s
                    .groups
                    .iter()
                    .map(|g| format!("shape:{g}"))
                    .collect::<Vec<_>>());
            }
            if let Some(ph) = &s.ph {
                let chain = engine.placeholder_chain(&place.part, ph)?;
                v["placeholder"] = json!({"type": ph.ty, "idx": ph.idx});
                v["inherits_from"] = json!({
                    "layout": chain.layout.map(|l| json!({"part": l.part, "shape": l.id, "name": l.name})),
                    "master": chain.master.map(|m| json!({"part": m.part, "shape": m.id, "name": m.name})),
                    "text_style": crate::inherit::text_style_for(Some(ph)),
                });
            }
            if let Some((_, from)) = engine.effective_xfrm(&place.part, &t.tree, t.index)? {
                v["geometry_from"] = json!(from);
            }
            Ok(v)
        }
    }
}

#[allow(dead_code)]
fn _address_of(s: &str) -> Option<Address> {
    parse_address(s)
}
