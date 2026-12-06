//! `"appearance": "source_template"`: the slide keeps its own layout,
//! master and theme. A template already in this deck with the same content
//! (an earlier import from the same source, or a deck built on the same
//! template) is reused; otherwise the layout is copied, with its master and
//! theme when no equal master exists. A copied master gets only the layouts
//! the imported slides use, so slides from one source template share one
//! master, one theme, and one copy of each layout.

use super::xml::{put_new, MASTER_ORDER};
use super::{Images, OpCtx};
use crate::alloc::next_master_layout_id;
use crate::copy::{copy_graph, CopyOptions, Edge, Policy};
use crate::names::{rel, NS_NONE, P};
use crate::{unsupported, PptxEngine};
use lumeo_core::xmltree::XmlDoc;
use lumeo_core::Result;
use serde_json::json;
use std::collections::BTreeMap;

/// What a part's relationships point at, for comparing two parts by
/// content: id -> (type, target bytes or external target).
fn rel_contents(
    engine: &PptxEngine,
    part: &str,
    skip: &[&str],
) -> Result<BTreeMap<String, (String, Vec<u8>)>> {
    let mut out = BTreeMap::new();
    for r in engine.rels(part)? {
        if skip.contains(&r.short_type()) {
            continue;
        }
        let bytes = if r.external {
            r.target.clone().into_bytes()
        } else {
            match r.target_part.as_deref().and_then(|t| engine.pkg.resolve(t)) {
                Some(t) => engine.pkg.part(t)?.as_ref().clone(),
                None => vec![],
            }
        };
        out.insert(r.id.clone(), (r.rel_type.clone(), bytes));
    }
    Ok(out)
}

/// A master's XML without its layout list (which differs between a copy
/// and its source).
fn master_text(doc: &XmlDoc) -> String {
    let mut d = doc.clone();
    if let Some(l) = d.child(d.root(), P, "sldLayoutIdLst") {
        d.detach(l);
    }
    d.serialize()
}

fn same_master(dst: &PptxEngine, d: &str, src: &PptxEngine, s: &str) -> Result<bool> {
    let (a, b) = (dst.doc(d)?, src.doc(s)?);
    if master_text(&a) != master_text(&b) {
        return Ok(false);
    }
    Ok(rel_contents(dst, d, &["slideLayout"])? == rel_contents(src, s, &["slideLayout"])?)
}

fn same_layout(dst: &PptxEngine, d: &str, src: &PptxEngine, s: &str) -> Result<bool> {
    if dst.doc(d)?.serialize() != src.doc(s)?.serialize() {
        return Ok(false);
    }
    Ok(rel_contents(dst, d, &["slideMaster"])? == rel_contents(src, s, &["slideMaster"])?)
}

/// The destination layout for a source layout under `source_template`.
pub(super) fn layout_for(
    engine: &mut PptxEngine,
    src: &PptxEngine,
    src_layout: &str,
    images: &mut Images,
    ctx: &mut OpCtx,
) -> Result<String> {
    let src_master = src.master_of(src_layout)?.ok_or_else(|| {
        unsupported(format!(
            "the source layout {src_layout} has no slide master, so its template cannot be brought along; use \"appearance\": \"destination_layout\" or \"keep_look\""
        ))
        .at("appearance")
    })?;
    let master = match find_master(engine, src, &src_master)? {
        Some(m) => m,
        None => copy_master(engine, src, &src_master, images, ctx)?,
    };
    for l in engine.related(&master, "slideLayout")? {
        if same_layout(engine, &l, src, src_layout)? {
            return Ok(l);
        }
    }
    copy_layout(engine, src, src_layout, &master, images, ctx)
}

fn find_master(engine: &PptxEngine, src: &PptxEngine, src_master: &str) -> Result<Option<String>> {
    for m in engine.pres()?.masters {
        if same_master(engine, &m.part, src, src_master)? {
            return Ok(Some(m.part));
        }
    }
    Ok(None)
}

/// Every master tree of the deck (for fresh master/layout ids).
fn master_docs(engine: &PptxEngine) -> Result<Vec<std::sync::Arc<XmlDoc>>> {
    engine
        .pres()?
        .masters
        .iter()
        .map(|m| engine.doc(&m.part))
        .collect()
}

fn fresh_master_layout_id(engine: &PptxEngine) -> Result<u32> {
    let docs = master_docs(engine)?;
    let refs: Vec<&XmlDoc> = docs.iter().map(|d| d.as_ref()).collect();
    let pres = engine.doc(engine.main_part())?;
    Ok(next_master_layout_id(&pres, &refs))
}

fn copy_master(
    engine: &mut PptxEngine,
    src: &PptxEngine,
    src_master: &str,
    images: &mut Images,
    ctx: &mut OpCtx,
) -> Result<String> {
    let index = images.clone();
    let policy = |e: &Edge| match e.short_type() {
        "slideLayout" => Policy::Drop,
        "image" => index.policy(src, e),
        _ => Policy::Copy,
    };
    let copied = copy_graph(
        engine,
        &src.pkg,
        src_master,
        &CopyOptions {
            policy: &policy,
            dedup_binaries: false,
        },
    )?;
    images.learn(engine, &copied)?;
    let part = copied.root.clone();
    {
        let doc = engine.doc_mut(&part)?;
        if let Some(l) = doc.child(doc.root(), P, "sldLayoutIdLst") {
            let kids: Vec<_> = doc.elements(l).collect();
            for k in kids {
                doc.detach(k);
            }
        }
    }
    let id = fresh_master_layout_id(engine)?;
    let main = engine.main_part().to_string();
    let rid = engine.add_rel(&main, rel::SLIDE_MASTER, &part, false)?;
    let doc = engine.doc_mut(&main)?;
    let root = doc.root();
    let lst = match doc.child(root, P, "sldMasterIdLst") {
        Some(l) => l,
        None => put_new(
            doc,
            root,
            super::xml::PRESENTATION_ORDER,
            P,
            "sldMasterIdLst",
            "p",
        ),
    };
    let n = doc.new_element(lst, P, "sldMasterId", "p");
    doc.append(lst, n);
    doc.set_attr(n, NS_NONE, "id", "", &id.to_string());
    crate::pkg::set_rel_attr(doc, n, "id", &rid);
    let added: Vec<String> = copied.added().into_iter().cloned().collect();
    ctx.side_effect(
        part.clone(),
        "slide_master_added",
        None,
        Some(json!({"from": src_master, "parts": added})),
    );
    Ok(part)
}

fn copy_layout(
    engine: &mut PptxEngine,
    src: &PptxEngine,
    src_layout: &str,
    master: &str,
    images: &mut Images,
    ctx: &mut OpCtx,
) -> Result<String> {
    let index = images.clone();
    let to_master = master.to_string();
    let policy = |e: &Edge| match e.short_type() {
        "slideMaster" => Policy::Map(to_master.clone()),
        "image" => index.policy(src, e),
        _ => Policy::Copy,
    };
    let copied = copy_graph(
        engine,
        &src.pkg,
        src_layout,
        &CopyOptions {
            policy: &policy,
            dedup_binaries: false,
        },
    )?;
    images.learn(engine, &copied)?;
    let part = copied.root.clone();
    let id = fresh_master_layout_id(engine)?;
    let rid = engine.add_rel(master, rel::SLIDE_LAYOUT, &part, false)?;
    let doc = engine.doc_mut(master)?;
    let root = doc.root();
    let lst = match doc.child(root, P, "sldLayoutIdLst") {
        Some(l) => l,
        None => put_new(doc, root, MASTER_ORDER, P, "sldLayoutIdLst", "p"),
    };
    let n = doc.new_element(lst, P, "sldLayoutId", "p");
    doc.append(lst, n);
    doc.set_attr(n, NS_NONE, "id", "", &id.to_string());
    crate::pkg::set_rel_attr(doc, n, "id", &rid);
    let name = engine.layout_name(&part)?;
    ctx.side_effect(
        part.clone(),
        "slide_layout_added",
        None,
        Some(json!({"name": name, "from": src_layout, "master": master})),
    );
    Ok(part)
}
