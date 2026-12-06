//! `add_section`, `rename_section`, `delete_section`, `set_custom_show`.

use super::{resolve_section, section_of, slide_arg, write_sections};
use crate::address::clip;
use crate::names::{uri, NS_NONE, P, P14, R};
use crate::pres::{section_list, Pres};
use crate::{invalid, OpCtx, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{FixOption, Result};
use serde_json::{json, Value};

/// The `ext` uri PowerPoint files the section list under.
const SECTIONS_EXT: &str = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}";

fn name_arg(op: &Value) -> Result<String> {
    let name = op["name"]
        .as_str()
        .ok_or_else(|| invalid("\"name\" must be a string").at("name"))?
        .trim()
        .to_string();
    if name.is_empty() {
        return Err(invalid("\"name\" is empty").at("name"));
    }
    Ok(name)
}

fn taken(pres: &Pres, name: &str, op: &Value) -> Result<()> {
    if let Some(k) = pres
        .sections
        .iter()
        .position(|s| crate::normalize::same_folded(&s.name, name))
    {
        let mut fixed = op.clone();
        fixed["name"] = json!(format!("{name} 2"));
        return Err(invalid(format!(
            "section {} is already named '{}': two sections with one name make \"section\" ambiguous; choose another name",
            k + 1,
            pres.sections[k].name
        ))
        .at("name")
        .with_option(FixOption::ops("Use another name (put yours in)", vec![fixed])));
    }
    Ok(())
}

/// A section id PowerPoint accepts (a GUID), derived from the deck's
/// section ids and the name, never one in use.
fn new_section_id(pres: &Pres, name: &str) -> String {
    let mut n = pres.sections.len();
    loop {
        let g = super::super::notes::stable_guid(&format!("section|{name}|{n}"));
        if !pres.sections.iter().any(|s| s.id.eq_ignore_ascii_case(&g)) {
            return g;
        }
        n += 1;
    }
}

/// The `p14:sectionLst`, created (in a new `p:ext` of the presentation's
/// `p:extLst`) when the deck has none.
fn ensure_section_list(doc: &mut XmlDoc) -> NodeId {
    if let Some(l) = section_list(doc) {
        return l;
    }
    let root = doc.root();
    let ext_lst = match doc.child(root, P, "extLst") {
        Some(e) => e,
        None => {
            let e = doc.new_element(root, P, "extLst", "p");
            doc.append(root, e); // extLst is the last child of p:presentation
            e
        }
    };
    let ext = doc.new_element(ext_lst, P, "ext", "p");
    doc.set_attr(ext, NS_NONE, "uri", "", SECTIONS_EXT);
    let lst = doc.new_element(ext, P14, "sectionLst", "p14");
    if doc.prefix_for(ext, P14).is_none() {
        doc.set_attr_q(lst, "xmlns:p14", NS_NONE, uri::P14);
    }
    doc.append(ext, lst);
    doc.append(ext_lst, ext);
    lst
}

/// A new `p14:section` with an empty slide list.
fn new_section(doc: &mut XmlDoc, lst: NodeId, name: &str, id: &str) -> NodeId {
    let s = doc.new_element(lst, P14, "section", "p14");
    doc.set_attr(s, NS_NONE, "name", "", name);
    doc.set_attr(s, NS_NONE, "id", "", id);
    let ids = doc.new_element(lst, P14, "sldIdLst", "p14");
    doc.append(s, ids);
    s
}

pub(in crate::ops) fn add_section(
    engine: &mut PptxEngine,
    op: &Value,
    ctx: &mut OpCtx,
) -> Result<()> {
    let name = name_arg(op)?;
    let pres = engine.pres()?;
    taken(&pres, &name, op)?;
    let start = match op.get("slide").filter(|v| !v.is_null()) {
        Some(_) => Some(slide_arg(engine, &pres, op, "slide")?),
        None => None,
    };
    let mut id = new_section_id(&pres, &name);
    let order: Vec<u32> = pres.slides.iter().map(|s| s.id).collect();
    let main = engine.main_part().to_string();
    // the new section's place among the sections and the slide lists after
    let (at, lists): (usize, Vec<Vec<u32>>) = if pres.sections.is_empty() {
        match &start {
            Some(s) if s.index > 1 => (
                1,
                vec![order[..s.index - 1].to_vec(), order[s.index - 1..].to_vec()],
            ),
            _ => (0, vec![order.clone()]),
        }
    } else {
        let mut lists: Vec<Vec<u32>> = pres.sections.iter().map(|s| s.slide_ids.clone()).collect();
        match &start {
            None => {
                lists.push(vec![]);
                (pres.sections.len(), lists)
            }
            Some(s) => {
                let k = section_of(&pres, s.id).ok_or_else(|| {
                    invalid(format!(
                        "{} is in no section, so a section cannot start there; the deck's sections need repair in PowerPoint",
                        s.address()
                    ))
                    .at("slide")
                })?;
                let cut = lists[k].iter().position(|&i| i == s.id).unwrap_or(0);
                let tail = lists[k].split_off(cut);
                lists.insert(k + 1, tail);
                (k + 1, lists)
            }
        }
    };
    let doc = engine.doc_mut(&main)?;
    let fresh_list = section_list(doc).is_none();
    let lst = ensure_section_list(doc);
    let existing: Vec<NodeId> = doc
        .elements(lst)
        .filter(|&s| doc.is(s, P14, "section"))
        .collect();
    let mut default_id = None;
    if fresh_list && lists.len() == 2 {
        let did = super::super::notes::stable_guid("section|Default Section|0");
        if did.eq_ignore_ascii_case(&id) {
            // the new section is named "Default Section" too: never one id twice
            id = super::super::notes::stable_guid(&format!("section|{name}|1"));
        }
        let d = new_section(doc, lst, "Default Section", &did);
        doc.append(lst, d);
        default_id = Some(did);
    }
    let s = new_section(doc, lst, &name, &id);
    match existing.get(at) {
        Some(&next) => doc.insert_before(next, s),
        None => {
            // after the last section (before an extLst of the list)
            let tail = doc.elements(lst).find(|&c| !doc.is(c, P14, "section"));
            match tail {
                Some(t) => doc.insert_before(t, s),
                None => doc.append(lst, s),
            }
        }
    }
    write_sections(doc, &lists);
    let label = |ids: &[u32]| -> Vec<String> {
        ids.iter()
            .filter_map(|i| pres.slide_by_id(*i))
            .map(|s| s.address())
            .collect()
    };
    ctx.requested(
        format!("section '{name}'"),
        "section_added",
        None,
        Some(json!({"position": at + 1, "slides": label(&lists[at])})),
    );
    if default_id.is_some() {
        ctx.side_effect(
            "section 'Default Section'",
            "section_added",
            None,
            Some(json!({"position": 1, "slides": label(&lists[0])})),
        );
    }
    if let Some(s) = &start {
        if !pres.sections.is_empty() {
            let k = at - 1;
            ctx.side_effect(
                format!("section '{}'", pres.sections[k].name),
                "slides_moved_to_new_section",
                Some(json!(label(&pres.sections[k].slide_ids))),
                Some(json!(label(&lists[k]))),
            );
            if lists[k].is_empty() {
                ctx.warn(format!(
                    "section '{}' is empty now: {} was its first slide",
                    pres.sections[k].name,
                    s.address()
                ));
            }
        }
    }
    Ok(())
}

pub(in crate::ops) fn rename_section(
    engine: &mut PptxEngine,
    op: &Value,
    ctx: &mut OpCtx,
) -> Result<()> {
    let name = name_arg(op)?;
    let pres = engine.pres()?;
    let k = resolve_section(&pres, &op["section"], op, "section")?;
    let old = pres.sections[k].name.clone();
    if old == name {
        return Err(invalid(format!(
            "nothing to change: section {} is already named '{name}'",
            k + 1
        ))
        .at("name"));
    }
    if pres
        .sections
        .iter()
        .enumerate()
        .any(|(i, s)| i != k && crate::normalize::same_folded(&s.name, &name))
    {
        taken(&pres, &name, op)?;
    }
    let main = engine.main_part().to_string();
    let doc = engine.doc_mut(&main)?;
    let lst = section_list(doc).expect("sections exist");
    let sec = doc
        .elements(lst)
        .filter(|&s| doc.is(s, P14, "section"))
        .nth(k)
        .expect("resolved");
    doc.set_attr(sec, NS_NONE, "name", "", &name);
    ctx.requested(
        format!("section {}", k + 1),
        "name",
        Some(json!(old)),
        Some(json!(name)),
    );
    Ok(())
}

pub(in crate::ops) fn delete_section(
    engine: &mut PptxEngine,
    op: &Value,
    ctx: &mut OpCtx,
) -> Result<()> {
    let pres = engine.pres()?;
    let k = resolve_section(&pres, &op["section"], op, "section")?;
    let name = pres.sections[k].name.clone();
    let main = engine.main_part().to_string();
    let doc = engine.doc_mut(&main)?;
    let lst = section_list(doc).expect("sections exist");
    let secs: Vec<NodeId> = doc
        .elements(lst)
        .filter(|&s| doc.is(s, P14, "section"))
        .collect();
    let moved: Vec<String> = pres.sections[k]
        .slide_ids
        .iter()
        .filter_map(|i| pres.slide_by_id(*i))
        .map(|s| s.address())
        .collect();
    if secs.len() == 1 {
        // the deck is left without sections: the whole p:ext goes
        let ext = doc.parent(lst).expect("in an ext");
        let ext_lst = doc.parent(ext);
        doc.detach(ext);
        if let Some(e) = ext_lst {
            if doc.elements(e).next().is_none() {
                doc.detach(e);
            }
        }
        ctx.requested(
            format!("section '{name}'"),
            "section_removed",
            Some(json!(moved)),
            None,
        );
        ctx.side_effect(
            "sections",
            "removed",
            Some(json!("the deck's only section")),
            None,
        );
        return Ok(());
    }
    let into = if k == 0 { 1 } else { k - 1 };
    let mut lists: Vec<Vec<u32>> = pres.sections.iter().map(|s| s.slide_ids.clone()).collect();
    let ids = std::mem::take(&mut lists[k]);
    if into < k {
        lists[into].extend(ids);
    } else {
        let mut v = ids;
        v.extend(lists[into].iter().copied());
        lists[into] = v;
    }
    lists.remove(k);
    doc.detach(secs[k]);
    write_sections(doc, &lists);
    ctx.requested(
        format!("section '{name}'"),
        "section_removed",
        Some(json!(moved.clone())),
        None,
    );
    if !moved.is_empty() {
        ctx.side_effect(
            format!("section '{}'", pres.sections[into].name),
            "slides_joined",
            None,
            Some(json!(moved)),
        );
    }
    Ok(())
}

pub(in crate::ops) fn set_custom_show(
    engine: &mut PptxEngine,
    op: &Value,
    ctx: &mut OpCtx,
) -> Result<()> {
    let name = name_arg(op)?;
    let list = op["slides"].as_array().ok_or_else(|| {
        invalid("\"slides\" is a list of slides (positions like \"s3\" or titles)").at("slides")
    })?;
    let pres = engine.pres()?;
    let mut slides = vec![];
    for (i, v) in list.iter().enumerate() {
        let path = format!("slides[{i}]");
        let v = match v {
            Value::Object(m) if m.len() == 1 && m.contains_key("slide") => &m["slide"],
            other => other,
        };
        slides.push(engine.resolve_slide(&pres, v, op, &path)?);
    }
    let existing = pres.custom_shows.iter().position(|c| c.name.trim() == name);
    let main = engine.main_part().to_string();
    let doc = engine.doc_mut(&main)?;
    let root = doc.root();
    let addr: Vec<String> = slides.iter().map(|s| s.address()).collect();
    let old_addr = |k: usize| -> Vec<String> {
        pres.custom_shows[k]
            .slide_rids
            .iter()
            .map(|rid| match pres.slides.iter().find(|s| &s.rid == rid) {
                Some(s) => s.address(),
                None => format!("missing ({rid})"),
            })
            .collect()
    };
    if slides.is_empty() {
        let Some(k) = existing else {
            return Err(invalid(format!(
                "there is no custom show named '{}' to remove",
                clip(&name, 60)
            ))
            .at("name"));
        };
        let lst = doc.child(root, P, "custShowLst").expect("shows exist");
        let show = doc
            .elements(lst)
            .filter(|&c| doc.is(c, P, "custShow"))
            .nth(k)
            .expect("listed");
        doc.detach(show);
        if doc.elements(lst).next().is_none() {
            doc.detach(lst);
        }
        ctx.requested(
            format!("custom show '{name}'"),
            "custom_show_removed",
            Some(json!(old_addr(k))),
            None,
        );
        return Ok(());
    }
    let r_prefix = doc.prefix_for(root, R).filter(|p| !p.is_empty());
    let new_sld_lst = |doc: &mut XmlDoc, ctxn: NodeId| -> NodeId {
        let sl = doc.new_element(ctxn, P, "sldLst", "p");
        for s in &slides {
            let e = doc.new_element(ctxn, P, "sld", "p");
            match &r_prefix {
                Some(p) => doc.set_attr_q(e, &format!("{p}:id"), R, &s.rid),
                None => {
                    doc.set_attr_q(e, "xmlns:r", NS_NONE, uri::R);
                    doc.set_attr_q(e, "r:id", R, &s.rid);
                }
            }
            doc.append(sl, e);
        }
        sl
    };
    match existing {
        Some(k) => {
            let before = old_addr(k);
            if before == addr {
                return Err(invalid(format!(
                    "nothing to change: custom show '{name}' already lists these slides"
                ))
                .at("slides"));
            }
            let lst = doc.child(root, P, "custShowLst").expect("shows exist");
            let show = doc
                .elements(lst)
                .filter(|&c| doc.is(c, P, "custShow"))
                .nth(k)
                .expect("listed");
            let sl = new_sld_lst(doc, show);
            match doc.child(show, P, "sldLst") {
                Some(old) => {
                    doc.insert_before(old, sl);
                    doc.detach(old);
                }
                None => doc.insert(show, 0, sl),
            }
            ctx.requested(
                format!("custom show '{name}'"),
                "slides",
                Some(json!(before)),
                Some(json!(addr)),
            );
        }
        None => {
            let lst = match doc.child(root, P, "custShowLst") {
                Some(l) => l,
                None => {
                    let l = doc.new_element(root, P, "custShowLst", "p");
                    let after = [
                        "photoAlbum",
                        "custDataLst",
                        "kinsoku",
                        "defaultTextStyle",
                        "modifyVerifier",
                        "extLst",
                    ];
                    let next = doc
                        .elements(root)
                        .find(|&c| doc.ns(c) == P && after.contains(&doc.local(c)));
                    match next {
                        Some(n) => doc.insert_before(n, l),
                        None => doc.append(root, l),
                    }
                    l
                }
            };
            let next_id = pres
                .custom_shows
                .iter()
                .filter_map(|c| c.id.parse::<u32>().ok())
                .max()
                .map_or(0, |m| m + 1);
            let show = doc.new_element(lst, P, "custShow", "p");
            doc.set_attr(show, NS_NONE, "name", "", &name);
            doc.set_attr(show, NS_NONE, "id", "", &next_id.to_string());
            let sl = new_sld_lst(doc, lst);
            doc.append(show, sl);
            doc.append(lst, show);
            ctx.requested(
                format!("custom show '{name}'"),
                "custom_show_added",
                None,
                Some(json!(addr)),
            );
        }
    }
    Ok(())
}
