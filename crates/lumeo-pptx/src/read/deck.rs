//! The deck: slides, layouts, masters, sections, custom shows, notes; and
//! the checks of the presentation's own bookkeeping.

use super::{CheckSpec, ReadCtx, ReadTarget};
use crate::address::{clip, notes_body};
use crate::names::{NS_NONE, P, R};
use crate::shapes;
use crate::text::paragraphs;
use lumeo_core::Result;
use serde_json::{json, Value};
use std::collections::{BTreeMap, BTreeSet};

pub(crate) const TARGETS: &[ReadTarget] = &[
    ReadTarget {
        name: "slides",
        about: "every slide in show order: position (s3), title, layout, section, hidden, notes, shape count",
        list: slides,
        summary: Some(slides_summary),
    },
    ReadTarget {
        name: "sections",
        about: "sections in order with their slides",
        list: sections,
        summary: Some(sections_summary),
    },
    ReadTarget {
        name: "layouts",
        about: "slide layouts by master, with the slides that use each",
        list: layouts,
        summary: None,
    },
    ReadTarget {
        name: "masters",
        about: "slide masters with their theme and layouts",
        list: masters,
        summary: None,
    },
    ReadTarget {
        name: "custom_shows",
        about: "custom shows with their slides in show order",
        list: custom_shows,
        summary: Some(custom_shows_summary),
    },
    ReadTarget {
        name: "notes",
        about: "speaker notes of every slide that has them",
        list: notes,
        summary: None,
    },
];

pub(crate) const CHECKS: &[CheckSpec] = &[
    CheckSpec {
        name: "pptx.slide_ids",
        ok: "slide ids are unique, from 256, and every slide entry resolves to a slide part",
        failed: "slide list problems",
        warn_only: false,
        run: check_slide_ids,
    },
    CheckSpec {
        name: "pptx.shape_ids",
        ok: "shape ids are unique on every slide, layout, master and notes page",
        failed: "shape ids repeat on a page",
        warn_only: false,
        run: check_shape_ids,
    },
    CheckSpec {
        name: "pptx.notes_links",
        ok: "every notes page belongs to exactly one slide and points back at it",
        failed: "notes pages and slides disagree",
        warn_only: false,
        run: check_notes,
    },
    CheckSpec {
        name: "pptx.sections",
        ok: "every section and custom show entry names a slide of the deck",
        failed: "sections or custom shows name missing slides",
        warn_only: false,
        run: check_sections,
    },
];

fn slides(ctx: &ReadCtx) -> Result<Vec<Value>> {
    let e = ctx.engine;
    let layouts = e.layouts(&ctx.pres)?;
    let mut out = vec![];
    for s in &ctx.pres.slides {
        let title = e.slide_title(&s.part)?;
        let layout = e.layout_of(&s.part)?;
        let doc = e.doc(&s.part)?;
        let count = shapes::tree(&doc).map_or(0, |t| t.shapes.len());
        let mut v = json!({
            "slide": s.address(),
            "title": title.map(|t| t.text),
            "shapes": count,
        });
        if let Some(l) = layout {
            if let Some(lr) = layouts.iter().find(|x| x.part == l) {
                v["layout"] = json!(lr.name);
                if ctx.pres.masters.len() > 1 {
                    v["master"] = json!(lr.master_index);
                }
            }
        }
        if let Some(sec) = ctx.pres.section_of(s.id) {
            v["section"] = json!(sec.name);
        }
        if e.slide_hidden(&s.part)? {
            v["hidden"] = json!(true);
        }
        v["notes"] = json!(e.notes_of(&s.part)?.is_some());
        out.push(v);
    }
    Ok(out)
}

fn slides_summary(items: &[Value]) -> Value {
    Value::Array(
        items
            .iter()
            .map(|s| {
                let mut v = json!({"slide": s["slide"], "title": s["title"]});
                for k in ["layout", "section", "hidden"] {
                    if !s[k].is_null() {
                        v[k] = s[k].clone();
                    }
                }
                if s["notes"] == true {
                    v["notes"] = json!(true);
                }
                v
            })
            .collect(),
    )
}

fn sections(ctx: &ReadCtx) -> Result<Vec<Value>> {
    Ok(ctx
        .pres
        .sections
        .iter()
        .map(|s| {
            let slides: Vec<String> = s
                .slide_ids
                .iter()
                .map(|id| match ctx.pres.slide_by_id(*id) {
                    Some(r) => r.address(),
                    None => format!("missing slide id {id}"),
                })
                .collect();
            json!({"name": s.name, "id": s.id, "slides": slides})
        })
        .collect())
}

fn sections_summary(items: &[Value]) -> Value {
    Value::Array(
        items
            .iter()
            .map(|s| json!({"name": s["name"], "slides": s["slides"]}))
            .collect(),
    )
}

fn layouts(ctx: &ReadCtx) -> Result<Vec<Value>> {
    let e = ctx.engine;
    let mut users: BTreeMap<String, Vec<String>> = BTreeMap::new();
    for s in &ctx.pres.slides {
        if let Some(l) = e.layout_of(&s.part)? {
            users.entry(l).or_default().push(s.address());
        }
    }
    Ok(e.layouts(&ctx.pres)?
        .into_iter()
        .map(|l| {
            let mut v = json!({
                "layout": format!("layout:{}", l.name),
                "name": l.name,
                "master": l.master_index,
                "part": l.part,
                "used_by": users.get(&l.part).cloned().unwrap_or_default(),
            });
            if let Some(t) = l.ty {
                v["type"] = json!(t);
            }
            v
        })
        .collect())
}

fn masters(ctx: &ReadCtx) -> Result<Vec<Value>> {
    let e = ctx.engine;
    let all = e.layouts(&ctx.pres)?;
    let mut out = vec![];
    for m in &ctx.pres.masters {
        out.push(json!({
            "master": format!("master:{}", m.index),
            "part": m.part,
            "theme": e.theme_of(&m.part)?,
            "layouts": all.iter().filter(|l| l.master == m.part).map(|l| l.name.clone()).collect::<Vec<_>>(),
        }));
    }
    if let Some(nm) = &ctx.pres.notes_master {
        out.push(json!({"notes_master": nm, "theme": e.theme_of(nm)?}));
    }
    Ok(out)
}

fn custom_shows(ctx: &ReadCtx) -> Result<Vec<Value>> {
    Ok(ctx
        .pres
        .custom_shows
        .iter()
        .map(|c| {
            let slides: Vec<String> = c
                .slide_rids
                .iter()
                .map(|rid| match ctx.engine.slide_of_rid(&ctx.pres, rid) {
                    Some(i) => ctx.pres.slides[i].address(),
                    None => format!("missing ({rid})"),
                })
                .collect();
            json!({"name": c.name, "id": c.id, "slides": slides})
        })
        .collect())
}

fn custom_shows_summary(items: &[Value]) -> Value {
    Value::Array(
        items
            .iter()
            .map(|s| json!({"name": s["name"], "slides": s["slides"]}))
            .collect(),
    )
}

fn notes(ctx: &ReadCtx) -> Result<Vec<Value>> {
    let e = ctx.engine;
    let mut out = vec![];
    for s in &ctx.pres.slides {
        let Some(np) = e.notes_of(&s.part)? else {
            continue;
        };
        let d = e.doc(&np)?;
        let text = notes_body(&d)
            .map(|(_, b)| {
                paragraphs(&d, b)
                    .into_iter()
                    .map(|p| p.text)
                    .collect::<Vec<_>>()
                    .join("\n")
            })
            .unwrap_or_default();
        out.push(json!({"notes": format!("{}/notes", s.address()), "text": clip(&text, 300)}));
    }
    Ok(out)
}

fn check_slide_ids(ctx: &ReadCtx) -> Vec<String> {
    let mut out: Vec<String> = ctx
        .pres
        .broken
        .iter()
        .map(|b| format!("{b}: the slide entry's relationship or part is missing"))
        .collect();
    let mut seen = BTreeSet::new();
    let Ok(doc) = ctx.engine.doc(ctx.engine.main_part()) else {
        return out;
    };
    let root = doc.root();
    if let Some(lst) = doc.child(root, P, "sldIdLst") {
        let mut rids = BTreeSet::new();
        for n in doc.elements(lst) {
            let id = doc.attr(n, NS_NONE, "id").unwrap_or_default();
            match id.parse::<u64>() {
                Ok(v) if (256..2_147_483_648).contains(&v) => {}
                _ => out.push(format!("slide id '{id}' is outside 256..2147483647")),
            }
            if !seen.insert(id.clone()) {
                out.push(format!("slide id {id} is used twice"));
            }
            let rid = doc.attr(n, R, "id").unwrap_or_default();
            if !rids.insert(rid.clone()) {
                out.push(format!("relationship {rid} is listed for two slides"));
            }
        }
    }
    let rels = ctx.engine.rels(ctx.engine.main_part()).unwrap_or_default();
    for (list, item, ty) in [
        ("sldMasterIdLst", "sldMasterId", "slideMaster"),
        ("notesMasterIdLst", "notesMasterId", "notesMaster"),
        ("handoutMasterIdLst", "handoutMasterId", "handoutMaster"),
        ("sldIdLst", "sldId", "slide"),
    ] {
        let Some(l) = doc.child(root, P, list) else {
            continue;
        };
        for n in doc.elements(l).filter(|&n| doc.is(n, P, item)) {
            let rid = doc.attr(n, R, "id").unwrap_or_default();
            match rels.iter().find(|r| r.id == rid) {
                Some(r) if r.short_type() == ty => {}
                Some(r) => out.push(format!(
                    "{item} {rid} points at a {} relationship, not {ty}",
                    r.short_type()
                )),
                None => out.push(format!(
                    "{item} names relationship {rid}, which does not exist"
                )),
            }
        }
    }
    out
}

fn check_shape_ids(ctx: &ReadCtx) -> Vec<String> {
    let mut out = vec![];
    let mut parts: Vec<(String, String)> = ctx
        .pres
        .slides
        .iter()
        .map(|s| (s.address(), s.part.clone()))
        .collect();
    for s in &ctx.pres.slides {
        if let Ok(Some(n)) = ctx.engine.notes_of(&s.part) {
            parts.push((format!("{}/notes", s.address()), n));
        }
    }
    if let Ok(ls) = ctx.engine.layouts(&ctx.pres) {
        parts.extend(
            ls.into_iter()
                .map(|l| (format!("layout:{}", l.name), l.part)),
        );
    }
    parts.extend(
        ctx.pres
            .masters
            .iter()
            .map(|m| (format!("master:{}", m.index), m.part.clone())),
    );
    for (label, part) in parts {
        let Ok(doc) = ctx.engine.doc(&part) else {
            continue;
        };
        let Some(tree) = shapes::tree(&doc) else {
            continue;
        };
        let mut seen: BTreeMap<u32, usize> = BTreeMap::new();
        for s in &tree.shapes {
            if let Some(id) = s.id {
                *seen.entry(id).or_default() += 1;
            }
        }
        for (id, n) in seen {
            if n > 1 {
                out.push(format!("{label}: shape id {id} is used by {n} shapes"));
            }
        }
    }
    out
}

fn check_notes(ctx: &ReadCtx) -> Vec<String> {
    let mut out = vec![];
    let mut owner: BTreeMap<String, String> = BTreeMap::new();
    for s in &ctx.pres.slides {
        let notes = ctx
            .engine
            .related(&s.part, "notesSlide")
            .unwrap_or_default();
        if notes.len() > 1 {
            out.push(format!("{} has {} notes pages", s.address(), notes.len()));
        }
        for n in notes {
            if let Some(o) = owner.insert(n.clone(), s.address()) {
                out.push(format!(
                    "{n} is the notes page of both {o} and {}",
                    s.address()
                ));
            }
            let back = ctx.engine.related(&n, "slide").unwrap_or_default();
            if !back.iter().any(|b| b.eq_ignore_ascii_case(&s.part)) {
                out.push(format!(
                    "{n} (notes of {}) does not point back at {}",
                    s.address(),
                    s.part
                ));
            }
        }
    }
    out
}

fn check_sections(ctx: &ReadCtx) -> Vec<String> {
    let mut out = vec![];
    let mut placed = BTreeSet::new();
    for sec in &ctx.pres.sections {
        for id in &sec.slide_ids {
            if ctx.pres.slide_by_id(*id).is_none() {
                out.push(format!(
                    "section '{}' lists slide id {id}, which is not in the deck",
                    sec.name
                ));
            }
            if !placed.insert(*id) {
                out.push(format!("slide id {id} is in two sections"));
            }
        }
    }
    if !ctx.pres.sections.is_empty() {
        for s in &ctx.pres.slides {
            if !placed.contains(&s.id) {
                out.push(format!("{} (id {}) is in no section", s.address(), s.id));
            }
        }
    }
    for c in &ctx.pres.custom_shows {
        for rid in &c.slide_rids {
            if ctx.engine.slide_of_rid(&ctx.pres, rid).is_none() {
                out.push(format!(
                    "custom show '{}' lists {rid}, which is not a slide of the deck",
                    c.name
                ));
            }
        }
    }
    out
}
