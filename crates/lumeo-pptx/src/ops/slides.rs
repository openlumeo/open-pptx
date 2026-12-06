//! Slide lifecycle: delete, move, add from a layout, duplicate, sections,
//! custom shows, apply a layout.
//!
//! - `lifecycle.rs`: `delete_slide`, `move_slide`, `add_slide`,
//!   `duplicate_slide`;
//! - `sections.rs`: `add_section`, `rename_section`, `delete_section`,
//!   `set_custom_show`;
//! - `layout.rs`: `apply_layout`;
//! - `lookalike.rs`: whether a slide `add_slide` built from an unused layout
//!   looks like the deck's own slides, and the ops that copy their look.
//!
//! The rules every op here keeps:
//! - Sections (`p14:sectionLst`) are runs of consecutive slides in show
//!   order, in section order; an op that places a slide puts it in a section
//!   that keeps that true (the one the op names, else the one the neighbours
//!   share, else the slide's own), and refuses when that is ambiguous.
//! - Custom shows (`p:custShowLst`) list slides by relationship id: a
//!   deleted slide leaves them; a new slide never joins one by itself.
//! - Slide ids (`p:sldId/@id`) are permanent: a move keeps them, a new slide
//!   gets a fresh one.

mod layout;
mod lifecycle;
mod lookalike;
mod sections;

use super::{OpCtx, OpSpec};
use crate::address::{clip, with_field};
use crate::names::{NS_NONE, P, P14};
use crate::pres::{section_list, Pres, SlideRef};
use crate::{invalid, not_found, refuse, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{FixOption, RefusalKind, Result};
use serde_json::{json, Value};
use std::collections::BTreeMap;

pub(super) const OPS: &[OpSpec] = &[
    OpSpec {
        name: "delete_slide",
        required: &["slide"],
        optional: &[],
        run: lifecycle::delete_slide,
        example: r#"{"op":"delete_slide","slide":"Old ferry timetable"}"#,
        note: "Removes one slide (\"s3\", 3, or its title) with its notes page and the parts only it used (charts and their workbooks, pictures no other slide shows). It leaves its section (an emptied section stays) and every custom show; links to it from other slides are removed. Later slides move up one position.",
    },
    OpSpec {
        name: "move_slide",
        required: &["slide"],
        optional: &["position", "after", "before", "section"],
        run: lifecycle::move_slide,
        example: r#"{"op":"move_slide","slide":"Harbor budget","after":"s1","section":"Finance"}"#,
        note: "Moves one slide to \"position\" (its new number, or \"start\"/\"end\"), or \"after\"/\"before\" another slide; its id, notes and custom shows stay. Sections are runs of consecutive slides: the slide joins \"section\" (a name or number) when given, else the section its new neighbours share, else keeps its own; at a boundary between two other sections the op is refused with both choices. With only \"section\", the slide changes section where it stands (when it sits at that section's edge).",
    },
    OpSpec {
        name: "add_slide",
        required: &["layout"],
        optional: &["title", "body", "position", "after", "before", "section"],
        run: lifecycle::add_slide,
        example: r#"{"op":"add_slide","layout":"Title and Content","title":"Tug crew roster","body":["Book the pilot berth","Confirm the tug crews"],"after":"s4"}"#,
        note: "Adds a slide built from a layout of the deck (\"layout\": its name, or \"master:2/layout:NAME\"), with the layout's placeholders (not date, footer or slide number), so its text follows the layout's styles. \"title\" fills the title placeholder; \"body\" (a string, \\n between paragraphs, or a list of paragraphs) fills the layout's one body placeholder. Placed at the end unless \"position\", \"after\" or \"before\" says otherwise; sections as in move_slide; it joins no custom show. To add a slide that looks like an existing one, use duplicate_slide and set_text.",
    },
    OpSpec {
        name: "duplicate_slide",
        required: &["slide"],
        optional: &["position", "after", "before", "section"],
        run: lifecycle::duplicate_slide,
        example: r#"{"op":"duplicate_slide","slide":"Harbor budget"}"#,
        note: "Copies a slide, as PowerPoint's Duplicate Slide: placed right after it in the same section unless \"position\", \"after\" or \"before\" (and \"section\") say otherwise. The copy has its own notes page and its own charts with their own workbooks, so either can be edited alone; pictures, the layout and links are shared or kept. Shape ids and names stay the same, creation ids and field ids are new; it joins no custom show. Address the copy by its new position (the receipt names it).",
    },
    OpSpec {
        name: "add_section",
        required: &["name"],
        optional: &["slide"],
        run: sections::add_section,
        example: r#"{"op":"add_section","name":"Appendix","slide":"s9"}"#,
        note: "Starts a section at \"slide\": it takes that slide and the ones after it up to the next section. Without \"slide\", an empty section is added at the end (in a deck without sections: one section holding every slide). In a deck without sections, the slides before \"slide\" go into a \"Default Section\", as PowerPoint does.",
    },
    OpSpec {
        name: "rename_section",
        required: &["section", "name"],
        optional: &[],
        run: sections::rename_section,
        example: r#"{"op":"rename_section","section":"Appendix","name":"Reference"}"#,
        note: "Renames a section (\"section\": its name or its number, 1 for the first). Its slides and id stay.",
    },
    OpSpec {
        name: "delete_section",
        required: &["section"],
        optional: &[],
        run: sections::delete_section,
        example: r#"{"op":"delete_section","section":"Reference"}"#,
        note: "Removes a section, not its slides: they join the section before it (the one after it when it is the first). Removing the only section leaves the deck without sections. To remove the slides too, delete_slide each.",
    },
    OpSpec {
        name: "set_custom_show",
        required: &["name", "slides"],
        optional: &[],
        run: sections::set_custom_show,
        example: r#"{"op":"set_custom_show","name":"Board cut","slides":["s1","Harbor budget","s7"]}"#,
        note: "Sets the slides of a custom show, in the order given (positions or titles); a show by that name is created when there is none. \"slides\": [] removes the show. Slides keep their place in the deck.",
    },
    OpSpec {
        name: "apply_layout",
        required: &["slide", "layout"],
        optional: &["placeholders", "reset_formatting"],
        run: layout::apply_layout,
        example: r#"{"op":"apply_layout","slide":"s3","layout":"Two Content","placeholders":{"Harbor notes":2},"reset_formatting":["Harbor notes"]}"#,
        note: "Gives a slide another layout of the deck. Each placeholder on the slide is linked to the layout's placeholder of the same kind (title to title; else same type and idx, same type, same family such as body/subtitle/content) and takes its idx and type; \"placeholders\" maps a slide shape (name or id) to a layout placeholder (its idx or name) or to null (keep the shape as it is, unlinked). Text, other shapes and explicit positions stay; a placeholder without its own position takes the new layout's. An empty placeholder with no counterpart is removed; one with text is refused until it is mapped. \"reset_formatting\" (shapes, or true for every linked placeholder) clears their direct character formatting so the text follows the layout's styles.",
    },
];

/// The slide named by `op[field]`: a position (3, "s3") or a title (an
/// anchor-shaped `{"slide": ...}` is taken too).
fn slide_arg(engine: &PptxEngine, pres: &Pres, op: &Value, field: &str) -> Result<SlideRef> {
    match &op[field] {
        Value::Object(m) => match m.get("slide") {
            Some(v) if m.len() == 1 => engine.resolve_slide(pres, v, op, &format!("{field}.slide")),
            _ => Err(invalid(format!(
                "\"{field}\" is a slide: a position (3 or \"s3\") or the slide's title"
            ))
            .at(field.to_string())),
        },
        v => engine.resolve_slide(pres, v, op, field),
    }
}

/// Where a slide goes: its 0-based index in the show order of `others` (the
/// slides other than the one placed), and whether the op said it.
fn placement(
    engine: &PptxEngine,
    pres: &Pres,
    op: &Value,
    moving: Option<&SlideRef>,
    default: usize,
) -> Result<(usize, bool)> {
    let given: Vec<&str> = ["position", "after", "before"]
        .into_iter()
        .filter(|k| op.get(*k).is_some_and(|v| !v.is_null()))
        .collect();
    let others: Vec<&SlideRef> = pres
        .slides
        .iter()
        .filter(|s| moving.is_none_or(|m| m.id != s.id))
        .collect();
    let n = others.len();
    match given.as_slice() {
        [] => Ok((default.min(n), false)),
        [k] => {
            let k = *k;
            if k == "position" {
                let v = &op["position"];
                let idx = match v {
                    Value::String(s) if s.eq_ignore_ascii_case("start") => 0,
                    Value::String(s) if s.eq_ignore_ascii_case("end") => n,
                    _ => {
                        let p = v
                            .as_u64()
                            .or_else(|| {
                                v.as_str().and_then(|s| {
                                    let s = s.trim();
                                    s.strip_prefix('s').unwrap_or(s).parse().ok()
                                })
                            })
                            .filter(|p| *p >= 1)
                            .ok_or_else(|| {
                                invalid(format!(
                                    "\"position\" is the slide's new number (1 to {}), \"start\" or \"end\", got {v}",
                                    n + 1
                                ))
                                .at("position")
                            })?;
                        let p = p as usize;
                        if p > n + 1 {
                            let mut fixed = op.clone();
                            fixed["position"] = json!("end");
                            return Err(not_found(format!(
                                "position {p} is past the end: the slide can go at 1 to {}",
                                n + 1
                            ))
                            .at("position")
                            .with_option(FixOption::ops("Put it at the end", vec![fixed])));
                        }
                        p - 1
                    }
                };
                return Ok((idx, true));
            }
            let other = slide_arg(engine, pres, op, k)?;
            if moving.is_some_and(|m| m.id == other.id) {
                return Err(invalid(format!(
                    "\"{k}\" names the slide being moved ({}); name another slide, or use \"position\"",
                    other.address()
                ))
                .at(k));
            }
            let at = others
                .iter()
                .position(|s| s.id == other.id)
                .expect("a slide of the deck");
            Ok((if k == "after" { at + 1 } else { at }, true))
        }
        _ => Err(invalid(format!(
            "give one of \"position\", \"after\" and \"before\", not {}",
            given.join(" and ")
        ))
        .at(given[1])),
    }
}

/// Index of the section holding slide `id`.
fn section_of(pres: &Pres, id: u32) -> Option<usize> {
    pres.sections.iter().position(|s| s.slide_ids.contains(&id))
}

/// A section named by `v`: its name (exact, then case-insensitive) or its
/// number (1 for the first).
fn resolve_section(pres: &Pres, v: &Value, op: &Value, field: &str) -> Result<usize> {
    let names = || {
        pres.sections
            .iter()
            .enumerate()
            .map(|(i, s)| format!("{} '{}'", i + 1, s.name))
            .collect::<Vec<_>>()
            .join(", ")
    };
    if pres.sections.is_empty() {
        return Err(not_found(
            "the deck has no sections; add_section creates one (its slides are the ones from the slide it starts at)",
        )
        .at(field.to_string())
        .with_option(FixOption::call(
            "See the outline",
            json!({"tool": "outline"}),
        )));
    }
    if let Some(n) = v.as_u64() {
        let n = n as usize;
        return if (1..=pres.sections.len()).contains(&n) {
            Ok(n - 1)
        } else {
            Err(
                not_found(format!("there is no section {n}; sections: {}", names()))
                    .at(field.to_string()),
            )
        };
    }
    let Some(name) = v.as_str() else {
        return Err(invalid(format!(
            "\"{field}\" is a section's name or number, got {v}"
        ))
        .at(field.to_string()));
    };
    let want = name.trim();
    let exact: Vec<usize> = (0..pres.sections.len())
        .filter(|&i| pres.sections[i].name.trim() == want)
        .collect();
    let hits = if exact.is_empty() {
        (0..pres.sections.len())
            .filter(|&i| crate::normalize::same_folded(&pres.sections[i].name, want))
            .collect()
    } else {
        exact
    };
    match hits.as_slice() {
        [one] => Ok(*one),
        [] => {
            let mut r = not_found(format!(
                "no section is named '{}'; sections: {}",
                clip(want, 60),
                names()
            ))
            .at(field.to_string());
            for (i, s) in pres.sections.iter().enumerate().take(8) {
                r = r.with_option(FixOption::ops(
                    format!("Use section {} '{}'", i + 1, clip(&s.name, 40)),
                    vec![with_field(op, field, json!(s.name))],
                ));
            }
            Err(r)
        }
        many => {
            let mut r = refuse(
                RefusalKind::AmbiguousTarget,
                format!(
                    "{} sections are named '{}'; name it by number",
                    many.len(),
                    clip(want, 60)
                ),
            )
            .at(field.to_string());
            for &i in many {
                r = r.with_option(FixOption::ops(
                    format!("Use section {}", i + 1),
                    vec![with_field(op, field, json!(i + 1))],
                ));
            }
            Err(r)
        }
    }
}

/// The section a slide placed at `index` of `others` (slide ids in show
/// order, the placed slide not among them) joins. `requested`: the op's
/// "section"; `prefer`: the slide's own section. None when the deck has no
/// sections.
fn choose_section(
    pres: &Pres,
    others: &[u32],
    index: usize,
    requested: Option<usize>,
    prefer: Option<usize>,
    op: &Value,
) -> Result<Option<usize>> {
    if pres.sections.is_empty() {
        return Ok(None);
    }
    let last = pres.sections.len() - 1;
    let lo = index
        .checked_sub(1)
        .and_then(|i| others.get(i))
        .and_then(|&id| section_of(pres, id))
        .unwrap_or(0);
    let hi = others
        .get(index)
        .and_then(|&id| section_of(pres, id))
        .unwrap_or(last);
    let name = |k: usize| format!("'{}'", pres.sections[k].name);
    if let Some(k) = requested {
        if (lo..=hi).contains(&k) {
            return Ok(Some(k));
        }
        // the place in show order where section k can take the slide
        let mut fixed = op.clone();
        for f in ["position", "after", "before"] {
            if let Some(m) = fixed.as_object_mut() {
                m.remove(f);
            }
        }
        let in_k: Vec<u32> = others
            .iter()
            .copied()
            .filter(|&id| section_of(pres, id) == Some(k))
            .collect();
        let after_k = others
            .iter()
            .copied()
            .find(|&id| section_of(pres, id).is_some_and(|s| s > k));
        match (in_k.last(), after_k) {
            (Some(&id), _) => {
                fixed["after"] = json!(slide_label(pres, id));
            }
            (None, Some(id)) => {
                fixed["before"] = json!(slide_label(pres, id));
            }
            (None, None) => {
                fixed["position"] = json!("end");
            }
        }
        return Err(refuse(
            RefusalKind::InvalidOp,
            format!(
                "section {} cannot take a slide there: sections are runs of consecutive slides, and that place is {}",
                name(k),
                if lo == hi {
                    format!("inside section {}", name(lo))
                } else {
                    format!(
                        "between sections {} and {}",
                        name(lo),
                        name(hi)
                    )
                }
            ),
        )
        .at("section")
        .with_option(FixOption::ops(
            format!("Put it at the end of section {}", name(k)),
            vec![fixed],
        )));
    }
    if lo == hi {
        return Ok(Some(lo));
    }
    if let Some(p) = prefer.filter(|p| (lo..=hi).contains(p)) {
        return Ok(Some(p));
    }
    let mut r = refuse(
        RefusalKind::AmbiguousTarget,
        format!(
            "that place is where sections {} meet; say which section the slide joins with \"section\"",
            (lo..=hi).map(name).collect::<Vec<_>>().join(" and ")
        ),
    )
    .at("section");
    for (k, sec) in pres.sections.iter().enumerate().take(hi + 1).skip(lo) {
        let mut fixed = op.clone();
        fixed["section"] = json!(sec.name);
        r = r.with_option(FixOption::ops(
            format!("Join section {}", name(k)),
            vec![fixed],
        ));
    }
    Err(r)
}

/// "s3" for the slide with this id (show order before the op).
fn slide_label(pres: &Pres, id: u32) -> String {
    pres.slide_by_id(id)
        .map(|s| s.address())
        .unwrap_or_else(|| format!("slide id {id}"))
}

/// The section of every slide after an op: `order` is the new show order,
/// `assign` the slides whose section the op sets (others keep theirs).
fn section_lists(pres: &Pres, order: &[u32], assign: &BTreeMap<u32, usize>) -> Vec<Vec<u32>> {
    let mut lists = vec![vec![]; pres.sections.len()];
    for id in order {
        let k = assign.get(id).copied().or_else(|| section_of(pres, *id));
        if let Some(k) = k {
            lists[k].push(*id);
        }
    }
    lists
}

/// Reorder `p:sldIdLst` to `order` (slide ids; every one has its
/// `p:sldId` already). Entries not in `order` are left out.
fn write_slide_order(doc: &mut XmlDoc, order: &[u32]) {
    let root = doc.root();
    let Some(lst) = doc.child(root, P, "sldIdLst") else {
        return;
    };
    let nodes: Vec<NodeId> = doc
        .elements(lst)
        .filter(|&n| doc.is(n, P, "sldId"))
        .collect();
    let id_of = |doc: &XmlDoc, n: NodeId| {
        doc.attr(n, NS_NONE, "id")
            .and_then(|v| v.parse::<u32>().ok())
    };
    let current: Vec<Option<u32>> = nodes.iter().map(|&n| id_of(doc, n)).collect();
    let wanted: Vec<Option<u32>> = order.iter().map(|&i| Some(i)).collect();
    if current == wanted {
        return;
    }
    let by_id: BTreeMap<u32, NodeId> = nodes
        .iter()
        .filter_map(|&n| id_of(doc, n).map(|i| (i, n)))
        .collect();
    // keep anything else the list holds (extLst) after the entries
    let first_other = doc.elements(lst).find(|&n| !doc.is(n, P, "sldId"));
    for &n in &nodes {
        doc.detach(n);
    }
    for id in order {
        if let Some(&n) = by_id.get(id) {
            match first_other {
                Some(o) => doc.insert_before(o, n),
                None => doc.append(lst, n),
            }
        }
    }
}

/// Write the slide lists of the sections (one list per `p14:section`, in
/// order); a section whose list is unchanged is not touched.
fn write_sections(doc: &mut XmlDoc, lists: &[Vec<u32>]) {
    let Some(sl) = section_list(doc) else {
        return;
    };
    let secs: Vec<NodeId> = doc
        .elements(sl)
        .filter(|&s| doc.is(s, P14, "section"))
        .collect();
    for (k, &sec) in secs.iter().enumerate() {
        let Some(want) = lists.get(k) else {
            continue;
        };
        let lst = doc.child(sec, P14, "sldIdLst");
        let have: Vec<u32> = lst
            .map(|l| {
                doc.elements(l)
                    .filter_map(|i| doc.attr(i, NS_NONE, "id"))
                    .filter_map(|v| v.parse().ok())
                    .collect()
            })
            .unwrap_or_default();
        if &have == want {
            continue;
        }
        let lst = match lst {
            Some(l) => l,
            None => {
                let l = doc.new_element(sec, P14, "sldIdLst", "p14");
                doc.insert(sec, 0, l);
                l
            }
        };
        let old: Vec<NodeId> = doc.elements(lst).collect();
        let mut by_id: BTreeMap<u32, NodeId> = BTreeMap::new();
        for n in old {
            if let Some(i) = doc.attr(n, NS_NONE, "id").and_then(|v| v.parse().ok()) {
                by_id.entry(i).or_insert(n);
            }
            doc.detach(n);
        }
        for id in want {
            let n = match by_id.get(id) {
                Some(&n) => n,
                None => {
                    let n = doc.new_element(lst, P14, "sldId", "p14");
                    doc.set_attr(n, NS_NONE, "id", "", &id.to_string());
                    n
                }
            };
            doc.append(lst, n);
        }
    }
}

/// Receipt items for the slides whose position changed between two show
/// orders (slide ids), and for the slides whose section changed.
fn report_moves(
    ctx: &mut OpCtx,
    pres: &Pres,
    before: &[u32],
    after: &[u32],
    lists: Option<&[Vec<u32>]>,
    skip: &[u32],
) {
    for (old, id) in before.iter().enumerate() {
        if skip.contains(id) {
            continue;
        }
        if let Some(new) = after.iter().position(|x| x == id) {
            if new != old {
                ctx.shifted(
                    format!("s{}", old + 1),
                    "slide_position",
                    Some(json!(format!("s{}", old + 1))),
                    Some(json!(format!("s{}", new + 1))),
                );
            }
        }
    }
    let Some(lists) = lists else {
        return;
    };
    for id in after {
        let was = section_of(pres, *id);
        let now = lists.iter().position(|l| l.contains(id));
        if was.is_some() && was != now {
            let pos = after.iter().position(|x| x == id).unwrap_or(0) + 1;
            let name = |k: Option<usize>| k.map(|k| json!(pres.sections[k].name));
            ctx.requested(format!("s{pos}"), "section", name(was), name(now));
        }
    }
}

/// Fresh creation ids (`a16:creationId/@id`, `p14:creationId/@val`) and
/// field ids (`a:fld/@id`) in a copied part, derived from `seed` and the old
/// value (no clock, no randomness). Returns how many were renewed.
fn renew_ids(doc: &mut XmlDoc, seed: &str) -> usize {
    use crate::names::{A, A16};
    let nodes = doc.descendants(doc.root());
    let mut n = 0;
    for node in nodes {
        if !doc.is_element(node) {
            continue;
        }
        let local = doc.local(node).to_string();
        let ns = doc.ns(node);
        if local == "creationId" && ns == A16 {
            if let Some(old) = doc.attr(node, NS_NONE, "id") {
                let new = super::notes::stable_guid(&format!("{seed}|{old}"));
                doc.set_attr(node, NS_NONE, "id", "", &new);
                n += 1;
            }
        } else if local == "creationId" && ns == P14 {
            if let Some(old) = doc.attr(node, NS_NONE, "val") {
                let h = lumeo_core::Fingerprint::of(format!("{seed}|{old}").as_bytes()).0;
                let v = u32::from_str_radix(&h[..8], 16).unwrap_or(1).max(1);
                doc.set_attr(node, NS_NONE, "val", "", &v.to_string());
                n += 1;
            }
        } else if local == "fld" && ns == A {
            if let Some(old) = doc.attr(node, NS_NONE, "id") {
                let new = super::notes::stable_guid(&format!("{seed}|fld|{old}"));
                doc.set_attr(node, NS_NONE, "id", "", &new);
                n += 1;
            }
        }
    }
    n
}

/// Insert a new `p:sldId` for relationship `rid` (it is placed by
/// [`write_slide_order`] afterwards). Returns its id.
fn new_slide_entry(doc: &mut XmlDoc, rid: &str) -> Result<u32> {
    use crate::names::{uri, R};
    let id = crate::alloc::next_slide_id(doc).ok_or_else(|| {
        refuse(
            RefusalKind::UnsupportedStructure,
            "the deck has used every slide id PowerPoint allows",
        )
    })?;
    let root = doc.root();
    let lst = match doc.child(root, P, "sldIdLst") {
        Some(l) => l,
        None => {
            let l = doc.new_element(root, P, "sldIdLst", "p");
            // after the master lists (CT_Presentation order)
            let before = doc.elements(root).find(|&c| {
                !matches!(
                    doc.local(c),
                    "sldMasterIdLst" | "notesMasterIdLst" | "handoutMasterIdLst"
                )
            });
            match before {
                Some(b) => doc.insert_before(b, l),
                None => doc.append(root, l),
            }
            l
        }
    };
    let n = doc.new_element(lst, P, "sldId", "p");
    doc.set_attr(n, NS_NONE, "id", "", &id.to_string());
    match doc.prefix_for(lst, R).filter(|p| !p.is_empty()) {
        Some(p) => doc.set_attr_q(n, &format!("{p}:id"), R, rid),
        None => {
            doc.set_attr_q(n, "xmlns:r", NS_NONE, uri::R);
            doc.set_attr_q(n, "r:id", R, rid);
        }
    }
    doc.append(lst, n);
    Ok(id)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::names::classify;

    #[test]
    fn creation_and_field_ids_are_renewed_from_the_seed() {
        let src = r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{11111111-1111-4111-8111-111111111111}"/><a:fld id="{22222222-2222-4222-8222-222222222222}" type="slidenum"/></p:spTree><p:extLst><p:ext uri="x"><p14:creationId xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" val="12345"/></p:ext></p:extLst></p:cSld></p:sld>"#;
        let mut a = XmlDoc::parse(src, classify).unwrap();
        let mut b = XmlDoc::parse(src, classify).unwrap();
        assert_eq!(renew_ids(&mut a, "ppt/slides/slide9.xml"), 3);
        renew_ids(&mut b, "ppt/slides/slide9.xml");
        let out = a.serialize();
        assert_eq!(out, b.serialize());
        assert!(!out.contains("11111111-1111"));
        assert!(!out.contains("22222222-2222"));
        assert!(!out.contains("val=\"12345\""));
    }
}
