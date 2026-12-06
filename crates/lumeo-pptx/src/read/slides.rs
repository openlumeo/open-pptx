//! Reads of the slide-lifecycle area: the placeholders of every layout
//! (what `add_slide` creates and what `apply_layout` links to), and the
//! check that sections follow the show order.

use super::{CheckSpec, ReadCtx, ReadTarget};
use crate::names::NS_NONE;
use crate::shapes;
use lumeo_core::Result;
use serde_json::{json, Value};

pub(crate) const TARGETS: &[ReadTarget] = &[ReadTarget {
    name: "placeholders",
    about: "every layout's placeholders (type, idx, name), the slots add_slide fills and apply_layout links to",
    list: placeholders,
    summary: None,
}];

pub(crate) const CHECKS: &[CheckSpec] = &[CheckSpec {
    name: "pptx.section_order",
    ok: "sections are runs of consecutive slides in show order",
    failed: "sections do not follow the slide order",
    warn_only: false,
    run: check_section_order,
}];

fn placeholders(ctx: &ReadCtx) -> Result<Vec<Value>> {
    let e = ctx.engine;
    let multi = ctx.pres.masters.len() > 1;
    let mut out = vec![];
    for l in e.layouts(&ctx.pres)? {
        let doc = e.doc(&l.part)?;
        let mut phs = vec![];
        if let Some(t) = shapes::tree(&doc) {
            for s in t.shapes.iter().filter(|s| s.parent.is_none()) {
                let Some(ph) = &s.ph else { continue };
                let mut v = json!({"type": ph.ty, "name": s.name});
                if let Some(i) = doc.attr(ph.node, NS_NONE, "idx") {
                    v["idx"] = json!(i.trim().parse::<u64>().map_or(json!(i), |n| json!(n)));
                }
                phs.push(v);
            }
        }
        let mut v = json!({
            "layout": if multi { format!("master:{}/layout:{}", l.master_index, l.name) } else { format!("layout:{}", l.name) },
            "placeholders": phs,
        });
        if let Some(t) = l.ty {
            v["type"] = json!(t);
        }
        out.push(v);
    }
    Ok(out)
}

/// PowerPoint repairs a file whose section lists, read in order, are not
/// the slide list.
fn check_section_order(ctx: &ReadCtx) -> Vec<String> {
    let p = &ctx.pres;
    if p.sections.is_empty() {
        return vec![];
    }
    let in_sections: Vec<u32> = p
        .sections
        .iter()
        .flat_map(|s| s.slide_ids.iter().copied())
        .filter(|id| p.slide_by_id(*id).is_some())
        .collect();
    let shown: Vec<u32> = p
        .slides
        .iter()
        .map(|s| s.id)
        .filter(|id| in_sections.contains(id))
        .collect();
    if in_sections == shown {
        return vec![];
    }
    let first = in_sections
        .iter()
        .zip(&shown)
        .position(|(a, b)| a != b)
        .unwrap_or(0);
    let sec = p
        .sections
        .iter()
        .find(|s| s.slide_ids.contains(&in_sections[first]))
        .map(|s| s.name.clone())
        .unwrap_or_default();
    vec![format!(
        "section '{sec}' lists slide id {} where the show has {} (sections must hold consecutive slides, in order)",
        in_sections[first],
        p.slide_by_id(shown[first])
            .map(|s| format!("{} (id {})", s.address(), s.id))
            .unwrap_or_default()
    )]
}
