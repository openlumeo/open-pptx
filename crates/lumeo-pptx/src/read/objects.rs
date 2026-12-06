//! Objects on slides: charts, images, tables; and the check that a chart's
//! embedded workbook belongs to that chart only.

use super::{CheckSpec, ReadCtx, ReadTarget};
use crate::address::Place;
use crate::names::{A, C, NS_NONE, R};
use crate::shapes::{self, Kind};
use lumeo_core::Result;
use serde_json::{json, Value};
use std::collections::BTreeMap;

pub(crate) const TARGETS: &[ReadTarget] = &[
    ReadTarget {
        name: "charts",
        about: "every chart: where it is, its chart part, type, series count, embedded workbook",
        list: charts,
        summary: Some(count_summary),
    },
    ReadTarget {
        name: "images",
        about: "every picture part with the slides and shapes that show it (shared pictures list several)",
        list: images,
        summary: Some(count_summary),
    },
    ReadTarget {
        name: "tables",
        about: "every table: where it is, rows, columns, merged cells",
        list: tables,
        summary: Some(count_summary),
    },
];

pub(crate) const CHECKS: &[CheckSpec] = &[CheckSpec {
    name: "pptx.chart_workbooks",
    ok: "every embedded chart workbook belongs to one chart",
    failed: "embedded workbooks shared by several charts (editing one chart's data in PowerPoint changes the other's workbook)",
    warn_only: true,
    run: check_chart_workbooks,
}];

fn count_summary(items: &[Value]) -> Value {
    json!(items.len())
}

/// Slides as places, in show order.
fn slide_places(ctx: &ReadCtx) -> Vec<Place> {
    ctx.pres
        .slides
        .iter()
        .map(|s| Place {
            part: s.part.clone(),
            label: s.address(),
            slide: Some(s.clone()),
            notes: false,
        })
        .collect()
}

/// The chart part a chart frame points at.
pub(crate) fn chart_part_of(
    ctx: &ReadCtx,
    part: &str,
    doc: &lumeo_core::xmltree::XmlDoc,
    frame: lumeo_core::xmltree::NodeId,
) -> Option<String> {
    let chart = doc
        .descendants(frame)
        .into_iter()
        .find(|&n| doc.local(n) == "chart" && (doc.ns(n) == C || doc.attr(n, R, "id").is_some()))?;
    let rid = doc.attr(chart, R, "id")?;
    ctx.engine
        .rel(part, &rid)
        .ok()
        .flatten()
        .and_then(|r| r.target_part)
}

fn charts(ctx: &ReadCtx) -> Result<Vec<Value>> {
    let e = ctx.engine;
    let mut out = vec![];
    for place in slide_places(ctx) {
        let doc = e.doc(&place.part)?;
        let Some(tree) = shapes::tree(&doc) else {
            continue;
        };
        for s in tree.shapes.iter().filter(|s| s.kind == Kind::Chart) {
            let mut v = json!({"chart": format!("{}/{}", place.label, s.key()), "name": s.name});
            if let Some(cp) = chart_part_of(ctx, &place.part, &doc, s.node) {
                if e.package_ref().has_part(&cp) {
                    let cd = e.doc(&cp)?;
                    let plot = cd
                        .descendants(cd.root())
                        .into_iter()
                        .find(|&n| cd.is(n, C, "plotArea"));
                    if let Some(plot) = plot {
                        let types: Vec<String> = cd
                            .elements(plot)
                            .map(|n| cd.local(n).to_string())
                            .filter(|l| l.ends_with("Chart"))
                            .collect();
                        v["type"] = json!(types.join("+"));
                    }
                    v["series"] = json!(cd
                        .descendants(cd.root())
                        .into_iter()
                        .filter(|&n| cd.is(n, C, "ser"))
                        .count());
                    let wb: Vec<Value> = e
                        .rels(&cp)?
                        .into_iter()
                        .filter(|r| matches!(r.short_type(), "package" | "oleObject"))
                        .map(|r| {
                            if r.external {
                                json!({"linked": r.target})
                            } else {
                                json!(r.target_part)
                            }
                        })
                        .collect();
                    v["workbook"] = match wb.as_slice() {
                        [] => Value::Null,
                        [one] => one.clone(),
                        many => json!(many),
                    };
                }
                v["part"] = json!(cp);
            }
            out.push(v);
        }
    }
    Ok(out)
}

fn images(ctx: &ReadCtx) -> Result<Vec<Value>> {
    let e = ctx.engine;
    let mut users: BTreeMap<String, Vec<Value>> = BTreeMap::new();
    let mut places = slide_places(ctx);
    for l in e.layouts(&ctx.pres)? {
        places.push(Place {
            label: format!("layout:{}", l.name),
            part: l.part,
            slide: None,
            notes: false,
        });
    }
    for m in &ctx.pres.masters {
        places.push(Place {
            label: format!("master:{}", m.index),
            part: m.part.clone(),
            slide: None,
            notes: false,
        });
    }
    for place in places {
        let doc = e.doc(&place.part)?;
        let Some(tree) = shapes::tree(&doc) else {
            continue;
        };
        for s in &tree.shapes {
            if s.kind == Kind::Group {
                continue;
            }
            for blip in doc
                .descendants(s.node)
                .into_iter()
                .filter(|&n| doc.is(n, A, "blip"))
            {
                let Some(rid) = doc
                    .attr(blip, R, "embed")
                    .or_else(|| doc.attr(blip, R, "link"))
                else {
                    continue;
                };
                let Some(r) = e.rel(&place.part, &rid)? else {
                    continue;
                };
                let key = if r.external {
                    r.target.clone()
                } else {
                    r.target_part.clone().unwrap_or_default()
                };
                users.entry(key).or_default().push(json!({
                    "at": format!("{}/{}", place.label, s.key()),
                    "name": s.name,
                    "kind": s.kind.as_str(),
                }));
            }
        }
    }
    let mut out = vec![];
    for (part, used) in users {
        let mut v = json!({"image": part, "used_by": used});
        if e.package_ref().has_part(&part) {
            v["bytes"] = json!(e.package_ref().part(&part)?.len());
            if let Some(ct) = e.content_type(&part)? {
                v["content_type"] = json!(ct);
            }
        } else {
            v["linked"] = json!(true);
        }
        if used.len() > 1 {
            v["shared"] = json!(true);
        }
        out.push(v);
    }
    Ok(out)
}

fn tables(ctx: &ReadCtx) -> Result<Vec<Value>> {
    let e = ctx.engine;
    let mut out = vec![];
    for place in slide_places(ctx) {
        let doc = e.doc(&place.part)?;
        let Some(tree) = shapes::tree(&doc) else {
            continue;
        };
        for s in tree.shapes.iter().filter(|s| s.kind == Kind::Table) {
            let Some(tbl) = doc
                .descendants(s.node)
                .into_iter()
                .find(|&n| doc.is(n, A, "tbl"))
            else {
                continue;
            };
            let rows = doc.elements(tbl).filter(|&n| doc.is(n, A, "tr")).count();
            let cols = doc.child(tbl, A, "tblGrid").map_or(0, |g| {
                doc.elements(g).filter(|&n| doc.is(n, A, "gridCol")).count()
            });
            let merged = doc
                .descendants(tbl)
                .into_iter()
                .filter(|&n| doc.is(n, A, "tc"))
                .filter(|&n| {
                    ["gridSpan", "rowSpan"].iter().any(|k| {
                        doc.attr(n, NS_NONE, k)
                            .and_then(|v| v.parse::<u32>().ok())
                            .is_some_and(|v| v > 1)
                    })
                })
                .count();
            let mut v = json!({
                "table": format!("{}/{}", place.label, s.key()),
                "name": s.name,
                "rows": rows,
                "columns": cols,
            });
            if merged > 0 {
                v["merged_cells"] = json!(merged);
            }
            out.push(v);
        }
    }
    Ok(out)
}

fn check_chart_workbooks(ctx: &ReadCtx) -> Vec<String> {
    let e = ctx.engine;
    let mut owners: BTreeMap<String, Vec<String>> = BTreeMap::new();
    for name in e.package_ref().part_names() {
        let lower = name.to_ascii_lowercase();
        if !(lower.ends_with(".xml") && lower.contains("chart")) || lower.contains("/_rels/") {
            continue;
        }
        let Ok(rels) = e.rels(&name) else { continue };
        for r in rels {
            if r.short_type() == "package" && !r.external {
                if let Some(t) = r.target_part {
                    owners.entry(t).or_default().push(name.clone());
                }
            }
        }
    }
    owners
        .into_iter()
        .filter(|(_, o)| o.len() > 1)
        .map(|(wb, o)| {
            format!(
                "{wb} is the workbook of {} charts: {}",
                o.len(),
                o.join(", ")
            )
        })
        .collect()
}
