//! Text sizing: `freeze_autofit` (agent E).
//!
//! PowerPoint's "Shrink text on overflow" (`a:normAutofit`) stores the
//! scale it shows the text at (`fontScale`) and how much it tightens the
//! line spacing (`lnSpcReduction`); the runs keep their unshrunk sizes, and
//! PowerPoint recomputes the scale whenever the text changes. Freezing writes
//! the shown values down: every run (and field and line break, and the
//! end-of-paragraph mark of an empty paragraph) gets an explicit size equal
//! to its effective size times the scale, every paragraph gets an explicit
//! line spacing equal to its effective spacing reduced by the reduction (a
//! percentage of the spacing: 115% reduced by 20% is 92%), and the body is
//! set to "Do not Autofit" (`a:noAutofit`). Nothing else changes.

use super::{OpCtx, OpSpec};
use crate::names::{A, NS_NONE};
use crate::read::format::style::Spacing;
use crate::shapes::Kind;
use crate::text::{paragraphs, ItemKind};
use crate::{invalid, unsupported, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{FixOption, Result};
use serde_json::{json, Value};

pub(super) const OPS: &[OpSpec] = &[OpSpec {
    name: "freeze_autofit",
    required: &["target"],
    optional: &["min_size"],
    run: freeze_autofit,
    example: r#"{"op":"freeze_autofit","target":{"slide":"Harbor expansion","shape":"Berth notes"},"min_size":12}"#,
    note: "For a shape whose text PowerPoint shrinks to fit (\"Shrink text on overflow\"): writes the size the text is shown at now (its size times the stored font scale) on every run, and the line spacing shown now (reduced by the stored line-spacing reduction) on every paragraph, then sets the shape to \"Do not Autofit\" so later edits do not shrink it again. min_size (points, e.g. 14 or \"14pt\") is the smallest size written: a smaller shown size is raised to it, never above the text's unshrunk size. Wording, emphasis, fields, line breaks and position do not change. A shape that resizes to fit its text keeps its current size. read format:s3/shape:7 shows the shown sizes and spacing first.",
}];

fn parse_points(v: &Value) -> Result<f64> {
    let n = match v {
        Value::Number(n) => n.as_f64(),
        Value::String(s) => {
            let t = s.trim().to_ascii_lowercase();
            t.strip_suffix("pt")
                .unwrap_or(&t)
                .trim()
                .parse::<f64>()
                .ok()
        }
        _ => None,
    };
    match n {
        Some(p) if (1.0..=4000.0).contains(&p) => Ok(p),
        _ => Err(invalid(format!(
            "\"min_size\" is a font size in points between 1 and 4000 (14 or \"14pt\"), got {v}"
        ))
        .at("min_size")),
    }
}

/// One place a text size is written.
struct SizeSpot {
    /// The element that holds (or will hold) `a:rPr`: a run, field or line
    /// break; or the `a:endParaRPr` / `a:pPr/a:defRPr` itself.
    holder: NodeId,
    /// The holder is the properties element.
    is_props: bool,
    effective: f64,
}

struct ParaPlan {
    node: NodeId,
    spots: Vec<SizeSpot>,
    /// The effective line spacing and where it came from.
    spacing: Option<(Spacing, String)>,
    has_space_around: bool,
}

fn round_sz(pt: f64) -> i64 {
    ((pt * 100.0).round() as i64).clamp(100, 400000)
}

fn freeze_autofit(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let t = engine.resolve_shape_target(&op["target"], op, "target")?;
    let label = t.label();
    let part = t.place.part.clone();
    let s = t.shape().clone();
    let min = match op.get("min_size") {
        None | Some(Value::Null) => None,
        Some(v) => Some(parse_points(v)?),
    };
    if s.kind == Kind::Group {
        let options: Vec<FixOption> = t
            .tree
            .descendants(t.index)
            .into_iter()
            .filter(|&i| t.tree.shapes[i].txbody.is_some())
            .filter_map(|i| t.tree.shapes[i].id)
            .map(|id| {
                let mut o = op.clone();
                o["target"] = json!(format!("{}/shape:{id}", t.place.label));
                FixOption::ops(format!("Freeze shape {id} of the group"), vec![o])
            })
            .collect();
        let mut r = invalid(format!(
            "{label} is a group; text sizing belongs to each shape in it. Freeze the member that shrinks its text"
        ))
        .at("target");
        for o in options {
            r = r.with_option(o);
        }
        return Err(r);
    }
    let Some(body) = s.txbody else {
        return Err(
            invalid(format!("{label} ({}) has no text to size", s.kind.as_str())).at("target"),
        );
    };
    let pres = engine.pres()?;
    let st = engine.shape_style(&pres, &part, s.node)?;
    let fit = st.fit();
    if fit.mode == "none" {
        return Err(invalid(format!(
            "{label} already does not autofit ({}); its text keeps the size it has, so there is nothing to freeze",
            fit.from
        ))
        .at("target")
        .with_option(FixOption::call(
            "See the shape's effective text sizes",
            json!({"tool": "read", "target": format!("format:{label}")}),
        )));
    }
    let scale = fit.font_scale as f64 / 100000.0;
    let reduction = fit.line_reduction as f64 / 100000.0;

    // what is shown now, read before anything changes
    let doc = engine.doc(&part)?;
    let mut plans = vec![];
    for p in paragraphs(&doc, body) {
        let lvl = crate::read::format::style::ShapeStyle::level(&doc, p.node);
        let mut spots = vec![];
        let mut has_text = false;
        for it in &p.items {
            if !matches!(it.kind, ItemKind::Run | ItemKind::Field | ItemKind::Break) {
                continue;
            }
            has_text |= it.kind != ItemKind::Break;
            let f = st.run_fmt(&doc, doc.child(it.node, A, "rPr"), lvl);
            spots.push(SizeSpot {
                holder: it.node,
                is_props: false,
                effective: f.size.unwrap_or(18.0),
            });
        }
        let end = doc.child(p.node, A, "endParaRPr");
        let end_has_sz = end.is_some_and(|e| doc.attr(e, NS_NONE, "sz").is_some());
        if !has_text || end_has_sz {
            let f = st.run_fmt(&doc, end, lvl);
            spots.push(SizeSpot {
                holder: end.unwrap_or(p.node),
                is_props: end.is_some(),
                effective: f.size.unwrap_or(18.0),
            });
        }
        if let Some(d) = doc
            .child(p.node, A, "pPr")
            .and_then(|pp| doc.child(pp, A, "defRPr"))
        {
            if let Some(sz) = doc
                .attr(d, NS_NONE, "sz")
                .and_then(|v| v.parse::<f64>().ok())
            {
                spots.push(SizeSpot {
                    holder: d,
                    is_props: true,
                    effective: sz / 100.0,
                });
            }
        }
        let spacing = st.spacing(&doc, p.node, "lnSpc");
        let around = ["spcBef", "spcAft"].iter().any(|w| {
            st.spacing(&doc, p.node, w).is_some_and(|(s, _)| match s {
                Spacing::Percent(v) | Spacing::Points(v) => v != 0,
            })
        });
        plans.push(ParaPlan {
            node: p.node,
            spots,
            spacing,
            has_space_around: around,
        });
    }
    if reduction > 0.0 {
        for (i, pl) in plans.iter().enumerate() {
            if let Some((Spacing::Points(_), from)) = &pl.spacing {
                return Err(unsupported(format!(
                    "{label}/p{} has its line spacing in points ({from}) and PowerPoint tightens it by {}%; how that reduction applies to an exact spacing is not known, so the shown spacing cannot be written safely",
                    i + 1,
                    reduction * 100.0
                ))
                .at("target"));
            }
        }
    }
    drop(doc);

    let doc = engine.doc_mut(&part)?;
    // the body: Do not Autofit
    let body_pr = match doc.child(body, A, "bodyPr") {
        Some(b) => b,
        None => {
            let b = doc.new_element(body, A, "bodyPr", "a");
            doc.insert(body, 0, b);
            b
        }
    };
    let no = doc.new_element(body_pr, A, "noAutofit", "a");
    let own = doc.elements(body_pr).find(|&c| {
        doc.ns(c) == A && matches!(doc.local(c), "normAutofit" | "spAutoFit" | "noAutofit")
    });
    match own {
        Some(o) => {
            doc.insert_before(o, no);
            doc.detach(o);
        }
        None => {
            let warp = doc.child(body_pr, A, "prstTxWarp");
            match warp {
                Some(w) => doc.insert_after(w, no),
                None => doc.insert(body_pr, 0, no),
            }
        }
    }
    ctx.requested(
        label.clone(),
        "autofit",
        Some(fit.json()),
        Some(json!({"mode": "none"})),
    );
    if fit.mode == "resize" {
        ctx.warn(format!(
            "{label} resized itself to fit its text; it now keeps its current size"
        ));
        return Ok(());
    }
    let mut raised = false;
    for (i, pl) in plans.iter().enumerate() {
        let at = format!("{label}/p{}", i + 1);
        let mut before = vec![];
        let mut after = vec![];
        for sp in &pl.spots {
            let shown = sp.effective * scale;
            let floor = min.map_or(0.0, |m| m.min(sp.effective));
            let new = shown.max(floor);
            raised |= new > shown + 1e-9;
            let sz = round_sz(new);
            let props = if sp.is_props {
                sp.holder
            } else if doc.is(sp.holder, A, "p") {
                let e = doc.new_element(sp.holder, A, "endParaRPr", "a");
                doc.append(sp.holder, e);
                e
            } else {
                match doc.child(sp.holder, A, "rPr") {
                    Some(r) => r,
                    None => {
                        let r = doc.new_element(sp.holder, A, "rPr", "a");
                        doc.insert(sp.holder, 0, r);
                        r
                    }
                }
            };
            doc.set_attr(props, NS_NONE, "sz", "", &sz.to_string());
            before.push(json!(sp.effective));
            after.push(json!(sz as f64 / 100.0));
        }
        before.dedup();
        after.dedup();
        if !pl.spots.is_empty() {
            ctx.requested(
                at.clone(),
                "text_size_pt",
                Some(json!({"size_pt": before, "shown_at_percent": scale * 100.0})),
                Some(json!(after)),
            );
        }
        if reduction > 0.0 {
            let (pct, from) = match &pl.spacing {
                Some((Spacing::Percent(v), from)) => (*v, from.clone()),
                _ => (100000, "default (single)".to_string()),
            };
            let new = (pct as f64 * (1.0 - reduction)).round() as i64;
            set_line_spacing(doc, pl.node, new);
            ctx.requested(
                at.clone(),
                "line_spacing_percent",
                Some(json!({"percent": pct as f64 / 1000.0, "from": from, "reduced_by_percent": reduction * 100.0})),
                Some(json!(new as f64 / 1000.0)),
            );
            if pl.has_space_around {
                ctx.warn(format!(
                    "{at} has space before or after it; PowerPoint may also have tightened that while shrinking, and it is kept as stored"
                ));
            }
        }
    }
    if raised {
        ctx.warn(format!(
            "{label}: text shown below the minimum was raised to it, so it may no longer fit the shape"
        ));
    }
    Ok(())
}

/// Write `a:pPr/a:lnSpc/a:spcPct/@val` (schema order: lnSpc is first).
fn set_line_spacing(doc: &mut XmlDoc, p: NodeId, val: i64) {
    let ppr = match doc.child(p, A, "pPr") {
        Some(x) => x,
        None => {
            let x = doc.new_element(p, A, "pPr", "a");
            doc.insert(p, 0, x);
            x
        }
    };
    let ln = match doc.child(ppr, A, "lnSpc") {
        Some(l) => {
            for c in doc.elements(l).collect::<Vec<_>>() {
                doc.detach(c);
            }
            l
        }
        None => {
            let l = doc.new_element(ppr, A, "lnSpc", "a");
            doc.insert(ppr, 0, l);
            l
        }
    };
    let pct = doc.new_element(ln, A, "spcPct", "a");
    doc.set_attr(pct, NS_NONE, "val", "", &val.to_string());
    doc.append(ln, pct);
}
