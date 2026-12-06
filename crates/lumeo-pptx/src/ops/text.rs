//! Text ops: `replace_text` (words where they stand) and `set_text` (a
//! shape's, a table cell's or the notes' whole text). Formatting ops of the
//! text area are added here too.

use super::{OpCtx, OpSpec};
use crate::address::{clip, Anchor, BodyTarget, Hit};
use crate::names::{A, P};
use crate::text::{self, parse_para, NewPara};
use crate::{invalid, unsupported, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::Result;
use serde_json::{json, Value};

pub(super) const OPS: &[OpSpec] = &[
    OpSpec {
        name: "replace_text",
        required: &["target", "with"],
        optional: &["all"],
        run: replace_text,
        example: r#"{"op":"replace_text","target":{"text":"third quarter","slide":"Harbor expansion"},"with":"fourth quarter"}"#,
        note: "target is an anchor naming one occurrence: {\"text\", \"slide\"?, \"shape\"?, \"in\"?, \"occurrence\"?, \"match\"?}; without slide/shape/in the whole deck is searched (slides, shapes in groups, table cells, speaker notes). With \"all\": true every occurrence in the anchor's scope is replaced. Matching is exact unless target.match is \"normalized\". Only the characters that differ are rewritten: the rest keeps its runs and formatting, and new characters take the formatting of the first character they replace. A match may span runs but never a line break or a field (slide number, date). \\n in \"with\" is a line break; \"with\": \"\" deletes the text.",
    },
    OpSpec {
        name: "set_text",
        required: &["target"],
        optional: &["text", "paragraphs"],
        run: set_text,
        example: r#"{"op":"set_text","target":{"slide":"s2","shape":"Harbor summary"},"paragraphs":["Berths open in May",{"runs":[{"text":"Dredging: ","bold":true},{"text":"on schedule"}]}]}"#,
        note: "Replaces the whole text of a shape (\"s3/shape:7\" or {\"slide\", \"shape\"}), a table cell (\"s3/shape:9/r2/c3\") or the speaker notes (\"s3/notes\"). Give \"text\" (each \\n starts a new paragraph) or \"paragraphs\" (strings, or {\"runs\": [{\"text\", \"bold\"?, \"italic\"?, \"underline\"?, \"strike\"?, \"size\"? (pt), \"color\"? (hex), \"font\"?}]}; \\n inside one is a line break). Paragraph N keeps its paragraph properties (level, bullets, alignment); characters that stay the same keep their formatting and new text takes the formatting of the first character it replaces; a run's own fields override the formatting it starts from (the paragraph's first run). Extra paragraphs copy the last paragraph's properties; surplus paragraphs are removed.",
    },
];

fn flag(op: &Value, k: &str) -> Result<bool> {
    match op.get(k) {
        None | Some(Value::Null) => Ok(false),
        Some(Value::Bool(b)) => Ok(*b),
        Some(other) => Err(invalid(format!("\"{k}\" must be true or false, got {other}")).at(k)),
    }
}

fn replace_text(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let anchor = Anchor::parse(&op["target"], "target")?;
    let with = op["with"]
        .as_str()
        .ok_or_else(|| invalid("\"with\" must be a string (\"\" deletes the text)").at("with"))?;
    let all = flag(op, "all")?;
    let Some(needle) = anchor.text.clone() else {
        return Err(invalid(
            "\"target\" needs the text to replace: {\"text\": \"old words\", \"slide\": \"s3\"} (an address alone names a place, not words; set_text replaces a whole shape's text)",
        )
        .at("target"));
    };
    let (search, hits): (_, Vec<Hit>) = if all {
        if anchor.occurrence.is_some() {
            return Err(invalid(
                "\"all\": true replaces every occurrence in the scope; drop target.occurrence, or drop \"all\" to replace only that one",
            )
            .at("all"));
        }
        let s = engine.search(&anchor, op, "target")?;
        if s.hits.is_empty() {
            return Err(engine.not_found_refusal(&anchor, op, "target"));
        }
        let hits = s.hits.clone();
        (s, hits)
    } else {
        let (s, h) = engine.resolve_text(&anchor, op, "target")?;
        (s, vec![h])
    };
    let mut changed = 0usize;
    // right to left inside a paragraph, so earlier offsets stay valid
    let mut order = hits.clone();
    order.sort_by_key(|h| (h.spot, h.para, std::cmp::Reverse(h.start)));
    for h in order {
        let spot = search.spots[h.spot].clone();
        let at = format!("{}/p{}", spot.label, h.para + 1);
        let doc = engine.doc_mut(&spot.part)?;
        let paras = text::paragraphs(doc, spot.body);
        let p = &paras[h.para];
        let before = p.text[h.start..h.end].to_string();
        let done = text::replace_range(doc, p, h.start, h.end, with).map_err(|mut r| {
            r.why = format!("{at}: {}", r.why);
            r.at("target")
        })?;
        if done.removed.is_empty() && done.inserted.is_empty() {
            continue;
        }
        changed += 1;
        ctx.requested(at, "text", Some(json!(before)), Some(json!(with)));
        let doc = engine.doc(&spot.part)?;
        warn_stale_autofit(&doc, spot.body, &spot.label, ctx);
    }
    if changed == 0 {
        return Err(invalid(format!(
            "nothing to change: every match of '{}' already reads '{}'",
            clip(&needle, 60),
            clip(with, 60)
        ))
        .at("with"));
    }
    Ok(())
}

/// The new paragraphs of an op with `text` or `paragraphs`.
pub(super) fn new_paragraphs(op: &Value) -> Result<Vec<NewPara>> {
    match (op.get("text"), op.get("paragraphs")) {
        (Some(t), None) | (Some(t), Some(Value::Null)) if !t.is_null() => {
            let s = t
                .as_str()
                .ok_or_else(|| invalid("\"text\" must be a string").at("text"))?;
            let s = s.replace("\r\n", "\n").replace('\r', "\n");
            Ok(s.split('\n').map(|l| NewPara::Text(l.to_string())).collect())
        }
        (None, Some(p)) | (Some(Value::Null), Some(p)) if !p.is_null() => {
            let arr = p.as_array().ok_or_else(|| {
                invalid("\"paragraphs\" must be an array of strings or {\"runs\": [...]}")
                    .at("paragraphs")
            })?;
            arr.iter()
                .enumerate()
                .map(|(i, v)| parse_para(v, &format!("paragraphs[{i}]")))
                .collect()
        }
        (Some(_), Some(_)) => Err(invalid(
            "give \"text\" or \"paragraphs\", not both",
        )
        .at("text")),
        _ => Err(invalid(
            "give the new text: \"text\": \"one paragraph per line\" or \"paragraphs\": [\"...\", {\"runs\": [...]}]",
        )
        .at("text")),
    }
}

/// A `p:txBody` for a shape that has none: `a:bodyPr`, `a:lstStyle`, one
/// empty paragraph, placed where the schema wants it (after `p:style`).
pub(crate) fn add_shape_body(doc: &mut XmlDoc, shape: NodeId) -> NodeId {
    let body = doc.new_element(shape, P, "txBody", "p");
    for local in ["bodyPr", "lstStyle", "p"] {
        let e = doc.new_element(shape, A, local, "a");
        if doc.prefix_for(shape, A).is_none() {
            doc.set_attr_q(e, "xmlns:a", crate::names::NS_NONE, crate::names::uri::A);
        }
        doc.append(body, e);
    }
    let ext = doc.child(shape, P, "extLst");
    match ext {
        Some(e) => doc.insert_before(e, body),
        None => doc.append(shape, body),
    }
    body
}

/// An `a:txBody` for a table cell that has none (the first child of `a:tc`).
fn add_cell_body(doc: &mut XmlDoc, tc: NodeId) -> NodeId {
    let body = doc.new_element(tc, A, "txBody", "a");
    for local in ["bodyPr", "lstStyle", "p"] {
        let e = doc.new_element(tc, A, local, "a");
        doc.append(body, e);
    }
    doc.insert(tc, 0, body);
    body
}

/// Write paragraphs into a resolved body target, creating the text body of a
/// shape or cell that has none. Records one receipt item per paragraph.
pub(super) fn write_body(
    engine: &mut PptxEngine,
    t: &BodyTarget,
    paras: &[NewPara],
    ctx: &mut OpCtx,
) -> Result<()> {
    let part = t.place.part.clone();
    let body = match t.body {
        Some(b) => b,
        None => {
            let shape = t.shape.as_ref().ok_or_else(|| {
                unsupported(format!("{} has no text body to write into", t.label))
            })?;
            let node = shape.shape().node;
            let is_cell = t
                .label
                .rsplit('/')
                .next()
                .is_some_and(|l| l.starts_with('c'))
                && shape.shape().kind == crate::shapes::Kind::Table;
            let doc = engine.doc_mut(&part)?;
            if is_cell {
                let (r, c) = parse_cell(&t.label).expect("a cell label");
                let tc = crate::address::table_cells(doc, node)
                    .into_iter()
                    .find(|&(rr, cc, _)| rr == r && cc == c)
                    .map(|x| x.2)
                    .expect("resolved before");
                add_cell_body(doc, tc)
            } else {
                add_shape_body(doc, node)
            }
        }
    };
    let doc = engine.doc_mut(&part)?;
    let changes = text::set_paragraphs(doc, body, paras)?;
    if !changes.is_empty() {
        warn_stale_autofit(doc, body, &t.label, ctx);
    }
    if changes.is_empty() {
        return Err(invalid(format!(
            "nothing to change: {} already has this text",
            t.label
        ))
        .at("text"));
    }
    for (i, before, after) in changes {
        let loc = format!("{}/p{}", t.label, i + 1);
        match (&before, &after) {
            (None, _) => ctx.requested(loc, "paragraph_added", None, after.map(|a| json!(a))),
            (_, None) => ctx.requested(loc, "paragraph_removed", before.map(|b| json!(b)), None),
            _ => ctx.requested(
                loc,
                "text",
                before.map(|b| json!(b)),
                after.map(|a| json!(a)),
            ),
        }
    }
    Ok(())
}

/// A text edit in a body that PowerPoint has shrunk to fit: the stored font
/// scale (and line-spacing reduction) was computed for the old text and this
/// edit does not recompute it. PowerPoint applies the stored values as they are
/// until the text is edited in PowerPoint, so longer text can overflow and
/// shorter text stays small.
fn warn_stale_autofit(doc: &XmlDoc, body: NodeId, label: &str, ctx: &mut OpCtx) {
    let Some(fit) = doc
        .child(body, A, "bodyPr")
        .and_then(|bp| doc.child(bp, A, "normAutofit"))
    else {
        return;
    };
    let pct = |k: &str| {
        doc.attr(fit, crate::names::NS_NONE, k)
            .and_then(|v| v.parse::<f64>().ok())
    };
    let scale = pct("fontScale").filter(|v| *v < 100000.0);
    let reduction = pct("lnSpcReduction").filter(|v| *v > 0.0);
    if scale.is_none() && reduction.is_none() {
        return;
    }
    let mut stored = vec![];
    if let Some(v) = scale {
        stored.push(format!("font scale {}%", v / 1000.0));
    }
    if let Some(v) = reduction {
        stored.push(format!("line spacing reduced by {}%", v / 1000.0));
    }
    ctx.warn(format!(
        "{label} shrinks its text to fit; the stored {} was computed for the old text and this edit does not recompute it (PowerPoint shows the new text at that scale until it is edited there, so it can overflow). freeze_autofit {{\"target\": \"{label}\"}} before the edit keeps the shown size as explicit sizes",
        stored.join(", ")
    ));
}

fn parse_cell(label: &str) -> Option<(usize, usize)> {
    let mut it = label.rsplit('/');
    let c = it.next()?.strip_prefix('c')?.parse().ok()?;
    let r = it.next()?.strip_prefix('r')?.parse().ok()?;
    Some((r, c))
}

fn set_text(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let paras = new_paragraphs(op)?;
    let t = engine.resolve_body_target(&op["target"], op, "target")?;
    write_body(engine, &t, &paras, ctx)
}
