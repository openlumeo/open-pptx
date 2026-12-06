//! For `add_slide` on a layout no other slide uses: does the new slide's text
//! look like the deck's own slides, and if not, the ops that copy their look.
//!
//! The reference slide (a general rule, nothing about any one deck): among
//! the deck's slides before the add, in show order, the first that has a
//! title and exactly one other shape with text, and no picture, table, chart,
//! group or other graphic; if none, the first slide with a title and at least
//! one other text shape, whose body is its largest such shape by area. Shapes
//! with text are top-level shapes with a text body that has text; date,
//! footer, header and slide number placeholders do not count. Hidden slides
//! and title slides (a centered-title placeholder, `ctrTitle`) are never the
//! reference. The title is `slide_title` (the title placeholder, else a shape
//! named like a title).
//!
//! The look compared, for the title and for the body the op filled: the
//! effective font, size in points, RGB color and bold of the first run of the
//! first paragraph with text, and its list marker kind (none, character,
//! numbered), resolved through layout, master and theme by
//! `read/format/style.rs`.

use crate::address::clip;
use crate::pres::{Pres, SlideRef};
use crate::read::format::style::ShapeStyle;
use crate::shapes::{self, Kind};
use crate::text;
use crate::PptxEngine;
use lumeo_core::Result;
use serde_json::{json, Value};

/// The compact CLI output shortens a warning past this many characters.
const WARNING_MAX: usize = 400;

/// What a reader sees of a text shape's first paragraph with text.
#[derive(Debug, Clone, PartialEq)]
struct Look {
    font: Option<String>,
    /// Points, in hundredths (exact for any size a file can store).
    size: Option<i64>,
    rgb: Option<String>,
    bold: bool,
    bullet: &'static str,
}

impl Look {
    /// "Arial 22pt #1F2A44 bold", then the list marker when `bullets`.
    fn describe(&self, bullets: bool) -> String {
        let mut s = match &self.font {
            Some(f) => clip(f, 24),
            None => "no font set".into(),
        };
        if let Some(sz) = self.size {
            s.push_str(&format!(" {}pt", sz as f64 / 100.0));
        }
        match &self.rgb {
            Some(c) => s.push_str(&format!(" #{c}")),
            None => s.push_str(" no color set"),
        }
        if self.bold {
            s.push_str(" bold");
        }
        if bullets {
            s.push_str(match self.bullet {
                "none" => ", no bullets",
                "character" => ", bullets",
                "numbered" => ", numbered",
                _ => ", picture bullets",
            });
        }
        s
    }
}

/// The look of shape `id` of `part`; None when it has no text body.
fn look(engine: &PptxEngine, pres: &Pres, part: &str, id: u32) -> Result<Option<Look>> {
    let doc = engine.doc(part)?;
    let Some(tree) = shapes::tree(&doc) else {
        return Ok(None);
    };
    let Some(s) = tree.shapes.iter().find(|s| s.id == Some(id)) else {
        return Ok(None);
    };
    let Some(body) = s.txbody else {
        return Ok(None);
    };
    let paras = text::paragraphs(&doc, body);
    let Some(p) = paras
        .iter()
        .find(|p| !p.text.trim().is_empty())
        .or(paras.first())
    else {
        return Ok(None);
    };
    let st = engine.shape_style(pres, part, s.node)?;
    let lvl = ShapeStyle::level(&doc, p.node);
    let f = st.first_text_fmt(&doc, p, lvl);
    let b = st.bullet(&doc, p);
    Ok(Some(Look {
        font: f.font,
        size: f.size.map(|v| (v * 100.0).round() as i64),
        rgb: f.color.and_then(|c| c.rgb),
        bold: f.bold,
        bullet: b.kind,
    }))
}

/// The deck's reference slide: its title and body shapes.
struct Reference {
    slide: SlideRef,
    title_text: String,
    title: u32,
    body: u32,
    body_name: String,
}

fn reference(engine: &PptxEngine, pres: &Pres) -> Result<Option<Reference>> {
    let mut fallback: Option<Reference> = None;
    for slide in &pres.slides {
        let Some(t) = engine.slide_title(&slide.part)? else {
            continue;
        };
        let Some(title) = t.shape else { continue };
        let doc = engine.doc(&slide.part)?;
        let Some(tree) = shapes::tree(&doc) else {
            continue;
        };
        // a hidden slide is not shown; a title slide's look is its own
        let title_slide = tree
            .shapes
            .iter()
            .any(|s| s.id == Some(title) && s.ph.as_ref().is_some_and(|p| p.ty == "ctrTitle"));
        if title_slide || engine.slide_hidden(&slide.part)? {
            continue;
        }
        let graphics = tree.shapes.iter().any(|s| {
            matches!(
                s.kind,
                Kind::Picture
                    | Kind::Table
                    | Kind::Chart
                    | Kind::Group
                    | Kind::Diagram
                    | Kind::Ole
                    | Kind::Graphic
            )
        });
        let texts: Vec<usize> = (0..tree.shapes.len())
            .filter(|&i| {
                let s = &tree.shapes[i];
                s.parent.is_none()
                    && s.kind == Kind::Shape
                    && s.id.is_some()
                    && s.id != Some(title)
                    && s.txbody.is_some()
                    && !s
                        .ph
                        .as_ref()
                        .is_some_and(|p| matches!(p.ty.as_str(), "dt" | "ftr" | "sldNum" | "hdr"))
                    && !shapes::shape_text(&doc, s.node).trim().is_empty()
            })
            .collect();
        let make = |i: usize| Reference {
            slide: slide.clone(),
            title_text: t.text.clone(),
            title,
            body: tree.shapes[i].id.unwrap_or_default(),
            body_name: tree.shapes[i].name.clone(),
        };
        if !graphics && texts.len() == 1 {
            return Ok(Some(make(texts[0])));
        }
        if fallback.is_none() && !texts.is_empty() {
            let mut best = texts[0];
            let mut best_area = -1i128;
            for &i in &texts {
                let area = engine
                    .effective_xfrm(&slide.part, &tree, i)?
                    .and_then(|(x, _)| x.rect())
                    .map_or(0, |(_, _, cx, cy)| cx as i128 * cy as i128);
                if area > best_area {
                    best = i;
                    best_area = area;
                }
            }
            fallback = Some(make(best));
        }
    }
    Ok(fallback)
}

/// The text of a "title"/"body" value as `set_text` takes it.
fn set_text(target: String, value: &Value) -> Value {
    match value {
        Value::Array(_) => json!({"op": "set_text", "target": target, "paragraphs": value}),
        _ => json!({"op": "set_text", "target": target, "text": value}),
    }
}

/// What `add_slide` says about the look of the slide it added.
pub(super) enum Advice {
    /// No reference slide, or nothing filled to compare: the general warning.
    NoReference,
    /// The new slide's text looks like the reference's: nothing to say.
    Same,
    /// The concrete warnings: the differences, then the ops.
    Differs(Vec<String>),
}

/// The new slide is `new_part` at 0-based `index` of the deck `before` (the
/// deck as it was before the add), in section `section`; `title` and `body`
/// are the ids of the shapes the op filled.
#[allow(clippy::too_many_arguments)]
pub(super) fn advise(
    engine: &PptxEngine,
    before: &Pres,
    layout: &str,
    new_part: &str,
    title: Option<u32>,
    body: Option<u32>,
    op: &Value,
    index: usize,
    section: Option<usize>,
) -> Result<Advice> {
    if title.is_none() && body.is_none() {
        return Ok(Advice::NoReference);
    }
    let Some(r) = reference(engine, before)? else {
        return Ok(Advice::NoReference);
    };
    let now = engine.pres()?;
    let mut diffs: Vec<String> = vec![];
    for (which, new_id, ref_id) in [("title", title, r.title), ("body", body, r.body)] {
        let Some(new_id) = new_id else { continue };
        let (Some(mine), Some(theirs)) = (
            look(engine, &now, new_part, new_id)?,
            look(engine, &now, &r.slide.part, ref_id)?,
        ) else {
            continue;
        };
        if mine != theirs {
            let whose = if which == "body" {
                format!(" ('{}')", clip(&r.body_name, 30))
            } else {
                String::new()
            };
            // the marker is named only when either side has one
            let bullets = mine.bullet != "none" || theirs.bullet != "none";
            diffs.push(format!(
                "{which} {} vs {}{whose}",
                mine.describe(bullets),
                theirs.describe(bullets)
            ));
        }
    }
    if diffs.is_empty() {
        return Ok(Advice::Same);
    }
    let at = r.slide.address();
    let pos = index + 1;
    let mut dup = json!({"op": "duplicate_slide", "slide": at, "position": pos});
    if let Some(k) = section {
        dup["section"] = json!(before.sections[k].name);
    }
    let mut ops = vec![dup];
    if let (Some(_), Some(v)) = (title, op.get("title").filter(|v| !v.is_null())) {
        ops.push(set_text(format!("s{pos}/shape:{}", r.title), v));
    }
    if let (Some(_), Some(v)) = (body, op.get("body").filter(|v| !v.is_null())) {
        ops.push(set_text(format!("s{pos}/shape:{}", r.body), v));
    }
    let named = format!("{at} (\"{}\")", clip(r.title_text.trim(), 30));
    let head = format!(
        "no other slide uses layout '{}', and the new slide's text does not look like {named}",
        clip(layout, 40)
    );
    let tail = format!("The next warning has the ops that match {at}");
    let one = format!("{head}: {}. {tail}", diffs.join("; "));
    let mut out = if one.chars().count() <= WARNING_MAX {
        vec![one]
    } else {
        // one warning per difference, so none is cut short
        let n = diffs.len();
        diffs
            .iter()
            .enumerate()
            .map(|(k, d)| {
                if k + 1 == n {
                    format!("{head}: {d}. {tail}")
                } else {
                    format!("{head}: {d}")
                }
            })
            .collect()
    };
    let head = format!("instead of this add_slide (if applied, delete_slide s{pos} first), these ops copy the look of {at}");
    let all = format!("{head}: {}", Value::Array(ops.clone()));
    if all.chars().count() <= WARNING_MAX {
        out.push(all);
    } else {
        let n = ops.len();
        for (k, o) in ops.iter().enumerate() {
            out.push(format!("{head}, op {} of {n}: {o}", k + 1));
        }
    }
    Ok(Advice::Differs(out))
}
