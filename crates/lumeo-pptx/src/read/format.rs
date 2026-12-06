//! Effective formatting through layout, master and theme (agent E).
//!
//! `read FILE format:ADDRESS` shows what PowerPoint displays for a shape (or
//! every shape of a slide, layout or master, or one paragraph), with where
//! each value comes from:
//! - per paragraph: font, size, color as RGB (through the theme and the color
//!   map), bold/italic/underline, list marker (kind, character or first number
//!   label, the number this paragraph shows, marker font, size in points
//!   including proportional sizes, color), line spacing, space before/after;
//!   runs are listed when a paragraph mixes formatting;
//! - per shape: fill and outline (type, RGB, outline width), and how the text
//!   fits (shrink on overflow with its scale, resize shape, none).
//!
//! The rules are in `format/style.rs` and `format/color.rs`.

pub(crate) mod color;
pub(crate) mod style;

use super::{page, CheckSpec, ReadTarget};
use crate::address::{parse_address, Container, Place, Sub};
use crate::pres::Pres;
use crate::shapes::{self, Kind};
use crate::text::{paragraphs, ItemKind, Para};
use crate::{invalid, not_found, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{FixOption, Result};
use serde_json::{json, Map, Value};
use style::{label_numbers, Bullet, RunFmt, ShapeStyle};

pub(crate) const TARGETS: &[ReadTarget] = &[];
pub(crate) const CHECKS: &[CheckSpec] = &[];

/// One paragraph's effective formatting.
pub(crate) struct ParaFmt {
    pub text: String,
    /// 0-based.
    pub level: u32,
    /// Stretches of text with one formatting, in order (a paragraph without
    /// text has one empty stretch: its end-of-paragraph formatting).
    pub runs: Vec<(String, RunFmt)>,
    pub bullet: Bullet,
    pub node: NodeId,
}

/// The effective formatting of every paragraph of a text body.
pub(crate) fn body_paragraphs(st: &ShapeStyle, doc: &XmlDoc, body: NodeId) -> Vec<ParaFmt> {
    let paras = paragraphs(doc, body);
    let mut out: Vec<ParaFmt> = paras.iter().map(|p| para_fmt(st, doc, p)).collect();
    let mut items: Vec<(u32, bool, Bullet)> = out
        .iter()
        .map(|p| (p.level, !p.text.trim().is_empty(), p.bullet.clone()))
        .collect();
    label_numbers(&mut items);
    for (p, (_, _, b)) in out.iter_mut().zip(items) {
        p.bullet = b;
    }
    out
}

fn para_fmt(st: &ShapeStyle, doc: &XmlDoc, p: &Para) -> ParaFmt {
    let level = ShapeStyle::level(doc, p.node);
    let mut runs: Vec<(String, RunFmt)> = vec![];
    for it in &p.items {
        match it.kind {
            ItemKind::Run | ItemKind::Field => {
                let f = st.run_fmt(doc, doc.child(it.node, A_NS, "rPr"), level);
                match runs.last_mut() {
                    Some((t, last)) if last.key() == f.key() => t.push_str(&it.text),
                    _ => runs.push((it.text.clone(), f)),
                }
            }
            _ => match runs.last_mut() {
                Some((t, _)) => t.push_str(&it.text),
                None if !it.text.is_empty() => {
                    let f = st.run_fmt(doc, doc.child(it.node, A_NS, "rPr"), level);
                    runs.push((it.text.clone(), f));
                }
                None => {}
            },
        }
    }
    if runs.is_empty() {
        let f = st.run_fmt(doc, doc.child(p.node, A_NS, "endParaRPr"), level);
        runs.push((String::new(), f));
    }
    ParaFmt {
        text: p.text.clone(),
        level,
        runs,
        bullet: st.bullet(doc, p),
        node: p.node,
    }
}

const A_NS: u8 = crate::names::A;

fn para_entry(
    st: &ShapeStyle,
    doc: &XmlDoc,
    label: &str,
    i: usize,
    p: &ParaFmt,
    scale: f64,
) -> Value {
    let mut m = Map::new();
    m.insert("p".into(), json!(format!("{label}/p{}", i + 1)));
    m.insert("text".into(), json!(p.text));
    m.insert("level".into(), json!(p.level + 1));
    let first = p.runs[0].1.json(true);
    let mut mixed = vec![];
    for (k, v) in &first {
        if k == "from" {
            continue;
        }
        let same = p.runs.iter().all(|(_, r)| r.json(false).get(k) == Some(v));
        if same {
            m.insert(k.clone(), v.clone());
        } else {
            mixed.push(k.clone());
            m.insert(k.clone(), Value::Null);
        }
    }
    // a key some later run has and the first does not (bold, ...)
    for (_, r) in p.runs.iter().skip(1) {
        for k in r.json(false).keys() {
            if !m.contains_key(k) && !mixed.contains(k) {
                mixed.push(k.clone());
            }
        }
    }
    if scale < 1.0 {
        if let Some(s) = p.runs[0]
            .1
            .size
            .filter(|_| !mixed.contains(&"size_pt".to_string()))
        {
            m.insert("displayed_size_pt".into(), json!(color::round2(s * scale)));
        }
    }
    m.insert("bullet".into(), p.bullet.json(true));
    for (key, which) in [
        ("line_spacing", "lnSpc"),
        ("space_before", "spcBef"),
        ("space_after", "spcAft"),
    ] {
        let v = match st.spacing(doc, p.node, which) {
            Some((s, from)) => {
                let mut v = s.json();
                v["from"] = json!(from);
                v
            }
            None if which == "lnSpc" => json!({"percent": 100.0, "from": "default (single)"}),
            None => continue,
        };
        m.insert(key.into(), v);
    }
    if !mixed.is_empty() {
        m.insert("mixed".into(), json!(mixed));
        let runs: Vec<Value> = p
            .runs
            .iter()
            .map(|(t, r)| {
                let mut x = r.json(false);
                let mut o = Map::new();
                o.insert("text".into(), json!(t));
                o.append(&mut x);
                Value::Object(o)
            })
            .collect();
        m.insert("runs".into(), json!(runs));
    }
    if let Some(Value::Object(from)) = first.get("from") {
        let mut f = from.clone();
        if !mixed.is_empty() {
            f.insert("note".into(), json!("from describes the first run"));
        }
        m.insert("from".into(), Value::Object(f));
    }
    Value::Object(m)
}

/// The format entry of one shape.
#[allow(clippy::too_many_arguments)]
fn shape_format(
    engine: &PptxEngine,
    pres: &Pres,
    place: &Place,
    doc: &XmlDoc,
    tree: &shapes::Tree,
    i: usize,
    only_para: Option<usize>,
    at: &str,
) -> Result<Value> {
    let s = &tree.shapes[i];
    let label = format!("{}/{}", place.label, s.key());
    let mut m = Map::new();
    m.insert("shape".into(), json!(label));
    m.insert("id".into(), json!(s.id));
    m.insert("name".into(), json!(s.name));
    m.insert("kind".into(), json!(s.kind.as_str()));
    if let Some(ph) = &s.ph {
        m.insert("placeholder".into(), json!(ph.ty));
    }
    let st = engine.shape_style(pres, &place.part, s.node)?;
    if matches!(
        s.kind,
        Kind::Shape | Kind::Picture | Kind::Connector | Kind::Group
    ) {
        if s.kind != Kind::Connector {
            m.insert("fill".into(), st.fill());
        }
        if s.kind != Kind::Group {
            m.insert("line".into(), st.line());
        }
    }
    match s.kind {
        Kind::Table => {
            m.insert(
                "text".into(),
                json!(format!("a table: read {label} for its cells; text formatting from table styles is not resolved here")),
            );
        }
        Kind::Group => {
            let n = tree.shapes.iter().filter(|x| x.parent == Some(i)).count();
            m.insert("members".into(), json!(n));
        }
        _ => {}
    }
    if let Some(body) = s.txbody {
        let fit = st.fit();
        let scale = if fit.mode == "shrink" {
            fit.font_scale as f64 / 100000.0
        } else {
            1.0
        };
        m.insert("text_fit".into(), fit.json());
        let paras = body_paragraphs(&st, doc, body);
        let entries: Vec<Value> = paras
            .iter()
            .enumerate()
            .map(|(k, p)| para_entry(&st, doc, &label, k, p, scale))
            .collect();
        if let Some(n) = only_para {
            return entries.get(n - 1).cloned().ok_or_else(|| {
                not_found(format!(
                    "{label} has {} paragraph(s); there is no p{n}",
                    entries.len()
                ))
                .at(at.to_string())
            });
        }
        m.insert("paragraphs".into(), json!(entries));
    } else if only_para.is_some() {
        return Err(not_found(format!("{label} has no text")).at(at.to_string()));
    }
    Ok(Value::Object(m))
}

/// `read FILE format:ADDRESS`.
pub(crate) fn read_format(
    engine: &PptxEngine,
    target: &str,
    offset: usize,
    limit: usize,
) -> Result<Value> {
    let at = format!("format:{target}");
    let Some(addr) = parse_address(target) else {
        return Err(invalid(format!(
            "'{target}' after format: is not an address; use format:s3, format:s3/shape:7, format:s3/shape:7/p2, format:layout:NAME/shape:2 or format:master:1/shape:3"
        ))
        .at(at.clone())
        .with_option(FixOption::call(
            "See the outline (slide and shape addresses)",
            json!({"tool": "outline"}),
        )));
    };
    let pres = engine.pres()?;
    if let Container::Notes(n) = addr.container {
        let s = engine.slide_at(&pres, n, &at)?;
        let Some(np) = engine.notes_of(&s.part)? else {
            return Err(not_found(format!("{} has no speaker notes", s.address())).at(at));
        };
        let doc = engine.doc(&np)?;
        let tree = shapes::tree(&doc).ok_or_else(|| not_found("the notes page has no shapes"))?;
        let Some(i) = tree
            .shapes
            .iter()
            .position(|x| x.ph.as_ref().is_some_and(|p| p.ty == "body") && x.txbody.is_some())
        else {
            return Err(not_found(format!("{} has no notes text box", s.address())).at(at));
        };
        let place = Place {
            part: np.clone(),
            label: format!("{}/notes", s.address()),
            slide: Some(s.clone()),
            notes: true,
        };
        let only = match addr.sub {
            Sub::Para(p) => Some(p),
            _ => None,
        };
        return shape_format(engine, &pres, &place, &doc, &tree, i, only, &at);
    }
    let place = engine.resolve_container(&pres, &addr.container, &at)?;
    let doc = engine.doc(&place.part)?;
    match addr.shape {
        Some(id) => {
            let t = engine.shape_by_id(&place, id, &at)?;
            let only = match addr.sub {
                Sub::None => None,
                Sub::Para(p) => Some(p),
                Sub::Cell(..) | Sub::CellPara(..) => {
                    return Err(crate::unsupported(
                        "the effective formatting of table cells (table styles) is not resolved; read the table address for its stored formatting",
                    )
                    .at(at)
                    .with_option(FixOption::call(
                        "Read the table",
                        json!({"tool": "read", "target": format!("{}/shape:{id}", place.label)}),
                    )))
                }
            };
            shape_format(engine, &pres, &place, &doc, &t.tree, t.index, only, &at)
        }
        None => {
            let Some(tree) = shapes::tree(&doc) else {
                return Ok(json!({"format": place.label, "shapes": [], "total": 0}));
            };
            let entries: Vec<Value> = (0..tree.shapes.len())
                .map(|i| shape_format(engine, &pres, &place, &doc, &tree, i, None, &at))
                .collect::<Result<_>>()?;
            Ok(page(
                "shapes",
                entries,
                offset,
                limit,
                json!({"format": place.label}),
            ))
        }
    }
}
