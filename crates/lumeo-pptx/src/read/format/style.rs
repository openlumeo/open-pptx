//! Effective text and shape formatting: the value PowerPoint shows for a
//! property, and where it came from.
//!
//! A run property is looked up in the run's `a:rPr`, then in the list
//! styles that apply at the paragraph's level (`a:lvlNpPr/a:defRPr`, then
//! `a:defPPr`), in this order: the shape's own `a:lstStyle`, the layout
//! placeholder's and the master placeholder's `a:lstStyle` (placeholders
//! only), the shape's style font reference (`p:style/a:fontRef`, font and
//! color), the master's `p:txStyles` entry (`titleStyle`, `bodyStyle` or
//! `otherStyle`; `p:notesStyle` on notes pages), and the presentation's
//! `p:defaultTextStyle`. A paragraph property is looked up in the
//! paragraph's `a:pPr`, then in the same list styles. The `a:defRPr` inside a
//! paragraph's own `a:pPr` is not used for its runs (PowerPoint does not).
//!
//! Theme fonts (`+mn-lt`, `+mj-ea`, ...) are the theme's font scheme; an
//! empty theme typeface means the file does not determine the font.
//! Colors go through [`super::color::Palette`].
//!
//! A shape's fill and outline come from its `p:spPr`, then (placeholders) the
//! layout and master placeholders' `p:spPr`, then its style references
//! (`a:fillRef`, `a:lnRef`) into the theme's format scheme.

use super::color::{round2, Palette, Shown};
use crate::inherit::text_style_for;
use crate::names::{A, NS_NONE, P};
use crate::pres::Pres;
use crate::shapes;
use crate::text::{ItemKind, Para};
use crate::PptxEngine;
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::Result;
use serde_json::{json, Map, Value};
use std::sync::Arc;

/// A list style that applies to a shape's text.
struct List {
    doc: Arc<XmlDoc>,
    node: NodeId,
    label: String,
}

/// `p:style/a:fontRef` of the shape.
struct FontRef {
    idx: String,
    color: Option<NodeId>,
}

/// The theme's font scheme: (latin, east asian, complex script) of the
/// major and minor fonts; an empty typeface is None.
#[derive(Debug, Clone, Default)]
pub(crate) struct Fonts {
    major: [Option<String>; 3],
    minor: [Option<String>; 3],
}

impl Fonts {
    fn read(theme: &XmlDoc) -> Fonts {
        let mut f = Fonts::default();
        let Some(scheme) = theme
            .descendants(theme.root())
            .into_iter()
            .find(|&n| theme.is(n, A, "fontScheme"))
        else {
            return f;
        };
        for (key, slot) in [("majorFont", &mut f.major), ("minorFont", &mut f.minor)] {
            if let Some(n) = theme.child(scheme, A, key) {
                for (i, k) in ["latin", "ea", "cs"].iter().enumerate() {
                    slot[i] = theme
                        .child(n, A, k)
                        .and_then(|c| theme.attr(c, NS_NONE, "typeface"))
                        .filter(|t| !t.is_empty());
                }
            }
        }
        f
    }

    /// A typeface as written (`Aptos`, `+mn-lt`) -> the font it names, and
    /// a note when it is a theme font.
    pub fn resolve(&self, typeface: &str) -> (Option<String>, Option<String>) {
        let Some(token) = typeface.strip_prefix('+') else {
            return ((!typeface.is_empty()).then(|| typeface.to_string()), None);
        };
        let (set, which) = match token.get(..2) {
            Some("mj") => (&self.major, "major"),
            Some("mn") => (&self.minor, "minor"),
            _ => return (None, Some(format!("{typeface} is not a theme font"))),
        };
        let (i, script) = match token.get(3..) {
            Some("lt") => (0, "latin"),
            Some("ea") => (1, "east asian"),
            Some("cs") => (2, "complex script"),
            _ => return (None, Some(format!("{typeface} is not a theme font"))),
        };
        let font = set[i].clone();
        let note = match &font {
            Some(_) => format!("{typeface}: the theme's {which} {script} font"),
            None => format!("{typeface}: the theme names no {which} {script} font"),
        };
        (font, Some(note))
    }
}

/// Everything that decides how one shape's text and outline look.
pub(crate) struct ShapeStyle {
    lists: Vec<List>,
    /// Index in `lists` before which the font reference applies.
    fontref_at: usize,
    fontref: Option<FontRef>,
    /// The shape's own part.
    doc: Arc<XmlDoc>,
    pub palette: Palette,
    pub fonts: Fonts,
    theme: Option<Arc<XmlDoc>>,
    /// `a:bodyPr` of the shape, then of the layout and master placeholders.
    bodies: Vec<(Arc<XmlDoc>, NodeId, String)>,
    /// `p:spPr` of the shape, then of the layout and master placeholders.
    sp_prs: Vec<(Arc<XmlDoc>, NodeId, String)>,
    style: Option<NodeId>,
    /// The enclosing group's `p:grpSpPr`, for `a:grpFill`.
    group_sp_pr: Option<NodeId>,
}

/// The kind of part a shape is on.
fn root_kind(doc: &XmlDoc) -> String {
    doc.local(doc.root()).to_string()
}

fn first_of(doc: &XmlDoc, node: NodeId, names: &[&str]) -> Option<NodeId> {
    doc.elements(node)
        .find(|&c| doc.ns(c) == A && names.contains(&doc.local(c)))
}

fn level_name(lvl: u32) -> String {
    format!("lvl{}pPr", lvl.min(8) + 1)
}

impl PptxEngine {
    /// The label of a layout or master part for `from` notes.
    fn part_label(&self, pres: &Pres, part: &str) -> Result<String> {
        if let Some(m) = pres.masters.iter().find(|m| m.part == part) {
            return Ok(format!("master:{}", m.index));
        }
        if let Some(s) = pres.slides.iter().find(|s| s.part == part) {
            return Ok(s.address());
        }
        let d = self.doc(part)?;
        if d.local(d.root()) == "sldLayout" {
            return Ok(format!("layout:{}", self.layout_name(part)?));
        }
        Ok(part.to_string())
    }

    /// The style of the shape element `node` on `part`.
    pub(crate) fn shape_style(&self, pres: &Pres, part: &str, node: NodeId) -> Result<ShapeStyle> {
        let doc = self.doc(part)?;
        let kind = root_kind(&doc);
        let (layout, master) = match kind.as_str() {
            "sld" => {
                let l = self.layout_of(part)?;
                let m = match &l {
                    Some(l) => self.master_of(l)?,
                    None => None,
                };
                (l, m)
            }
            "sldLayout" => (None, self.master_of(part)?),
            "notes" => (None, self.related(part, "notesMaster")?.into_iter().next()),
            _ => (None, Some(part.to_string())),
        };
        let theme = match &master {
            Some(m) => self.theme_of(m)?,
            None => None,
        };
        let theme = match theme {
            Some(t) => Some(self.doc(&t)?),
            None => None,
        };
        let mut palette = Palette::default();
        if let Some(t) = &theme {
            palette.scheme = Palette::read_scheme(t);
        }
        if let Some(m) = &master {
            let md = self.doc(m)?;
            if let Some(cm) = md.child(md.root(), P, "clrMap") {
                palette.map = Palette::read_map(&md, cm);
                palette.map_from = format!("{}'s color map", self.part_label(pres, m)?);
            }
        }
        let over = |d: &XmlDoc| {
            d.child(d.root(), P, "clrMapOvr")
                .and_then(|o| d.child(o, A, "overrideClrMapping"))
        };
        if let Some(l) = &layout {
            let ld = self.doc(l)?;
            if let Some(o) = over(&ld) {
                palette.map = Palette::read_map(&ld, o);
                palette.map_from = format!("{}'s color map override", self.part_label(pres, l)?);
            }
        }
        if master.as_deref() != Some(part) {
            if let Some(o) = over(&doc) {
                palette.map = Palette::read_map(&doc, o);
                palette.map_from = "the slide's color map override".into();
                if kind == "sldLayout" {
                    palette.map_from = "the layout's color map override".into();
                }
            }
        }
        let fonts = theme.as_deref().map(Fonts::read).unwrap_or_default();

        let ph = shapes::placeholder(&doc, node);
        let mut lists = vec![];
        let mut bodies = vec![];
        let mut sp_prs = vec![];
        let tx = doc.child(node, P, "txBody");
        if let Some(l) = tx.and_then(|t| doc.child(t, A, "lstStyle")) {
            lists.push(List {
                doc: doc.clone(),
                node: l,
                label: "the shape's list style".into(),
            });
        }
        if let Some(b) = tx.and_then(|t| doc.child(t, A, "bodyPr")) {
            bodies.push((doc.clone(), b, "the shape".to_string()));
        }
        if let Some(s) = doc.child(node, P, "spPr") {
            sp_prs.push((doc.clone(), s, "the shape".to_string()));
        }
        if let Some(ph) = &ph {
            let chain = self.placeholder_chain(part, ph)?;
            for r in [chain.layout, chain.master].into_iter().flatten() {
                let d = self.doc(&r.part)?;
                let label = format!(
                    "{}/shape:{}",
                    self.part_label(pres, &r.part)?,
                    r.id.map_or("?".to_string(), |i| i.to_string())
                );
                let t = d.child(r.node, P, "txBody");
                if let Some(l) = t.and_then(|t| d.child(t, A, "lstStyle")) {
                    lists.push(List {
                        doc: d.clone(),
                        node: l,
                        label: format!("{label} list style"),
                    });
                }
                if let Some(b) = t.and_then(|t| d.child(t, A, "bodyPr")) {
                    bodies.push((d.clone(), b, label.clone()));
                }
                if let Some(s) = d.child(r.node, P, "spPr") {
                    sp_prs.push((d.clone(), s, label));
                }
            }
        }
        let style = doc.child(node, P, "style");
        let fontref = style
            .and_then(|s| doc.child(s, A, "fontRef"))
            .map(|f| FontRef {
                idx: doc.attr(f, NS_NONE, "idx").unwrap_or_default(),
                color: doc.elements(f).next(),
            });
        let fontref_at = lists.len();
        if let Some(m) = &master {
            let md = self.doc(m)?;
            let mlabel = self.part_label(pres, m)?;
            let root = md.root();
            let (holder, name) = if md.local(root) == "notesMaster" {
                (Some(root), "notesStyle")
            } else {
                (md.child(root, P, "txStyles"), text_style_for(ph.as_ref()))
            };
            if let Some(n) = holder.and_then(|h| md.child(h, P, name)) {
                lists.push(List {
                    doc: md.clone(),
                    node: n,
                    label: format!("{mlabel} {name}"),
                });
            }
        }
        let pd = self.doc(self.main_part())?;
        if let Some(d) = pd.child(pd.root(), P, "defaultTextStyle") {
            lists.push(List {
                doc: pd.clone(),
                node: d,
                label: "the presentation's defaultTextStyle".into(),
            });
        }
        let group_sp_pr = doc
            .parent(node)
            .filter(|&p| doc.is(p, P, "grpSp"))
            .and_then(|g| doc.child(g, P, "grpSpPr"));
        Ok(ShapeStyle {
            lists,
            fontref_at,
            fontref,
            doc,
            palette,
            fonts,
            theme,
            bodies,
            sp_prs,
            style,
            group_sp_pr,
        })
    }
}

/// What a run property is at the style's font reference (`idx`, color).
type RefFn<'a, T> = &'a dyn Fn(&XmlDoc, &str, Option<NodeId>) -> Option<T>;

/// No style font reference value.
fn no_ref<T>(_: &XmlDoc, _: &str, _: Option<NodeId>) -> Option<T> {
    None
}

/// A looked-up value and where it came from.
pub(crate) type Found<T> = Option<(T, String)>;

/// Effective run formatting.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct RunFmt {
    pub font: Option<String>,
    pub size: Option<f64>,
    pub color: Option<Shown>,
    pub bold: bool,
    pub italic: bool,
    pub underline: String,
    pub strike: String,
    pub baseline: f64,
    /// property -> where it came from.
    pub from: Vec<(&'static str, String)>,
}

impl RunFmt {
    /// What is shown, without the provenance (for comparing runs).
    pub fn key(&self) -> Value {
        json!([
            self.font,
            self.size,
            self.color.as_ref().map(|c| c.rgb.clone()),
            self.bold,
            self.italic,
            self.underline,
            self.strike,
            self.baseline
        ])
    }
    pub fn json(&self, with_from: bool) -> Map<String, Value> {
        let mut m = Map::new();
        m.insert("font".into(), json!(self.font));
        m.insert("size_pt".into(), json!(self.size));
        m.insert(
            "color_rgb".into(),
            json!(self.color.as_ref().and_then(|c| c.rgb.clone())),
        );
        if let Some(c) = &self.color {
            if c.rgb.is_none() || !c.via.is_empty() {
                m.insert("color".into(), c.json());
            }
        }
        if self.bold {
            m.insert("bold".into(), json!(true));
        }
        if self.italic {
            m.insert("italic".into(), json!(true));
        }
        if self.underline != "none" {
            m.insert("underline".into(), json!(self.underline));
        }
        if self.strike != "noStrike" {
            m.insert("strike".into(), json!(self.strike));
        }
        if self.baseline != 0.0 {
            m.insert("baseline_percent".into(), json!(self.baseline));
        }
        if with_from {
            let f: Map<String, Value> = self
                .from
                .iter()
                .map(|(k, v)| (k.to_string(), json!(v)))
                .collect();
            m.insert("from".into(), Value::Object(f));
        }
        m
    }
}

/// A paragraph's list marker as shown.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Bullet {
    /// none, character, numbered, picture.
    pub kind: &'static str,
    /// The character, or for a numbered list the label of its first number
    /// (startAt), with punctuation.
    pub marker: Option<String>,
    /// The number this paragraph shows (numbered lists).
    pub label: Option<String>,
    pub scheme: Option<String>,
    pub start_at: Option<i64>,
    pub font: Option<String>,
    pub size: Option<f64>,
    pub color: Option<Shown>,
    pub from: Vec<(&'static str, String)>,
}

impl Bullet {
    pub fn none(from: String) -> Bullet {
        Bullet {
            kind: "none",
            marker: None,
            label: None,
            scheme: None,
            start_at: None,
            font: None,
            size: None,
            color: None,
            from: vec![("kind", from)],
        }
    }
    pub fn json(&self, with_from: bool) -> Value {
        let mut m = Map::new();
        m.insert("kind".into(), json!(self.kind));
        m.insert("marker".into(), json!(self.marker));
        if self.kind == "numbered" {
            m.insert("scheme".into(), json!(self.scheme));
            m.insert("start_at".into(), json!(self.start_at));
            m.insert("label".into(), json!(self.label));
        }
        m.insert("font".into(), json!(self.font));
        m.insert("size_pt".into(), json!(self.size));
        m.insert(
            "color_rgb".into(),
            json!(self.color.as_ref().and_then(|c| c.rgb.clone())),
        );
        if with_from {
            let f: Map<String, Value> = self
                .from
                .iter()
                .map(|(k, v)| (k.to_string(), json!(v)))
                .collect();
            m.insert("from".into(), Value::Object(f));
        }
        Value::Object(m)
    }
}

/// Line or paragraph spacing: a percentage of the line or points.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(crate) enum Spacing {
    /// 1000ths of a percent (100000 = single).
    Percent(i64),
    /// 100ths of a point.
    Points(i64),
}

impl Spacing {
    pub fn json(self) -> Value {
        match self {
            Spacing::Percent(v) => json!({"percent": v as f64 / 1000.0}),
            Spacing::Points(v) => json!({"pt": v as f64 / 100.0}),
        }
    }
}

fn spacing(doc: &XmlDoc, holder: NodeId) -> Option<Spacing> {
    if let Some(p) = doc.child(holder, A, "spcPct") {
        let v = doc.attr(p, NS_NONE, "val")?;
        return Some(Spacing::Percent(parse_pct(&v)?));
    }
    let p = doc.child(holder, A, "spcPts")?;
    Some(Spacing::Points(doc.attr(p, NS_NONE, "val")?.parse().ok()?))
}

/// "115000" or "115%" -> 115000.
pub(crate) fn parse_pct(v: &str) -> Option<i64> {
    match v.strip_suffix('%') {
        Some(p) => p
            .trim()
            .parse::<f64>()
            .ok()
            .map(|f| (f * 1000.0).round() as i64),
        None => v.trim().parse().ok(),
    }
}

/// How a text body fits its shape.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Fit {
    /// none, shrink (shrink text on overflow), resize (resize shape to fit).
    pub mode: &'static str,
    /// 1000ths of a percent.
    pub font_scale: i64,
    pub line_reduction: i64,
    pub from: String,
}

impl Fit {
    pub fn json(&self) -> Value {
        let mut v = json!({"mode": self.mode, "from": self.from});
        if self.mode == "shrink" {
            v["font_scale_percent"] = json!(self.font_scale as f64 / 1000.0);
            v["line_spacing_reduction_percent"] = json!(self.line_reduction as f64 / 1000.0);
        }
        v
    }
}

impl ShapeStyle {
    /// A paragraph property: the paragraph's `a:pPr`, then the list styles.
    pub fn para_prop<T>(
        &self,
        pdoc: &XmlDoc,
        ppr: Option<NodeId>,
        lvl: u32,
        f: &dyn Fn(&XmlDoc, NodeId) -> Option<T>,
    ) -> Found<T> {
        if let Some(v) = ppr.and_then(|p| f(pdoc, p)) {
            return Some((v, "the paragraph".into()));
        }
        let name = level_name(lvl);
        for l in &self.lists {
            for n in [name.as_str(), "defPPr"] {
                if let Some(p) = l.doc.child(l.node, A, n) {
                    if let Some(v) = f(&l.doc, p) {
                        let at = if n == "defPPr" {
                            "defaults".to_string()
                        } else {
                            format!("level {}", lvl.min(8) + 1)
                        };
                        return Some((v, format!("{} ({at})", l.label)));
                    }
                }
            }
        }
        None
    }

    /// A run property: the run's `a:rPr`, then the list styles' `a:defRPr`
    /// (with the style font reference before the master's text styles).
    pub fn run_prop<T>(
        &self,
        pdoc: &XmlDoc,
        rpr: Option<NodeId>,
        lvl: u32,
        f: &dyn Fn(&XmlDoc, NodeId) -> Option<T>,
        fontref: RefFn<T>,
    ) -> Found<T> {
        if let Some(v) = rpr.and_then(|r| f(pdoc, r)) {
            return Some((v, "the run".into()));
        }
        let name = level_name(lvl);
        for (i, l) in self.lists.iter().enumerate() {
            if i == self.fontref_at {
                if let Some(v) = self.fontref_value(fontref) {
                    return Some(v);
                }
            }
            for n in [name.as_str(), "defPPr"] {
                let Some(d) = l
                    .doc
                    .child(l.node, A, n)
                    .and_then(|p| l.doc.child(p, A, "defRPr"))
                else {
                    continue;
                };
                if let Some(v) = f(&l.doc, d) {
                    let at = if n == "defPPr" {
                        "defaults".to_string()
                    } else {
                        format!("level {}", lvl.min(8) + 1)
                    };
                    return Some((v, format!("{} ({at})", l.label)));
                }
            }
        }
        if self.fontref_at >= self.lists.len() {
            return self.fontref_value(fontref);
        }
        None
    }

    fn fontref_value<T>(&self, f: RefFn<T>) -> Found<T> {
        let r = self.fontref.as_ref()?;
        f(&self.doc, &r.idx, r.color).map(|v| (v, "the shape style's font reference".into()))
    }

    /// The effective formatting of a run (`a:r`, `a:fld`, `a:br`) or of an
    /// `a:endParaRPr` (pass it as `rpr`).
    pub fn run_fmt(&self, pdoc: &XmlDoc, rpr: Option<NodeId>, lvl: u32) -> RunFmt {
        let mut from = vec![];
        let font = self.run_prop(
            pdoc,
            rpr,
            lvl,
            &|d, n| {
                d.child(n, A, "latin")
                    .and_then(|l| d.attr(l, NS_NONE, "typeface"))
            },
            &|_, idx, _| match idx {
                "major" => Some("+mj-lt".to_string()),
                "minor" => Some("+mn-lt".to_string()),
                _ => None,
            },
        );
        let font = match font {
            Some((t, at)) => {
                let (f, note) = self.fonts.resolve(&t);
                from.push(("font", note.map_or(at.clone(), |n| format!("{at}; {n}"))));
                f
            }
            None => {
                from.push(("font", "not set in the file".into()));
                None
            }
        };
        let size = self.run_prop(
            pdoc,
            rpr,
            lvl,
            &|d, n| {
                d.attr(n, NS_NONE, "sz")
                    .and_then(|v| v.parse::<f64>().ok())
                    .map(|v| v / 100.0)
            },
            &no_ref,
        );
        let size = match size {
            Some((v, at)) => {
                from.push(("size_pt", at));
                Some(v)
            }
            None => {
                from.push(("size_pt", "PowerPoint's default (18 pt)".into()));
                Some(18.0)
            }
        };
        let pal = &self.palette;
        let color = self.run_prop(
            pdoc,
            rpr,
            lvl,
            &|d, n| {
                let fill = first_of(
                    d,
                    n,
                    &["solidFill", "noFill", "gradFill", "pattFill", "blipFill"],
                )?;
                Some(fill_color(pal, d, fill, None))
            },
            &|d, _, c| c.map(|c| pal.resolve(d, c, None)),
        );
        let color = match color {
            Some((c, at)) => {
                from.push(("color_rgb", at));
                Some(c)
            }
            None => {
                from.push(("color_rgb", "not set in the file".into()));
                None
            }
        };
        let flag = |k: &'static str| {
            self.run_prop(pdoc, rpr, lvl, &|d, n| d.attr(n, NS_NONE, k), &no_ref)
                .map(|(v, _)| matches!(v.as_str(), "1" | "true"))
                .unwrap_or(false)
        };
        let text = |k: &'static str, default: &str| {
            self.run_prop(pdoc, rpr, lvl, &|d, n| d.attr(n, NS_NONE, k), &no_ref)
                .map(|(v, _)| v)
                .unwrap_or_else(|| default.to_string())
        };
        RunFmt {
            font,
            size,
            color,
            bold: flag("b"),
            italic: flag("i"),
            underline: text("u", "none"),
            strike: text("strike", "noStrike"),
            baseline: text("baseline", "0").parse::<f64>().unwrap_or(0.0) / 1000.0,
            from,
        }
    }

    /// The formatting of the text a paragraph's marker follows: its first
    /// run (or field), else its end-of-paragraph properties.
    pub fn first_text_fmt(&self, pdoc: &XmlDoc, para: &Para, lvl: u32) -> RunFmt {
        let first = para
            .items
            .iter()
            .find(|i| matches!(i.kind, ItemKind::Run | ItemKind::Field) && !i.text.is_empty())
            .map(|i| pdoc.child(i.node, A, "rPr"));
        let rpr = match first {
            Some(r) => r,
            None => pdoc.child(para.node, A, "endParaRPr"),
        };
        self.run_fmt(pdoc, rpr, lvl)
    }

    /// The paragraph's level (0-based).
    pub fn level(pdoc: &XmlDoc, p: NodeId) -> u32 {
        pdoc.child(p, A, "pPr")
            .and_then(|pp| pdoc.attr(pp, NS_NONE, "lvl"))
            .and_then(|v| v.parse().ok())
            .unwrap_or(0)
    }

    /// The list marker of a paragraph (without the rendered number, which
    /// depends on the paragraphs before it: see [`label_numbers`]).
    pub fn bullet(&self, pdoc: &XmlDoc, para: &Para) -> Bullet {
        let lvl = Self::level(pdoc, para.node);
        let ppr = pdoc.child(para.node, A, "pPr");
        let kind = self.para_prop(pdoc, ppr, lvl, &|d, n| {
            first_of(d, n, &["buNone", "buAutoNum", "buChar", "buBlip"]).map(|c| {
                (
                    d.local(c).to_string(),
                    d.attr(c, NS_NONE, "char"),
                    d.attr(c, NS_NONE, "type"),
                    d.attr(c, NS_NONE, "startAt"),
                )
            })
        });
        let Some(((kind, ch, scheme, start), kind_from)) = kind else {
            return Bullet::none("no list style sets a marker".into());
        };
        if kind == "buNone" {
            return Bullet::none(kind_from);
        }
        let text = self.first_text_fmt(pdoc, para, lvl);
        let mut from = vec![("kind", kind_from)];
        let (kind, marker, start_at) = match kind.as_str() {
            "buChar" => ("character", ch, None),
            "buAutoNum" => {
                let start = start.and_then(|s| s.parse::<i64>().ok()).unwrap_or(1);
                let label = scheme.as_deref().and_then(|s| number_label(s, start));
                ("numbered", label, Some(start))
            }
            _ => ("picture", None, None),
        };
        let font = self.para_prop(pdoc, ppr, lvl, &|d, n| {
            first_of(d, n, &["buFontTx", "buFont"]).map(|c| d.attr(c, NS_NONE, "typeface"))
        });
        let font = match font {
            Some((Some(t), at)) => {
                let (f, note) = self.fonts.resolve(&t);
                from.push(("font", note.map_or(at.clone(), |n| format!("{at}; {n}"))));
                f
            }
            Some((None, at)) => {
                from.push(("font", format!("follows the text ({at})")));
                text.font.clone()
            }
            None => {
                from.push((
                    "font",
                    "follows the text (no list style sets a marker font)".into(),
                ));
                text.font.clone()
            }
        };
        let size = self.para_prop(pdoc, ppr, lvl, &|d, n| {
            let c = first_of(d, n, &["buSzTx", "buSzPct", "buSzPts"])?;
            let v = d.attr(c, NS_NONE, "val");
            Some((d.local(c).to_string(), v))
        });
        let size = match size {
            Some(((k, v), at)) => match (k.as_str(), v) {
                ("buSzPts", Some(v)) => {
                    from.push(("size_pt", at));
                    v.parse::<f64>().ok().map(|p| p / 100.0)
                }
                ("buSzPct", Some(v)) => {
                    let pct = parse_pct(&v).unwrap_or(100000) as f64 / 100000.0;
                    from.push((
                        "size_pt",
                        format!("{}% of the text size ({at})", round2(pct * 100.0)),
                    ));
                    text.size.map(|s| round2(s * pct))
                }
                _ => {
                    from.push(("size_pt", format!("follows the text ({at})")));
                    text.size
                }
            },
            None => {
                from.push(("size_pt", "follows the text".into()));
                text.size
            }
        };
        let pal = &self.palette;
        let color = self.para_prop(pdoc, ppr, lvl, &|d, n| {
            let c = first_of(d, n, &["buClrTx", "buClr"])?;
            Some(if d.local(c) == "buClrTx" {
                None
            } else {
                d.elements(c).next().map(|x| pal.resolve(d, x, None))
            })
        });
        let color = match color {
            Some((Some(c), at)) => {
                from.push(("color_rgb", at));
                Some(c)
            }
            _ => {
                from.push(("color_rgb", "follows the text".into()));
                text.color.clone()
            }
        };
        Bullet {
            kind,
            marker,
            label: None,
            scheme: if kind == "numbered" { scheme } else { None },
            start_at,
            font,
            size,
            color,
            from,
        }
    }

    /// Line spacing, space before and after of a paragraph.
    pub fn spacing(&self, pdoc: &XmlDoc, p: NodeId, which: &str) -> Found<Spacing> {
        let lvl = Self::level(pdoc, p);
        let ppr = pdoc.child(p, A, "pPr");
        self.para_prop(pdoc, ppr, lvl, &|d, n| {
            d.child(n, A, which).and_then(|h| spacing(d, h))
        })
    }

    /// How the text fits the shape: the first `a:bodyPr` in the chain that
    /// says.
    pub fn fit(&self) -> Fit {
        for (d, b, label) in &self.bodies {
            let Some(c) = first_of(d, *b, &["noAutofit", "normAutofit", "spAutoFit"]) else {
                continue;
            };
            let num = |k: &str, default: i64| {
                d.attr(c, NS_NONE, k)
                    .and_then(|v| parse_pct(&v))
                    .unwrap_or(default)
            };
            return match d.local(c) {
                "normAutofit" => Fit {
                    mode: "shrink",
                    font_scale: num("fontScale", 100000),
                    line_reduction: num("lnSpcReduction", 0),
                    from: label.clone(),
                },
                "spAutoFit" => Fit {
                    mode: "resize",
                    font_scale: 100000,
                    line_reduction: 0,
                    from: label.clone(),
                },
                _ => Fit {
                    mode: "none",
                    font_scale: 100000,
                    line_reduction: 0,
                    from: label.clone(),
                },
            };
        }
        Fit {
            mode: "none",
            font_scale: 100000,
            line_reduction: 0,
            from: "not set in the file (PowerPoint does not autofit)".into(),
        }
    }

    /// The theme's format scheme list `name` (fillStyleLst, lnStyleLst,
    /// bgFillStyleLst) entry `i` (0-based).
    fn theme_style(&self, name: &str, i: usize) -> Option<(Arc<XmlDoc>, NodeId)> {
        let t = self.theme.as_ref()?;
        let lst = t
            .descendants(t.root())
            .into_iter()
            .find(|&n| t.is(n, A, name))?;
        let item = t.elements(lst).nth(i)?;
        Some((t.clone(), item))
    }

    /// The shape's fill as shown.
    pub fn fill(&self) -> Value {
        let names = [
            "noFill",
            "solidFill",
            "gradFill",
            "blipFill",
            "pattFill",
            "grpFill",
        ];
        for (d, sp, label) in &self.sp_prs {
            if let Some(f) = first_of(d, *sp, &names) {
                if d.local(f) == "grpFill" {
                    if let Some(g) = self.group_sp_pr {
                        if let Some(gf) = first_of(&self.doc, g, &names[..5]) {
                            let mut v = fill_json(&self.palette, &self.doc, gf, None);
                            v["from"] = json!(format!("the group's fill ({label} says grpFill)"));
                            return v;
                        }
                    }
                    return json!({"type": "none", "rgb": null, "from": format!("{label}: grpFill outside a filled group")});
                }
                let mut v = fill_json(&self.palette, d, f, None);
                v["from"] = json!(label);
                return v;
            }
        }
        if let Some(v) = self.style_ref("fillRef", |idx| {
            if idx >= 1001 {
                Some(("bgFillStyleLst", (idx - 1001) as usize))
            } else {
                Some(("fillStyleLst", (idx - 1) as usize))
            }
        }) {
            return v;
        }
        json!({"type": "none", "rgb": null, "from": "no fill is set"})
    }

    /// The shape's outline as shown.
    pub fn line(&self) -> Value {
        let names = ["noFill", "solidFill", "gradFill", "pattFill"];
        let mut width: Option<(f64, String)> = None;
        for (d, sp, label) in &self.sp_prs {
            let Some(ln) = d.child(*sp, A, "ln") else {
                continue;
            };
            if width.is_none() {
                if let Some(w) = d.attr(ln, NS_NONE, "w").and_then(|w| w.parse::<f64>().ok()) {
                    width = Some((round2(w / 12700.0), label.clone()));
                }
            }
            if let Some(f) = first_of(d, ln, &names) {
                let mut v = fill_json(&self.palette, d, f, None);
                v["from"] = json!(label);
                add_width(&mut v, width.or_else(|| self.style_width()));
                return v;
            }
        }
        if let Some(mut v) = self.style_ref("lnRef", |idx| Some(("lnStyleLst", (idx - 1) as usize)))
        {
            add_width(&mut v, width.or_else(|| self.style_width()));
            return v;
        }
        json!({"type": "none", "rgb": null, "from": "no outline is set"})
    }

    /// The outline width of the theme line style the shape's `a:lnRef`
    /// names.
    fn style_width(&self) -> Option<(f64, String)> {
        let idx = self.style_idx("lnRef").filter(|&i| i > 0)?;
        let (t, ln) = self.theme_style("lnStyleLst", (idx - 1) as usize)?;
        let w = t.attr(ln, NS_NONE, "w")?.parse::<f64>().ok()?;
        Some((round2(w / 12700.0), format!("the theme's line style {idx}")))
    }

    fn style_idx(&self, name: &str) -> Option<i64> {
        let r = self.doc.child(self.style?, A, name)?;
        self.doc.attr(r, NS_NONE, "idx")?.parse().ok()
    }

    /// A style reference (`a:fillRef`, `a:lnRef`) into the theme.
    fn style_ref(
        &self,
        name: &str,
        pick: impl Fn(i64) -> Option<(&'static str, usize)>,
    ) -> Option<Value> {
        let r = self.doc.child(self.style?, A, name)?;
        let idx: i64 = self.doc.attr(r, NS_NONE, "idx")?.parse().ok()?;
        let label = format!("the shape style's {name} (idx {idx})");
        if idx == 0 {
            return Some(json!({"type": "none", "rgb": null, "from": label}));
        }
        let ph = self
            .doc
            .elements(r)
            .next()
            .map(|c| self.palette.resolve(&self.doc, c, None));
        let (list, i) = pick(idx)?;
        let Some((t, item)) = self.theme_style(list, i) else {
            return Some(
                json!({"type": "unknown", "rgb": null, "from": label, "why": format!("the theme has no {list} entry {idx}")}),
            );
        };
        let fill = if list == "lnStyleLst" {
            first_of(&t, item, &["noFill", "solidFill", "gradFill", "pattFill"])
        } else {
            Some(item)
        };
        let Some(fill) = fill else {
            return Some(json!({"type": "none", "rgb": null, "from": label}));
        };
        let mut v = fill_json(&self.palette, &t, fill, ph.as_ref());
        v["from"] = json!(label);
        Some(v)
    }
}

fn add_width(v: &mut Value, width: Option<(f64, String)>) {
    if v["type"] != "none" {
        if let Some((w, from)) = width {
            v["width_pt"] = json!(w);
            v["width_from"] = json!(from);
        }
    }
}

/// The color a text fill element shows.
fn fill_color(pal: &Palette, d: &XmlDoc, fill: NodeId, ph: Option<&Shown>) -> Shown {
    match d.local(fill) {
        "solidFill" => match d.elements(fill).next() {
            Some(c) => pal.resolve(d, c, ph),
            None => Shown {
                rgb: None,
                via: String::new(),
                why: Some("an empty solid fill".into()),
                alpha: None,
                last: None,
            },
        },
        "noFill" => Shown {
            rgb: None,
            via: "no fill".into(),
            why: Some("the text has no fill (invisible unless outlined)".into()),
            alpha: None,
            last: None,
        },
        other => Shown {
            rgb: None,
            via: other.into(),
            why: Some(format!(
                "a {} has no single color",
                match other {
                    "gradFill" => "gradient",
                    "pattFill" => "pattern",
                    _ => "picture fill",
                }
            )),
            alpha: None,
            last: None,
        },
    }
}

/// The JSON of a shape fill element.
fn fill_json(pal: &Palette, d: &XmlDoc, fill: NodeId, ph: Option<&Shown>) -> Value {
    match d.local(fill) {
        "noFill" => json!({"type": "none", "rgb": null}),
        "solidFill" => {
            let c = fill_color(pal, d, fill, ph);
            let mut v = json!({"type": "solid", "rgb": c.rgb});
            if let (Some(m), Value::Object(cj)) = (v.as_object_mut(), c.json()) {
                for (k, x) in cj {
                    if k != "rgb" {
                        m.insert(k, x);
                    }
                }
            }
            v
        }
        "gradFill" => {
            let stops: Vec<Value> = d
                .child(fill, A, "gsLst")
                .map(|l| {
                    d.elements(l)
                        .filter(|&g| d.is(g, A, "gs"))
                        .map(|g| {
                            let c = d.elements(g).next().map(|c| pal.resolve(d, c, ph));
                            json!({
                                "position_percent": d.attr(g, NS_NONE, "pos").and_then(|p| parse_pct(&p)).map(|p| p as f64 / 1000.0),
                                "rgb": c.and_then(|c| c.rgb),
                            })
                        })
                        .collect()
                })
                .unwrap_or_default();
            json!({"type": "gradient", "rgb": null, "why": "a gradient has no single color", "stops": stops})
        }
        "pattFill" => {
            let side = |k: &str| {
                d.child(fill, A, k)
                    .and_then(|h| d.elements(h).next())
                    .map(|c| pal.resolve(d, c, ph))
                    .and_then(|c| c.rgb)
            };
            json!({"type": "pattern", "rgb": null, "why": "a pattern has no single color", "pattern": d.attr(fill, NS_NONE, "prst"), "foreground_rgb": side("fgClr"), "background_rgb": side("bgClr")})
        }
        "blipFill" => {
            json!({"type": "picture", "rgb": null, "why": "a picture fill has no single color"})
        }
        other => json!({"type": other, "rgb": null}),
    }
}

/// The label of number `n` in an `a:buAutoNum` scheme ("arabicPeriod" ->
/// "3."), for the schemes with Latin digits or letters.
pub(crate) fn number_label(scheme: &str, n: i64) -> Option<String> {
    let (body, punct) = if let Some(b) = scheme.strip_suffix("ParenBoth") {
        (b, "()")
    } else if let Some(b) = scheme.strip_suffix("ParenR") {
        (b, ")")
    } else if let Some(b) = scheme.strip_suffix("Period") {
        (b, ".")
    } else {
        (scheme.strip_suffix("Plain")?, "")
    };
    let digits = match body {
        "arabic" => n.to_string(),
        "alphaLc" => alpha(n)?.to_lowercase(),
        "alphaUc" => alpha(n)?,
        "romanLc" => roman(n)?.to_lowercase(),
        "romanUc" => roman(n)?,
        _ => return None,
    };
    Some(match punct {
        "()" => format!("({digits})"),
        p => format!("{digits}{p}"),
    })
}

fn alpha(n: i64) -> Option<String> {
    if n < 1 {
        return None;
    }
    // PowerPoint: a..z, then aa..zz, aaa..
    let letter = (b'A' + ((n - 1) % 26) as u8) as char;
    let reps = ((n - 1) / 26 + 1) as usize;
    Some(std::iter::repeat_n(letter, reps).collect())
}

fn roman(mut n: i64) -> Option<String> {
    if !(1..=3999).contains(&n) {
        return None;
    }
    let table = [
        (1000, "M"),
        (900, "CM"),
        (500, "D"),
        (400, "CD"),
        (100, "C"),
        (90, "XC"),
        (50, "L"),
        (40, "XL"),
        (10, "X"),
        (9, "IX"),
        (5, "V"),
        (4, "IV"),
        (1, "I"),
    ];
    let mut s = String::new();
    for (v, r) in table {
        while n >= v {
            s.push_str(r);
            n -= v;
        }
    }
    Some(s)
}

/// Fill in the number each numbered paragraph shows. `items` are (level,
/// has text, bullet) in paragraph order. A paragraph continues the numbering
/// of the nearest paragraph before it at the same level with the same scheme
/// and start; deeper paragraphs in between and empty paragraphs do not
/// interrupt it; a shallower paragraph or one at the same level with another
/// marker does.
pub(crate) fn label_numbers(items: &mut [(u32, bool, Bullet)]) {
    for i in 0..items.len() {
        if items[i].2.kind != "numbered" {
            continue;
        }
        let (lvl, scheme, start) = (items[i].0, items[i].2.scheme.clone(), items[i].2.start_at);
        let mut count = 0i64;
        for j in (0..i).rev() {
            let (l, has_text, b) = (&items[j].0, items[j].1, &items[j].2);
            if !has_text || *l > lvl {
                continue;
            }
            if *l < lvl {
                break;
            }
            if b.kind == "numbered" && b.scheme == scheme && b.start_at == start {
                count += 1;
            } else {
                break;
            }
        }
        let n = start.unwrap_or(1) + count;
        items[i].2.label = scheme.as_deref().and_then(|s| number_label(s, n));
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn labels() {
        assert_eq!(number_label("arabicPeriod", 3).as_deref(), Some("3."));
        assert_eq!(number_label("alphaLcParenR", 2).as_deref(), Some("b)"));
        assert_eq!(number_label("romanUcPeriod", 14).as_deref(), Some("XIV."));
        assert_eq!(number_label("arabicParenBoth", 1).as_deref(), Some("(1)"));
        assert_eq!(number_label("alphaUcPeriod", 27).as_deref(), Some("AA."));
        assert_eq!(number_label("circleNumDbPlain", 1), None);
    }

    #[test]
    fn theme_font_tokens() {
        let f = Fonts {
            major: [Some("Display".into()), None, None],
            minor: [Some("Body".into()), None, None],
        };
        assert_eq!(f.resolve("+mn-lt").0.as_deref(), Some("Body"));
        assert_eq!(f.resolve("+mj-lt").0.as_deref(), Some("Display"));
        assert_eq!(f.resolve("+mj-cs").0, None);
        assert_eq!(f.resolve("Verdana").0.as_deref(), Some("Verdana"));
    }
}
