//! Charts (agent D): the chart model `set_chart_data` and the reads share,
//! the read of a chart address (`s3/shape:8`: its series, categories and
//! values with where each comes from), the `chart_data` listing, and the
//! `pptx.chart_caches` check (a chart's cached values agree with the
//! embedded workbook cells its references name).
//!
//! A series (`c:ser`) holds its name (`c:tx`), categories (`c:cat`) and
//! values (`c:val`) either as references into the chart's embedded workbook
//! with a cache of the values last plotted (`c:strRef`/`c:numRef` with
//! `c:f` and `c:strCache`/`c:numCache`), or as literals in the chart itself
//! (`c:v`, `c:strLit`/`c:numLit`). PowerPoint draws the cache; "Edit Data"
//! opens the workbook and re-reads the referenced cells.

use super::{CheckSpec, ReadCtx, ReadTarget};
use crate::address::{Place, ShapeTarget};
use crate::names::{C, NS_NONE, R};
use crate::shapes::Kind;
use crate::{unsupported, PptxEngine};
use lumeo_core::rels::relationships;
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{Package, Result};
use serde_json::{json, Map, Value};
use std::collections::BTreeMap;

pub(crate) const TARGETS: &[ReadTarget] = &[ReadTarget {
    name: "chart_data",
    about: "every chart's series: name, categories and values, and whether each is linked to the embedded workbook or stored in the chart",
    list: chart_data,
    summary: None,
}];

pub(crate) const CHECKS: &[CheckSpec] = &[CheckSpec {
    name: "pptx.chart_caches",
    ok: "every chart's cached values agree with the embedded workbook cells they refer to",
    failed: "chart values that disagree with their embedded workbook (PowerPoint shows the cached values until someone opens Edit Data, then the workbook's)",
    warn_only: true,
    run: check_chart_caches,
}];

// ------------------------------------------------------------ chart model

/// Chart groups whose series are categories + values (`c:cat`, `c:val`):
/// the kinds `set_chart_data` writes.
pub(crate) const CATEGORY_KINDS: &[&str] = &[
    "barChart",
    "bar3DChart",
    "lineChart",
    "line3DChart",
    "areaChart",
    "area3DChart",
    "pieChart",
    "pie3DChart",
    "doughnutChart",
    "ofPieChart",
    "radarChart",
];

/// `c:chartSpace/c:chart/c:plotArea`.
pub(crate) fn plot_area(doc: &XmlDoc) -> Option<NodeId> {
    let chart = doc.child(doc.root(), C, "chart")?;
    doc.child(chart, C, "plotArea")
}

/// The chart groups of the plot area (`c:barChart`, `c:lineChart`, ...).
pub(crate) fn groups(doc: &XmlDoc) -> Vec<NodeId> {
    let Some(plot) = plot_area(doc) else {
        return vec![];
    };
    doc.elements(plot)
        .filter(|&n| doc.ns(n) == C && doc.local(n).ends_with("Chart"))
        .collect()
}

/// One `c:ser`.
#[derive(Debug, Clone)]
pub(crate) struct Ser {
    pub node: NodeId,
    pub group: NodeId,
    pub kind: String,
    pub idx: u32,
    pub order: u32,
}

fn val_u32(doc: &XmlDoc, parent: NodeId, local: &str) -> Option<u32> {
    doc.child(parent, C, local)
        .and_then(|n| doc.attr(n, NS_NONE, "val"))
        .and_then(|v| v.trim().parse().ok())
}

/// Every series in plot order (`c:order`, then document order).
pub(crate) fn series(doc: &XmlDoc) -> Vec<Ser> {
    let mut out = vec![];
    for g in groups(doc) {
        for s in doc.elements(g).filter(|&n| doc.is(n, C, "ser")) {
            let idx = val_u32(doc, s, "idx").unwrap_or(out.len() as u32);
            out.push(Ser {
                node: s,
                group: g,
                kind: doc.local(g).to_string(),
                idx,
                order: val_u32(doc, s, "order").unwrap_or(idx),
            });
        }
    }
    out.sort_by_key(|s| s.order);
    out
}

/// How a series stores one of its parts.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Form {
    /// `c:strRef` / `c:numRef`: a workbook reference with a cache.
    Ref,
    /// `c:strLit` / `c:numLit`, or a `c:v` name: values in the chart only.
    Lit,
    /// `c:multiLvlStrRef`: categories in several levels.
    MultiLevel,
    /// Not there.
    Missing,
}

/// The name, categories or values of a series as stored.
#[derive(Debug, Clone)]
pub(crate) struct Source {
    pub form: Form,
    /// `c:f` of a reference.
    pub f: Option<String>,
    /// Points by index, `ptCount` long (None: no point stored there).
    pub points: Vec<Option<String>>,
    pub format_code: Option<String>,
    /// The cache element of a reference (`c:strCache`/`c:numCache`).
    pub cache: Option<NodeId>,
}

impl Source {
    fn missing() -> Source {
        Source {
            form: Form::Missing,
            f: None,
            points: vec![],
            format_code: None,
            cache: None,
        }
    }
    /// The stored points as text ("" for a missing point).
    pub fn texts(&self) -> Vec<String> {
        self.points
            .iter()
            .map(|p| p.clone().unwrap_or_default())
            .collect()
    }
}

fn points_of(doc: &XmlDoc, holder: NodeId) -> Vec<Option<String>> {
    let count = val_u32(doc, holder, "ptCount");
    let mut by_idx: BTreeMap<usize, String> = BTreeMap::new();
    for pt in doc.elements(holder).filter(|&n| doc.is(n, C, "pt")) {
        let Some(i) = doc
            .attr(pt, NS_NONE, "idx")
            .and_then(|v| v.trim().parse::<usize>().ok())
        else {
            continue;
        };
        let v = doc
            .child(pt, C, "v")
            .map(|v| doc.own_text(v))
            .unwrap_or_default();
        by_idx.insert(i, v);
    }
    let n = count
        .map(|c| c as usize)
        .unwrap_or_else(|| by_idx.keys().next_back().map_or(0, |k| k + 1));
    (0..n).map(|i| by_idx.get(&i).cloned()).collect()
}

fn format_code_of(doc: &XmlDoc, holder: NodeId) -> Option<String> {
    doc.child(holder, C, "formatCode").map(|n| doc.own_text(n))
}

/// The source in role `role` (`tx`, `cat`, `val`) of series `ser`.
pub(crate) fn source(doc: &XmlDoc, ser: NodeId, role: &str) -> Source {
    let Some(holder) = doc.child(ser, C, role) else {
        return Source::missing();
    };
    if let Some(v) = doc.child(holder, C, "v") {
        return Source {
            form: Form::Lit,
            f: None,
            points: vec![Some(doc.own_text(v))],
            format_code: None,
            cache: None,
        };
    }
    for (local, form, num) in [
        ("strRef", Form::Ref, false),
        ("numRef", Form::Ref, true),
        ("strLit", Form::Lit, false),
        ("numLit", Form::Lit, true),
        ("multiLvlStrRef", Form::MultiLevel, false),
    ] {
        let Some(n) = doc.child(holder, C, local) else {
            continue;
        };
        let mut s = Source {
            form,
            f: doc.child(n, C, "f").map(|f| doc.own_text(f)),
            points: vec![],
            format_code: None,
            cache: None,
        };
        match form {
            Form::Ref => {
                let cache = doc
                    .child(n, C, if num { "numCache" } else { "strCache" })
                    .or_else(|| doc.child(n, C, "multiLvlStrCache"));
                if let Some(c) = cache {
                    s.points = points_of(doc, c);
                    s.format_code = format_code_of(doc, c);
                }
                s.cache = cache;
            }
            Form::Lit => {
                s.points = points_of(doc, n);
                s.format_code = format_code_of(doc, n);
            }
            Form::MultiLevel => {
                if let Some(c) = doc.child(n, C, "multiLvlStrCache") {
                    // the innermost level carries one label per point
                    if let Some(l) = doc.elements(c).find(|&x| doc.is(x, C, "lvl")) {
                        s.points = points_of(doc, l);
                    }
                }
            }
            Form::Missing => {}
        }
        return s;
    }
    Source::missing()
}

/// The JSON of one source for reads: the values, and where they come from.
fn source_json(s: &Source, numbers: bool) -> Value {
    let vals: Vec<Value> = s
        .points
        .iter()
        .map(|p| match p {
            None => Value::Null,
            Some(t) if numbers => number_json(t),
            Some(t) => json!(t),
        })
        .collect();
    vals.into()
}

fn from_json(s: &Source) -> Value {
    match (s.form, &s.f) {
        (Form::Ref | Form::MultiLevel, Some(f)) => json!(f),
        (Form::Lit, _) => json!("stored in the chart"),
        (Form::Missing, _) => Value::Null,
        _ => json!("cache only"),
    }
}

/// The chart part of a chart graphic frame (and the relationship id and the
/// `c:chart` element pointing at it).
pub(crate) fn chart_ref(
    engine: &PptxEngine,
    part: &str,
    doc: &XmlDoc,
    frame: NodeId,
) -> Result<Option<(String, NodeId, String)>> {
    let Some(el) = doc
        .descendants(frame)
        .into_iter()
        .find(|&n| doc.is(n, C, "chart") && doc.attr(n, R, "id").is_some())
    else {
        return Ok(None);
    };
    let rid = doc.attr(el, R, "id").unwrap_or_default();
    let Some(rel) = engine.rel(part, &rid)? else {
        return Ok(None);
    };
    Ok(rel
        .target_part
        .filter(|_| !rel.external)
        .and_then(|t| engine.package_ref().resolve(&t).map(str::to_string))
        .map(|t| (t, el, rid)))
}

/// The workbook relationship of a chart part.
#[derive(Debug, Clone)]
pub(crate) enum Workbook {
    None,
    /// An embedded package part (normally `.xlsx`).
    Embedded {
        rid: String,
        part: String,
    },
    /// A workbook outside the deck (a linked chart).
    Linked {
        target: String,
    },
}

pub(crate) fn workbook_of(engine: &PptxEngine, chart_part: &str) -> Result<Workbook> {
    for r in engine.rels(chart_part)? {
        if !matches!(r.short_type(), "package" | "oleObject") {
            continue;
        }
        if r.external {
            return Ok(Workbook::Linked { target: r.target });
        }
        if let Some(p) = r
            .target_part
            .as_deref()
            .and_then(|t| engine.package_ref().resolve(t))
        {
            return Ok(Workbook::Embedded {
                rid: r.id.clone(),
                part: p.to_string(),
            });
        }
    }
    Ok(Workbook::None)
}

/// The chart graphic frames (part, shape address) that show a chart part.
pub(crate) fn frames_showing(engine: &PptxEngine, chart_part: &str) -> Result<Vec<String>> {
    let mut out = vec![];
    for (src, rel) in engine.incoming(chart_part)? {
        if rel.short_type() != "chart" {
            continue;
        }
        let Ok(doc) = engine.doc(&src) else { continue };
        let n = doc
            .descendants(doc.root())
            .into_iter()
            .filter(|&e| doc.is(e, C, "chart") && doc.attr(e, R, "id").as_deref() == Some(&rel.id))
            .count();
        for _ in 0..n {
            out.push(src.clone());
        }
    }
    Ok(out)
}

// ------------------------------------------------------------ references

/// A rectangle of cells, 1-based, inclusive.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct Rect {
    pub r1: u32,
    pub c1: u32,
    pub r2: u32,
    pub c2: u32,
}

impl Rect {
    pub fn cell(r: u32, c: u32) -> Rect {
        Rect {
            r1: r,
            c1: c,
            r2: r,
            c2: c,
        }
    }
    pub fn cells(&self) -> Vec<(u32, u32)> {
        let mut v = vec![];
        for r in self.r1..=self.r2 {
            for c in self.c1..=self.c2 {
                v.push((r, c));
            }
        }
        v
    }
    pub fn len(&self) -> usize {
        ((self.r2 - self.r1 + 1) * (self.c2 - self.c1 + 1)) as usize
    }
    pub fn a1(&self) -> String {
        if self.r1 == self.r2 && self.c1 == self.c2 {
            cell_name(self.r1, self.c1)
        } else {
            format!(
                "{}:{}",
                cell_name(self.r1, self.c1),
                cell_name(self.r2, self.c2)
            )
        }
    }
    /// `$A$2:$A$5` (or `$B$1` for one cell).
    pub fn absolute(&self) -> String {
        let one = |r: u32, c: u32| format!("${}${r}", col_letters(c));
        if self.r1 == self.r2 && self.c1 == self.c2 {
            one(self.r1, self.c1)
        } else {
            format!("{}:{}", one(self.r1, self.c1), one(self.r2, self.c2))
        }
    }
    pub fn parse(s: &str) -> Option<Rect> {
        let (a, b) = match s.split_once(':') {
            Some((a, b)) => (a, b),
            None => (s, s),
        };
        let (r1, c1) = parse_cell(a)?;
        let (r2, c2) = parse_cell(b)?;
        Some(Rect {
            r1: r1.min(r2),
            c1: c1.min(c2),
            r2: r1.max(r2),
            c2: c1.max(c2),
        })
    }
}

pub(crate) fn col_letters(mut c: u32) -> String {
    let mut s = vec![];
    while c > 0 {
        let rem = (c - 1) % 26;
        s.push(b'A' + rem as u8);
        c = (c - 1) / 26;
    }
    s.reverse();
    String::from_utf8(s).unwrap_or_default()
}

pub(crate) fn cell_name(r: u32, c: u32) -> String {
    format!("{}{r}", col_letters(c))
}

/// `B4` or `$B$4` -> (row 4, column 2).
pub(crate) fn parse_cell(s: &str) -> Option<(u32, u32)> {
    let s = s.trim().replace('$', "");
    let split = s.find(|c: char| c.is_ascii_digit())?;
    let (letters, digits) = s.split_at(split);
    if letters.is_empty() || letters.len() > 3 || !letters.chars().all(|c| c.is_ascii_alphabetic())
    {
        return None;
    }
    let mut col = 0u32;
    for ch in letters.chars() {
        col = col * 26 + (ch.to_ascii_uppercase() as u32 - 'A' as u32 + 1);
    }
    let row: u32 = digits.parse().ok()?;
    if row == 0 || col == 0 {
        return None;
    }
    Some((row, col))
}

/// `Sheet1!$A$2:$A$5` or `'My data'!$B$1` -> (sheet name, cells).
pub(crate) fn parse_ref(f: &str) -> Option<(String, Rect)> {
    let f = f.trim().trim_start_matches('=');
    let f = f
        .strip_prefix('(')
        .and_then(|x| x.strip_suffix(')'))
        .unwrap_or(f);
    let bang = f.rfind('!')?;
    let (sheet, cells) = (&f[..bang], &f[bang + 1..]);
    let sheet = match sheet.strip_prefix('\'').and_then(|s| s.strip_suffix('\'')) {
        Some(q) => q.replace("''", "'"),
        None => {
            if sheet.contains(['\'', ',', ' ']) {
                return None;
            }
            sheet.to_string()
        }
    };
    if sheet.is_empty() || sheet.starts_with('[') {
        return None;
    }
    Some((sheet, Rect::parse(cells)?))
}

/// A sheet name as a reference writes it (quoted when it needs to be).
pub(crate) fn quote_sheet(name: &str) -> String {
    let plain = name
        .chars()
        .all(|c| c.is_alphanumeric() || c == '_' || c == '.')
        && !name.chars().next().is_some_and(|c| c.is_ascii_digit())
        && parse_cell(name).is_none();
    if plain {
        name.to_string()
    } else {
        format!("'{}'", name.replace('\'', "''"))
    }
}

// ------------------------------------------------------------ workbooks

/// SpreadsheetML main namespace class (for embedded workbook parts).
pub(crate) const X: u8 = 200;

pub(crate) fn classify(uri: &str) -> u8 {
    match uri {
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        | "http://purl.oclc.org/ooxml/spreadsheetml/main" => X,
        _ => crate::names::classify(uri),
    }
}

/// An embedded workbook, opened.
pub(crate) struct Book {
    pub pkg: Package,
    /// (sheet name, worksheet part), in workbook order.
    pub sheets: Vec<(String, String)>,
    pub shared_strings: Option<String>,
}

pub(crate) fn parse_part(pkg: &Package, part: &str) -> Result<XmlDoc> {
    let text = pkg.part_str(part)?;
    XmlDoc::parse(&text, classify).map_err(|e| {
        unsupported(format!(
            "the embedded workbook's {part} is not readable XML: {e}"
        ))
    })
}

pub(crate) fn open_book(bytes: Vec<u8>) -> Result<Book> {
    let pkg = Package::open_bytes(bytes)?;
    let workbook = relationships(&pkg, "")?
        .into_iter()
        .find(|r| r.short_type() == "officeDocument")
        .and_then(|r| r.target_part)
        .ok_or_else(|| unsupported("the embedded workbook has no main workbook part"))?;
    let doc = parse_part(&pkg, &workbook)?;
    let rels = relationships(&pkg, &workbook)?;
    let mut sheets = vec![];
    if let Some(list) = doc.child(doc.root(), X, "sheets") {
        for s in doc.elements(list).filter(|&n| doc.is(n, X, "sheet")) {
            let name = doc.attr(s, NS_NONE, "name").unwrap_or_default();
            let Some(rid) = doc.attr(s, R, "id") else {
                continue;
            };
            if let Some(t) = rels
                .iter()
                .find(|r| r.id == rid && r.short_type() == "worksheet")
                .and_then(|r| r.target_part.clone())
            {
                sheets.push((name, t));
            }
        }
    }
    let shared_strings = rels
        .iter()
        .find(|r| r.short_type() == "sharedStrings" && !r.external)
        .and_then(|r| r.target_part.clone())
        .filter(|p| pkg.has_part(p));
    Ok(Book {
        pkg,
        sheets,
        shared_strings,
    })
}

impl Book {
    pub fn sheet_part(&self, name: &str) -> Option<&str> {
        self.sheets
            .iter()
            .find(|(n, _)| n.eq_ignore_ascii_case(name))
            .map(|(_, p)| p.as_str())
    }
    pub fn shared(&self) -> Result<Vec<String>> {
        let Some(p) = &self.shared_strings else {
            return Ok(vec![]);
        };
        let doc = parse_part(&self.pkg, p)?;
        Ok(doc
            .elements(doc.root())
            .filter(|&n| doc.is(n, X, "si"))
            .map(|si| si_text(&doc, si))
            .collect())
    }
    /// Every cell value of a sheet as text (numbers as written, shared
    /// strings resolved, booleans TRUE/FALSE).
    pub fn values(&self, sheet_part: &str) -> Result<BTreeMap<(u32, u32), String>> {
        let shared = self.shared()?;
        let doc = parse_part(&self.pkg, sheet_part)?;
        let mut out = BTreeMap::new();
        let Some(data) = doc.child(doc.root(), X, "sheetData") else {
            return Ok(out);
        };
        for row in doc.elements(data).filter(|&n| doc.is(n, X, "row")) {
            for c in doc.elements(row).filter(|&n| doc.is(n, X, "c")) {
                let Some(at) = doc.attr(c, NS_NONE, "r").and_then(|r| parse_cell(&r)) else {
                    continue;
                };
                out.insert(at, cell_text(&doc, c, &shared));
            }
        }
        Ok(out)
    }
}

/// The text of a shared string item (rich runs joined).
pub(crate) fn si_text(doc: &XmlDoc, si: NodeId) -> String {
    doc.descendants(si)
        .into_iter()
        .filter(|&n| doc.is(n, X, "t") && !doc.ancestors(n).iter().any(|&a| doc.is(a, X, "rPh")))
        .map(|t| doc.own_text(t))
        .collect()
}

pub(crate) fn cell_text(doc: &XmlDoc, c: NodeId, shared: &[String]) -> String {
    let t = doc.attr(c, NS_NONE, "t").unwrap_or_default();
    if t == "inlineStr" {
        return doc
            .child(c, X, "is")
            .map_or(String::new(), |is| si_text(doc, is));
    }
    let v = doc
        .child(c, X, "v")
        .map(|v| doc.own_text(v))
        .unwrap_or_default();
    match t.as_str() {
        "s" => v
            .trim()
            .parse::<usize>()
            .ok()
            .and_then(|i| shared.get(i).cloned())
            .unwrap_or_default(),
        "b" => if v.trim() == "1" { "TRUE" } else { "FALSE" }.to_string(),
        _ => v,
    }
}

/// Two cell texts are the same value (numbers compared as numbers).
pub(crate) fn same_value(a: &str, b: &str) -> bool {
    match (a.trim().parse::<f64>(), b.trim().parse::<f64>()) {
        (Ok(x), Ok(y)) => x == y || (x - y).abs() <= 1e-12 * x.abs().max(y.abs()),
        _ => a == b,
    }
}

/// A stored number as JSON (whole numbers without a fraction); text that
/// is not a number stays text.
pub(crate) fn number_json(t: &str) -> Value {
    match t.trim().parse::<f64>() {
        Ok(x) if x.is_finite() && x.fract() == 0.0 && x.abs() < 9.0e15 => json!(x as i64),
        Ok(x) => serde_json::Number::from_f64(x).map_or_else(|| json!(t), Value::Number),
        Err(_) => json!(t),
    }
}

/// A number the way a chart cache and a worksheet store it.
pub(crate) fn number_text(v: f64) -> String {
    if v == 0.0 {
        return "0".into();
    }
    format!("{v}")
}

// ------------------------------------------------------------ reads

/// The chart part of a shape target, refusing anything that is not a chart.
fn series_entries(doc: &XmlDoc) -> Vec<Value> {
    series(doc)
        .iter()
        .enumerate()
        .map(|(i, s)| {
            let tx = source(doc, s.node, "tx");
            let cat = source(doc, s.node, "cat");
            let val = source(doc, s.node, "val");
            let mut m = Map::new();
            m.insert("series".into(), json!(i + 1));
            m.insert(
                "name".into(),
                tx.points
                    .first()
                    .cloned()
                    .flatten()
                    .map_or(Value::Null, Value::from),
            );
            if s.kind != "barChart" || groups(doc).len() > 1 {
                m.insert("chart_type".into(), json!(s.kind));
            }
            m.insert("categories".into(), source_json(&cat, false));
            m.insert("values".into(), source_json(&val, true));
            let mut from = Map::new();
            from.insert("name".into(), from_json(&tx));
            from.insert("categories".into(), from_json(&cat));
            from.insert("values".into(), from_json(&val));
            m.insert("from".into(), Value::Object(from));
            Value::Object(m)
        })
        .collect()
}

/// What a read of a chart's address adds to the shape's entry.
pub(crate) fn chart_details(engine: &PptxEngine, t: &ShapeTarget, head: &mut Value) -> Result<()> {
    let doc = engine.doc(&t.place.part)?;
    let Some((cp, _, _)) = chart_ref(engine, &t.place.part, &doc, t.shape().node)? else {
        return Ok(());
    };
    describe_chart(engine, &cp, head)
}

fn describe_chart(engine: &PptxEngine, cp: &str, v: &mut Value) -> Result<()> {
    v["chart_part"] = json!(cp);
    let shown = frames_showing(engine, cp)?;
    if shown.len() > 1 {
        v["shared_by"] = json!(shown);
    }
    v["workbook"] = match workbook_of(engine, cp)? {
        Workbook::None => Value::Null,
        Workbook::Embedded { part, .. } => {
            let users: Vec<String> = engine
                .incoming(&part)?
                .into_iter()
                .map(|(s, _)| s)
                .filter(|s| s != cp)
                .collect();
            if users.is_empty() {
                json!(part)
            } else {
                json!({"part": part, "also_used_by": users})
            }
        }
        Workbook::Linked { target } => json!({"linked": target}),
    };
    let Ok(cd) = engine.doc(cp) else {
        return Ok(());
    };
    let kinds: Vec<String> = groups(&cd)
        .iter()
        .map(|&g| cd.local(g).to_string())
        .collect();
    v["type"] = json!(kinds.join("+"));
    v["series"] = json!(series_entries(&cd));
    v["edit"] = json!("set_chart_data replaces the categories and series (names and values); the chart keeps its type and formatting");
    Ok(())
}

fn chart_data(ctx: &ReadCtx) -> Result<Vec<Value>> {
    let e = ctx.engine;
    let mut out = vec![];
    for s in &ctx.pres.slides {
        let place = Place {
            part: s.part.clone(),
            label: s.address(),
            slide: Some(s.clone()),
            notes: false,
        };
        let doc = e.doc(&place.part)?;
        let Some(tree) = crate::shapes::tree(&doc) else {
            continue;
        };
        for sh in tree.shapes.iter().filter(|x| x.kind == Kind::Chart) {
            let mut v = json!({"chart": format!("{}/{}", place.label, sh.key()), "name": sh.name});
            if let Some((cp, _, _)) = chart_ref(e, &place.part, &doc, sh.node)? {
                describe_chart(e, &cp, &mut v)?;
                if let Some(m) = v.as_object_mut() {
                    m.remove("edit");
                }
            }
            out.push(v);
        }
    }
    Ok(out)
}

/// Every chart part of the package (by content, not by name).
fn chart_parts(engine: &PptxEngine) -> Vec<String> {
    engine
        .package_ref()
        .part_names()
        .into_iter()
        .filter(|n| {
            let l = n.to_ascii_lowercase();
            l.ends_with(".xml") && !l.contains("/_rels/") && l.contains("chart")
        })
        .filter(|n| engine.doc(n).is_ok_and(|d| d.is(d.root(), C, "chartSpace")))
        .collect()
}

/// Problems of one chart part's caches against its embedded workbook.
pub(crate) fn cache_problems(engine: &PptxEngine, cp: &str) -> Vec<String> {
    let Ok(Workbook::Embedded { part, .. }) = workbook_of(engine, cp) else {
        return vec![];
    };
    let lower = part.to_ascii_lowercase();
    if !(lower.ends_with(".xlsx") || lower.ends_with(".xlsm")) {
        return vec![];
    }
    let Ok(bytes) = engine.package_ref().part(&part) else {
        return vec![];
    };
    let Ok(book) = open_book(bytes.as_ref().clone()) else {
        return vec![format!("{cp}: its workbook {part} cannot be opened")];
    };
    let Ok(doc) = engine.doc(cp) else {
        return vec![];
    };
    let mut values: BTreeMap<String, BTreeMap<(u32, u32), String>> = BTreeMap::new();
    let mut out = vec![];
    for (i, s) in series(&doc).iter().enumerate() {
        for (role, what) in [("tx", "name"), ("cat", "categories"), ("val", "values")] {
            let src = source(&doc, s.node, role);
            if src.form != Form::Ref || src.cache.is_none() {
                continue;
            }
            let Some(f) = src.f.as_deref().filter(|f| !f.trim().is_empty()) else {
                continue;
            };
            let Some((sheet, rect)) = parse_ref(f) else {
                continue;
            };
            let Some(sp) = book.sheet_part(&sheet).map(str::to_string) else {
                out.push(format!(
                    "{cp} series {} {what}: {f} names a sheet the workbook does not have",
                    i + 1
                ));
                continue;
            };
            if !values.contains_key(&sp) {
                let Ok(v) = book.values(&sp) else { continue };
                values.insert(sp.clone(), v);
            }
            let cells = &values[&sp];
            let want: Vec<String> = rect
                .cells()
                .iter()
                .map(|k| cells.get(k).cloned().unwrap_or_default())
                .collect();
            let have = src.texts();
            let mut have = have;
            have.resize(want.len(), String::new());
            if have.len() != want.len() || !have.iter().zip(&want).all(|(a, b)| same_value(a, b)) {
                out.push(format!(
                    "{cp} series {} {what}: the chart shows {} but {f} holds {}",
                    i + 1,
                    have.join(", "),
                    want.join(", ")
                ));
            }
        }
    }
    out
}

fn check_chart_caches(ctx: &ReadCtx) -> Vec<String> {
    chart_parts(ctx.engine)
        .iter()
        .flat_map(|cp| cache_problems(ctx.engine, cp))
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn references_parse_and_print() {
        assert_eq!(
            parse_ref("Sheet1!$A$2:$A$5"),
            Some((
                "Sheet1".into(),
                Rect {
                    r1: 2,
                    c1: 1,
                    r2: 5,
                    c2: 1
                }
            ))
        );
        assert_eq!(
            parse_ref("'Q3 data'!$B$1").map(|x| x.0),
            Some("Q3 data".to_string())
        );
        assert_eq!(parse_ref("[1]Sheet1!$A$1"), None);
        assert_eq!(Rect::cell(1, 28).absolute(), "$AB$1");
        assert_eq!(quote_sheet("Sheet1"), "Sheet1");
        assert_eq!(quote_sheet("Q3 data"), "'Q3 data'");
        assert_eq!(quote_sheet("A1"), "'A1'");
        assert_eq!(number_text(10.0), "10");
        assert_eq!(number_text(2.5), "2.5");
        assert!(same_value("10", "10.0"));
        assert!(!same_value("North", "South"));
    }
}
