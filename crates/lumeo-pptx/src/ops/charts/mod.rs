//! Charts: `set_chart_data`, which replaces a chart's categories and series
//! and keeps the chart XML's caches and the embedded workbook in agreement.
//!
//! What it does, in order:
//! 1. A chart part shown by more than one graphic frame is first copied for
//!    the targeted frame (with its own workbook and styles), so the other
//!    frames keep their data. A workbook shared with another chart is copied
//!    the same way.
//! 2. With an embedded workbook, the data is written into the cells the
//!    series refer to (or, for a chart whose data was stored in the chart
//!    only, into PowerPoint's standard layout on the first sheet: names in
//!    row 1 from column B, categories in column A from row 2), cells of the
//!    old data outside the new block are cleared, and an Excel table that
//!    covered exactly the old block is resized. The series then refer to
//!    those cells, with caches holding the same values.
//! 3. Without a workbook, the chart keeps storing its values in the chart.
//! 4. Each series keeps its formatting; an added series copies the last
//!    one's (its accent colour moves on to the next accent); surplus series
//!    are removed. Points past the new count lose their own formatting
//!    (`c:dPt`, `c:dLbl`).
//!
//! Chart kinds it does not write (scatter, bubble, stock, surface, chartEx
//! charts, multi-level categories, date axes, linked workbooks, formula
//! cells) are refused.

mod sheet;

use super::{OpCtx, OpSpec};
use crate::copy::{copy_graph, CopyOptions, Edge, Policy};
use crate::names::{graphic, rel, A, C, NS_NONE, R};
use crate::read::charts::{
    self as model, number_text, parse_ref, quote_sheet, Form, Rect, Source, Workbook,
    CATEGORY_KINDS,
};
use crate::shapes::Kind;
use crate::{invalid, unsupported, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{FixOption, Result};
use serde_json::{json, Value};
use sheet::{Sheet, Val};
use std::collections::BTreeSet;

pub(super) const OPS: &[OpSpec] = &[OpSpec {
    name: "set_chart_data",
    required: &["target", "categories", "series"],
    optional: &[],
    run: set_chart_data,
    example: r#"{"op":"set_chart_data","target":{"slide":"s3","shape":"Harbor volumes"},"categories":["Spring","Summer","Autumn"],"series":[{"name":"Ferries","values":[14,22,9]},{"name":"Barges","values":[6,8.5,null]}]}"#,
    note: "Replaces the chart's categories and series (each {name, values}, one value per category; null leaves a gap). The chart keeps its type and formatting; extra series copy the last one's look, surplus ones are removed. With an embedded workbook the cells are written too and the chart refers to them (PowerPoint's Edit Data shows the same numbers); a chart without one stays without one. A chart another frame also shows is copied first, so that frame keeps its data. Refused for scatter, bubble, stock, surface and chartEx charts, multi-level categories, date axes and linked workbooks.",
}];

/// The data asked for.
struct Want {
    cats: Vec<String>,
    series: Vec<(String, Vec<Option<f64>>)>,
}

fn parse_want(op: &Value) -> Result<Want> {
    let cats = op["categories"].as_array().ok_or_else(|| {
        invalid("\"categories\" must be a list of category labels, e.g. [\"Spring\", \"Summer\"]")
            .at("categories")
    })?;
    if cats.is_empty() {
        return Err(
            invalid("\"categories\" is empty; a chart needs at least one category")
                .at("categories"),
        );
    }
    let mut out = vec![];
    for (i, c) in cats.iter().enumerate() {
        out.push(match c {
            Value::String(s) => s.clone(),
            Value::Number(n) => n.as_f64().map(number_text).unwrap_or_else(|| n.to_string()),
            _ => {
                return Err(invalid(format!(
                    "categories[{i}] must be a string (or a number); got {c}"
                ))
                .at(format!("categories[{i}]")))
            }
        });
    }
    let list = op["series"].as_array().ok_or_else(|| {
        invalid("\"series\" must be a list like [{\"name\": \"Ferries\", \"values\": [14, 22]}]")
            .at("series")
    })?;
    if list.is_empty() {
        return Err(
            invalid("\"series\" is empty; give at least one {\"name\", \"values\"}").at("series"),
        );
    }
    let mut series = vec![];
    for (i, s) in list.iter().enumerate() {
        let at = format!("series[{i}]");
        let m = s.as_object().ok_or_else(|| {
            invalid(format!(
                "{at} must be {{\"name\": \"...\", \"values\": [...]}}"
            ))
            .at(at.clone())
        })?;
        if let Some(k) = m.keys().find(|k| !matches!(k.as_str(), "name" | "values")) {
            return Err(invalid(format!(
                "{at} has an unknown field '{k}'; a series is {{\"name\", \"values\"}}"
            ))
            .at(format!("{at}.{k}")));
        }
        let name = match m.get("name") {
            Some(Value::String(n)) => n.clone(),
            Some(Value::Number(n)) => n.to_string(),
            _ => {
                return Err(
                    invalid(format!("{at} needs \"name\" (a string)")).at(format!("{at}.name"))
                )
            }
        };
        let vals = m.get("values").and_then(Value::as_array).ok_or_else(|| {
            invalid(format!(
                "{at} needs \"values\": a list of numbers, one per category"
            ))
            .at(format!("{at}.values"))
        })?;
        if vals.len() != out.len() {
            return Err(invalid(format!(
                "{at} has {} value(s) but there are {} categories; give one value per category (null for a gap)",
                vals.len(),
                out.len()
            ))
            .at(format!("{at}.values")));
        }
        let mut nums = vec![];
        for (k, v) in vals.iter().enumerate() {
            nums.push(match v {
                Value::Null => None,
                Value::Number(n) => n.as_f64(),
                Value::String(t) => match t.trim().parse::<f64>() {
                    Ok(x) if x.is_finite() => Some(x),
                    _ => {
                        return Err(invalid(format!(
                            "{at}.values[{k}] is \"{t}\", not a number; chart values are numbers (null for a gap)"
                        ))
                        .at(format!("{at}.values[{k}]")))
                    }
                },
                other => {
                    return Err(invalid(format!(
                        "{at}.values[{k}] must be a number or null; got {other}"
                    ))
                    .at(format!("{at}.values[{k}]")))
                }
            });
        }
        series.push((name, nums));
    }
    Ok(Want { cats: out, series })
}

/// A cell to write: where, what, and the cell a new one takes its style from.
type Write = ((u32, u32), Val, Option<(u32, u32)>);

/// Where the data lives in the workbook.
struct Layout {
    sheet: String,
    sheet_part: String,
    /// Series in columns (names in a row above, categories in a column).
    by_cols: bool,
    /// The row (by_cols) or column of the series names.
    header: u32,
    /// The column (by_cols) or row of the categories.
    cat_line: u32,
    /// The first row (by_cols) or column of the points.
    first: u32,
    /// The column (by_cols) or row of each old series.
    lines: Vec<u32>,
    /// Cells the old data occupied.
    old_cells: BTreeSet<(u32, u32)>,
    /// The old block (names, categories and values), for tables over it.
    old_block: Rect,
    /// The old data was stored in the chart only.
    was_literal: bool,
}

impl Layout {
    fn at(&self, line: u32, k: usize) -> (u32, u32) {
        let p = self.first + k as u32;
        if self.by_cols {
            (p, line)
        } else {
            (line, p)
        }
    }
    fn head(&self, line: u32) -> (u32, u32) {
        if self.by_cols {
            (self.header, line)
        } else {
            (line, self.header)
        }
    }
    fn cat(&self, k: usize) -> (u32, u32) {
        self.at(self.cat_line, k)
    }
    fn block(&self, lines: &[u32], n: usize) -> Rect {
        let hi_line = lines.iter().copied().max().unwrap_or(self.cat_line);
        let last = self.first + n.max(1) as u32 - 1;
        if self.by_cols {
            Rect {
                r1: self.header,
                c1: self.cat_line,
                r2: last,
                c2: hi_line,
            }
        } else {
            Rect {
                r1: self.cat_line,
                c1: self.header,
                r2: hi_line,
                c2: last,
            }
        }
    }
    fn range(&self, line: u32, n: usize) -> String {
        let (r1, c1) = self.at(line, 0);
        let (r2, c2) = self.at(line, n - 1);
        format!(
            "{}!{}",
            quote_sheet(&self.sheet),
            Rect { r1, c1, r2, c2 }.absolute()
        )
    }
    fn cat_range(&self, n: usize) -> String {
        self.range(self.cat_line, n)
    }
    fn head_ref(&self, line: u32) -> String {
        let (r, c) = self.head(line);
        format!(
            "{}!{}",
            quote_sheet(&self.sheet),
            Rect::cell(r, c).absolute()
        )
    }
}

fn refuse_layout(why: String) -> lumeo_core::Refusal {
    unsupported(format!(
        "{why}; set_chart_data writes series laid out the way PowerPoint lays them out (one row or column per series, the categories beside them)"
    ))
    .at("target")
}

/// The layout of the old data in the workbook.
fn layout(book: &model::Book, olds: &[(Source, Source, Source)]) -> Result<Layout> {
    let any_ref = olds
        .iter()
        .any(|(t, c, v)| [t, c, v].iter().any(|s| s.form == Form::Ref));
    if !any_ref {
        let (sheet, sheet_part) = book.sheets.first().cloned().ok_or_else(|| {
            unsupported("the chart's embedded workbook has no worksheet").at("target")
        })?;
        let n = olds
            .iter()
            .map(|(_, c, v)| c.points.len().max(v.points.len()))
            .max()
            .unwrap_or(0);
        let lines: Vec<u32> = (0..olds.len() as u32).map(|i| 2 + i).collect();
        let mut l = Layout {
            sheet,
            sheet_part,
            by_cols: true,
            header: 1,
            cat_line: 1,
            first: 2,
            lines: lines.clone(),
            old_cells: BTreeSet::new(),
            old_block: Rect::cell(1, 1),
            was_literal: true,
        };
        if n > 0 {
            for &line in &lines {
                l.old_cells.insert(l.head(line));
                for k in 0..n {
                    l.old_cells.insert(l.at(line, k));
                }
            }
            for k in 0..n {
                l.old_cells.insert(l.cat(k));
            }
        }
        l.old_block = l.block(&lines, n);
        return Ok(l);
    }
    let parse = |s: &Source, what: &str, i: usize| -> Result<Option<(String, Rect)>> {
        if s.form != Form::Ref {
            return Ok(None);
        }
        match s.f.as_deref().and_then(parse_ref) {
            Some(x) => Ok(Some(x)),
            None => Err(refuse_layout(format!(
                "series {} {what} refers to {:?}, which is not a range on one sheet",
                i + 1,
                s.f.clone().unwrap_or_default()
            ))),
        }
    };
    let Some((sheet, v0)) = parse(&olds[0].2, "values", 0)? else {
        return Err(refuse_layout(
            "the first series stores its values in the chart while other parts refer to the workbook".into(),
        ));
    };
    let sheet_part = book.sheet_part(&sheet).map(str::to_string).ok_or_else(|| {
        unsupported(format!(
            "the chart refers to sheet '{sheet}', which its embedded workbook does not have"
        ))
        .at("target")
    })?;
    let cat0 = parse(&olds[0].1, "categories", 0)?;
    let by_cols = if v0.c1 == v0.c2 && v0.r1 == v0.r2 {
        !cat0
            .as_ref()
            .is_some_and(|(_, c)| c.r1 == c.r2 && c.c2 > c.c1)
    } else {
        v0.c1 == v0.c2
    };
    if !(v0.c1 == v0.c2 || v0.r1 == v0.r2) {
        return Err(refuse_layout(format!(
            "series 1 values ({}) span several rows and columns",
            v0.a1()
        )));
    }
    let (first, line0) = if by_cols {
        (v0.r1, v0.c1)
    } else {
        (v0.c1, v0.r1)
    };
    let mut lines = vec![line0];
    let mut old_cells: BTreeSet<(u32, u32)> = v0.cells().into_iter().collect();
    for (i, (_, _, v)) in olds.iter().enumerate().skip(1) {
        let Some((sh, r)) = parse(v, "values", i)? else {
            return Err(refuse_layout(format!(
                "series {} stores its values in the chart while series 1 refers to the workbook",
                i + 1
            )));
        };
        let start = if by_cols { r.r1 } else { r.c1 };
        let single = if by_cols { r.c1 == r.c2 } else { r.r1 == r.r2 };
        if !sh.eq_ignore_ascii_case(&sheet) || start != first || !single {
            return Err(refuse_layout(format!(
                "series {} values ({sh}!{}) are not laid out like series 1's ({sheet}!{})",
                i + 1,
                r.a1(),
                v0.a1()
            )));
        }
        lines.push(if by_cols { r.c1 } else { r.r1 });
        old_cells.extend(r.cells());
    }
    let cat_line = match &cat0 {
        Some((sh, c)) if sh.eq_ignore_ascii_case(&sheet) => {
            old_cells.extend(c.cells());
            if by_cols {
                c.c1
            } else {
                c.r1
            }
        }
        _ => {
            let lo = *lines.iter().min().unwrap_or(&line0);
            if lo <= 1 {
                return Err(refuse_layout(
                    "the categories are not in the workbook and there is no column before the values to put them in".into(),
                ));
            }
            lo - 1
        }
    };
    let mut header = None;
    for (i, (t, _, _)) in olds.iter().enumerate() {
        if let Some((sh, r)) = parse(t, "name", i)? {
            if sh.eq_ignore_ascii_case(&sheet) && r.len() == 1 {
                old_cells.insert((r.r1, r.c1));
                header.get_or_insert(if by_cols { r.r1 } else { r.c1 });
            }
        }
    }
    let header = match header {
        Some(h) => h,
        None if first > 1 => first - 1,
        None => {
            return Err(refuse_layout(
                "the series names are not in the workbook and there is no row above the values to put them in".into(),
            ))
        }
    };
    if header >= first || cat_line >= *lines.iter().min().unwrap_or(&line0) {
        return Err(refuse_layout(
            "the names are not before the values or the categories are not before the series"
                .into(),
        ));
    }
    let n = olds
        .iter()
        .map(|(_, c, v)| c.points.len().max(v.points.len()))
        .max()
        .unwrap_or(1);
    let mut l = Layout {
        sheet,
        sheet_part,
        by_cols,
        header,
        cat_line,
        first,
        lines: lines.clone(),
        old_cells,
        old_block: Rect::cell(1, 1),
        was_literal: false,
    };
    l.old_block = l.block(&lines, n);
    Ok(l)
}

// ------------------------------------------------------------ chart XML

/// Child order inside `c:ser` (the union of the series kinds written).
const SER_ORDER: &[&str] = &[
    "idx",
    "order",
    "tx",
    "spPr",
    "invertIfNegative",
    "pictureOptions",
    "marker",
    "explosion",
    "dPt",
    "dLbls",
    "trendline",
    "errBars",
    "cat",
    "val",
    "shape",
    "smooth",
    "bubble3D",
    "extLst",
];

/// The `c:{local}` child of a series, created at its schema position.
fn ser_child(doc: &mut XmlDoc, ser: NodeId, local: &str) -> NodeId {
    if let Some(n) = doc.child(ser, C, local) {
        return n;
    }
    let rank = |l: &str| {
        SER_ORDER
            .iter()
            .position(|x| *x == l)
            .unwrap_or(SER_ORDER.len())
    };
    let me = rank(local);
    let el = doc.new_element(ser, C, local, "c");
    let before = doc
        .elements(ser)
        .find(|&n| doc.ns(n) == C && rank(doc.local(n)) > me);
    match before {
        Some(b) => doc.insert_before(b, el),
        None => doc.append(ser, el),
    }
    el
}

fn clear_children(doc: &mut XmlDoc, n: NodeId) {
    let kids: Vec<NodeId> = doc.children(n).to_vec();
    for k in kids {
        doc.detach(k);
    }
}

fn add(doc: &mut XmlDoc, parent: NodeId, local: &str) -> NodeId {
    let el = doc.new_element(parent, C, local, "c");
    doc.append(parent, el);
    el
}

fn add_val(doc: &mut XmlDoc, parent: NodeId, local: &str, val: &str) -> NodeId {
    let el = add(doc, parent, local);
    doc.set_attr(el, NS_NONE, "val", "", val);
    el
}

/// `ptCount` and the `pt`s of a cache or literal.
fn fill_points(doc: &mut XmlDoc, holder: NodeId, points: &[Option<String>]) {
    add_val(doc, holder, "ptCount", &points.len().to_string());
    for (i, p) in points.iter().enumerate() {
        let Some(text) = p else { continue };
        let pt = add(doc, holder, "pt");
        doc.set_attr(pt, NS_NONE, "idx", "", &i.to_string());
        let v = add(doc, pt, "v");
        doc.set_text(v, text);
    }
}

/// How a part of a series is to be stored.
enum Store {
    /// A reference to these cells, with a cache.
    Ref(String),
    /// Values in the chart.
    Lit,
    /// Keep the old reference's formula (resized), refresh its cache.
    KeepRef(String),
}

fn write_text_source(
    doc: &mut XmlDoc,
    ser: NodeId,
    role: &str,
    points: &[Option<String>],
    store: &Store,
) {
    let holder = ser_child(doc, ser, role);
    clear_children(doc, holder);
    match store {
        Store::Ref(f) | Store::KeepRef(f) => {
            let r = add(doc, holder, "strRef");
            let fe = add(doc, r, "f");
            doc.set_text(fe, f);
            let cache = add(doc, r, "strCache");
            fill_points(doc, cache, points);
        }
        Store::Lit if role == "tx" => {
            let v = add(doc, holder, "v");
            doc.set_text(
                v,
                points.first().cloned().flatten().as_deref().unwrap_or(""),
            );
        }
        Store::Lit => {
            let l = add(doc, holder, "strLit");
            fill_points(doc, l, points);
        }
    }
}

fn write_values(
    doc: &mut XmlDoc,
    ser: NodeId,
    points: &[Option<String>],
    format_code: &str,
    store: &Store,
) {
    let holder = ser_child(doc, ser, "val");
    clear_children(doc, holder);
    let inner = match store {
        Store::Ref(f) | Store::KeepRef(f) => {
            let r = add(doc, holder, "numRef");
            let fe = add(doc, r, "f");
            doc.set_text(fe, f);
            add(doc, r, "numCache")
        }
        Store::Lit => add(doc, holder, "numLit"),
    };
    let fc = add(doc, inner, "formatCode");
    doc.set_text(fc, format_code);
    fill_points(doc, inner, points);
}

/// Formatting of points that no longer exist goes.
fn trim_points(doc: &mut XmlDoc, ser: NodeId, n: usize) -> usize {
    let idx_of = |doc: &XmlDoc, x: NodeId| {
        doc.child(x, C, "idx")
            .and_then(|i| doc.attr(i, NS_NONE, "val"))
            .and_then(|v| v.parse::<usize>().ok())
    };
    let mut gone = vec![];
    for d in doc.elements(ser).filter(|&x| doc.is(x, C, "dPt")) {
        if idx_of(doc, d).is_some_and(|i| i >= n) {
            gone.push(d);
        }
    }
    if let Some(lbls) = doc.child(ser, C, "dLbls") {
        for d in doc.elements(lbls).filter(|&x| doc.is(x, C, "dLbl")) {
            if idx_of(doc, d).is_some_and(|i| i >= n) {
                gone.push(d);
            }
        }
    }
    for g in &gone {
        doc.detach(*g);
    }
    gone.len()
}

/// A copy of `like` for a new series, placed after the last series of its
/// chart group: fresh idx and order, no per-point formatting, no
/// extensions (they carry ids unique to a series), and the next accent
/// colour where `like` uses an accent.
fn new_series(
    doc: &mut XmlDoc,
    like: NodeId,
    group: NodeId,
    idx: u32,
    order: u32,
    step: u32,
) -> NodeId {
    let ser = doc.deep_clone(like);
    for local in ["dPt", "extLst"] {
        let kids: Vec<NodeId> = doc.elements(ser).filter(|&n| doc.is(n, C, local)).collect();
        for k in kids {
            doc.detach(k);
        }
    }
    if let Some(lbls) = doc.child(ser, C, "dLbls") {
        let kids: Vec<NodeId> = doc
            .elements(lbls)
            .filter(|&n| doc.is(n, C, "dLbl"))
            .collect();
        for k in kids {
            doc.detach(k);
        }
    }
    for (local, v) in [("idx", idx), ("order", order)] {
        let n = ser_child(doc, ser, local);
        doc.set_attr(n, NS_NONE, "val", "", &v.to_string());
    }
    let accents: Vec<NodeId> = doc
        .descendants(ser)
        .into_iter()
        .filter(|&n| doc.is(n, A, "schemeClr"))
        .filter(|&n| {
            !doc.ancestors(n).iter().any(|&a| {
                doc.is(a, C, "dLbls") || doc.is(a, C, "trendline") || doc.is(a, C, "errBars")
            })
        })
        .collect();
    for n in accents {
        let Some(v) = doc.attr(n, NS_NONE, "val") else {
            continue;
        };
        if let Some(k) = v
            .strip_prefix("accent")
            .and_then(|d| d.parse::<u32>().ok())
            .filter(|k| (1..=6).contains(k))
        {
            let next = (k - 1 + step) % 6 + 1;
            doc.set_attr(n, NS_NONE, "val", "", &format!("accent{next}"));
        }
    }
    let last = doc
        .elements(group)
        .rfind(|&n| doc.is(n, C, "ser"))
        .unwrap_or(like);
    doc.insert_after(last, ser);
    ser
}

// ------------------------------------------------------------ the op

fn data_json(cats: &[String], series: &[(String, Vec<Value>)]) -> Value {
    json!({
        "categories": cats,
        "series": series.iter().map(|(n, v)| json!({"name": n, "values": v})).collect::<Vec<_>>(),
    })
}

fn old_json(olds: &[(Source, Source, Source)]) -> Value {
    let cats = olds.first().map(|o| o.1.texts()).unwrap_or_default();
    let series: Vec<(String, Vec<Value>)> = olds
        .iter()
        .map(|(t, _, v)| {
            (
                t.points.first().cloned().flatten().unwrap_or_default(),
                v.points
                    .iter()
                    .map(|p| p.as_deref().map_or(Value::Null, model::number_json))
                    .collect(),
            )
        })
        .collect();
    data_json(&cats, &series)
}

fn chart_options(
    engine: &PptxEngine,
    op: &Value,
    part: &str,
    label_prefix: &str,
) -> Vec<FixOption> {
    let Ok(doc) = engine.doc(part) else {
        return vec![];
    };
    let Some(tree) = crate::shapes::tree(&doc) else {
        return vec![];
    };
    tree.shapes
        .iter()
        .filter(|s| s.kind == Kind::Chart)
        .take(6)
        .map(|s| {
            let mut fixed = op.clone();
            let addr = format!("{label_prefix}/{}", s.key());
            fixed["target"] = json!(addr);
            FixOption::ops(
                format!("Use the chart {} ('{}')", addr, s.name),
                vec![fixed],
            )
        })
        .collect()
}

fn set_chart_data(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let want = parse_want(op)?;
    let t = engine.resolve_shape_target(&op["target"], op, "target")?;
    let label = t.label();
    let part = t.place.part.clone();
    let s = t.shape().clone();
    if s.kind != Kind::Chart {
        let mut r = invalid(format!(
            "{label} ('{}') is a {}, not a chart",
            s.name,
            s.kind.as_str()
        ))
        .at("target");
        for o in chart_options(engine, op, &part, &t.place.label) {
            r = r.with_option(o);
        }
        return Err(r);
    }
    if s.graphic_uri.as_deref() == Some(graphic::CHART_EX) {
        return Err(unsupported(format!(
            "{label} is a newer chart kind (waterfall, treemap, sunburst, histogram, box and whisker or funnel: a chartEx part), whose data set_chart_data does not write"
        ))
        .at("target"));
    }
    let doc = engine.doc(&part)?;
    let Some((mut cp, el, rid)) = model::chart_ref(engine, &part, &doc, s.node)? else {
        return Err(unsupported(format!(
            "{label} points at no chart part (its relationship is missing or external)"
        ))
        .at("target"));
    };
    drop(doc);

    // a chart other frames show too is copied for this one
    let shown = model::frames_showing(engine, &cp)?;
    if shown.len() > 1 {
        let snap = engine.snapshot()?;
        let policy = |_: &Edge| Policy::Copy;
        let copied = copy_graph(
            engine,
            &snap,
            &cp,
            &CopyOptions {
                policy: &policy,
                dedup_binaries: false,
            },
        )?;
        let new_rid = engine.add_rel(&part, rel::CHART, &copied.root, false)?;
        let d = engine.doc_mut(&part)?;
        d.set_attr(el, R, "id", "r", &new_rid);
        engine.drop_unused_rels(&part, &BTreeSet::from([rid.clone()]))?;
        ctx.side_effect(
            label.clone(),
            "chart_unshared",
            Some(json!({"part": cp, "shown_by": shown.len()})),
            Some(json!({"part": copied.root})),
        );
        for p in copied.added() {
            if *p != copied.root {
                ctx.side_effect(p.clone(), "part_added", None, Some(json!(p)));
            }
        }
        cp = copied.root.clone();
    }

    // the workbook, owned by this chart alone
    let wb = match model::workbook_of(engine, &cp)? {
        Workbook::None => None,
        Workbook::Linked { target } => {
            return Err(unsupported(format!(
                "{label} takes its data from a workbook outside the deck ({target}); PowerPoint reloads it from there, so change that workbook instead"
            ))
            .at("target"))
        }
        Workbook::Embedded { rid: wrid, part: wpart } => {
            let lower = wpart.to_ascii_lowercase();
            if !(lower.ends_with(".xlsx") || lower.ends_with(".xlsm")) {
                return Err(unsupported(format!(
                    "{label}'s embedded workbook {wpart} is not an .xlsx workbook (an older binary format), which set_chart_data does not write"
                ))
                .at("target"));
            }
            let others: Vec<String> = engine
                .incoming(&wpart)?
                .into_iter()
                .map(|(src, _)| src)
                .filter(|src| !src.eq_ignore_ascii_case(&cp))
                .collect();
            if others.is_empty() {
                Some(wpart)
            } else {
                let (dir, stem, ext) = crate::alloc::split_partname(&wpart);
                let name = crate::alloc::free_partname(engine.package_ref(), &dir, &stem, &ext);
                let bytes = engine.package_ref().part(&wpart)?.as_ref().clone();
                let ct = engine.content_type(&wpart)?.unwrap_or_else(|| {
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet".into()
                });
                engine.add_part(&name, bytes, &ct)?;
                engine.retarget_rel(&cp, &wrid, &name)?;
                ctx.side_effect(
                    format!("{cp}: workbook"),
                    "workbook_unshared",
                    Some(json!({"part": wpart, "also_used_by": others})),
                    Some(json!({"part": name})),
                );
                Some(name)
            }
        }
    };

    // the chart's structure
    let doc = engine.doc(&cp)?;
    let groups = model::groups(&doc);
    if groups.is_empty() {
        return Err(unsupported(format!(
            "{label}'s chart part {cp} has no plot area with a chart in it"
        ))
        .at("target"));
    }
    for &g in &groups {
        let kind = doc.local(g);
        if !CATEGORY_KINDS.contains(&kind) {
            let why = match kind {
                "scatterChart" | "bubbleChart" => "plots x and y values, not categories",
                "stockChart" => "is a stock chart (its series are fixed: high, low, close...)",
                _ => "is a kind whose series set_chart_data does not write",
            };
            return Err(unsupported(format!(
                "{label} is a {kind}, which {why}; set_chart_data writes bar, column, line, area, pie, doughnut and radar charts"
            ))
            .at("target"));
        }
    }
    if let Some(plot) = model::plot_area(&doc) {
        if doc.child(plot, C, "dateAx").is_some() {
            return Err(unsupported(format!(
                "{label} has a date axis, whose categories are dates, not labels; set_chart_data does not write date categories"
            ))
            .at("target"));
        }
    }
    let old = model::series(&doc);
    if old.is_empty() {
        return Err(unsupported(format!(
            "{label} has no series to take formatting from; add one in PowerPoint first"
        ))
        .at("target"));
    }
    if groups.len() > 1 && want.series.len() != old.len() {
        return Err(invalid(format!(
            "{label} combines {} chart types ({}), each series belonging to one; give exactly {} series so each keeps its type",
            groups.len(),
            groups.iter().map(|&g| doc.local(g).to_string()).collect::<Vec<_>>().join(", "),
            old.len()
        ))
        .at("series"));
    }
    let olds: Vec<(Source, Source, Source)> = old
        .iter()
        .map(|s| {
            (
                model::source(&doc, s.node, "tx"),
                model::source(&doc, s.node, "cat"),
                model::source(&doc, s.node, "val"),
            )
        })
        .collect();
    if olds.iter().any(|o| o.1.form == Form::MultiLevel) {
        return Err(unsupported(format!(
            "{label} has categories in several levels (grouped labels); set_chart_data writes one level"
        ))
        .at("target"));
    }
    let before = old_json(&olds);
    let format_code = olds
        .iter()
        .find_map(|o| o.2.format_code.clone())
        .unwrap_or_else(|| "General".into());
    drop(doc);

    let n = want.cats.len();
    let m = want.series.len();
    let cat_points: Vec<Option<String>> = want.cats.iter().cloned().map(Some).collect();
    let val_points: Vec<Vec<Option<String>>> = want
        .series
        .iter()
        .map(|(_, v)| v.iter().map(|x| x.map(number_text)).collect())
        .collect();

    // the workbook cells
    let mut refs: Option<(Layout, Vec<u32>)> = None;
    if let Some(wpart) = &wb {
        let bytes = engine.package_ref().part(wpart)?.as_ref().clone();
        let mut book = model::open_book(bytes)?;
        let lay = layout(&book, &olds)?;
        let mut lines = lay.lines.clone();
        let hi = lines.iter().copied().max().unwrap_or(lay.cat_line);
        let extra: Vec<u32> = (1..)
            .map(|k| hi + k)
            .take(m.saturating_sub(lines.len()))
            .collect();
        lines.extend(extra);
        lines.truncate(m);
        let mut sh = Sheet::open(&book, &lay.sheet_part)?;
        // what will be written
        let mut writes: Vec<Write> = vec![];
        for (i, &line) in lines.iter().enumerate() {
            let like = (i > 0).then(|| lay.head(lines[i - 1]));
            writes.push((lay.head(line), Val::Str(want.series[i].0.clone()), like));
        }
        for (k, c) in want.cats.iter().enumerate() {
            let like = (k > 0).then(|| lay.cat(k - 1));
            writes.push((lay.cat(k), Val::Str(c.clone()), like));
        }
        for (i, &line) in lines.iter().enumerate() {
            for (k, value) in want.series[i].1.iter().enumerate().take(n) {
                let like = if k > 0 {
                    Some(lay.at(line, k - 1))
                } else if i > 0 {
                    Some(lay.at(lines[i - 1], 0))
                } else {
                    None
                };
                let v = match *value {
                    Some(x) => Val::Num(x),
                    None => Val::Empty,
                };
                writes.push((lay.at(line, k), v, like));
            }
        }
        let new_cells: BTreeSet<(u32, u32)> = writes.iter().map(|w| w.0).collect();
        let clear: BTreeSet<(u32, u32)> = lay.old_cells.difference(&new_cells).copied().collect();
        for &(r, c) in new_cells.iter().chain(clear.iter()) {
            if let Some(f) = sh.formula(r, c) {
                return Err(unsupported(format!(
                    "{label}'s workbook cell {}!{} holds a formula (={f}); set_chart_data writes values only and would replace it. Change that formula's inputs in the workbook instead",
                    lay.sheet,
                    model::cell_name(r, c)
                ))
                .at("target"));
            }
        }
        let cleared = sheet::filled(&sh, &clear);
        let fresh: BTreeSet<(u32, u32)> = new_cells.difference(&lay.old_cells).copied().collect();
        let overwritten: Vec<String> = sheet::filled(&sh, &fresh)
            .into_iter()
            .filter(|(at, v)| {
                writes
                    .iter()
                    .find(|w| w.0 == *at)
                    .is_some_and(|w| w.1 != Val::Str(v.clone()))
            })
            .map(|((r, c), v)| format!("{}={v}", model::cell_name(r, c)))
            .collect();
        let new_block = lay.block(&lines, n);
        for (at, v, like) in &writes {
            sh.write(at.0, at.1, v, *like);
        }
        for &(r, c) in &clear {
            sh.clear(r, c);
        }
        if lay.was_literal {
            let outside = sh.filled_outside(new_block);
            if !outside.is_empty() {
                ctx.warn(format!(
                    "{label}'s data was stored in the chart, so its workbook {wpart} was not linked to it; the chart now uses {}!{}, and the sheet's other cells ({}) were left as they were (PowerPoint's Edit Data shows them beside the chart's data)",
                    lay.sheet,
                    new_block.a1(),
                    outside
                ));
            }
        }
        let (tables, left) = sh.resize_tables(&book, lay.old_block, new_block)?;
        let resized: Vec<(String, String, String)> = tables
            .iter()
            .map(|(p, a, b, _)| (p.clone(), a.clone(), b.clone()))
            .collect();
        sh.finish(&mut book, tables)?;
        sheet::store(engine, wpart, &book)?;
        ctx.side_effect(
            format!("{wpart}: {}!{}", lay.sheet, new_block.a1()),
            "workbook_data",
            None,
            Some(json!("series names, categories and values written")),
        );
        if !overwritten.is_empty() {
            ctx.side_effect(
                format!("{wpart}: {}", lay.sheet),
                "workbook_cells_overwritten",
                Some(json!(overwritten)),
                Some(json!("chart data")),
            );
        }
        if !cleared.is_empty() {
            let list: Vec<String> = cleared
                .iter()
                .map(|((r, c), v)| format!("{}={v}", model::cell_name(*r, *c)))
                .collect();
            ctx.side_effect(
                format!("{wpart}: {}", lay.sheet),
                "workbook_cells_cleared",
                Some(json!(list)),
                None,
            );
        }
        for (p, a, b) in resized {
            ctx.side_effect(
                format!("{wpart}: {p}"),
                "table_resized",
                Some(json!(a)),
                Some(json!(b)),
            );
        }
        for l in left {
            ctx.warn(format!(
                "the table {l} in {wpart} overlaps the chart data but does not match it; it was left as it was"
            ));
        }
        if lay.was_literal {
            ctx.side_effect(
                label.clone(),
                "chart_linked_to_workbook",
                Some(json!("values stored in the chart")),
                Some(json!(format!("{}!{}", lay.sheet, new_block.a1()))),
            );
        }
        refs = Some((lay, lines));
    }

    // the chart XML
    let doc = engine.doc_mut(&cp)?;
    let max_idx = model::series(doc).iter().map(|s| s.idx).max().unwrap_or(0);
    let max_order = model::series(doc)
        .iter()
        .map(|s| s.order)
        .max()
        .unwrap_or(0);
    let mut sers: Vec<NodeId> = old.iter().map(|s| s.node).collect();
    let mut added = vec![];
    for i in old.len()..m {
        let like = old.last().expect("checked non-empty");
        let step = (i - old.len() + 1) as u32;
        let ser = new_series(
            doc,
            sers[i - 1],
            like.group,
            max_idx + step,
            max_order + step,
            1,
        );
        sers.push(ser);
        added.push(i + 1);
    }
    let mut trimmed = 0;
    for i in 0..m {
        let ser = sers[i];
        let (old_tx, old_cat, old_val) = match olds.get(i) {
            Some(o) => (Some(&o.0), Some(&o.1), Some(&o.2)),
            None => (
                olds.last().map(|o| &o.0),
                olds.last().map(|o| &o.1),
                olds.last().map(|o| &o.2),
            ),
        };
        let keep = |s: Option<&Source>, count: usize| -> Option<String> {
            let s = s?;
            if s.form != Form::Ref {
                return None;
            }
            let f = s.f.as_deref()?;
            Some(match parse_ref(f) {
                Some((sh, r)) => {
                    let r = if r.c1 == r.c2 && count > 0 {
                        Rect {
                            r2: r.r1 + count as u32 - 1,
                            ..r
                        }
                    } else if count > 0 {
                        Rect {
                            c2: r.c1 + count as u32 - 1,
                            ..r
                        }
                    } else {
                        r
                    };
                    format!("{}!{}", quote_sheet(&sh), r.absolute())
                }
                None => f.to_string(),
            })
        };
        let (tx_store, cat_store, val_store) = match &refs {
            Some((lay, lines)) => (
                Store::Ref(lay.head_ref(lines[i])),
                Store::Ref(lay.cat_range(n)),
                Store::Ref(lay.range(lines[i], n)),
            ),
            None => (Store::Lit, Store::Lit, Store::Lit),
        };
        let kept_tx = keep(old_tx, 1);
        let kept_cat = keep(old_cat, n);
        let kept_val = keep(old_val, n);
        let tx_store = match (&tx_store, &kept_tx) {
            (Store::Lit, Some(f)) => Store::KeepRef(f.clone()),
            _ => tx_store,
        };
        let cat_store = match (&cat_store, &kept_cat) {
            (Store::Lit, Some(f)) => Store::KeepRef(f.clone()),
            _ => cat_store,
        };
        let val_store = match (&val_store, &kept_val) {
            (Store::Lit, Some(f)) => Store::KeepRef(f.clone()),
            _ => val_store,
        };
        write_text_source(doc, ser, "tx", &[Some(want.series[i].0.clone())], &tx_store);
        write_text_source(doc, ser, "cat", &cat_points, &cat_store);
        let fc = old_val
            .and_then(|v| v.format_code.clone())
            .unwrap_or_else(|| format_code.clone());
        write_values(doc, ser, &val_points[i], &fc, &val_store);
        trimmed += trim_points(doc, ser, n);
    }
    let mut removed = vec![];
    for (i, s) in old.iter().enumerate().skip(m) {
        doc.detach(s.node);
        removed.push(i + 1);
    }
    let after = data_json(
        &want.cats,
        &want
            .series
            .iter()
            .map(|(nm, v)| {
                (
                    nm.clone(),
                    v.iter()
                        .map(|x| x.map_or(Value::Null, |x| model::number_json(&number_text(x))))
                        .collect(),
                )
            })
            .collect::<Vec<_>>(),
    );
    ctx.requested(label.clone(), "chart_data", Some(before), Some(after));
    for i in added {
        ctx.side_effect(
            format!("{label}: series {i}"),
            "series_added",
            None,
            Some(json!(format!("formatted like series {}", old.len()))),
        );
    }
    for i in removed {
        ctx.side_effect(format!("{label}: series {i}"), "series_removed", None, None);
    }
    if trimmed > 0 {
        ctx.side_effect(
            label.clone(),
            "point_formatting_removed",
            Some(json!(format!(
                "{trimmed} point format(s) or label(s) past category {n}"
            ))),
            None,
        );
    }
    if m > 1
        && old
            .iter()
            .all(|s| matches!(s.kind.as_str(), "pieChart" | "pie3DChart" | "ofPieChart"))
    {
        ctx.warn(format!(
            "{label} is a pie chart, which shows only its first series; the other {} are kept in the data",
            m - 1
        ));
    }
    Ok(())
}
