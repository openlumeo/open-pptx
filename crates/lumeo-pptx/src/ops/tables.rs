//! Tables: rows, columns and merges in `a:tbl`.
//!
//! A PowerPoint table is a grid: `a:tblGrid` holds one `a:gridCol` (width)
//! per column and every `a:tr` (height) one `a:tc` per column. A merged
//! cell is the top-left `a:tc` with `gridSpan` (columns) and/or `rowSpan`
//! (rows); the cells it covers stay in the grid with `hMerge="1"` (covered
//! from the left) and/or `vMerge="1"` (covered from above).
//!
//! - `insert_table_row` / `insert_table_column`: the new cells copy a
//!   neighbour's cell formatting (fill, borders, margins, paragraph and run
//!   properties) and take the given texts; a merge the new line falls
//!   strictly inside grows to cover it; the frame grows by the new height or
//!   width (other rows and columns keep their sizes).
//! - `delete_table_row` / `delete_table_column`: merges over the line shrink;
//!   a merge that started there moves its text and formatting to the next
//!   line.
//! - `merge_table_cells`: a rectangle becomes one cell; the texts of the
//!   other cells move into it as paragraphs (what PowerPoint does).

use super::{OpCtx, OpSpec};
use crate::address::ShapeTarget;
use crate::names::{A, NS_NONE, P};
use crate::shapes::Kind;
use crate::text::{paragraphs, set_paragraphs, NewPara};
use crate::units::{inches, parse_length};
use crate::{invalid, unsupported, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{FixOption, Result};
use serde_json::{json, Value};

pub(super) const OPS: &[OpSpec] = &[
    OpSpec {
        name: "insert_table_row",
        required: &["target"],
        optional: &["after", "before", "values", "format_from", "height"],
        run: insert_table_row,
        example: r#"{"op":"insert_table_row","target":{"slide":"s2","shape":"Ferry timetable"},"after":3,"values":["Harbor Point","07:40","12:15"]}"#,
        note: "Adds one row after (or before) row N (rows count from 1, as in s3/shape:9/r2/c1). Its cells copy the formatting of row format_from (default: the row named by after/before) and take values, one per column (\"\" or null for an empty cell; a cell inside a merge that grows must be empty). A merge the new row falls inside grows over it; the new row's own cells are not merged. The new row is as tall as the format row (or height); the table frame grows by it and other rows keep their heights.",
    },
    OpSpec {
        name: "insert_table_column",
        required: &["target"],
        optional: &["after", "before", "values", "format_from", "width"],
        run: insert_table_column,
        example: r#"{"op":"insert_table_column","target":"s2/shape:4","after":2,"values":["Late ferry","21:05","22:30"]}"#,
        note: "Adds one column after (or before) column N (columns count from 1). Its cells copy the formatting of column format_from (default: the column named by after/before) and take values, one per row (\"\" or null for empty; a cell inside a merge that grows must be empty). A merge the new column falls strictly inside grows over it; one that only touches it does not (merge_table_cells extends it). The column is as wide as the format column (or width); the frame grows by it and other columns keep their widths.",
    },
    OpSpec {
        name: "delete_table_row",
        required: &["target", "row"],
        optional: &[],
        run: delete_table_row,
        example: r#"{"op":"delete_table_row","target":{"slide":"s2","shape":"Ferry timetable"},"row":4}"#,
        note: "Removes row N; the frame shrinks by its height. A merge over it gets one row shorter; a merge that started in it continues from the next row with its text and formatting.",
    },
    OpSpec {
        name: "delete_table_column",
        required: &["target", "column"],
        optional: &[],
        run: delete_table_column,
        example: r#"{"op":"delete_table_column","target":"s2/shape:4","column":3}"#,
        note: "Removes column N; the frame shrinks by its width. A merge over it gets one column narrower; a merge that started in it continues from the next column with its text and formatting.",
    },
    OpSpec {
        name: "merge_table_cells",
        required: &["target", "from", "to"],
        optional: &[],
        run: merge_table_cells,
        example: r#"{"op":"merge_table_cells","target":{"slide":"s2","shape":"Ferry timetable"},"from":"r1/c1","to":"r1/c4"}"#,
        note: "Merges the rectangle from cell from to cell to (\"rR/cC\") into one cell, keeping the top-left cell's text and formatting; text in the other cells is added to it as paragraphs, as PowerPoint does. A rectangle that cuts through an existing merge is refused with the rectangle that covers it. A merge already inside the rectangle becomes part of the new one.",
    },
];

const MERGE_ATTRS: [&str; 4] = ["gridSpan", "rowSpan", "hMerge", "vMerge"];

/// The grid of a table, read from the tree as it is now.
struct Grid {
    tbl: NodeId,
    cols: Vec<NodeId>,
    rows: Vec<NodeId>,
    cells: Vec<Vec<NodeId>>,
}

/// A merged cell: its origin and size (0-based).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Span {
    r: usize,
    c: usize,
    rows: usize,
    cols: usize,
}

impl Span {
    fn contains(&self, r: usize, c: usize) -> bool {
        r >= self.r && r < self.r + self.rows && c >= self.c && c < self.c + self.cols
    }
}

fn attr_num(doc: &XmlDoc, n: NodeId, k: &str) -> Option<i64> {
    doc.attr(n, NS_NONE, k).and_then(|v| v.trim().parse().ok())
}

fn flag(doc: &XmlDoc, n: NodeId, k: &str) -> bool {
    matches!(doc.attr(n, NS_NONE, k).as_deref(), Some("1" | "true"))
}

fn tbl_of(doc: &XmlDoc, frame: NodeId) -> Option<NodeId> {
    doc.child(frame, A, "graphic")
        .and_then(|g| doc.child(g, A, "graphicData"))
        .and_then(|d| doc.child(d, A, "tbl"))
}

fn grid(doc: &XmlDoc, frame: NodeId, label: &str) -> Result<Grid> {
    let tbl = tbl_of(doc, frame)
        .ok_or_else(|| unsupported(format!("{label} has no a:tbl")).at("target"))?;
    let tbl_grid = doc.child(tbl, A, "tblGrid").ok_or_else(|| {
        unsupported(format!("{label} has no column grid (a:tblGrid)")).at("target")
    })?;
    let cols: Vec<NodeId> = doc
        .elements(tbl_grid)
        .filter(|&n| doc.is(n, A, "gridCol"))
        .collect();
    let rows: Vec<NodeId> = doc.elements(tbl).filter(|&n| doc.is(n, A, "tr")).collect();
    let mut cells = vec![];
    for (i, &tr) in rows.iter().enumerate() {
        let row: Vec<NodeId> = doc.elements(tr).filter(|&n| doc.is(n, A, "tc")).collect();
        if row.len() != cols.len() {
            return Err(unsupported(format!(
                "{label} row {} has {} cells for {} columns; the table's grid is broken (PowerPoint would repair it), so the engine does not edit it",
                i + 1,
                row.len(),
                cols.len()
            ))
            .at("target"));
        }
        cells.push(row);
    }
    Ok(Grid {
        tbl,
        cols,
        rows,
        cells,
    })
}

fn spans(doc: &XmlDoc, g: &Grid) -> Vec<Span> {
    let mut out = vec![];
    for (r, row) in g.cells.iter().enumerate() {
        for (c, &tc) in row.iter().enumerate() {
            if flag(doc, tc, "hMerge") || flag(doc, tc, "vMerge") {
                continue;
            }
            let cols = attr_num(doc, tc, "gridSpan").unwrap_or(1).max(1) as usize;
            let rows = attr_num(doc, tc, "rowSpan").unwrap_or(1).max(1) as usize;
            if cols > 1 || rows > 1 {
                out.push(Span {
                    r,
                    c,
                    rows: rows.min(g.rows.len() - r),
                    cols: cols.min(g.cols.len() - c),
                });
            }
        }
    }
    out
}

fn cell_text(doc: &XmlDoc, tc: NodeId) -> String {
    doc.child(tc, A, "txBody")
        .map(|b| {
            paragraphs(doc, b)
                .into_iter()
                .map(|p| p.text)
                .collect::<Vec<_>>()
                .join("\n")
        })
        .unwrap_or_default()
}

fn set_span_attr(doc: &mut XmlDoc, tc: NodeId, k: &str, v: usize) {
    if v > 1 {
        doc.set_attr(tc, NS_NONE, k, "", &v.to_string());
    } else {
        doc.remove_attr(tc, NS_NONE, k);
    }
}

fn set_flag(doc: &mut XmlDoc, tc: NodeId, k: &str, on: bool) {
    if on {
        doc.set_attr(tc, NS_NONE, k, "", "1");
    } else {
        doc.remove_attr(tc, NS_NONE, k);
    }
}

/// Mark `tc` as covered by a merge whose origin is `origin`: hMerge right
/// of the origin's column, vMerge below its row.
fn cover(doc: &mut XmlDoc, tc: NodeId, right: bool, below: bool) {
    for k in ["gridSpan", "rowSpan"] {
        doc.remove_attr(tc, NS_NONE, k);
    }
    set_flag(doc, tc, "hMerge", right);
    set_flag(doc, tc, "vMerge", below);
}

fn texts_of(v: Option<&Value>, n: usize, what: &str, other: &str) -> Result<Option<Vec<String>>> {
    let Some(v) = v.filter(|v| !v.is_null()) else {
        return Ok(None);
    };
    let a = v.as_array().ok_or_else(|| {
        invalid(format!(
            "\"values\" must be a list of cell texts, one per {what}"
        ))
        .at("values")
    })?;
    if a.len() != n {
        return Err(invalid(format!(
            "\"values\" has {} item(s) but the table has {n} {other}; give one per {what} (\"\" for an empty cell)",
            a.len()
        ))
        .at("values"));
    }
    a.iter()
        .enumerate()
        .map(|(i, x)| match x {
            Value::Null => Ok(String::new()),
            Value::String(s) => Ok(s.clone()),
            Value::Number(n) => Ok(n.to_string()),
            Value::Bool(b) => Ok(b.to_string()),
            _ => {
                Err(invalid(format!("values[{i}] must be text or a number"))
                    .at(format!("values[{i}]")))
            }
        })
        .collect::<Result<Vec<_>>>()
        .map(Some)
}

fn line_number(v: &Value, field: &str, letter: char) -> Result<usize> {
    let n = match v {
        Value::Number(n) => n.as_u64(),
        Value::String(s) => s
            .trim()
            .trim_start_matches([letter, letter.to_ascii_uppercase()])
            .parse::<u64>()
            .ok(),
        _ => None,
    };
    match n {
        Some(n) if n >= 1 => Ok(n as usize),
        _ => Err(invalid(format!(
            "\"{field}\" must be a {} number counting from 1 (as in {letter}2 of s3/shape:9/r2/c1); got {v}",
            if letter == 'r' { "row" } else { "column" }
        ))
        .at(field.to_string())),
    }
}

fn line_list(doc: &XmlDoc, g: &Grid, rows: bool) -> String {
    if rows {
        g.cells
            .iter()
            .enumerate()
            .take(12)
            .map(|(i, r)| {
                let t = r
                    .iter()
                    .map(|&c| cell_text(doc, c))
                    .find(|t| !t.is_empty())
                    .unwrap_or_default();
                format!("{} '{}'", i + 1, crate::address::clip(&t, 24))
            })
            .collect::<Vec<_>>()
            .join(", ")
    } else {
        (0..g.cols.len())
            .take(12)
            .map(|c| {
                let t = g
                    .cells
                    .iter()
                    .map(|r| cell_text(doc, r[c]))
                    .find(|t| !t.is_empty())
                    .unwrap_or_default();
                format!("{} '{}'", c + 1, crate::address::clip(&t, 24))
            })
            .collect::<Vec<_>>()
            .join(", ")
    }
}

fn out_of_range(
    doc: &XmlDoc,
    g: &Grid,
    label: &str,
    field: &str,
    n: usize,
    rows: bool,
) -> lumeo_core::Refusal {
    let (count, what) = if rows {
        (g.rows.len(), "rows")
    } else {
        (g.cols.len(), "columns")
    };
    invalid(format!(
        "{label} has {count} {what}, so there is no {} {n}. Its {what}: {}",
        &what[..what.len() - 1],
        line_list(doc, g, rows)
    ))
    .at(field.to_string())
}

/// The table a target names, refusing other shapes.
fn table_target(engine: &PptxEngine, op: &Value) -> Result<ShapeTarget> {
    let t = engine.resolve_shape_target(&op["target"], op, "target")?;
    if t.shape().kind != Kind::Table {
        let mut r = invalid(format!(
            "{} ('{}') is a {}, not a table",
            t.label(),
            t.shape().name,
            t.shape().kind.as_str()
        ))
        .at("target");
        for s in t
            .tree
            .shapes
            .iter()
            .filter(|s| s.kind == Kind::Table)
            .take(6)
        {
            let mut fixed = op.clone();
            fixed["target"] = json!(format!("{}/{}", t.place.label, s.key()));
            r = r.with_option(FixOption::ops(
                format!("Use the table {}/{} ('{}')", t.place.label, s.key(), s.name),
                vec![fixed],
            ));
        }
        return Err(r);
    }
    Ok(t)
}

/// Where a new line goes: (index of the new line, index of the format line).
fn placement(
    doc: &XmlDoc,
    g: &Grid,
    op: &Value,
    label: &str,
    rows: bool,
) -> Result<(usize, usize)> {
    let letter = if rows { 'r' } else { 'c' };
    let count = if rows { g.rows.len() } else { g.cols.len() };
    let after = op.get("after").filter(|v| !v.is_null());
    let before = op.get("before").filter(|v| !v.is_null());
    let (at, fmt) = match (after, before) {
        (Some(a), None) => {
            let n = line_number(a, "after", letter)?;
            if n > count {
                return Err(out_of_range(doc, g, label, "after", n, rows));
            }
            (n, n - 1)
        }
        (None, Some(b)) => {
            let n = line_number(b, "before", letter)?;
            if n > count {
                return Err(out_of_range(doc, g, label, "before", n, rows));
            }
            (n - 1, n - 1)
        }
        _ => {
            let mut a = op.clone();
            if let Some(o) = a.as_object_mut() {
                o.remove("before");
            }
            a["after"] = json!(count);
            return Err(invalid(format!(
                "give exactly one of \"after\" or \"before\": the {} number the new one goes next to (1 to {count})",
                if rows { "row" } else { "column" }
            ))
            .at("after")
            .with_option(FixOption::ops("Add it at the end", vec![a])));
        }
    };
    let fmt = match op.get("format_from").filter(|v| !v.is_null()) {
        Some(v) => {
            let n = line_number(v, "format_from", letter)?;
            if n > count {
                return Err(out_of_range(doc, g, label, "format_from", n, rows));
            }
            n - 1
        }
        None => fmt,
    };
    Ok((at, fmt))
}

/// A fresh value for the `a16:rowId` / `a16:colId` extensions of a copied
/// row or column (they must be unique in the table).
fn fresh_ext_ids(doc: &mut XmlDoc, tbl: NodeId, node: NodeId, local: &str) {
    let max = doc
        .descendants(tbl)
        .into_iter()
        .filter(|&n| doc.local(n) == local)
        .filter_map(|n| attr_num(doc, n, "val"))
        .max()
        .unwrap_or(0);
    let mine: Vec<NodeId> = doc
        .descendants(node)
        .into_iter()
        .filter(|&n| doc.local(n) == local)
        .collect();
    for (k, n) in mine.into_iter().enumerate() {
        doc.set_attr(n, NS_NONE, "val", "", &(max + 1 + k as i64).to_string());
    }
}

/// Copy `template` (an `a:tc`) without its merge attributes and put it
/// before `before` in `row` (at the end when None). Its text is set after
/// it is in place, so new runs see the namespaces the file declares.
fn place_cell(doc: &mut XmlDoc, template: NodeId, row: NodeId, before: Option<NodeId>) -> NodeId {
    let tc = doc.deep_clone(template);
    for k in MERGE_ATTRS {
        doc.remove_attr(tc, NS_NONE, k);
    }
    match before {
        Some(b) => doc.insert_before(b, tc),
        None => {
            let ext = doc.elements(row).find(|&n| doc.local(n) == "extLst");
            match ext {
                Some(e) => doc.insert_before(e, tc),
                None => doc.append(row, tc),
            }
        }
    }
    tc
}

/// Set a cell's text (one paragraph; `\n` is a line break), keeping the
/// formatting its paragraph and runs had.
fn set_cell_text(doc: &mut XmlDoc, tc: NodeId, text: &str) -> Result<()> {
    let body = match doc.child(tc, A, "txBody") {
        Some(b) => b,
        None => {
            if text.is_empty() {
                return Ok(());
            }
            let b = doc.new_element(tc, A, "txBody", "a");
            for local in ["bodyPr", "lstStyle", "p"] {
                let e = doc.new_element(tc, A, local, "a");
                doc.append(b, e);
            }
            doc.insert(tc, 0, b);
            b
        }
    };
    set_paragraphs(doc, body, &[NewPara::Text(text.to_string())])?;
    Ok(())
}

fn frame_ext(doc: &XmlDoc, frame: NodeId) -> Option<NodeId> {
    let x = doc.child(frame, P, "xfrm")?;
    doc.elements(x).find(|&n| doc.local(n) == "ext")
}

/// Grow (or shrink) the frame by `dx`/`dy` EMU so it stays the size of its
/// grid. Returns (before, after) extents.
fn resize_frame(
    doc: &mut XmlDoc,
    frame: NodeId,
    dx: i64,
    dy: i64,
) -> Option<((i64, i64), (i64, i64))> {
    let ext = frame_ext(doc, frame)?;
    let cx = attr_num(doc, ext, "cx")?;
    let cy = attr_num(doc, ext, "cy")?;
    let (ncx, ncy) = ((cx + dx).max(0), (cy + dy).max(0));
    doc.set_attr(ext, NS_NONE, "cx", "", &ncx.to_string());
    doc.set_attr(ext, NS_NONE, "cy", "", &ncy.to_string());
    Some(((cx, cy), (ncx, ncy)))
}

/// A warning when the table now reaches past the slide.
fn bounds_warning(engine: &PptxEngine, t: &ShapeTarget, ctx: &mut OpCtx) -> Result<()> {
    let pres = engine.pres()?;
    let Some((sw, sh)) = pres.slide_size else {
        return Ok(());
    };
    let doc = engine.doc(&t.place.part)?;
    let Some(tree) = crate::shapes::tree(&doc) else {
        return Ok(());
    };
    let Some(i) = tree.index_of(t.shape().node) else {
        return Ok(());
    };
    let Some(rect) = tree.shapes[i].xfrm.and_then(|x| x.rect()) else {
        return Ok(());
    };
    let mut approx = false;
    let Some((x, y, cx, cy)) = tree.to_slide_space(i, rect, &mut approx) else {
        return Ok(());
    };
    let (right, bottom) = (x + cx - sw, y + cy - sh);
    if right > 0 || bottom > 0 {
        let mut parts = vec![];
        if right > 0 {
            parts.push(format!("{:.2} in past the right edge", inches(right)));
        }
        if bottom > 0 {
            parts.push(format!("{:.2} in past the bottom", inches(bottom)));
        }
        ctx.warn(format!(
            "{} now reaches {} of the slide; move it or make it smaller with set_geometry, or narrow its lines",
            t.label(),
            parts.join(" and ")
        ));
    }
    Ok(())
}

fn insert_table_row(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let t = table_target(engine, op)?;
    let label = t.label();
    let part = t.place.part.clone();
    let frame = t.shape().node;
    let doc = engine.doc(&part)?;
    let g = grid(&doc, frame, &label)?;
    let (at, fmt) = placement(&doc, &g, op, &label, true)?;
    let values = texts_of(op.get("values"), g.cols.len(), "column", "columns")?;
    let height = match op.get("height").filter(|v| !v.is_null()) {
        Some(v) => parse_length(v, "height")?,
        None => attr_num(&doc, g.rows[fmt], "h").unwrap_or(370840),
    };
    if height <= 0 {
        return Err(invalid("height must be larger than 0").at("height"));
    }
    // merges the new row falls strictly inside grow over it
    let growing: Vec<Span> = spans(&doc, &g)
        .into_iter()
        .filter(|s| s.rows > 1 && s.r < at && at < s.r + s.rows)
        .collect();
    let covered = |c: usize| growing.iter().find(|s| c >= s.c && c < s.c + s.cols);
    if let Some(v) = &values {
        for (c, text) in v.iter().enumerate() {
            if let (Some(s), false) = (covered(c), text.is_empty()) {
                return Err(invalid(format!(
                    "values[{c}] is '{text}', but the new row's cell in column {} is covered by the merged cell r{}/c{}, which grows over the new row; give \"\" there",
                    c + 1,
                    s.r + 1,
                    s.c + 1
                ))
                .at(format!("values[{c}]")));
            }
        }
    }
    drop(doc);
    let doc = engine.doc_mut(&part)?;
    let template = g.rows[fmt];
    let tr = doc.shallow_clone(template);
    doc.set_attr(tr, NS_NONE, "h", "", &height.to_string());
    match g.rows.get(at) {
        Some(&next) => doc.insert_before(next, tr),
        None => doc.insert_after(*g.rows.last().expect("a table has rows"), tr),
    }
    for c in 0..g.cols.len() {
        let tc = place_cell(doc, g.cells[fmt][c], tr, None);
        match covered(c) {
            Some(s) => {
                cover(doc, tc, c > s.c, true);
                set_cell_text(doc, tc, "")?;
            }
            None => {
                let text = values.as_ref().map_or("", |v| v[c].as_str());
                set_cell_text(doc, tc, text)?;
            }
        }
    }
    let row_ext = doc.elements(template).find(|&n| doc.local(n) == "extLst");
    if let Some(ext) = row_ext {
        let e = doc.deep_clone(ext);
        doc.append(tr, e);
        fresh_ext_ids(doc, g.tbl, tr, "rowId");
    }
    for s in &growing {
        let origin = g.cells[s.r][s.c];
        set_span_attr(doc, origin, "rowSpan", s.rows + 1);
        ctx.side_effect(
            format!("{label}/r{}/c{}", s.r + 1, s.c + 1),
            "merge_extended",
            Some(json!(format!("{} rows", s.rows))),
            Some(json!(format!("{} rows", s.rows + 1))),
        );
    }
    let sizes = resize_frame(doc, frame, 0, height);
    ctx.requested(
        format!("{label}/r{}", at + 1),
        "row_inserted",
        None,
        Some(json!({
            "values": values.clone().unwrap_or_else(|| vec![String::new(); g.cols.len()]),
            "format_from": format!("r{}", fmt + 1),
            "height": inches(height),
        })),
    );
    if at < g.rows.len() {
        ctx.shifted(
            label.clone(),
            "rows_renumbered",
            Some(json!(format!("r{}..r{}", at + 1, g.rows.len()))),
            Some(json!(format!("r{}..r{}", at + 2, g.rows.len() + 1))),
        );
    }
    if let Some((b, a)) = sizes {
        ctx.side_effect(
            label.clone(),
            "frame_height",
            Some(json!(inches(b.1))),
            Some(json!(inches(a.1))),
        );
    }
    bounds_warning(engine, &t, ctx)
}

fn insert_table_column(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let t = table_target(engine, op)?;
    let label = t.label();
    let part = t.place.part.clone();
    let frame = t.shape().node;
    let doc = engine.doc(&part)?;
    let g = grid(&doc, frame, &label)?;
    let (at, fmt) = placement(&doc, &g, op, &label, false)?;
    let values = texts_of(op.get("values"), g.rows.len(), "row", "rows")?;
    let width = match op.get("width").filter(|v| !v.is_null()) {
        Some(v) => parse_length(v, "width")?,
        None => attr_num(&doc, g.cols[fmt], "w").unwrap_or(914400),
    };
    if width <= 0 {
        return Err(invalid("width must be larger than 0").at("width"));
    }
    let growing: Vec<Span> = spans(&doc, &g)
        .into_iter()
        .filter(|s| s.cols > 1 && s.c < at && at < s.c + s.cols)
        .collect();
    let covered = |r: usize| growing.iter().find(|s| r >= s.r && r < s.r + s.rows);
    if let Some(v) = &values {
        for (r, text) in v.iter().enumerate() {
            if let (Some(s), false) = (covered(r), text.is_empty()) {
                return Err(invalid(format!(
                    "values[{r}] is '{text}', but the new column's cell in row {} is covered by the merged cell r{}/c{}, which grows over the new column; give \"\" there",
                    r + 1,
                    s.r + 1,
                    s.c + 1
                ))
                .at(format!("values[{r}]")));
            }
        }
    }
    drop(doc);
    let doc = engine.doc_mut(&part)?;
    let col = doc.deep_clone(g.cols[fmt]);
    doc.set_attr(col, NS_NONE, "w", "", &width.to_string());
    match g.cols.get(at) {
        Some(&next) => doc.insert_before(next, col),
        None => doc.insert_after(*g.cols.last().expect("a table has columns"), col),
    }
    fresh_ext_ids(doc, g.tbl, col, "colId");
    for r in 0..g.rows.len() {
        let before = g.cells[r].get(at).copied();
        let tc = place_cell(doc, g.cells[r][fmt], g.rows[r], before);
        match covered(r) {
            Some(s) => {
                cover(doc, tc, true, r > s.r);
                set_cell_text(doc, tc, "")?;
            }
            None => {
                let text = values.as_ref().map_or("", |v| v[r].as_str());
                set_cell_text(doc, tc, text)?;
            }
        }
    }
    for s in &growing {
        let origin = g.cells[s.r][s.c];
        set_span_attr(doc, origin, "gridSpan", s.cols + 1);
        ctx.side_effect(
            format!("{label}/r{}/c{}", s.r + 1, s.c + 1),
            "merge_extended",
            Some(json!(format!("{} columns", s.cols))),
            Some(json!(format!("{} columns", s.cols + 1))),
        );
    }
    let sizes = resize_frame(doc, frame, width, 0);
    ctx.requested(
        format!("{label}/c{}", at + 1),
        "column_inserted",
        None,
        Some(json!({
            "values": values.clone().unwrap_or_else(|| vec![String::new(); g.rows.len()]),
            "format_from": format!("c{}", fmt + 1),
            "width": inches(width),
        })),
    );
    if at < g.cols.len() {
        ctx.shifted(
            label.clone(),
            "columns_renumbered",
            Some(json!(format!("c{}..c{}", at + 1, g.cols.len()))),
            Some(json!(format!("c{}..c{}", at + 2, g.cols.len() + 1))),
        );
    }
    if let Some((b, a)) = sizes {
        ctx.side_effect(
            label.clone(),
            "frame_width",
            Some(json!(inches(b.0))),
            Some(json!(inches(a.0))),
        );
    }
    // a merge that ends where the column went in is not extended: say so
    let touching: Vec<String> = {
        let d = engine.doc(&part)?;
        let g2 = grid(&d, frame, &label)?;
        spans(&d, &g2)
            .into_iter()
            .filter(|s| s.cols > 1 && (s.c + s.cols == at || s.c == at + 1))
            .map(|s| format!("r{}/c{}", s.r + 1, s.c + 1))
            .collect()
    };
    if !touching.is_empty() {
        ctx.warn(format!(
            "the merged cell(s) {} of {label} end beside the new column and were not extended over it; to extend one, merge_table_cells from its first cell to the new column",
            touching.join(", ")
        ));
    }
    bounds_warning(engine, &t, ctx)
}

/// Move a merge's origin from `from` to `to` (the cell after it), keeping
/// the merged cell's text and formatting.
fn move_origin(doc: &mut XmlDoc, from: NodeId, to: NodeId, rows: usize, cols: usize) {
    for local in ["txBody", "tcPr"] {
        let src = doc.child(from, A, local);
        let dst = doc.child(to, A, local);
        if let Some(s) = src {
            let copy = doc.deep_clone(s);
            match dst {
                Some(d) => {
                    doc.insert_before(d, copy);
                    doc.detach(d);
                }
                None => {
                    if local == "txBody" {
                        doc.insert(to, 0, copy);
                    } else {
                        let ext = doc.elements(to).find(|&n| doc.local(n) == "extLst");
                        match ext {
                            Some(e) => doc.insert_before(e, copy),
                            None => doc.append(to, copy),
                        }
                    }
                }
            }
        }
    }
    for k in MERGE_ATTRS {
        doc.remove_attr(to, NS_NONE, k);
    }
    set_span_attr(doc, to, "rowSpan", rows);
    set_span_attr(doc, to, "gridSpan", cols);
}

fn delete_table_row(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let t = table_target(engine, op)?;
    let label = t.label();
    let part = t.place.part.clone();
    let frame = t.shape().node;
    let doc = engine.doc(&part)?;
    let g = grid(&doc, frame, &label)?;
    let n = line_number(&op["row"], "row", 'r')?;
    if n > g.rows.len() {
        return Err(out_of_range(&doc, &g, &label, "row", n, true));
    }
    if g.rows.len() == 1 {
        return Err(invalid(format!(
            "{label} has one row; delete the table with delete_shape instead"
        ))
        .at("row")
        .with_option(FixOption::ops(
            "Delete the table",
            vec![json!({"op": "delete_shape", "target": label})],
        )));
    }
    let d = n - 1;
    let text: Vec<String> = g.cells[d].iter().map(|&c| cell_text(&doc, c)).collect();
    let h = attr_num(&doc, g.rows[d], "h").unwrap_or(0);
    let sp = spans(&doc, &g);
    drop(doc);
    let doc = engine.doc_mut(&part)?;
    for s in sp
        .iter()
        .filter(|s| s.rows > 1 && s.r <= d && d < s.r + s.rows)
    {
        if s.r == d {
            let to = g.cells[d + 1][s.c];
            move_origin(doc, g.cells[d][s.c], to, s.rows - 1, s.cols);
            for &tc in &g.cells[d + 1][s.c + 1..s.c + s.cols] {
                cover(doc, tc, true, false);
            }
            ctx.side_effect(
                format!("{label}/r{}/c{}", d + 2, s.c + 1),
                "merge_moved",
                Some(json!(format!("merged cell r{}/c{}", d + 1, s.c + 1))),
                Some(json!(format!(
                    "starts at r{}/c{} (now r{}/c{})",
                    d + 2,
                    s.c + 1,
                    d + 1,
                    s.c + 1
                ))),
            );
        } else {
            set_span_attr(doc, g.cells[s.r][s.c], "rowSpan", s.rows - 1);
            ctx.side_effect(
                format!("{label}/r{}/c{}", s.r + 1, s.c + 1),
                "merge_shrunk",
                Some(json!(format!("{} rows", s.rows))),
                Some(json!(format!("{} rows", s.rows - 1))),
            );
        }
    }
    doc.detach(g.rows[d]);
    let sizes = resize_frame(doc, frame, 0, -h);
    ctx.requested(
        format!("{label}/r{n}"),
        "row_deleted",
        Some(json!(text)),
        None,
    );
    if n < g.rows.len() {
        ctx.shifted(
            label.clone(),
            "rows_renumbered",
            Some(json!(format!("r{}..r{}", n + 1, g.rows.len()))),
            Some(json!(format!("r{}..r{}", n, g.rows.len() - 1))),
        );
    }
    if let Some((b, a)) = sizes {
        ctx.side_effect(
            label,
            "frame_height",
            Some(json!(inches(b.1))),
            Some(json!(inches(a.1))),
        );
    }
    Ok(())
}

fn delete_table_column(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let t = table_target(engine, op)?;
    let label = t.label();
    let part = t.place.part.clone();
    let frame = t.shape().node;
    let doc = engine.doc(&part)?;
    let g = grid(&doc, frame, &label)?;
    let n = line_number(&op["column"], "column", 'c')?;
    if n > g.cols.len() {
        return Err(out_of_range(&doc, &g, &label, "column", n, false));
    }
    if g.cols.len() == 1 {
        return Err(invalid(format!(
            "{label} has one column; delete the table with delete_shape instead"
        ))
        .at("column")
        .with_option(FixOption::ops(
            "Delete the table",
            vec![json!({"op": "delete_shape", "target": label})],
        )));
    }
    let d = n - 1;
    let text: Vec<String> = g.cells.iter().map(|r| cell_text(&doc, r[d])).collect();
    let w = attr_num(&doc, g.cols[d], "w").unwrap_or(0);
    let sp = spans(&doc, &g);
    drop(doc);
    let doc = engine.doc_mut(&part)?;
    for s in sp
        .iter()
        .filter(|s| s.cols > 1 && s.c <= d && d < s.c + s.cols)
    {
        if s.c == d {
            let to = g.cells[s.r][d + 1];
            move_origin(doc, g.cells[s.r][d], to, s.rows, s.cols - 1);
            for row in &g.cells[s.r + 1..s.r + s.rows] {
                cover(doc, row[d + 1], false, true);
            }
            ctx.side_effect(
                format!("{label}/r{}/c{}", s.r + 1, d + 2),
                "merge_moved",
                Some(json!(format!("merged cell r{}/c{}", s.r + 1, d + 1))),
                Some(json!(format!(
                    "starts at r{}/c{} (now r{}/c{})",
                    s.r + 1,
                    d + 2,
                    s.r + 1,
                    d + 1
                ))),
            );
        } else {
            set_span_attr(doc, g.cells[s.r][s.c], "gridSpan", s.cols - 1);
            ctx.side_effect(
                format!("{label}/r{}/c{}", s.r + 1, s.c + 1),
                "merge_shrunk",
                Some(json!(format!("{} columns", s.cols))),
                Some(json!(format!("{} columns", s.cols - 1))),
            );
        }
    }
    for row in &g.cells {
        doc.detach(row[d]);
    }
    doc.detach(g.cols[d]);
    let sizes = resize_frame(doc, frame, -w, 0);
    ctx.requested(
        format!("{label}/c{n}"),
        "column_deleted",
        Some(json!(text)),
        None,
    );
    if n < g.cols.len() {
        ctx.shifted(
            label.clone(),
            "columns_renumbered",
            Some(json!(format!("c{}..c{}", n + 1, g.cols.len()))),
            Some(json!(format!("c{}..c{}", n, g.cols.len() - 1))),
        );
    }
    if let Some((b, a)) = sizes {
        ctx.side_effect(
            label,
            "frame_width",
            Some(json!(inches(b.0))),
            Some(json!(inches(a.0))),
        );
    }
    Ok(())
}

/// `r2/c3` (also a full cell address `s3/shape:9/r2/c3`) -> (row, column), 1-based.
fn parse_cell_ref(v: &Value, field: &str) -> Result<(usize, usize)> {
    let bad = || {
        invalid(format!(
            "\"{field}\" must be a cell like \"r2/c3\" (row 2, column 3); got {v}"
        ))
        .at(field.to_string())
    };
    let s = v.as_str().ok_or_else(bad)?;
    let parts: Vec<&str> = s.trim().split('/').collect();
    if parts.len() < 2 {
        return Err(bad());
    }
    let (r, c) = (parts[parts.len() - 2], parts[parts.len() - 1]);
    let num = |x: &str, p: char| {
        x.strip_prefix(p)
            .or_else(|| x.strip_prefix(p.to_ascii_uppercase()))
            .and_then(|d| d.parse::<usize>().ok())
            .filter(|&n| n >= 1)
    };
    match (num(r, 'r'), num(c, 'c')) {
        (Some(r), Some(c)) => Ok((r, c)),
        _ => Err(bad()),
    }
}

fn merge_table_cells(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let t = table_target(engine, op)?;
    let label = t.label();
    let part = t.place.part.clone();
    let frame = t.shape().node;
    let (fr, fc) = parse_cell_ref(&op["from"], "from")?;
    let (tr, tcn) = parse_cell_ref(&op["to"], "to")?;
    let doc = engine.doc(&part)?;
    let g = grid(&doc, frame, &label)?;
    for (field, r, c) in [("from", fr, fc), ("to", tr, tcn)] {
        if r > g.rows.len() || c > g.cols.len() {
            return Err(invalid(format!(
                "{label} has {} rows and {} columns, so there is no cell r{r}/c{c}",
                g.rows.len(),
                g.cols.len()
            ))
            .at(field));
        }
    }
    let (mut r1, mut r2) = (fr.min(tr) - 1, fr.max(tr) - 1);
    let (mut c1, mut c2) = (fc.min(tcn) - 1, fc.max(tcn) - 1);
    if r1 == r2 && c1 == c2 {
        return Err(invalid(
            "\"from\" and \"to\" name the same cell; a merge needs two or more cells",
        )
        .at("to"));
    }
    let sp = spans(&doc, &g);
    // a merge the rectangle cuts through: refuse with the rectangle that covers it
    let inside = |s: &Span, r1: usize, r2: usize, c1: usize, c2: usize| {
        s.r >= r1 && s.r + s.rows - 1 <= r2 && s.c >= c1 && s.c + s.cols - 1 <= c2
    };
    let apart = |s: &Span, r1: usize, r2: usize, c1: usize, c2: usize| {
        s.r > r2 || s.r + s.rows - 1 < r1 || s.c > c2 || s.c + s.cols - 1 < c1
    };
    let cut: Vec<Span> = sp
        .iter()
        .filter(|s| !inside(s, r1, r2, c1, c2) && !apart(s, r1, r2, c1, c2))
        .copied()
        .collect();
    if !cut.is_empty() {
        let (or1, or2, oc1, oc2) = (r1, r2, c1, c2);
        loop {
            let mut grew = false;
            for s in &sp {
                if !apart(s, r1, r2, c1, c2) && !inside(s, r1, r2, c1, c2) {
                    r1 = r1.min(s.r);
                    c1 = c1.min(s.c);
                    r2 = r2.max(s.r + s.rows - 1);
                    c2 = c2.max(s.c + s.cols - 1);
                    grew = true;
                }
            }
            if !grew {
                break;
            }
        }
        let mut fixed = op.clone();
        fixed["from"] = json!(format!("r{}/c{}", r1 + 1, c1 + 1));
        fixed["to"] = json!(format!("r{}/c{}", r2 + 1, c2 + 1));
        return Err(invalid(format!(
            "r{}/c{}:r{}/c{} cuts through the merged cell {}; a merge must take a merged cell whole",
            or1 + 1,
            oc1 + 1,
            or2 + 1,
            oc2 + 1,
            cut.iter()
                .map(|s| format!("r{}/c{} ({}x{})", s.r + 1, s.c + 1, s.rows, s.cols))
                .collect::<Vec<_>>()
                .join(", ")
        ))
        .at("to")
        .with_option(FixOption::ops("Merge the rectangle that covers it", vec![fixed])));
    }
    let want = Span {
        r: r1,
        c: c1,
        rows: r2 - r1 + 1,
        cols: c2 - c1 + 1,
    };
    if sp.contains(&want) {
        return Err(invalid(format!(
            "r{}/c{}:r{}/c{} is already one merged cell",
            r1 + 1,
            c1 + 1,
            r2 + 1,
            c2 + 1
        ))
        .at("to"));
    }
    let before: Vec<String> = sp
        .iter()
        .filter(|s| inside(s, r1, r2, c1, c2))
        .map(|s| format!("r{}/c{} ({}x{})", s.r + 1, s.c + 1, s.rows, s.cols))
        .collect();
    // texts of covered cells (a merged cell's covered cells have none of their own)
    let mut moved: Vec<(usize, usize, String)> = vec![];
    for (r, row) in g.cells.iter().enumerate().take(r2 + 1).skip(r1) {
        for (c, &tc) in row.iter().enumerate().take(c2 + 1).skip(c1) {
            if (r, c) == (r1, c1) {
                continue;
            }
            let covered_old = sp.iter().any(|s| s.contains(r, c) && (s.r, s.c) != (r, c));
            if covered_old {
                continue;
            }
            let text = cell_text(&doc, tc);
            if !text.is_empty() {
                moved.push((r, c, text));
            }
        }
    }
    drop(doc);
    let doc = engine.doc_mut(&part)?;
    let origin = g.cells[r1][c1];
    if !moved.is_empty() {
        let origin_empty = cell_text(doc, origin).is_empty();
        let body = match doc.child(origin, A, "txBody") {
            Some(b) => b,
            None => {
                set_cell_text(doc, origin, " ")?;
                let b = doc.child(origin, A, "txBody").expect("just made");
                set_paragraphs(doc, b, &[NewPara::Text(String::new())])?;
                b
            }
        };
        let mut first = true;
        for (r, c, _) in &moved {
            let src = g.cells[*r][*c];
            let Some(sb) = doc.child(src, A, "txBody") else {
                continue;
            };
            let ps: Vec<NodeId> = doc.elements(sb).filter(|&n| doc.is(n, A, "p")).collect();
            if first && origin_empty {
                let old: Vec<NodeId> = doc.elements(body).filter(|&n| doc.is(n, A, "p")).collect();
                for o in old {
                    doc.detach(o);
                }
            }
            first = false;
            for p in ps {
                let copy = doc.deep_clone(p);
                let last = doc.elements(body).rfind(|&n| doc.is(n, A, "p"));
                match last {
                    Some(l) => doc.insert_after(l, copy),
                    None => doc.append(body, copy),
                }
            }
            set_cell_text(doc, src, "")?;
        }
    }
    for (r, row) in g.cells.iter().enumerate().take(r2 + 1).skip(r1) {
        for (c, &tc) in row.iter().enumerate().take(c2 + 1).skip(c1) {
            if (r, c) == (r1, c1) {
                doc.remove_attr(tc, NS_NONE, "hMerge");
                doc.remove_attr(tc, NS_NONE, "vMerge");
                set_span_attr(doc, tc, "gridSpan", want.cols);
                set_span_attr(doc, tc, "rowSpan", want.rows);
            } else {
                cover(doc, tc, c > c1, r > r1);
            }
        }
    }
    ctx.requested(
        format!("{label}/r{}/c{}", r1 + 1, c1 + 1),
        "cells_merged",
        if before.is_empty() {
            None
        } else {
            Some(json!(before))
        },
        Some(json!(format!(
            "r{}/c{}:r{}/c{} ({} rows x {} columns)",
            r1 + 1,
            c1 + 1,
            r2 + 1,
            c2 + 1,
            want.rows,
            want.cols
        ))),
    );
    for (r, c, text) in moved {
        ctx.side_effect(
            format!("{label}/r{}/c{}", r + 1, c + 1),
            "text_moved_into_merge",
            Some(json!(text)),
            Some(json!(format!("r{}/c{}", r1 + 1, c1 + 1))),
        );
    }
    Ok(())
}
