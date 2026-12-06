//! Cell edits in a chart's embedded workbook: values, shared strings, the
//! sheet's dimension and the Excel tables (list objects) over the data.
//!
//! The workbook is its own zip package inside the deck. Only the worksheet,
//! the shared strings and a table part that covered the old data are
//! rewritten; every other entry of the workbook is copied as it was.

use crate::read::charts::{cell_name, cell_text, parse_cell, parse_part, Book, Rect, X};
use crate::{unsupported, PptxEngine};
use lumeo_core::rels::relationships;
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::Result;
use std::collections::{BTreeMap, BTreeSet};

use crate::names::NS_NONE;

/// A value to write in a cell.
#[derive(Debug, Clone, PartialEq)]
pub(super) enum Val {
    Str(String),
    Num(f64),
    Empty,
}

/// A table resized: (part, old range, new range, its edited tree).
pub(super) type Resized = (String, String, String, XmlDoc);

/// One worksheet of an embedded workbook, being edited.
pub(super) struct Sheet {
    pub part: String,
    doc: XmlDoc,
    data: NodeId,
    shared: Option<(String, XmlDoc, Vec<String>)>,
    shared_changed: bool,
    touched_rows: BTreeSet<u32>,
}

fn attr_u32(doc: &XmlDoc, n: NodeId, k: &str) -> Option<u32> {
    doc.attr(n, NS_NONE, k).and_then(|v| v.trim().parse().ok())
}

impl Sheet {
    pub fn open(book: &Book, part: &str) -> Result<Sheet> {
        let doc = parse_part(&book.pkg, part)?;
        let data = doc.child(doc.root(), X, "sheetData").ok_or_else(|| {
            unsupported(format!(
                "the embedded workbook's {part} has no sheetData; it is not a worksheet the engine can write"
            ))
        })?;
        // implicit positions (rows or cells without r) would shift under an insert
        for row in doc.elements(data).filter(|&n| doc.is(n, X, "row")) {
            let implicit = doc.attr(row, NS_NONE, "r").is_none()
                || doc
                    .elements(row)
                    .filter(|&c| doc.is(c, X, "c"))
                    .any(|c| doc.attr(c, NS_NONE, "r").is_none());
            if implicit {
                return Err(unsupported(format!(
                    "the embedded workbook's {part} stores cells without their positions (no r attribute); open the chart's data in PowerPoint once and save, then retry"
                )));
            }
        }
        let shared = match &book.shared_strings {
            Some(p) => {
                let d = parse_part(&book.pkg, p)?;
                let items: Vec<String> = d
                    .elements(d.root())
                    .filter(|&n| d.is(n, X, "si"))
                    .map(|si| crate::read::charts::si_text(&d, si))
                    .collect();
                Some((p.clone(), d, items))
            }
            None => None,
        };
        Ok(Sheet {
            part: part.to_string(),
            doc,
            data,
            shared,
            shared_changed: false,
            touched_rows: BTreeSet::new(),
        })
    }

    fn row(&self, r: u32) -> Option<NodeId> {
        self.doc
            .elements(self.data)
            .filter(|&n| self.doc.is(n, X, "row"))
            .find(|&n| attr_u32(&self.doc, n, "r") == Some(r))
    }

    fn cell(&self, r: u32, c: u32) -> Option<NodeId> {
        let row = self.row(r)?;
        self.doc
            .elements(row)
            .filter(|&n| self.doc.is(n, X, "c"))
            .find(|&n| {
                self.doc
                    .attr(n, NS_NONE, "r")
                    .and_then(|v| parse_cell(&v))
                    .is_some_and(|(_, cc)| cc == c)
            })
    }

    /// The text of a cell as it is now.
    pub fn text(&self, r: u32, c: u32) -> String {
        let shared: &[String] = self.shared.as_ref().map_or(&[], |s| &s.2);
        self.cell(r, c)
            .map(|n| cell_text(&self.doc, n, shared))
            .unwrap_or_default()
    }

    /// The cells with a value outside `rect`, as a short A1 list.
    pub fn filled_outside(&self, rect: Rect) -> String {
        let shared: &[String] = self.shared.as_ref().map_or(&[], |s| &s.2);
        let mut out = vec![];
        for row in self
            .doc
            .elements(self.data)
            .filter(|&n| self.doc.is(n, X, "row"))
        {
            for c in self.doc.elements(row).filter(|&n| self.doc.is(n, X, "c")) {
                let Some((r, cc)) = self.doc.attr(c, NS_NONE, "r").and_then(|v| parse_cell(&v))
                else {
                    continue;
                };
                let inside = r >= rect.r1 && r <= rect.r2 && cc >= rect.c1 && cc <= rect.c2;
                if !inside && !cell_text(&self.doc, c, shared).is_empty() {
                    out.push(cell_name(r, cc));
                }
            }
        }
        let n = out.len();
        if n > 8 {
            out.truncate(8);
            out.push(format!("and {} more", n - 8));
        }
        out.join(", ")
    }

    /// The formula of a cell, if it has one.
    pub fn formula(&self, r: u32, c: u32) -> Option<String> {
        let n = self.cell(r, c)?;
        self.doc.child(n, X, "f").map(|f| self.doc.own_text(f))
    }

    fn row_mut(&mut self, r: u32) -> NodeId {
        if let Some(row) = self.row(r) {
            return row;
        }
        let doc = &mut self.doc;
        let row = doc.new_element(self.data, X, "row", "");
        doc.set_attr(row, NS_NONE, "r", "", &r.to_string());
        let after = doc
            .elements(self.data)
            .filter(|&n| doc.is(n, X, "row"))
            .find(|&n| attr_u32(doc, n, "r").is_some_and(|x| x > r));
        match after {
            Some(a) => doc.insert_before(a, row),
            None => doc.append(self.data, row),
        }
        row
    }

    fn style_of(&self, at: Option<(u32, u32)>) -> Option<String> {
        let (r, c) = at?;
        let n = self.cell(r, c)?;
        self.doc.attr(n, NS_NONE, "s")
    }

    fn cell_mut(&mut self, r: u32, c: u32, like: Option<(u32, u32)>) -> NodeId {
        if let Some(n) = self.cell(r, c) {
            return n;
        }
        let style = self.style_of(like);
        let row = self.row_mut(r);
        let doc = &mut self.doc;
        let cell = doc.new_element(row, X, "c", "");
        doc.set_attr(cell, NS_NONE, "r", "", &cell_name(r, c));
        if let Some(s) = style {
            doc.set_attr(cell, NS_NONE, "s", "", &s);
        }
        let after = doc.elements(row).filter(|&n| doc.is(n, X, "c")).find(|&n| {
            doc.attr(n, NS_NONE, "r")
                .and_then(|v| parse_cell(&v))
                .is_some_and(|(_, cc)| cc > c)
        });
        match after {
            Some(a) => doc.insert_before(a, cell),
            None => {
                // before the row's extLst, if any
                let ext = doc.elements(row).find(|&n| doc.local(n) == "extLst");
                match ext {
                    Some(e) => doc.insert_before(e, cell),
                    None => doc.append(row, cell),
                }
            }
        }
        cell
    }

    fn shared_index(&mut self, text: &str) -> Option<usize> {
        let (_, d, items) = self.shared.as_mut()?;
        if let Some(i) = items.iter().position(|s| s == text) {
            return Some(i);
        }
        let root = d.root();
        let si = d.new_element(root, X, "si", "");
        let t = d.new_element(root, X, "t", "");
        if text.starts_with(char::is_whitespace) || text.ends_with(char::is_whitespace) {
            d.set_attr_q(t, "xml:space", crate::names::NS_XML, "preserve");
        }
        d.set_text(t, text);
        d.append(si, t);
        let ext = d.elements(root).find(|&n| d.local(n) == "extLst");
        match ext {
            Some(e) => d.insert_before(e, si),
            None => d.append(root, si),
        }
        items.push(text.to_string());
        let n = items.len();
        d.set_attr(root, NS_NONE, "uniqueCount", "", &n.to_string());
        self.shared_changed = true;
        Some(n - 1)
    }

    fn bump_count(&mut self, delta: i64) {
        if let Some((_, d, _)) = self.shared.as_mut() {
            let root = d.root();
            if let Some(c) = d
                .attr(root, NS_NONE, "count")
                .and_then(|v| v.parse::<i64>().ok())
            {
                d.set_attr(root, NS_NONE, "count", "", &(c + delta).max(0).to_string());
                self.shared_changed = true;
            }
        }
    }

    fn strip_value(&mut self, cell: NodeId) {
        let was_shared = self.doc.attr(cell, NS_NONE, "t").as_deref() == Some("s");
        let doc = &mut self.doc;
        let kids: Vec<NodeId> = doc
            .elements(cell)
            .filter(|&n| matches!(doc.local(n), "f" | "v" | "is"))
            .collect();
        for k in kids {
            doc.detach(k);
        }
        doc.remove_attr(cell, NS_NONE, "t");
        if was_shared {
            self.bump_count(-1);
        }
    }

    /// Write `val` at (r, c). A new cell takes the style of `like`.
    pub fn write(&mut self, r: u32, c: u32, val: &Val, like: Option<(u32, u32)>) {
        if self.cell(r, c).is_none() && *val == Val::Empty {
            return;
        }
        let cell = self.cell_mut(r, c, like);
        self.strip_value(cell);
        self.touched_rows.insert(r);
        match val {
            Val::Empty => {}
            Val::Num(x) => {
                let doc = &mut self.doc;
                let v = doc.new_element(cell, X, "v", "");
                doc.set_text(v, &crate::read::charts::number_text(*x));
                insert_value(doc, cell, v);
            }
            Val::Str(s) => match self.shared_index(s) {
                Some(i) => {
                    let doc = &mut self.doc;
                    doc.set_attr(cell, NS_NONE, "t", "", "s");
                    let v = doc.new_element(cell, X, "v", "");
                    doc.set_text(v, &i.to_string());
                    insert_value(doc, cell, v);
                    self.bump_count(1);
                }
                None => {
                    let doc = &mut self.doc;
                    doc.set_attr(cell, NS_NONE, "t", "", "inlineStr");
                    let is = doc.new_element(cell, X, "is", "");
                    let t = doc.new_element(cell, X, "t", "");
                    if s.starts_with(char::is_whitespace) || s.ends_with(char::is_whitespace) {
                        doc.set_attr_q(t, "xml:space", crate::names::NS_XML, "preserve");
                    }
                    doc.set_text(t, s);
                    doc.append(is, t);
                    insert_value(doc, cell, is);
                }
            },
        }
    }

    /// Clear a cell's value; a cell with no style is removed.
    pub fn clear(&mut self, r: u32, c: u32) {
        let Some(cell) = self.cell(r, c) else {
            return;
        };
        self.strip_value(cell);
        self.touched_rows.insert(r);
        let styled = self.doc.attr(cell, NS_NONE, "s").is_some();
        if !styled {
            self.doc.detach(cell);
        }
    }

    /// Row spans and the sheet's dimension after the edits.
    fn tidy(&mut self) {
        let doc = &mut self.doc;
        for r in self.touched_rows.clone() {
            let Some(row) = doc
                .elements(self.data)
                .filter(|&n| doc.is(n, X, "row"))
                .find(|&n| attr_u32(doc, n, "r") == Some(r))
            else {
                continue;
            };
            let cols: Vec<u32> = doc
                .elements(row)
                .filter(|&n| doc.is(n, X, "c"))
                .filter_map(|n| doc.attr(n, NS_NONE, "r").and_then(|v| parse_cell(&v)))
                .map(|(_, c)| c)
                .collect();
            let bare = doc
                .try_el(row)
                .is_some_and(|e| e.attrs.iter().all(|a| matches!(a.local(), "r" | "spans")));
            if cols.is_empty() && bare {
                doc.detach(row);
                continue;
            }
            if doc.attr(row, NS_NONE, "spans").is_some() {
                if let (Some(lo), Some(hi)) = (cols.iter().min(), cols.iter().max()) {
                    // spans is a hint; widen it, never narrow what Excel wrote
                    let old = doc.attr(row, NS_NONE, "spans").unwrap_or_default();
                    let (a, b) = old
                        .split_once(':')
                        .and_then(|(a, b)| Some((a.parse::<u32>().ok()?, b.parse::<u32>().ok()?)))
                        .unwrap_or((*lo, *hi));
                    let span = format!("{}:{}", a.min(*lo), b.max(*hi));
                    doc.set_attr(row, NS_NONE, "spans", "", &span);
                }
            }
        }
        let Some(dim) = doc.child(doc.root(), X, "dimension") else {
            return;
        };
        let mut bounds: Option<Rect> = None;
        for row in doc.elements(self.data).filter(|&n| doc.is(n, X, "row")) {
            for c in doc.elements(row).filter(|&n| doc.is(n, X, "c")) {
                let Some((r, cc)) = doc.attr(c, NS_NONE, "r").and_then(|v| parse_cell(&v)) else {
                    continue;
                };
                bounds = Some(match bounds {
                    None => Rect::cell(r, cc),
                    Some(b) => Rect {
                        r1: b.r1.min(r),
                        c1: b.c1.min(cc),
                        r2: b.r2.max(r),
                        c2: b.c2.max(cc),
                    },
                });
            }
        }
        let text = bounds.map_or("A1".to_string(), |b| b.a1());
        doc.set_attr(dim, NS_NONE, "ref", "", &text);
    }

    /// Resize the tables of this sheet whose range was exactly `old` to
    /// `new`, naming their columns after the new header row. Returns
    /// (table part, before, after) for each table resized, and the tables
    /// that overlap the data without matching it (left as they were).
    pub fn resize_tables(
        &self,
        book: &Book,
        old: Rect,
        new: Rect,
    ) -> Result<(Vec<Resized>, Vec<String>)> {
        let mut done = vec![];
        let mut left = vec![];
        for r in relationships(&book.pkg, &self.part)? {
            if r.short_type() != "table" || r.external {
                continue;
            }
            let Some(tp) = r.target_part.clone().filter(|p| book.pkg.has_part(p)) else {
                continue;
            };
            let mut d = parse_part(&book.pkg, &tp)?;
            let root = d.root();
            let Some(have) = d.attr(root, NS_NONE, "ref").and_then(|v| Rect::parse(&v)) else {
                continue;
            };
            let name = d
                .attr(root, NS_NONE, "displayName")
                .or_else(|| d.attr(root, NS_NONE, "name"))
                .unwrap_or_else(|| tp.clone());
            if have != old {
                let overlap = have.r1 <= new.r2.max(old.r2)
                    && have.r2 >= new.r1.min(old.r1)
                    && have.c1 <= new.c2.max(old.c2)
                    && have.c2 >= new.c1.min(old.c1);
                if overlap {
                    left.push(format!("{name} ({})", have.a1()));
                }
                continue;
            }
            if old == new {
                continue;
            }
            d.set_attr(root, NS_NONE, "ref", "", &new.a1());
            if let Some(af) = d.child(root, X, "autoFilter") {
                d.set_attr(af, NS_NONE, "ref", "", &new.a1());
            }
            let header = d
                .attr(root, NS_NONE, "headerRowCount")
                .is_none_or(|v| v.trim() != "0");
            if let Some(cols) = d.child(root, X, "tableColumns") {
                let kids: Vec<NodeId> = d
                    .elements(cols)
                    .filter(|&n| d.is(n, X, "tableColumn"))
                    .collect();
                let want = (new.c2 - new.c1 + 1) as usize;
                let mut max_id = kids
                    .iter()
                    .filter_map(|&k| attr_u32(&d, k, "id"))
                    .max()
                    .unwrap_or(0);
                let mut used: Vec<String> = vec![];
                for k in 0..want {
                    let from_cell = if header {
                        self.text(new.r1, new.c1 + k as u32)
                    } else {
                        String::new()
                    };
                    let kept = kids.get(k).and_then(|&n| d.attr(n, NS_NONE, "name"));
                    let base = if !from_cell.is_empty() {
                        from_cell
                    } else {
                        kept.clone().unwrap_or_else(|| format!("Column{}", k + 1))
                    };
                    let mut nm = base.clone();
                    let mut i = 2;
                    while used.iter().any(|u| u.eq_ignore_ascii_case(&nm)) {
                        nm = format!("{base}{i}");
                        i += 1;
                    }
                    used.push(nm.clone());
                    match kids.get(k) {
                        Some(&n) => d.set_attr(n, NS_NONE, "name", "", &nm),
                        None => {
                            max_id += 1;
                            let n = d.new_element(cols, X, "tableColumn", "");
                            d.set_attr(n, NS_NONE, "id", "", &max_id.to_string());
                            d.set_attr(n, NS_NONE, "name", "", &nm);
                            d.append(cols, n);
                        }
                    }
                }
                for &extra in kids.iter().skip(want) {
                    d.detach(extra);
                }
                if d.attr(cols, NS_NONE, "count").is_some() {
                    d.set_attr(cols, NS_NONE, "count", "", &want.to_string());
                }
            }
            done.push((tp, have.a1(), new.a1(), d));
        }
        Ok((done, left))
    }

    /// Write the edited parts into the workbook package.
    pub fn finish(mut self, book: &mut Book, tables: Vec<Resized>) -> Result<()> {
        self.tidy();
        book.pkg
            .set_part(&self.part, self.doc.serialize().into_bytes())?;
        if self.shared_changed {
            if let Some((p, d, _)) = &self.shared {
                book.pkg.set_part(p, d.serialize().into_bytes())?;
            }
        }
        for (p, _, _, d) in tables {
            book.pkg.set_part(&p, d.serialize().into_bytes())?;
        }
        Ok(())
    }
}

/// Put a value element (`v` or `is`) after a cell's formula and before its
/// extLst.
fn insert_value(doc: &mut XmlDoc, cell: NodeId, v: NodeId) {
    let ext = doc.elements(cell).find(|&n| doc.local(n) == "extLst");
    match ext {
        Some(e) => doc.insert_before(e, v),
        None => doc.append(cell, v),
    }
}

/// The workbook bytes after the edits, written back into the deck.
pub(super) fn store(engine: &mut PptxEngine, part: &str, book: &Book) -> Result<()> {
    let bytes = book.pkg.to_bytes()?;
    engine.package_mut().set_part(part, bytes)
}

/// Cells of a sheet in `rect` whose text is not empty.
pub(super) fn filled(sheet: &Sheet, cells: &BTreeSet<(u32, u32)>) -> BTreeMap<(u32, u32), String> {
    cells
        .iter()
        .filter_map(|&(r, c)| {
            let t = sheet.text(r, c);
            (!t.is_empty()).then_some(((r, c), t))
        })
        .collect()
}
