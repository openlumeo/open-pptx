//! Addressing: how an op or a read names a place in the deck.
//!
//! Addresses (strings):
//! ```text
//! ADDRESS   := CONTAINER [ "/" SHAPE [ "/" PLACE ] ] | SLIDE "/notes" [ "/p" N ]
//! CONTAINER := SLIDE | "layout:" NAME | "master:" N | "master:" N "/layout:" NAME
//! SLIDE     := "s" N                      slide N in show order (1-based)
//! SHAPE     := "shape:" ID                the shape whose p:cNvPr id is ID
//!                                         (inside groups too: groups are
//!                                         containers, not barriers)
//! PLACE     := "p" N                      paragraph N of the shape's text
//!            | "r" R "/c" C [ "/p" N ]    cell (row R, column C) of a table
//! ```
//! `s3/notes` is the speaker notes of slide 3 (the body placeholder of its
//! notes page). Layout names that contain "/" can be written as the
//! `p:cSld` name up to the first "/shape:".
//!
//! Anchors (objects), in op fields such as `target`:
//! ```json
//! {"slide": "s3" | 3 | "3" | "Slide title", // optional
//!  "shape": 7 | "shape:7" | "Shape name" | "notes", // optional
//!  "text": "words to find",              // optional for shape targets
//!  "in": "s3/shape:7/p2",                // optional: an address to search in
//!  "occurrence": 2,                      // optional: the n-th match
//!  "match": "exact" | "normalized"}      // default exact
//! ```
//! A slide named by title matches the title exactly, else (if exactly one
//! slide does) with case, spacing, dashes and quotes folded. A shape named
//! by name must be the only shape with that name on the slide; a name that
//! matches no shape is tried as the shape's text. `"notes"` names the slide's
//! speaker notes. Every anchor must name exactly one place: no match is
//! `target_not_found`, several are `ambiguous_target`; both list the
//! candidates as ready-to-run ops.

use crate::names::{A, NS_NONE, P};
use crate::normalize::{find_all, fold, same_folded, MatchMode};
use crate::pres::{LayoutRef, Pres, SlideRef};
use crate::shapes::{self, Kind, Tree};
use crate::text::{paragraphs, Para};
use crate::{invalid, not_found, refuse, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{FixOption, Refusal, RefusalKind, Result};
use serde_json::{json, Map, Value};
use std::sync::Arc;

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Container {
    /// Slide N (1-based).
    Slide(usize),
    /// The notes page of slide N.
    Notes(usize),
    /// A layout by name, optionally of master N.
    Layout(Option<usize>, String),
    /// Master N (1-based).
    Master(usize),
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Sub {
    None,
    /// Paragraph N (1-based).
    Para(usize),
    /// Table cell (row, column), 1-based.
    Cell(usize, usize),
    /// Paragraph N of a table cell.
    CellPara(usize, usize, usize),
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Address {
    pub container: Container,
    pub shape: Option<u32>,
    pub sub: Sub,
}

fn num_after(s: &str, prefix: char) -> Option<usize> {
    let rest = s.strip_prefix(prefix)?;
    if rest.is_empty() || !rest.chars().all(|c| c.is_ascii_digit()) {
        return None;
    }
    rest.parse().ok().filter(|&n| n > 0)
}

/// `s3` -> 3.
pub fn slide_number(s: &str) -> Option<usize> {
    num_after(s.trim(), 's').or_else(|| num_after(s.trim(), 'S'))
}

fn parse_place(rest: &[&str]) -> Option<Sub> {
    match rest {
        [] => Some(Sub::None),
        [p] => num_after(p, 'p').map(Sub::Para),
        [r, c] => Some(Sub::Cell(num_after(r, 'r')?, num_after(c, 'c')?)),
        [r, c, p] => Some(Sub::CellPara(
            num_after(r, 'r')?,
            num_after(c, 'c')?,
            num_after(p, 'p')?,
        )),
        _ => None,
    }
}

/// Parse an address; None when the string is not one.
pub fn parse_address(s: &str) -> Option<Address> {
    let s = s.trim().trim_matches('/');
    let (container, rest): (Container, &str) = if let Some(after) = s.strip_prefix("layout:") {
        let (name, rest) = match after.find("/shape:") {
            Some(i) => (&after[..i], &after[i + 1..]),
            None => (after, ""),
        };
        if name.trim().is_empty() {
            return None;
        }
        (Container::Layout(None, name.trim().to_string()), rest)
    } else if let Some(after) = s.strip_prefix("master:") {
        let (n, rest) = after.split_once('/').unwrap_or((after, ""));
        let n: usize = n.trim().parse().ok().filter(|&n| n > 0)?;
        if let Some(l) = rest.strip_prefix("layout:") {
            let (name, rest) = match l.find("/shape:") {
                Some(i) => (&l[..i], &l[i + 1..]),
                None => (l, ""),
            };
            (Container::Layout(Some(n), name.trim().to_string()), rest)
        } else {
            (Container::Master(n), rest)
        }
    } else {
        let (head, rest) = s.split_once('/').unwrap_or((s, ""));
        let n = slide_number(head)?;
        if rest == "notes" {
            return Some(Address {
                container: Container::Notes(n),
                shape: None,
                sub: Sub::None,
            });
        }
        if let Some(p) = rest.strip_prefix("notes/") {
            return Some(Address {
                container: Container::Notes(n),
                shape: None,
                sub: Sub::Para(num_after(p, 'p')?),
            });
        }
        (Container::Slide(n), rest)
    };
    if rest.is_empty() {
        return Some(Address {
            container,
            shape: None,
            sub: Sub::None,
        });
    }
    let parts: Vec<&str> = rest.split('/').collect();
    let id: u32 = parts[0].strip_prefix("shape:")?.trim().parse().ok()?;
    Some(Address {
        container,
        shape: Some(id),
        sub: parse_place(&parts[1..])?,
    })
}

/// A resolved container: the part and how to name it.
#[derive(Debug, Clone)]
pub struct Place {
    pub part: String,
    /// `s3`, `s3/notes`, `layout:Title Slide`, `master:1`.
    pub label: String,
    /// The slide (for slides and notes pages).
    pub slide: Option<SlideRef>,
    pub notes: bool,
}

/// A text body somewhere in the deck: a shape's text, a table cell, notes.
#[derive(Debug, Clone)]
pub struct Spot {
    pub part: String,
    /// `p:txBody` / `a:txBody`.
    pub body: NodeId,
    /// `s3/shape:7`, `s3/shape:9/r2/c3`, `s3/notes`.
    pub label: String,
    /// 1-based slide position, when on a slide or its notes.
    pub slide: Option<usize>,
    pub shape_id: Option<u32>,
    pub shape_name: String,
    pub notes: bool,
}

/// A match: paragraph `para` of spot `spot`, bytes `start..end`.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Hit {
    pub spot: usize,
    pub para: usize,
    pub start: usize,
    pub end: usize,
}

/// The spots searched and the matches found in them.
pub struct Search {
    pub spots: Vec<Spot>,
    pub docs: Vec<Arc<XmlDoc>>,
    pub hits: Vec<Hit>,
}

impl Search {
    pub fn paras(&self, spot: usize) -> Vec<Para> {
        paragraphs(&self.docs[spot], self.spots[spot].body)
    }
    pub fn para_text(&self, h: &Hit) -> String {
        self.paras(h.spot)
            .get(h.para)
            .map(|p| p.text.clone())
            .unwrap_or_default()
    }
    /// `s3/shape:7/p2`.
    pub fn address(&self, h: &Hit) -> String {
        format!("{}/p{}", self.spots[h.spot].label, h.para + 1)
    }
}

/// A text anchor or shape anchor, parsed.
#[derive(Debug, Clone, Default)]
pub struct Anchor {
    pub text: Option<String>,
    pub slide: Option<Value>,
    pub shape: Option<Value>,
    pub within: Option<String>,
    pub occurrence: Option<usize>,
    pub mode: Option<MatchMode>,
}

pub const ANCHOR_FIELDS: [&str; 6] = ["text", "slide", "shape", "in", "occurrence", "match"];

impl Anchor {
    /// Parse the anchor in field `field` of an op: an object, or a string
    /// that is an address (`s3/shape:7`) or, failing that, the text.
    pub fn parse(v: &Value, field: &str) -> Result<Anchor> {
        let bad = |why: String| invalid(why).at(field.to_string());
        match v {
            Value::String(s) if s.trim().is_empty() => Err(bad(format!("\"{field}\" is empty"))),
            Value::String(s) => Ok(match parse_address(s) {
                Some(_) => Anchor {
                    within: Some(s.trim().to_string()),
                    ..Anchor::default()
                },
                None => Anchor {
                    text: Some(s.clone()),
                    ..Anchor::default()
                },
            }),
            Value::Number(n) => Err(bad(format!(
                "\"{field}\" is a number ({n}); name a shape as {{\"slide\": \"s1\", \"shape\": {n}}} or an address \"s1/shape:{n}\""
            ))),
            Value::Object(m) => {
                if let Some(k) = m.keys().find(|k| !ANCHOR_FIELDS.contains(&k.as_str())) {
                    return Err(invalid(format!(
                        "unknown field '{k}' in \"{field}\"; an anchor takes {}",
                        ANCHOR_FIELDS.join(", ")
                    ))
                    .at(format!("{field}.{k}")));
                }
                let string = |k: &str| -> Result<Option<String>> {
                    match m.get(k) {
                        None | Some(Value::Null) => Ok(None),
                        Some(Value::String(s)) => Ok(Some(s.clone())),
                        Some(o) => Err(invalid(format!("{field}.{k} must be a string, got {o}"))
                            .at(format!("{field}.{k}"))),
                    }
                };
                let occurrence = match m.get("occurrence") {
                    None | Some(Value::Null) => None,
                    Some(v) => Some(v.as_u64().filter(|&n| n > 0).ok_or_else(|| {
                        invalid(format!("{field}.occurrence is a number from 1"))
                            .at(format!("{field}.occurrence"))
                    })? as usize),
                };
                let mode = match string("match")? {
                    None => None,
                    Some(s) => Some(MatchMode::parse(&s).ok_or_else(|| {
                        invalid(format!(
                            "{field}.match must be \"exact\" or \"normalized\", not \"{s}\""
                        ))
                        .at(format!("{field}.match"))
                    })?),
                };
                let within = string("in")?;
                if let Some(w) = &within {
                    if parse_address(w).is_none() {
                        return Err(invalid(format!(
                            "{field}.in must be an address such as \"s3\", \"s3/shape:7\", \"s3/shape:7/p2\" or \"s3/notes\", not '{w}'"
                        ))
                        .at(format!("{field}.in")));
                    }
                }
                let keep = |k: &str| m.get(k).filter(|v| !v.is_null()).cloned();
                let a = Anchor {
                    text: string("text")?,
                    slide: keep("slide"),
                    shape: keep("shape"),
                    within,
                    occurrence,
                    mode,
                };
                if a.text.as_deref() == Some("") {
                    return Err(bad(format!("{field}.text is empty")));
                }
                Ok(a)
            }
            other => Err(bad(format!(
                "\"{field}\" must be an address such as \"s3/shape:7\" or an anchor object, got {other}"
            ))),
        }
    }

    pub fn mode(&self) -> MatchMode {
        self.mode.unwrap_or(MatchMode::Exact)
    }

    /// The anchor as JSON (for refusal options).
    pub fn to_json(&self) -> Value {
        let mut m = Map::new();
        if let Some(t) = &self.text {
            m.insert("text".into(), json!(t));
        }
        if let Some(s) = &self.slide {
            m.insert("slide".into(), s.clone());
        }
        if let Some(s) = &self.shape {
            m.insert("shape".into(), s.clone());
        }
        if let Some(w) = &self.within {
            m.insert("in".into(), json!(w));
        }
        if let Some(o) = self.occurrence {
            m.insert("occurrence".into(), json!(o));
        }
        if let Some(md) = self.mode {
            m.insert("match".into(), json!(md.as_str()));
        }
        Value::Object(m)
    }

    fn scope_words(&self) -> String {
        let mut w = vec![];
        if let Some(s) = &self.slide {
            w.push(format!("slide {}", show(s)));
        }
        if let Some(s) = &self.shape {
            w.push(format!("shape {}", show(s)));
        }
        if let Some(i) = &self.within {
            w.push(i.clone());
        }
        if w.is_empty() {
            "the deck (slides and speaker notes)".into()
        } else {
            w.join(", ")
        }
    }
}

fn show(v: &Value) -> String {
    match v {
        Value::String(s) => format!("'{s}'"),
        other => other.to_string(),
    }
}

/// `op` with the value at a dotted path (`target`, `target.slide`) replaced.
pub fn with_field(op: &Value, path: &str, v: Value) -> Value {
    let mut out = op.clone();
    let mut cur = &mut out;
    let parts: Vec<&str> = path.split('.').collect();
    for (i, p) in parts.iter().enumerate() {
        if i + 1 == parts.len() {
            cur[*p] = v;
            break;
        }
        if !cur[*p].is_object() {
            cur[*p] = json!({});
        }
        cur = &mut cur[*p];
    }
    out
}

pub fn clip(text: &str, max: usize) -> String {
    if text.chars().count() <= max {
        text.to_string()
    } else {
        format!("{}...", text.chars().take(max).collect::<String>())
    }
}

/// A snippet of `text` around bytes `start..end`, the match in brackets.
pub fn snippet(text: &str, start: usize, end: usize, radius: usize) -> String {
    let before: String = {
        let b: Vec<char> = text[..start].chars().collect();
        let from = b.len().saturating_sub(radius);
        let s: String = b[from..].iter().collect();
        if from > 0 {
            format!("...{s}")
        } else {
            s
        }
    };
    let after: String = {
        let a: Vec<char> = text[end..].chars().collect();
        let s: String = a.iter().take(radius).collect();
        if a.len() > radius {
            format!("{s}...")
        } else {
            s
        }
    };
    format!("{before}[{}]{after}", &text[start..end])
}

/// The cells of an `a:tbl` that show text: (row, column, `a:tc`), 1-based.
/// Cells merged into another (`hMerge`, `vMerge`) are left out.
pub fn table_cells(doc: &XmlDoc, frame: NodeId) -> Vec<(usize, usize, NodeId)> {
    let Some(tbl) = doc
        .child(frame, A, "graphic")
        .and_then(|g| doc.child(g, A, "graphicData"))
        .and_then(|d| doc.child(d, A, "tbl"))
    else {
        return vec![];
    };
    let mut out = vec![];
    for (r, tr) in doc
        .elements(tbl)
        .filter(|&t| doc.is(t, A, "tr"))
        .enumerate()
    {
        for (c, tc) in doc.elements(tr).filter(|&t| doc.is(t, A, "tc")).enumerate() {
            out.push((r + 1, c + 1, tc));
        }
    }
    out
}

fn merged_away(doc: &XmlDoc, tc: NodeId) -> bool {
    ["hMerge", "vMerge"]
        .iter()
        .any(|a| matches!(doc.attr(tc, NS_NONE, a).as_deref(), Some("1" | "true")))
}

/// The text bodies of one part: shapes with text (inside groups too) and
/// table cells, in z-order. `prefix` is the container label.
pub fn spots_of(
    doc: &XmlDoc,
    part: &str,
    prefix: &str,
    slide: Option<usize>,
    notes: bool,
) -> Vec<Spot> {
    let Some(tree) = shapes::tree(doc) else {
        return vec![];
    };
    let mut out = vec![];
    for s in &tree.shapes {
        let label = format!("{prefix}/{}", s.key());
        if let Some(b) = s.txbody {
            out.push(Spot {
                part: part.to_string(),
                body: b,
                label,
                slide,
                shape_id: s.id,
                shape_name: s.name.clone(),
                notes,
            });
        } else if s.kind == Kind::Table {
            for (r, c, tc) in table_cells(doc, s.node) {
                if merged_away(doc, tc) {
                    continue;
                }
                if let Some(b) = doc.child(tc, A, "txBody") {
                    out.push(Spot {
                        part: part.to_string(),
                        body: b,
                        label: format!("{label}/r{r}/c{c}"),
                        slide,
                        shape_id: s.id,
                        shape_name: s.name.clone(),
                        notes,
                    });
                }
            }
        }
    }
    out
}

/// The notes body of a notes page: its `body` placeholder's text body.
pub fn notes_body(doc: &XmlDoc) -> Option<(usize, NodeId)> {
    let tree = shapes::tree(doc)?;
    tree.shapes.iter().enumerate().find_map(|(i, s)| {
        (s.ph.as_ref().is_some_and(|p| p.ty == "body"))
            .then_some(s.txbody)
            .flatten()
            .map(|b| (i, b))
    })
}

/// A shape target, resolved.
#[derive(Debug, Clone)]
pub struct ShapeTarget {
    pub place: Place,
    pub tree: Tree,
    pub index: usize,
}

impl ShapeTarget {
    /// `s3/shape:7`.
    pub fn label(&self) -> String {
        format!(
            "{}/{}",
            self.place.label,
            self.tree.shapes[self.index].key()
        )
    }
    pub fn shape(&self) -> &shapes::Shape {
        &self.tree.shapes[self.index]
    }
}

/// What a text-body target names: a shape (with or without text yet), a
/// table cell, or the speaker notes.
#[derive(Debug, Clone)]
pub struct BodyTarget {
    pub place: Place,
    /// The shape that holds the text (None for notes without a body yet).
    pub shape: Option<ShapeTarget>,
    /// The text body (None for a shape that has no `p:txBody` yet).
    pub body: Option<NodeId>,
    pub label: String,
}

impl PptxEngine {
    /// Slide `n` (1-based), refused with the slide count when absent.
    pub fn slide_at(&self, pres: &Pres, n: usize, at: &str) -> Result<SlideRef> {
        pres.slides.get(n.wrapping_sub(1)).cloned().ok_or_else(|| {
            not_found(format!(
                "there is no slide {n}: the deck has {} slide(s) (s1 to s{})",
                pres.slides.len(),
                pres.slides.len()
            ))
            .at(at.to_string())
            .with_option(FixOption::call(
                "List the slides",
                json!({"tool": "read", "target": "slides"}),
            ))
        })
    }

    /// Titles of every slide (None for a slide without one).
    pub fn titles(&self, pres: &Pres) -> Result<Vec<Option<String>>> {
        pres.slides
            .iter()
            .map(|s| Ok(self.slide_title(&s.part)?.map(|t| t.text)))
            .collect()
    }

    /// Resolve the `slide` value of an anchor: a position (3 or "s3") or a
    /// title. `op` and `path` are used to build ready-to-run options.
    pub fn resolve_slide(
        &self,
        pres: &Pres,
        v: &Value,
        op: &Value,
        path: &str,
    ) -> Result<SlideRef> {
        match v {
            Value::Number(n) => {
                let n = n.as_u64().unwrap_or(0) as usize;
                return self.slide_at(pres, n, path);
            }
            Value::String(s) => {
                if let Some(n) = slide_number(s).or_else(|| s.trim().parse::<usize>().ok()) {
                    return self.slide_at(pres, n, path);
                }
                let titles = self.titles(pres)?;
                let want = s.trim();
                let exact: Vec<usize> = (0..titles.len())
                    .filter(|&i| titles[i].as_deref().map(str::trim) == Some(want))
                    .collect();
                let hits = if exact.is_empty() {
                    (0..titles.len())
                        .filter(|&i| titles[i].as_deref().is_some_and(|t| same_folded(t, want)))
                        .collect()
                } else {
                    exact
                };
                match hits.as_slice() {
                    [one] => return Ok(pres.slides[*one].clone()),
                    [] => {
                        let fw = fold(want).text;
                        let near: Vec<usize> = (0..titles.len())
                            .filter(|&i| {
                                titles[i].as_deref().is_some_and(|t| {
                                    let ft = fold(t).text;
                                    !fw.trim().is_empty()
                                        && (ft.contains(fw.trim())
                                            || fw.contains(ft.trim())
                                            || crate::normalize::distance(ft.trim(), fw.trim())
                                                <= (fw.trim().chars().count() / 5).max(2))
                                })
                            })
                            .collect();
                        let mut r = not_found(format!(
                            "no slide is titled '{}'{}",
                            clip(want, 80),
                            if near.is_empty() {
                                String::new()
                            } else {
                                format!(
                                    "; similar titles: {}",
                                    near.iter()
                                        .map(|&i| format!(
                                            "s{} '{}'",
                                            i + 1,
                                            clip(titles[i].as_deref().unwrap_or(""), 50)
                                        ))
                                        .collect::<Vec<_>>()
                                        .join(", ")
                                )
                            }
                        ))
                        .at(path.to_string());
                        for &i in near.iter().take(6) {
                            r = r.with_option(FixOption::ops(
                                format!(
                                    "Use s{} ('{}')",
                                    i + 1,
                                    clip(titles[i].as_deref().unwrap_or(""), 50)
                                ),
                                vec![with_field(op, path, json!(format!("s{}", i + 1)))],
                            ));
                        }
                        return Err(r.with_option(FixOption::call(
                            "List the slides with their titles",
                            json!({"tool": "read", "target": "slides"}),
                        )));
                    }
                    many => {
                        let mut r = refuse(
                            RefusalKind::AmbiguousTarget,
                            format!(
                                "{} slides are titled '{}' ({}); name the slide by position",
                                many.len(),
                                clip(want, 80),
                                many.iter()
                                    .map(|i| format!("s{}", i + 1))
                                    .collect::<Vec<_>>()
                                    .join(", ")
                            ),
                        )
                        .at(path.to_string());
                        for &i in many.iter().take(8) {
                            r = r.with_option(FixOption::ops(
                                format!("Use s{}", i + 1),
                                vec![with_field(op, path, json!(format!("s{}", i + 1)))],
                            ));
                        }
                        return Err(r);
                    }
                }
            }
            _ => {}
        }
        Err(invalid(format!(
            "\"{path}\" names a slide by position (3 or \"s3\") or by its title, got {v}"
        ))
        .at(path.to_string()))
    }

    /// Resolve a layout by name (optionally of master N).
    pub fn resolve_layout(
        &self,
        pres: &Pres,
        master: Option<usize>,
        name: &str,
        at: &str,
    ) -> Result<LayoutRef> {
        let all = self.layouts(pres)?;
        let fit: Vec<&LayoutRef> = all
            .iter()
            .filter(|l| master.is_none_or(|m| l.master_index == m))
            .filter(|l| l.name.trim().eq_ignore_ascii_case(name.trim()))
            .collect();
        match fit.as_slice() {
            [one] => Ok((*one).clone()),
            [] => Err(not_found(format!(
                "no layout named '{name}'{}; layouts: {}",
                master
                    .map(|m| format!(" in master {m}"))
                    .unwrap_or_default(),
                all.iter()
                    .map(|l| format!("'{}' (master {})", l.name, l.master_index))
                    .collect::<Vec<_>>()
                    .join(", ")
            ))
            .at(at.to_string())
            .with_option(FixOption::call(
                "List the layouts",
                json!({"tool": "read", "target": "layouts"}),
            ))),
            many => {
                let mut r = refuse(
                    RefusalKind::AmbiguousTarget,
                    format!(
                        "{} layouts are named '{name}' (one per master); say which master: master:N/layout:{name}",
                        many.len()
                    ),
                )
                .at(at.to_string());
                for l in many {
                    r = r.with_option(FixOption::call(
                        format!("The one of master {}", l.master_index),
                        json!({"tool": "read", "target": format!("master:{}/layout:{}", l.master_index, l.name)}),
                    ));
                }
                Err(r)
            }
        }
    }

    /// The part of a container.
    pub fn resolve_container(&self, pres: &Pres, c: &Container, at: &str) -> Result<Place> {
        match c {
            Container::Slide(n) => {
                let s = self.slide_at(pres, *n, at)?;
                Ok(Place {
                    part: s.part.clone(),
                    label: s.address(),
                    slide: Some(s),
                    notes: false,
                })
            }
            Container::Notes(n) => {
                let s = self.slide_at(pres, *n, at)?;
                match self.notes_of(&s.part)? {
                    Some(part) => Ok(Place {
                        part,
                        label: format!("{}/notes", s.address()),
                        slide: Some(s),
                        notes: true,
                    }),
                    None => Err(not_found(format!(
                        "slide {} has no speaker notes (no notes page); set_notes creates one",
                        s.index
                    ))
                    .at(at.to_string())
                    .with_option(FixOption::ops(
                        "Write speaker notes for this slide",
                        vec![json!({"op": "set_notes", "slide": s.address(), "text": "Speaker notes"})],
                    ))),
                }
            }
            Container::Layout(m, name) => {
                let l = self.resolve_layout(pres, *m, name, at)?;
                Ok(Place {
                    label: format!("layout:{}", l.name),
                    part: l.part,
                    slide: None,
                    notes: false,
                })
            }
            Container::Master(n) => {
                let m = pres.masters.get(n.wrapping_sub(1)).ok_or_else(|| {
                    not_found(format!(
                        "there is no master {n}: the deck has {} slide master(s)",
                        pres.masters.len()
                    ))
                    .at(at.to_string())
                })?;
                Ok(Place {
                    part: m.part.clone(),
                    label: format!("master:{n}"),
                    slide: None,
                    notes: false,
                })
            }
        }
    }

    /// The shape with PowerPoint id `id` in a container.
    pub fn shape_by_id(&self, place: &Place, id: u32, at: &str) -> Result<ShapeTarget> {
        let doc = self.doc(&place.part)?;
        let tree =
            shapes::tree(&doc).ok_or_else(|| unsupported_tree(&place.label).at(at.to_string()))?;
        let hits = tree.by_id(id);
        match hits.as_slice() {
            [i] => Ok(ShapeTarget {
                place: place.clone(),
                index: *i,
                tree,
            }),
            [] => Err(not_found(format!(
                "{} has no shape with id {id}; its shapes: {}",
                place.label,
                shape_list(&tree, 20)
            ))
            .at(at.to_string())
            .with_option(FixOption::call(
                "List the shapes there",
                json!({"tool": "read", "target": place.label}),
            ))),
            many => Err(refuse(
                RefusalKind::AmbiguousTarget,
                format!(
                    "{} shapes on {} share id {id} ({}); the file repeats an id PowerPoint keeps unique. Name the shape by its name instead",
                    many.len(),
                    place.label,
                    many.iter().map(|&i| format!("'{}'", tree.shapes[i].name)).collect::<Vec<_>>().join(", ")
                ),
            )
            .at(at.to_string())),
        }
    }

    /// Resolve the `shape` value of an anchor inside a container: an id, a
    /// name (exactly one shape with it), or the shape's text.
    pub fn resolve_shape_in(
        &self,
        place: &Place,
        v: &Value,
        op: &Value,
        path: &str,
    ) -> Result<ShapeTarget> {
        let id = match v {
            Value::Number(n) => n.as_u64().map(|n| n as u32),
            Value::String(s) => s
                .trim()
                .strip_prefix("shape:")
                .and_then(|n| n.trim().parse().ok()),
            _ => None,
        };
        if let Some(id) = id {
            return self.shape_by_id(place, id, path);
        }
        let Value::String(name) = v else {
            return Err(invalid(format!(
                "\"{path}\" names a shape by id (7 or \"shape:7\"), by name, or by its text, got {v}"
            ))
            .at(path.to_string()));
        };
        let doc = self.doc(&place.part)?;
        let tree = shapes::tree(&doc)
            .ok_or_else(|| unsupported_tree(&place.label).at(path.to_string()))?;
        let by = |f: &dyn Fn(usize) -> bool| -> Vec<usize> {
            (0..tree.shapes.len()).filter(|&i| f(i)).collect()
        };
        let mut hits = by(&|i| tree.shapes[i].name == *name);
        let mut how = "named";
        if hits.is_empty() {
            hits = by(&|i| same_folded(&tree.shapes[i].name, name));
        }
        if hits.is_empty() {
            how = "with the text";
            let want = fold(name).text;
            let want = want.trim();
            hits = by(&|i| {
                tree.shapes[i].kind != Kind::Group && {
                    let t = fold(&shapes::shape_text(&doc, tree.shapes[i].node)).text;
                    !want.is_empty() && t.trim() == want
                }
            });
            if hits.is_empty() {
                hits = by(&|i| {
                    tree.shapes[i].kind != Kind::Group && {
                        let t = fold(&shapes::shape_text(&doc, tree.shapes[i].node)).text;
                        !want.is_empty() && t.contains(want)
                    }
                });
            }
        }
        match hits.as_slice() {
            [i] => Ok(ShapeTarget {
                place: place.clone(),
                index: *i,
                tree,
            }),
            [] => Err(not_found(format!(
                "{} has no shape named '{}' (nor one with that text); its shapes: {}",
                place.label,
                clip(name, 60),
                shape_list(&tree, 20)
            ))
            .at(path.to_string())
            .with_option(FixOption::call(
                "List the shapes there",
                json!({"tool": "read", "target": place.label}),
            ))),
            many => {
                let mut r = refuse(
                    RefusalKind::AmbiguousTarget,
                    format!(
                        "{} shapes on {} are {how} '{}': {}; name one by its id",
                        many.len(),
                        place.label,
                        clip(name, 60),
                        many.iter()
                            .map(|&i| describe_shape(&doc, &tree, i))
                            .collect::<Vec<_>>()
                            .join("; ")
                    ),
                )
                .at(path.to_string());
                for &i in many.iter().take(8) {
                    if let Some(id) = tree.shapes[i].id {
                        r = r.with_option(FixOption::ops(
                            format!("Use {}", describe_shape(&doc, &tree, i)),
                            vec![with_field(op, path, json!(id))],
                        ));
                    }
                }
                Err(r)
            }
        }
    }

    /// Resolve a shape target (an address string, or an anchor with
    /// `slide`, `shape`, `in` and/or `text`). `field` is the op field.
    pub fn resolve_shape_target(&self, v: &Value, op: &Value, field: &str) -> Result<ShapeTarget> {
        let a = Anchor::parse(v, field)?;
        let pres = self.pres()?;
        if let Some(w) = &a.within {
            let addr = parse_address(w).expect("checked by Anchor::parse");
            let place = self.resolve_container(&pres, &addr.container, field)?;
            if let Some(id) = addr.shape {
                if a.shape.is_some() {
                    return Err(invalid(format!(
                        "\"{field}\" names the shape twice (in \"in\" and in \"shape\"); give one"
                    ))
                    .at(field.to_string()));
                }
                return self.shape_by_id(&place, id, field);
            }
            if let Some(s) = &a.shape {
                return self.resolve_shape_in(&place, s, op, &format!("{field}.shape"));
            }
            if a.text.is_none() {
                return Err(invalid(format!(
                    "'{w}' names a {} , not a shape: add the shape (\"{w}/shape:ID\")",
                    if place.notes { "notes page" } else { "slide" }
                ))
                .at(field.to_string())
                .with_option(FixOption::call(
                    "List the shapes there",
                    json!({"tool": "read", "target": w}),
                )));
            }
        }
        if a.shape.is_none() && a.text.is_none() {
            return Err(invalid(format!(
                "\"{field}\" must name a shape: an address \"s3/shape:7\" or {{\"slide\": \"s3\", \"shape\": \"Shape name\"}}"
            ))
            .at(field.to_string()));
        }
        if let Some(s) = &a.shape {
            if a.text.is_none() {
                let slides: Vec<SlideRef> = match &a.slide {
                    Some(sv) => {
                        vec![self.resolve_slide(&pres, sv, op, &format!("{field}.slide"))?]
                    }
                    None => pres.slides.clone(),
                };
                if slides.len() == 1 {
                    let place = Place {
                        part: slides[0].part.clone(),
                        label: slides[0].address(),
                        slide: Some(slides[0].clone()),
                        notes: false,
                    };
                    return self.resolve_shape_in(&place, s, op, &format!("{field}.shape"));
                }
                // no slide given: the one slide that has such a shape
                let mut found = vec![];
                for sl in &slides {
                    let place = Place {
                        part: sl.part.clone(),
                        label: sl.address(),
                        slide: Some(sl.clone()),
                        notes: false,
                    };
                    match self.resolve_shape_in(&place, s, op, &format!("{field}.shape")) {
                        Ok(t) => found.push(t),
                        Err(r) if r.kind == RefusalKind::AmbiguousTarget => return Err(r),
                        Err(_) => {}
                    }
                }
                return match found.len() {
                    1 => Ok(found.remove(0)),
                    0 => Err(not_found(format!(
                        "no slide has a shape {}; add \"slide\" to say where to look",
                        show(s)
                    ))
                    .at(format!("{field}.shape"))),
                    _ => {
                        let mut r = refuse(
                            RefusalKind::AmbiguousTarget,
                            format!(
                                "{} slides have a shape {} ({}); add \"slide\"",
                                found.len(),
                                show(s),
                                found
                                    .iter()
                                    .map(|t| t.label())
                                    .collect::<Vec<_>>()
                                    .join(", ")
                            ),
                        )
                        .at(field.to_string());
                        for t in found.iter().take(8) {
                            r = r.with_option(FixOption::ops(
                                format!("Use {}", t.label()),
                                vec![with_field(op, field, json!(t.label()))],
                            ));
                        }
                        Err(r)
                    }
                };
            }
        }
        // a text anchor: the shape that holds the one match
        let (search, hit) = self.resolve_text(&a, op, field)?;
        let spot = &search.spots[hit.spot];
        let place = self.place_of_spot(&pres, spot, field)?;
        match spot.shape_id {
            Some(id) => self.shape_by_id(&place, id, field),
            None => Err(not_found("the text is not in a shape with an id").at(field.to_string())),
        }
    }

    fn place_of_spot(&self, pres: &Pres, spot: &Spot, at: &str) -> Result<Place> {
        let n = spot.slide.unwrap_or(0);
        if spot.notes {
            self.resolve_container(pres, &Container::Notes(n), at)
        } else if spot.slide.is_some() {
            self.resolve_container(pres, &Container::Slide(n), at)
        } else {
            let addr = parse_address(&spot.label).ok_or_else(|| not_found("no such place"))?;
            self.resolve_container(pres, &addr.container, at)
        }
    }

    /// The notes body of a slide as a target: the place (notes page) and the
    /// body node, or None when the slide has no notes page.
    pub fn notes_target(&self, slide: &SlideRef) -> Result<Option<BodyTarget>> {
        let Some(part) = self.notes_of(&slide.part)? else {
            return Ok(None);
        };
        let place = Place {
            part: part.clone(),
            label: format!("{}/notes", slide.address()),
            slide: Some(slide.clone()),
            notes: true,
        };
        let doc = self.doc(&part)?;
        let found = notes_body(&doc);
        let tree = shapes::tree(&doc);
        drop(doc);
        Ok(Some(BodyTarget {
            label: place.label.clone(),
            shape: match (found, tree) {
                (Some((i, _)), Some(tree)) => Some(ShapeTarget {
                    place: place.clone(),
                    tree,
                    index: i,
                }),
                _ => None,
            },
            body: found.map(|f| f.1),
            place,
        }))
    }

    /// Resolve the target of a whole-text op (`set_text`): a shape, a table
    /// cell (`s3/shape:9/r2/c3`), or the notes (`s3/notes`, `{"slide",
    /// "shape": "notes"}`).
    pub fn resolve_body_target(&self, v: &Value, op: &Value, field: &str) -> Result<BodyTarget> {
        let pres = self.pres()?;
        let addr = match v {
            Value::String(s) => parse_address(s),
            Value::Object(m) => m
                .get("in")
                .and_then(Value::as_str)
                .and_then(parse_address)
                .filter(|_| m.keys().all(|k| k == "in")),
            _ => None,
        };
        if let Some(addr) = &addr {
            if let Container::Notes(n) = addr.container {
                let s = self.slide_at(&pres, n, field)?;
                return self.notes_target(&s)?.ok_or_else(|| {
                    self.resolve_container(&pres, &addr.container, field)
                        .expect_err("no notes page")
                });
            }
            if let Some(id) = addr.shape {
                let place = self.resolve_container(&pres, &addr.container, field)?;
                let t = self.shape_by_id(&place, id, field)?;
                return self.body_of(t, addr.sub, field);
            }
        }
        if let Value::Object(m) = v {
            if m.get("shape").and_then(Value::as_str) == Some("notes") {
                let Some(sv) = m.get("slide") else {
                    return Err(invalid(format!(
                        "\"{field}\" names the notes: say whose, {{\"slide\": \"s3\", \"shape\": \"notes\"}} or \"s3/notes\""
                    ))
                    .at(field.to_string()));
                };
                let s = self.resolve_slide(&pres, sv, op, &format!("{field}.slide"))?;
                let doc = self.doc(&s.part)?;
                let named =
                    shapes::tree(&doc).is_some_and(|t| t.shapes.iter().any(|x| x.name == "notes"));
                drop(doc);
                if !named {
                    return self.notes_target(&s)?.ok_or_else(|| {
                        self.resolve_container(&pres, &Container::Notes(s.index), field)
                            .expect_err("no notes page")
                    });
                }
            }
        }
        let t = self.resolve_shape_target(v, op, field)?;
        self.body_of(t, Sub::None, field)
    }

    fn body_of(&self, t: ShapeTarget, sub: Sub, at: &str) -> Result<BodyTarget> {
        let label = t.label();
        let doc = self.doc(&t.place.part)?;
        let s = t.shape();
        match (s.kind, sub) {
            (Kind::Shape, Sub::None) => Ok(BodyTarget {
                place: t.place.clone(),
                body: s.txbody,
                label,
                shape: Some(t.clone()),
            }),
            (Kind::Table, Sub::Cell(r, c)) => {
                let cell = table_cells(&doc, s.node)
                    .into_iter()
                    .find(|&(rr, cc, _)| rr == r && cc == c)
                    .ok_or_else(|| {
                        not_found(format!("{label} has no cell r{r}/c{c}")).at(at.to_string())
                    })?;
                let body = doc.child(cell.2, A, "txBody");
                Ok(BodyTarget {
                    place: t.place.clone(),
                    body,
                    label: format!("{label}/r{r}/c{c}"),
                    shape: Some(t.clone()),
                })
            }
            (Kind::Table, Sub::None) => Err(unsupported(format!(
                "{label} is a table: name one cell, \"{label}/r1/c1\""
            ))
            .at(at.to_string())),
            (_, Sub::Para(_)) | (_, Sub::CellPara(..)) => Err(invalid(format!(
                "this op takes a shape or a table cell, not a paragraph: use \"{label}\""
            ))
            .at(at.to_string())),
            (k, _) => Err(unsupported(format!(
                "{label} is a {} ('{}'), which has no text of its own",
                k.as_str(),
                s.name
            ))
            .at(at.to_string())),
        }
    }

    /// The spots an anchor searches, and the documents they are in.
    fn scope(&self, a: &Anchor, op: &Value, field: &str) -> Result<(Vec<Spot>, Vec<Arc<XmlDoc>>)> {
        let pres = self.pres()?;
        let mut spots: Vec<Spot> = vec![];
        let slide_spots = |s: &SlideRef, with_notes: bool, out: &mut Vec<Spot>| -> Result<()> {
            let doc = self.doc(&s.part)?;
            out.extend(spots_of(&doc, &s.part, &s.address(), Some(s.index), false));
            if with_notes {
                if let Some(np) = self.notes_of(&s.part)? {
                    let nd = self.doc(&np)?;
                    if let Some((i, body)) = notes_body(&nd) {
                        let tree = shapes::tree(&nd).expect("notes_body found a tree");
                        out.push(Spot {
                            part: np.clone(),
                            body,
                            label: format!("{}/notes", s.address()),
                            slide: Some(s.index),
                            shape_id: tree.shapes[i].id,
                            shape_name: tree.shapes[i].name.clone(),
                            notes: true,
                        });
                    }
                }
            }
            Ok(())
        };
        if let Some(w) = &a.within {
            let addr = parse_address(w).expect("checked");
            match &addr.container {
                Container::Notes(n) => {
                    let s = self.slide_at(&pres, *n, field)?;
                    let mut all = vec![];
                    slide_spots(&s, true, &mut all)?;
                    spots.extend(all.into_iter().filter(|x| x.notes));
                }
                c => {
                    let place = self.resolve_container(&pres, c, field)?;
                    let doc = self.doc(&place.part)?;
                    let sl = place.slide.as_ref().map(|s| s.index);
                    let all = spots_of(&doc, &place.part, &place.label, sl, false);
                    match addr.shape {
                        None => {
                            spots.extend(all);
                            if let Some(s) = &place.slide {
                                let mut n = vec![];
                                slide_spots(s, true, &mut n)?;
                                spots.extend(n.into_iter().filter(|x| x.notes));
                            }
                        }
                        Some(id) => {
                            let t = self.shape_by_id(&place, id, field)?;
                            let mut ids = vec![t.shape().id];
                            ids.extend(
                                t.tree
                                    .descendants(t.index)
                                    .iter()
                                    .map(|&i| t.tree.shapes[i].id),
                            );
                            let cell = match addr.sub {
                                Sub::Cell(r, c) | Sub::CellPara(r, c, _) => {
                                    Some(format!("/r{r}/c{c}"))
                                }
                                _ => None,
                            };
                            spots.extend(all.into_iter().filter(|x| {
                                ids.contains(&x.shape_id)
                                    && cell.as_ref().is_none_or(|c| x.label.ends_with(c.as_str()))
                            }));
                        }
                    }
                }
            }
        } else {
            let slides: Vec<SlideRef> = match &a.slide {
                Some(sv) => vec![self.resolve_slide(&pres, sv, op, &format!("{field}.slide"))?],
                None => pres.slides.clone(),
            };
            for s in &slides {
                slide_spots(s, true, &mut spots)?;
            }
        }
        if let Some(sv) = &a.shape {
            let want_notes = sv.as_str() == Some("notes");
            let mut keep: Vec<Spot> = vec![];
            let mut slides_seen: Vec<usize> = spots.iter().filter_map(|s| s.slide).collect();
            slides_seen.dedup();
            for n in slides_seen {
                let s = self.slide_at(&pres, n, field)?;
                let place = Place {
                    part: s.part.clone(),
                    label: s.address(),
                    slide: Some(s.clone()),
                    notes: false,
                };
                let named_notes = want_notes && {
                    let d = self.doc(&s.part)?;
                    shapes::tree(&d).is_some_and(|t| t.shapes.iter().any(|x| x.name == "notes"))
                };
                if want_notes && !named_notes {
                    keep.extend(
                        spots
                            .iter()
                            .filter(|x| x.notes && x.slide == Some(n))
                            .cloned(),
                    );
                    continue;
                }
                match self.resolve_shape_in(&place, sv, op, &format!("{field}.shape")) {
                    Ok(t) => {
                        let mut ids = vec![t.shape().id];
                        ids.extend(
                            t.tree
                                .descendants(t.index)
                                .iter()
                                .map(|&i| t.tree.shapes[i].id),
                        );
                        keep.extend(
                            spots
                                .iter()
                                .filter(|x| {
                                    !x.notes && x.slide == Some(n) && ids.contains(&x.shape_id)
                                })
                                .cloned(),
                        );
                    }
                    Err(r) if a.slide.is_some() || r.kind == RefusalKind::AmbiguousTarget => {
                        return Err(r)
                    }
                    Err(_) => {}
                }
            }
            spots = keep;
        }
        let mut docs = vec![];
        for s in &spots {
            docs.push(self.doc(&s.part)?);
        }
        Ok((spots, docs))
    }

    /// Every match of an anchor's text in its scope, in deck order.
    pub fn search(&self, a: &Anchor, op: &Value, field: &str) -> Result<Search> {
        let (spots, docs) = self.scope(a, op, field)?;
        let mut hits = vec![];
        let para_only = a
            .within
            .as_deref()
            .and_then(parse_address)
            .and_then(|ad| match ad.sub {
                Sub::Para(n) | Sub::CellPara(_, _, n) => Some(n - 1),
                _ => None,
            })
            .or_else(|| {
                a.within.as_deref().and_then(parse_address).and_then(|ad| {
                    match (ad.container, ad.sub) {
                        (Container::Notes(_), Sub::Para(n)) => Some(n - 1),
                        _ => None,
                    }
                })
            });
        if let Some(text) = &a.text {
            for (si, spot) in spots.iter().enumerate() {
                for (pi, p) in paragraphs(&docs[si], spot.body).iter().enumerate() {
                    if para_only.is_some_and(|n| n != pi) {
                        continue;
                    }
                    for (s, e) in find_all(&p.text, text, a.mode()) {
                        hits.push(Hit {
                            spot: si,
                            para: pi,
                            start: s,
                            end: e,
                        });
                    }
                }
            }
        }
        Ok(Search { spots, docs, hits })
    }

    /// Candidates for a refusal: one narrowed anchor per hit.
    fn candidates(&self, a: &Anchor, s: &Search) -> Vec<(String, Anchor)> {
        let mut out = vec![];
        for h in &s.hits {
            let spot = &s.spots[h.spot];
            // the occurrence of this hit within its spot
            let nth = s
                .hits
                .iter()
                .filter(|o| o.spot == h.spot && (o.para, o.start) <= (h.para, h.start))
                .count();
            let many = s.hits.iter().filter(|o| o.spot == h.spot).count() > 1;
            let narrowed = Anchor {
                text: a.text.clone(),
                within: Some(spot.label.clone()),
                occurrence: many.then_some(nth),
                mode: a.mode,
                ..Anchor::default()
            };
            let ptext = s.para_text(h);
            out.push((
                format!(
                    "{} ('{}'): {}",
                    s.address(h),
                    clip(&spot.shape_name, 40),
                    snippet(&ptext, h.start, h.end, 30)
                ),
                narrowed,
            ));
        }
        out
    }

    /// The refusal for an anchor whose text has no match, with the near
    /// matches (normalized) and matches outside the scope as options.
    pub fn not_found_refusal(&self, a: &Anchor, op: &Value, field: &str) -> Refusal {
        let text = a.text.clone().unwrap_or_default();
        let mut why = format!(
            "no {} match of '{}' in {}",
            a.mode().as_str(),
            clip(&text, 80),
            a.scope_words()
        );
        let mut options = vec![];
        if a.mode() == MatchMode::Exact {
            let mut folded = a.clone();
            folded.mode = Some(MatchMode::Normalized);
            folded.occurrence = None;
            if let Ok(s) = self.search(&folded, op, field) {
                if !s.hits.is_empty() {
                    why.push_str(&format!(
                        "; {} place(s) match when letter case, spacing and dash or quote variants are ignored (\"match\": \"normalized\")",
                        s.hits.len()
                    ));
                    for (label, c) in self.candidates(&folded, &s).into_iter().take(8) {
                        options.push(FixOption::ops(
                            format!("Use the normalized match at {label}"),
                            vec![with_field(op, field, c.to_json())],
                        ));
                    }
                }
            }
        }
        if options.is_empty() && (a.slide.is_some() || a.shape.is_some() || a.within.is_some()) {
            let wide = Anchor {
                text: a.text.clone(),
                mode: a.mode,
                ..Anchor::default()
            };
            if let Ok(s) = self.search(&wide, op, field) {
                if !s.hits.is_empty() {
                    why.push_str(&format!(
                        "; it occurs {} time(s) elsewhere in the deck",
                        s.hits.len()
                    ));
                    for (label, c) in self.candidates(&wide, &s).into_iter().take(8) {
                        options.push(FixOption::ops(
                            format!("Use the occurrence at {label}"),
                            vec![with_field(op, field, c.to_json())],
                        ));
                    }
                }
            }
        }
        let mut r = not_found(why).at(field.to_string());
        r.options = options;
        if r.options.is_empty() {
            r = r.with_option(FixOption::call(
                "Search the deck for the text",
                json!({"tool": "find", "query": text, "options": {"match": "normalized"}}),
            ));
        }
        r
    }

    /// The one match an anchor names (its `occurrence`, or the only match).
    pub fn resolve_text(&self, a: &Anchor, op: &Value, field: &str) -> Result<(Search, Hit)> {
        if a.text.is_none() {
            return Err(invalid(format!(
                "\"{field}\" needs the text to find: {{\"text\": \"words\", \"slide\": \"s3\"}}"
            ))
            .at(field.to_string()));
        }
        let s = self.search(a, op, field)?;
        if s.hits.is_empty() {
            return Err(self.not_found_refusal(a, op, field));
        }
        if let Some(n) = a.occurrence {
            return match s.hits.get(n - 1).copied() {
                Some(h) => Ok((s, h)),
                None => Err(not_found(format!(
                    "occurrence {n} asked for, but '{}' occurs {} time(s) in {}",
                    clip(a.text.as_deref().unwrap_or(""), 60),
                    s.hits.len(),
                    a.scope_words()
                ))
                .at(format!("{field}.occurrence"))),
            };
        }
        if s.hits.len() == 1 {
            let h = s.hits[0];
            return Ok((s, h));
        }
        let mut r = refuse(
            RefusalKind::AmbiguousTarget,
            format!(
                "'{}' occurs {} times in {}; name one (each option below names one), or use \"all\": true where the op takes it",
                clip(a.text.as_deref().unwrap_or(""), 60),
                s.hits.len(),
                a.scope_words()
            ),
        )
        .at(field.to_string());
        for (label, c) in self.candidates(a, &s).into_iter().take(10) {
            r = r.with_option(FixOption::ops(
                format!("Use {label}"),
                vec![with_field(op, field, c.to_json())],
            ));
        }
        Err(r)
    }
}

fn unsupported_tree(label: &str) -> Refusal {
    crate::unsupported(format!("{label} has no shape tree (p:cSld/p:spTree)"))
}

fn unsupported(why: String) -> Refusal {
    crate::unsupported(why)
}

/// `id 7 'Title 1' (shape, group 'Diagram')`.
pub fn describe_shape(doc: &XmlDoc, tree: &Tree, i: usize) -> String {
    let s = &tree.shapes[i];
    let mut d = format!("{} '{}' ({}", s.key(), clip(&s.name, 40), s.kind.as_str());
    let groups = tree.group_names(i);
    if !groups.is_empty() {
        d.push_str(&format!(", in group '{}'", groups.join("' > '")));
    }
    let t = shapes::shape_text(doc, s.node);
    if !t.trim().is_empty() {
        d.push_str(&format!(", text '{}'", clip(t.trim(), 30)));
    }
    d.push(')');
    d
}

fn shape_list(tree: &Tree, max: usize) -> String {
    let mut v: Vec<String> = tree
        .shapes
        .iter()
        .take(max)
        .map(|s| format!("{} '{}'", s.key(), clip(&s.name, 30)))
        .collect();
    if tree.shapes.len() > max {
        v.push(format!("and {} more", tree.shapes.len() - max));
    }
    if v.is_empty() {
        "none".into()
    } else {
        v.join(", ")
    }
}

/// The element name of the shape tree in a container's root (`p:sld` etc.).
pub fn root_kind(doc: &XmlDoc) -> &str {
    let r = doc.root();
    if doc.ns(r) == P {
        doc.local(r)
    } else {
        ""
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn addresses_parse() {
        let a = parse_address("s3/shape:7/p2").unwrap();
        assert_eq!(a.container, Container::Slide(3));
        assert_eq!(a.shape, Some(7));
        assert_eq!(a.sub, Sub::Para(2));
        assert_eq!(
            parse_address("s2/shape:9/r2/c3").unwrap().sub,
            Sub::Cell(2, 3)
        );
        assert_eq!(
            parse_address("s1/notes").unwrap().container,
            Container::Notes(1)
        );
        assert_eq!(
            parse_address("layout:Title and Content/shape:2").unwrap(),
            Address {
                container: Container::Layout(None, "Title and Content".into()),
                shape: Some(2),
                sub: Sub::None
            }
        );
        assert_eq!(
            parse_address("master:2/layout:Blank").unwrap().container,
            Container::Layout(Some(2), "Blank".into())
        );
        assert_eq!(
            parse_address("master:1").unwrap().container,
            Container::Master(1)
        );
        for bad in [
            "s0",
            "slide3",
            "s3/shape:x",
            "s3/p",
            "Financial summary",
            "s3/shape:7/q1",
        ] {
            assert!(parse_address(bad).is_none(), "{bad}");
        }
    }

    #[test]
    fn anchors_parse_strictly() {
        let a =
            Anchor::parse(&json!({"text": "x", "slide": 2, "occurrence": 1}), "target").unwrap();
        assert_eq!(a.text.as_deref(), Some("x"));
        assert!(Anchor::parse(&json!({"txt": "x"}), "target").is_err());
        assert!(Anchor::parse(&json!({"text": "x", "in": "nowhere"}), "target").is_err());
        assert!(Anchor::parse(&json!({"text": "x", "occurrence": 0}), "target").is_err());
        assert_eq!(
            Anchor::parse(&json!("s2/shape:4"), "target")
                .unwrap()
                .within
                .as_deref(),
            Some("s2/shape:4")
        );
        let v = with_field(
            &json!({"op": "x", "target": {"text": "a"}}),
            "target.slide",
            json!("s2"),
        );
        assert_eq!(v["target"]["slide"], "s2");
    }
}
