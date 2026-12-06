//! Text bodies, paragraphs and runs, and the edits every text op uses.
//!
//! A DrawingML paragraph (`a:p`) holds `a:pPr?`, then runs (`a:r`), line
//! breaks (`a:br`) and fields (`a:fld`, a slide number or a date that
//! PowerPoint fills in), then `a:endParaRPr?`. Its text is the runs' and
//! fields' `a:t` text with a line feed for each line break.
//!
//! [`replace_range`] is the one primitive: replace a byte range of a
//! paragraph's text. It
//! - narrows the edit to the characters that really differ, so a common
//!   head and tail stay in the runs they are in, with their formatting;
//! - gives new text the formatting of the first character it replaces (or,
//!   for a pure insertion, of the character before it);
//! - never edits across a line break or into a field (refused: a field's
//!   text is recomputed by PowerPoint, and a line break is not text);
//! - removes runs it empties, keeping the paragraph's formatting in
//!   `a:endParaRPr` when the paragraph ends up with no run.
//!
//! [`set_paragraphs`] replaces a whole text body paragraph by paragraph on
//! top of it.

use crate::names::{A, NS_NONE};
use crate::unsupported;
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::Result;
use serde_json::{json, Map, Value};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ItemKind {
    Run,
    Break,
    Field,
    /// Anything else inside the paragraph (math in alternate content...):
    /// no text, and an edit may not remove it.
    Other,
}

#[derive(Debug, Clone)]
pub struct Item {
    pub kind: ItemKind,
    /// `a:r`, `a:br`, `a:fld` or the other element.
    pub node: NodeId,
    /// The `a:t` of a run or field.
    pub t: Option<NodeId>,
    pub text: String,
    /// Byte offset of the item's text in the paragraph text.
    pub start: usize,
}

impl Item {
    pub fn end(&self) -> usize {
        self.start + self.text.len()
    }
}

#[derive(Debug, Clone)]
pub struct Para {
    pub node: NodeId,
    pub items: Vec<Item>,
    pub text: String,
}

/// The paragraphs of a text body (`p:txBody`, `a:txBody`, or any element
/// whose children are `a:p`).
pub fn paragraphs(doc: &XmlDoc, body: NodeId) -> Vec<Para> {
    doc.elements(body)
        .filter(|&p| doc.is(p, A, "p"))
        .map(|p| para(doc, p))
        .collect()
}

pub fn para(doc: &XmlDoc, p: NodeId) -> Para {
    let mut items = vec![];
    let mut text = String::new();
    for c in doc.elements(p) {
        let (kind, t, s) = if doc.is(c, A, "r") || doc.is(c, A, "fld") {
            let t = doc.child(c, A, "t");
            let s = t.map(|t| doc.own_text(t)).unwrap_or_default();
            let kind = if doc.local(c) == "r" {
                ItemKind::Run
            } else {
                ItemKind::Field
            };
            (kind, t, s)
        } else if doc.is(c, A, "br") {
            (ItemKind::Break, None, "\n".to_string())
        } else if doc.is(c, A, "pPr") || doc.is(c, A, "endParaRPr") {
            continue;
        } else {
            (ItemKind::Other, None, String::new())
        };
        items.push(Item {
            kind,
            node: c,
            t,
            text: s.clone(),
            start: text.len(),
        });
        text.push_str(&s);
    }
    Para {
        node: p,
        items,
        text,
    }
}

/// The text of one `a:p`.
pub fn para_text(doc: &XmlDoc, p: NodeId) -> String {
    para(doc, p).text
}

/// Narrow a replacement to what differs: `(prefix, suffix)`, the byte
/// lengths of the common head and tail of `old` and `new`.
pub fn common_affixes(old: &str, new: &str) -> (usize, usize) {
    let mut p = 0;
    for ((i, a), b) in old.char_indices().zip(new.chars()) {
        if a != b {
            break;
        }
        p = i + a.len_utf8();
    }
    let mut s = 0;
    let (ro, rn) = (&old[p..], &new[p..]);
    for ((i, a), b) in ro.char_indices().rev().zip(rn.chars().rev()) {
        if a != b {
            break;
        }
        s = ro.len() - i;
    }
    (p, s)
}

/// What [`replace_range`] did.
#[derive(Debug, Clone, Default)]
pub struct Replaced {
    /// Text removed (the part of the old text that differed).
    pub removed: String,
    /// Text written in its place.
    pub inserted: String,
}

fn clone_rpr(doc: &mut XmlDoc, run: NodeId) -> Option<NodeId> {
    let rpr = doc.child(run, A, "rPr")?;
    Some(doc.deep_clone(rpr))
}

/// A new detached run `<a:r><a:rPr .../><a:t>text</a:t></a:r>` whose
/// formatting is a copy of `rpr` (an `a:rPr` or an `a:endParaRPr`).
pub fn new_run(doc: &mut XmlDoc, context: NodeId, rpr: Option<NodeId>, text: &str) -> NodeId {
    let run = doc.new_element(context, A, "r", "a");
    if let Some(r) = rpr {
        let copy = doc.deep_clone(r);
        if doc.local(copy) != "rPr" {
            doc.rename_local(copy, "rPr");
        }
        doc.append(run, copy);
    }
    let t = doc.new_element(context, A, "t", "a");
    doc.set_text(t, text);
    doc.append(run, t);
    run
}

fn new_break(doc: &mut XmlDoc, context: NodeId, rpr: Option<NodeId>) -> NodeId {
    let br = doc.new_element(context, A, "br", "a");
    if let Some(r) = rpr {
        let copy = doc.deep_clone(r);
        if doc.local(copy) != "rPr" {
            doc.rename_local(copy, "rPr");
        }
        doc.append(br, copy);
    }
    br
}

fn set_run_text(doc: &mut XmlDoc, run: NodeId, t: Option<NodeId>, text: &str) {
    match t {
        Some(t) => doc.set_text(t, text),
        None => {
            let t = doc.new_element(run, A, "t", "a");
            doc.set_text(t, text);
            doc.append(run, t);
        }
    }
}

/// Insert `segments[1..]` after `after` as line break + run pairs, each run
/// formatted like `like` (an `a:r`). The last run gets `tail` appended.
fn insert_lines(doc: &mut XmlDoc, after: NodeId, like: NodeId, segments: &[&str], tail: &str) {
    let mut at = after;
    let rpr = doc.child(like, A, "rPr");
    for (k, seg) in segments.iter().enumerate().skip(1) {
        let br = new_break(doc, like, rpr);
        doc.insert_after(at, br);
        let text = if k + 1 == segments.len() {
            format!("{seg}{tail}")
        } else {
            seg.to_string()
        };
        let run = new_run(doc, like, rpr, &text);
        doc.insert_after(br, run);
        at = run;
    }
}

/// When a paragraph is left with no runs, keep the formatting of the text
/// it had in `a:endParaRPr` (where PowerPoint keeps it).
fn keep_end_formatting(doc: &mut XmlDoc, p: NodeId, saved: Option<NodeId>) {
    let has_run = doc
        .elements(p)
        .any(|c| doc.is(c, A, "r") || doc.is(c, A, "fld"));
    if has_run || doc.child(p, A, "endParaRPr").is_some() {
        return;
    }
    if let Some(rpr) = saved {
        doc.rename_local(rpr, "endParaRPr");
        doc.append(p, rpr);
    }
}

/// Replace bytes `start..end` of the text of `para` with `new` (a line feed
/// in `new` is a line break). `para` must have been read from `doc` as it
/// is now.
pub fn replace_range(
    doc: &mut XmlDoc,
    para: &Para,
    start: usize,
    end: usize,
    new: &str,
) -> Result<Replaced> {
    let old = &para.text[start..end];
    let new = new.replace("\r\n", "\n").replace(['\r', '\u{b}'], "\n");
    let (p, s) = common_affixes(old, &new);
    let (cs, ce) = (start + p, end - s);
    let insert = &new[p..new.len() - s];
    let out = Replaced {
        removed: para.text[cs..ce].to_string(),
        inserted: insert.to_string(),
    };
    if cs == ce && insert.is_empty() {
        return Ok(out);
    }
    let pieces: Vec<&Item> = para
        .items
        .iter()
        .filter(|it| !it.text.is_empty() && it.start < ce && it.end() > cs)
        .collect();
    for it in &pieces {
        match it.kind {
            ItemKind::Break => {
                return Err(unsupported(
                    "the text to change runs across a line break; change the text on each side of it separately (a line break is not text that can be replaced)",
                ))
            }
            ItemKind::Field => {
                return Err(unsupported(format!(
                    "the text to change is (or runs into) a field that PowerPoint fills in itself ('{}', a slide number, date or similar); its shown text is recomputed, so it is never edited. Change the text around it instead",
                    it.text
                )))
            }
            _ => {}
        }
    }
    if para
        .items
        .iter()
        .any(|it| it.kind == ItemKind::Other && it.start > cs && it.start < ce)
    {
        return Err(unsupported(
            "the text to change runs across an object embedded in the paragraph (an equation or similar); change the text on each side of it separately",
        ));
    }
    let segments: Vec<&str> = insert.split('\n').collect();
    if pieces.is_empty() {
        // a pure insertion: into the run holding the character before the
        // insertion point, else the run starting at it
        let host = para
            .items
            .iter()
            .find(|it| it.kind == ItemKind::Run && it.start < cs && it.end() >= cs)
            .or_else(|| {
                para.items
                    .iter()
                    .find(|it| it.kind == ItemKind::Run && it.start == cs)
            })
            .or_else(|| {
                para.items
                    .iter()
                    .rev()
                    .find(|it| it.kind == ItemKind::Run && it.end() <= cs)
            })
            .or_else(|| para.items.iter().find(|it| it.kind == ItemKind::Run));
        let Some(host) = host else {
            // no run at all: a new one, formatted like the paragraph end
            let end_rpr = doc.child(para.node, A, "endParaRPr");
            let run = new_run(doc, para.node, end_rpr, segments[0]);
            let anchor = para
                .items
                .iter()
                .find(|it| it.start >= cs && it.kind != ItemKind::Other)
                .map(|it| it.node)
                .or(end_rpr);
            match anchor {
                Some(a) => doc.insert_before(a, run),
                None => doc.append(para.node, run),
            }
            insert_lines(doc, run, run, &segments, "");
            return Ok(out);
        };
        let at = (cs.clamp(host.start, host.end())) - host.start;
        let (head, tail) = host.text.split_at(at);
        let tail = tail.to_string();
        if segments.len() == 1 {
            set_run_text(
                doc,
                host.node,
                host.t,
                &format!("{head}{}{tail}", segments[0]),
            );
        } else {
            set_run_text(doc, host.node, host.t, &format!("{head}{}", segments[0]));
            insert_lines(doc, host.node, host.node, &segments, &tail);
        }
        return Ok(out);
    }
    let first = pieces[0];
    let last = pieces[pieces.len() - 1];
    let saved = clone_rpr(doc, first.node);
    let head = &first.text[..cs - first.start];
    if pieces.len() == 1 {
        let tail = first.text[ce - first.start..].to_string();
        if segments.len() == 1 {
            let text = format!("{head}{}{tail}", segments[0]);
            if text.is_empty() {
                doc.detach(first.node);
            } else {
                set_run_text(doc, first.node, first.t, &text);
            }
        } else {
            set_run_text(doc, first.node, first.t, &format!("{head}{}", segments[0]));
            insert_lines(doc, first.node, first.node, &segments, &tail);
        }
    } else {
        let tail = &last.text[ce - last.start..];
        if tail.is_empty() {
            doc.detach(last.node);
        } else {
            set_run_text(doc, last.node, last.t, tail);
        }
        for mid in &pieces[1..pieces.len() - 1] {
            doc.detach(mid.node);
        }
        let text = format!("{head}{}", segments[0]);
        if text.is_empty() && segments.len() == 1 {
            doc.detach(first.node);
        } else {
            set_run_text(doc, first.node, first.t, &text);
            insert_lines(doc, first.node, first.node, &segments, "");
        }
    }
    keep_end_formatting(doc, para.node, saved);
    Ok(out)
}

/// One run of a `{"runs": [...]}` paragraph.
#[derive(Debug, Clone, Default)]
pub struct RunSpec {
    pub text: String,
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub strike: Option<bool>,
    /// Points.
    pub size: Option<f64>,
    /// Six hex digits.
    pub color: Option<String>,
    pub font: Option<String>,
}

/// A new paragraph's content.
#[derive(Debug, Clone)]
pub enum NewPara {
    /// Plain text; a line feed is a line break.
    Text(String),
    Runs(Vec<RunSpec>),
}

impl NewPara {
    pub fn text(&self) -> String {
        match self {
            NewPara::Text(s) => s.clone(),
            NewPara::Runs(r) => r.iter().map(|r| r.text.as_str()).collect(),
        }
    }
}

const RUN_FIELDS: [&str; 8] = [
    "text",
    "bold",
    "italic",
    "underline",
    "strike",
    "size",
    "color",
    "font",
];

/// Parse `"text"` or `{"runs": [{"text", "bold"?, ...}]}` (also a bare run
/// list). `field` names the value in refusals.
pub fn parse_para(v: &Value, field: &str) -> Result<NewPara> {
    let bad = |why: String| crate::invalid(why).at(field.to_string());
    match v {
        Value::String(s) => Ok(NewPara::Text(s.clone())),
        Value::Object(m) => {
            if let Some(k) = m.keys().find(|k| k.as_str() != "runs") {
                return Err(bad(format!(
                    "{field} has an unknown field '{k}': a paragraph is a string or {{\"runs\": [{{\"text\": \"...\", \"bold\": true}}]}}"
                )));
            }
            let runs = m
                .get("runs")
                .and_then(Value::as_array)
                .ok_or_else(|| bad(format!("{field}.runs must be an array of runs")))?;
            parse_runs(runs, &format!("{field}.runs")).map(NewPara::Runs)
        }
        Value::Array(runs) => parse_runs(runs, field).map(NewPara::Runs),
        other => Err(bad(format!(
            "{field} must be a string or {{\"runs\": [...]}}, got {other}"
        ))),
    }
}

fn parse_runs(runs: &[Value], field: &str) -> Result<Vec<RunSpec>> {
    let mut out = vec![];
    for (i, r) in runs.iter().enumerate() {
        let at = format!("{field}[{i}]");
        let bad = |why: String| crate::invalid(why).at(at.clone());
        let m = match r {
            Value::String(s) => {
                out.push(RunSpec {
                    text: s.clone(),
                    ..RunSpec::default()
                });
                continue;
            }
            Value::Object(m) => m,
            other => return Err(bad(format!("{at} must be a run object, got {other}"))),
        };
        if let Some(k) = m.keys().find(|k| !RUN_FIELDS.contains(&k.as_str())) {
            return Err(bad(format!(
                "unknown run field '{k}'; a run takes {}",
                RUN_FIELDS.join(", ")
            )));
        }
        let flag = |k: &str| -> Result<Option<bool>> {
            match m.get(k) {
                None | Some(Value::Null) => Ok(None),
                Some(Value::Bool(b)) => Ok(Some(*b)),
                Some(o) => Err(bad(format!("{at}.{k} must be true or false, got {o}"))),
            }
        };
        let text = m
            .get("text")
            .and_then(Value::as_str)
            .ok_or_else(|| bad(format!("{at} needs \"text\"")))?;
        let size = match m.get("size") {
            None | Some(Value::Null) => None,
            Some(v) => match v.as_f64() {
                Some(n) if (1.0..=4000.0).contains(&n) => Some(n),
                _ => return Err(bad(format!("{at}.size is a point size from 1 to 4000"))),
            },
        };
        let color = match m.get("color") {
            None | Some(Value::Null) => None,
            Some(Value::String(c)) => {
                let c = c.trim_start_matches('#');
                if c.len() != 6 || !c.chars().all(|x| x.is_ascii_hexdigit()) {
                    return Err(bad(format!(
                        "{at}.color is six hex digits such as \"1F4E79\""
                    )));
                }
                Some(c.to_ascii_uppercase())
            }
            Some(o) => return Err(bad(format!("{at}.color must be a string, got {o}"))),
        };
        out.push(RunSpec {
            text: text.to_string(),
            bold: flag("bold")?,
            italic: flag("italic")?,
            underline: flag("underline")?,
            strike: flag("strike")?,
            size,
            color,
            font: match m.get("font") {
                None | Some(Value::Null) => None,
                Some(Value::String(f)) => Some(f.clone()),
                Some(o) => return Err(bad(format!("{at}.font must be a string, got {o}"))),
            },
        });
    }
    Ok(out)
}

/// Child order of `a:rPr` (CT_TextCharacterProperties).
const RPR_ORDER: [&[&str]; 13] = [
    &["ln"],
    &[
        "noFill",
        "solidFill",
        "gradFill",
        "blipFill",
        "pattFill",
        "grpFill",
    ],
    &["effectLst", "effectDag"],
    &["highlight"],
    &["uLnTx", "uLn"],
    &["uFillTx", "uFill"],
    &["latin"],
    &["ea"],
    &["cs"],
    &["sym"],
    &["hlinkClick"],
    &["hlinkMouseOver"],
    &["rtl", "extLst"],
];

fn rank(local: &str) -> usize {
    RPR_ORDER
        .iter()
        .position(|g| g.contains(&local))
        .unwrap_or(RPR_ORDER.len())
}

/// Insert `child` into `rpr` at the place the schema gives it, replacing an
/// element of the same group.
fn put_rpr_child(doc: &mut XmlDoc, rpr: NodeId, child: NodeId) {
    let r = rank(doc.local(child));
    let same: Vec<NodeId> = doc
        .elements(rpr)
        .filter(|&c| rank(doc.local(c)) == r)
        .collect();
    for s in same {
        doc.detach(s);
    }
    let after = doc.elements(rpr).find(|&c| rank(doc.local(c)) > r);
    match after {
        Some(a) => doc.insert_before(a, child),
        None => doc.append(rpr, child),
    }
}

/// Apply a run spec's formatting to a run's `a:rPr` (created when missing).
pub fn apply_run_format(doc: &mut XmlDoc, run: NodeId, spec: &RunSpec) {
    let plain = spec.bold.is_none()
        && spec.italic.is_none()
        && spec.underline.is_none()
        && spec.strike.is_none()
        && spec.size.is_none()
        && spec.color.is_none()
        && spec.font.is_none();
    if plain {
        return;
    }
    let rpr = match doc.child(run, A, "rPr") {
        Some(r) => r,
        None => {
            let r = doc.new_element(run, A, "rPr", "a");
            doc.insert(run, 0, r);
            r
        }
    };
    let set = |doc: &mut XmlDoc, k: &str, v: Option<String>| {
        if let Some(v) = v {
            doc.set_attr(rpr, NS_NONE, k, "", &v)
        }
    };
    set(
        doc,
        "b",
        spec.bold.map(|b| if b { "1" } else { "0" }.into()),
    );
    set(
        doc,
        "i",
        spec.italic.map(|b| if b { "1" } else { "0" }.into()),
    );
    set(
        doc,
        "u",
        spec.underline
            .map(|b| if b { "sng" } else { "none" }.into()),
    );
    set(
        doc,
        "strike",
        spec.strike
            .map(|b| if b { "sngStrike" } else { "noStrike" }.into()),
    );
    set(
        doc,
        "sz",
        spec.size.map(|s| ((s * 100.0).round() as i64).to_string()),
    );
    if let Some(c) = &spec.color {
        let fill = doc.new_element(rpr, A, "solidFill", "a");
        let clr = doc.new_element(rpr, A, "srgbClr", "a");
        doc.set_attr(clr, NS_NONE, "val", "", c);
        doc.append(fill, clr);
        put_rpr_child(doc, rpr, fill);
    }
    if let Some(f) = &spec.font {
        let latin = doc.new_element(rpr, A, "latin", "a");
        doc.set_attr(latin, NS_NONE, "typeface", "", f);
        put_rpr_child(doc, rpr, latin);
    }
}

/// The formatting a paragraph's new text starts from: its first run's
/// `a:rPr`, else its `a:endParaRPr`.
fn base_rpr(doc: &XmlDoc, p: NodeId) -> Option<NodeId> {
    doc.elements(p)
        .find(|&c| doc.is(c, A, "r"))
        .and_then(|r| doc.child(r, A, "rPr"))
        .or_else(|| doc.child(p, A, "endParaRPr"))
}

/// Remove every run, line break and field of `p` and write `content`, each
/// run formatted like `base` plus its own overrides.
fn rebuild(doc: &mut XmlDoc, p: NodeId, base: Option<NodeId>, content: &NewPara) {
    let base = base.map(|b| doc.deep_clone(b));
    let old: Vec<NodeId> = doc
        .elements(p)
        .filter(|&c| !doc.is(c, A, "pPr") && !doc.is(c, A, "endParaRPr"))
        .collect();
    for o in old {
        doc.detach(o);
    }
    let end = doc.child(p, A, "endParaRPr");
    let runs: Vec<RunSpec> = match content {
        NewPara::Text(t) => vec![RunSpec {
            text: t.clone(),
            ..RunSpec::default()
        }],
        NewPara::Runs(r) => r.clone(),
    };
    for spec in &runs {
        let text = spec
            .text
            .replace("\r\n", "\n")
            .replace(['\r', '\u{b}'], "\n");
        for (k, seg) in text.split('\n').enumerate() {
            if k > 0 {
                let br = new_break(doc, p, base);
                match end {
                    Some(e) => doc.insert_before(e, br),
                    None => doc.append(p, br),
                }
            }
            if seg.is_empty() {
                continue;
            }
            let run = new_run(doc, p, base, seg);
            apply_run_format(doc, run, spec);
            match end {
                Some(e) => doc.insert_before(e, run),
                None => doc.append(p, run),
            }
        }
    }
    if end.is_none() {
        if let Some(b) = base {
            let has_run = doc.elements(p).any(|c| doc.is(c, A, "r"));
            if !has_run {
                doc.rename_local(b, "endParaRPr");
                doc.append(p, b);
            }
        }
    }
}

/// What [`set_paragraphs`] did, per paragraph: (index, before, after).
pub type ParaChanges = Vec<(usize, Option<String>, Option<String>)>;

/// Replace the paragraphs of a text body. Paragraph i keeps its paragraph
/// properties; plain text is written with [`replace_range`] over the whole
/// paragraph (so unchanged characters keep their runs and new text takes
/// the formatting of the first character it replaces), falling back to
/// rewriting the paragraph from its first run's formatting when the old text
/// has line breaks or fields in the changed stretch. `{runs}` paragraphs are
/// rewritten from the first run's formatting with each run's overrides.
/// Extra paragraphs copy the last paragraph's properties; paragraphs past
/// the new count are removed (a body keeps at least one, empty).
pub fn set_paragraphs(doc: &mut XmlDoc, body: NodeId, new: &[NewPara]) -> Result<ParaChanges> {
    let old = paragraphs(doc, body);
    let mut changes = vec![];
    let last_old = old.last().map(|p| p.node);
    for (i, content) in new.iter().enumerate() {
        match old.get(i) {
            Some(p) => {
                let before = p.text.clone();
                match content {
                    NewPara::Text(t) => {
                        let fixed = t.replace("\r\n", "\n").replace(['\r', '\u{b}'], "\n");
                        if replace_range(doc, p, 0, p.text.len(), &fixed).is_err() {
                            let base = base_rpr(doc, p.node);
                            rebuild(doc, p.node, base, content);
                        }
                    }
                    NewPara::Runs(_) => {
                        let base = base_rpr(doc, p.node);
                        rebuild(doc, p.node, base, content);
                    }
                }
                let after = para_text(doc, p.node);
                if after != before || matches!(content, NewPara::Runs(_)) {
                    changes.push((i, Some(before), Some(after)));
                }
            }
            None => {
                let template = last_old;
                let np = match template {
                    Some(t) => {
                        let c = doc.shallow_clone(t);
                        if let Some(ppr) = doc.child(t, A, "pPr") {
                            let ppr = doc.deep_clone(ppr);
                            doc.append(c, ppr);
                        }
                        if let Some(end) = doc.child(t, A, "endParaRPr") {
                            let end = doc.deep_clone(end);
                            doc.append(c, end);
                        }
                        c
                    }
                    None => doc.new_element(body, A, "p", "a"),
                };
                let base = template.and_then(|t| base_rpr(doc, t));
                rebuild(doc, np, base, content);
                let after_node = doc.elements(body).rfind(|&c| doc.is(c, A, "p"));
                match after_node {
                    Some(a) => doc.insert_after(a, np),
                    None => doc.append(body, np),
                }
                changes.push((i, None, Some(para_text(doc, np))));
            }
        }
    }
    let keep = new.len().max(1);
    for (i, p) in old.iter().enumerate().skip(keep) {
        doc.detach(p.node);
        changes.push((i, Some(p.text.clone()), None));
    }
    if new.is_empty() {
        if let Some(p) = old.first() {
            let before = p.text.clone();
            if !before.is_empty() {
                let base = base_rpr(doc, p.node);
                rebuild(doc, p.node, base, &NewPara::Text(String::new()));
                changes.push((0, Some(before), Some(String::new())));
            }
        }
    }
    Ok(changes)
}

/// Run formatting as stored in an `a:rPr` (not inherited values).
pub fn rpr_json(doc: &XmlDoc, rpr: NodeId) -> Value {
    let mut m = Map::new();
    for (attr, key) in [
        ("b", "bold"),
        ("i", "italic"),
        ("u", "underline"),
        ("strike", "strike"),
        ("baseline", "baseline"),
        ("cap", "caps"),
        ("spc", "spacing"),
        ("lang", "lang"),
    ] {
        if let Some(v) = doc.attr(rpr, NS_NONE, attr) {
            let val = match (attr, v.as_str()) {
                ("b" | "i", "1" | "true") => json!(true),
                ("b" | "i", "0" | "false") => json!(false),
                _ => json!(v),
            };
            m.insert(key.into(), val);
        }
    }
    if let Some(sz) = doc
        .attr(rpr, NS_NONE, "sz")
        .and_then(|v| v.parse::<f64>().ok())
    {
        m.insert("size".into(), json!(sz / 100.0));
    }
    for c in doc.elements(rpr) {
        match doc.local(c) {
            "solidFill" => {
                if let Some(col) = doc.elements(c).next() {
                    m.insert("color".into(), color_json(doc, col));
                }
            }
            "noFill" => {
                m.insert("color".into(), json!("none"));
            }
            "gradFill" | "pattFill" | "blipFill" => {
                m.insert("fill".into(), json!(doc.local(c)));
            }
            "latin" => {
                if let Some(t) = doc.attr(c, NS_NONE, "typeface") {
                    m.insert("font".into(), json!(t));
                }
            }
            "ea" => {
                if let Some(t) = doc.attr(c, NS_NONE, "typeface") {
                    m.insert("font_east_asian".into(), json!(t));
                }
            }
            "cs" => {
                if let Some(t) = doc.attr(c, NS_NONE, "typeface") {
                    m.insert("font_complex".into(), json!(t));
                }
            }
            "highlight" => {
                if let Some(col) = doc.elements(c).next() {
                    m.insert("highlight".into(), color_json(doc, col));
                }
            }
            "hlinkClick" => {
                m.insert(
                    "link".into(),
                    json!(doc.attr(c, crate::names::R, "id").unwrap_or_default()),
                );
            }
            _ => {}
        }
    }
    Value::Object(m)
}

/// A DrawingML color element as stored: `"1F4E79"`, `{"scheme": "accent1",
/// "lumMod": 75000}`, ...
pub fn color_json(doc: &XmlDoc, c: NodeId) -> Value {
    let val = doc.attr(c, NS_NONE, "val").unwrap_or_default();
    let mods: Vec<(String, Value)> = doc
        .elements(c)
        .map(|m| {
            (
                doc.local(m).to_string(),
                doc.attr(m, NS_NONE, "val")
                    .and_then(|v| v.parse::<i64>().ok())
                    .map_or(json!(true), |n| json!(n)),
            )
        })
        .collect();
    let base = match doc.local(c) {
        "srgbClr" if mods.is_empty() => return json!(val),
        "srgbClr" => json!({"rgb": val}),
        "schemeClr" => json!({"scheme": val}),
        "sysClr" => json!({"system": val, "last": doc.attr(c, NS_NONE, "lastClr")}),
        "prstClr" => json!({"preset": val}),
        other => json!({ other: val }),
    };
    let mut base = base;
    for (k, v) in mods {
        base[k] = v;
    }
    base
}

/// The JSON of one paragraph for reads: text, level, runs with their stored
/// formatting.
pub fn para_json(doc: &XmlDoc, p: &Para) -> Value {
    let mut runs = vec![];
    for it in &p.items {
        match it.kind {
            ItemKind::Run => {
                let mut r = json!({"text": it.text});
                if let Some(rpr) = doc.child(it.node, A, "rPr") {
                    let f = rpr_json(doc, rpr);
                    if f.as_object().is_some_and(|m| !m.is_empty()) {
                        r["format"] = f;
                    }
                }
                runs.push(r);
            }
            ItemKind::Break => runs.push(json!({"line_break": true})),
            ItemKind::Field => runs.push(json!({
                "field": doc.attr(it.node, NS_NONE, "type").unwrap_or_default(),
                "text": it.text,
            })),
            ItemKind::Other => runs.push(json!({"object": doc.el(it.node).name})),
        }
    }
    let mut v = json!({"text": p.text, "runs": runs});
    if let Some(ppr) = doc.child(p.node, A, "pPr") {
        if let Some(l) = doc.attr(ppr, NS_NONE, "lvl") {
            v["level"] = json!(l.parse::<u32>().unwrap_or(0));
        }
        if let Some(a) = doc.attr(ppr, NS_NONE, "algn") {
            v["align"] = json!(a);
        }
        for c in doc.elements(ppr) {
            match doc.local(c) {
                "buNone" => v["bullet"] = json!("none"),
                "buChar" => {
                    v["bullet"] = json!({"char": doc.attr(c, NS_NONE, "char").unwrap_or_default()})
                }
                "buAutoNum" => {
                    v["bullet"] =
                        json!({"numbered": doc.attr(c, NS_NONE, "type").unwrap_or_default()})
                }
                "buBlip" => v["bullet"] = json!("picture"),
                _ => {}
            }
        }
    }
    v
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::names::classify;

    const NS: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#;

    fn body(inner: &str) -> (XmlDoc, NodeId) {
        let d = XmlDoc::parse(&format!("<a:txBody {NS}>{inner}</a:txBody>"), classify).unwrap();
        let r = d.root();
        (d, r)
    }

    #[test]
    fn a_replacement_keeps_unchanged_text_in_its_runs() {
        let (mut d, b) = body(
            r#"<a:p><a:r><a:rPr b="1"/><a:t>Plan: </a:t></a:r><a:r><a:t>old words</a:t></a:r></a:p>"#,
        );
        let p = &paragraphs(&d, b)[0];
        let r = replace_range(&mut d, p, 0, p.text.len(), "Plan: new words here").unwrap();
        assert_eq!(r.removed, "old words");
        let out = d.serialize();
        assert!(
            out.contains(
                r#"<a:r><a:rPr b="1"/><a:t>Plan: </a:t></a:r><a:r><a:t>new words here</a:t></a:r>"#
            ),
            "{out}"
        );
    }

    #[test]
    fn a_match_across_runs_takes_the_first_runs_formatting() {
        let (mut d, b) = body(
            r#"<a:p><a:r><a:rPr i="1"/><a:t>Blue </a:t></a:r><a:r><a:t>harbor</a:t></a:r><a:r><a:t> team</a:t></a:r></a:p>"#,
        );
        let p = &paragraphs(&d, b)[0];
        replace_range(&mut d, p, 0, 11, "Red dock").unwrap();
        let out = d.serialize();
        assert!(
            out.contains(
                r#"<a:r><a:rPr i="1"/><a:t>Red dock</a:t></a:r><a:r><a:t> team</a:t></a:r>"#
            ),
            "{out}"
        );
    }

    #[test]
    fn line_breaks_and_fields_are_never_crossed() {
        let (mut d, b) = body(
            r#"<a:p><a:r><a:t>Page </a:t></a:r><a:fld id="{1}" type="slidenum"><a:t>4</a:t></a:fld><a:br/><a:r><a:t>next</a:t></a:r></a:p>"#,
        );
        let p = &paragraphs(&d, b)[0];
        assert_eq!(p.text, "Page 4\nnext");
        assert!(replace_range(&mut d, p, 5, 6, "9").is_err());
        assert!(replace_range(&mut d, p, 6, 8, "xx").is_err());
        // inside one run is fine
        replace_range(&mut d, p, 0, 4, "Slide").unwrap();
        assert!(d.serialize().contains("<a:t>Slide </a:t>"));
    }

    #[test]
    fn line_feeds_become_breaks_and_emptied_paragraphs_keep_their_formatting() {
        let (mut d, b) = body(r#"<a:p><a:r><a:rPr sz="2000"/><a:t>one</a:t></a:r></a:p>"#);
        let p = &paragraphs(&d, b)[0];
        replace_range(&mut d, p, 0, 3, "first\nsecond").unwrap();
        let out = d.serialize();
        assert!(out.contains(r#"<a:t>first</a:t></a:r><a:br><a:rPr sz="2000"/></a:br><a:r><a:rPr sz="2000"/><a:t>second</a:t></a:r>"#), "{out}");
        let (mut d, b) = body(r#"<a:p><a:r><a:rPr sz="2000"/><a:t>gone</a:t></a:r></a:p>"#);
        let p = &paragraphs(&d, b)[0];
        replace_range(&mut d, p, 0, 4, "").unwrap();
        assert!(d
            .serialize()
            .contains(r#"<a:p><a:endParaRPr sz="2000"/></a:p>"#));
    }

    #[test]
    fn set_paragraphs_adds_and_removes_paragraphs() {
        let (mut d, b) = body(
            r#"<a:p><a:pPr lvl="1"/><a:r><a:rPr sz="1800"/><a:t>a</a:t></a:r></a:p><a:p><a:r><a:t>b</a:t></a:r></a:p><a:p><a:r><a:t>c</a:t></a:r></a:p>"#,
        );
        let ch = set_paragraphs(
            &mut d,
            b,
            &[
                NewPara::Text("alpha".into()),
                NewPara::Runs(vec![
                    RunSpec {
                        text: "bold ".into(),
                        bold: Some(true),
                        ..RunSpec::default()
                    },
                    RunSpec {
                        text: "plain".into(),
                        color: Some("FF0000".into()),
                        ..RunSpec::default()
                    },
                ]),
            ],
        )
        .unwrap();
        assert_eq!(ch.len(), 3);
        let texts: Vec<String> = paragraphs(&d, b).into_iter().map(|p| p.text).collect();
        assert_eq!(texts, ["alpha", "bold plain"]);
        let out = d.serialize();
        assert!(
            out.contains(r#"<a:pPr lvl="1"/><a:r><a:rPr sz="1800"/><a:t>alpha</a:t>"#),
            "{out}"
        );
        assert!(out.contains(r#"<a:r><a:rPr b="1"/><a:t>bold </a:t></a:r><a:r><a:rPr><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>plain</a:t></a:r>"#), "{out}");
        set_paragraphs(
            &mut d,
            b,
            &[
                NewPara::Text("x".into()),
                NewPara::Text("y".into()),
                NewPara::Text("z".into()),
            ],
        )
        .unwrap();
        let out = d.serialize();
        assert!(
            out.ends_with(r#"<a:p><a:r><a:rPr b="1"/><a:t>z</a:t></a:r></a:p></a:txBody>"#),
            "{out}"
        );
    }
}
