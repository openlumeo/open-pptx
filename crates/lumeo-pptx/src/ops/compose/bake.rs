//! `"appearance": "keep_look"`: the slide goes onto a layout of this deck,
//! and everything it showed through the source's layout, master and theme
//! is written onto the slide itself, so it looks the same here and keeps
//! that look when this deck's theme changes later.
//!
//! What is written, for every shape (values the slide already states stay):
//! - placeholders become ordinary shapes (their text stays editable) with
//!   the position, geometry, fill, line and effects they inherited, and the
//!   text-frame settings (insets, anchoring, autofit, columns...) of their
//!   layout and master placeholders;
//! - a shape style (`p:style`) gets the fill, line and effects it draws
//!   from the theme written into the shape's properties;
//! - every paragraph gets the alignment, indents, spacing and bullet the
//!   source chain gave it (shape list style, layout and master placeholder,
//!   master text styles, the presentation's default text style), and every
//!   run, field, line break and empty paragraph the size, emphasis, fill,
//!   underline, highlight and fonts;
//! - theme colors become the RGB colors the source theme gave them (with
//!   their color transforms), theme fonts (`+mn-lt`) the typefaces it named;
//!   in copied charts too;
//! - the background the slide showed (its own, its layout's or master's)
//!   becomes the slide's own.
//!
//! A value the source chain leaves to PowerPoint's default but this deck's
//! chain sets (in the master's other-text style or the default text style)
//! is written as PowerPoint's default, so this deck's value does not leak in.
//! Not carried: decorative shapes drawn by the source layout or master
//! (reported), table style colors and automatic chart colors (they follow
//! the theme of the deck they are in; reported).

use super::xml::{
    fix_colors, fix_fonts, graft, group_child, put_new, rank, slot, write_xfrm, Look, BODYPR_ORDER,
    CSLD_ORDER, PPR_ORDER, RPR_ORDER, SPPR_ORDER,
};
use super::OpCtx;
use crate::copy::{copy_rels_for, Copied, CopyOptions, Edge, Policy};
use crate::inherit::text_style_for;
use crate::names::{A, NS_NONE, P};
use crate::pkg::{remap_rids, rids_in};
use crate::shapes::{self, Kind};
use crate::PptxEngine;
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::Result;
use serde_json::json;
use std::collections::BTreeSet;
use std::sync::Arc;

/// A node of a source part.
#[derive(Clone)]
struct At {
    doc: Arc<XmlDoc>,
    part: String,
    node: NodeId,
}

const PPR_ATTRS: [&str; 10] = [
    "marL",
    "marR",
    "indent",
    "algn",
    "defTabSz",
    "rtl",
    "eaLnBrk",
    "fontAlgn",
    "latinLnBrk",
    "hangingPunct",
];

const PPR_DEFAULTS: [(&str, &str); 10] = [
    ("marL", "0"),
    ("marR", "0"),
    ("indent", "0"),
    ("algn", "l"),
    ("defTabSz", "914400"),
    ("rtl", "0"),
    ("eaLnBrk", "1"),
    ("fontAlgn", "auto"),
    ("latinLnBrk", "0"),
    ("hangingPunct", "1"),
];

const RPR_ATTRS: [(&str, &str); 10] = [
    ("sz", "1800"),
    ("b", "0"),
    ("i", "0"),
    ("u", "none"),
    ("strike", "noStrike"),
    ("kern", "0"),
    ("cap", "none"),
    ("spc", "0"),
    ("baseline", "0"),
    ("normalizeH", "0"),
];

/// The `a:pPr` groups baked (lnSpc .. tabLst), as indexes of PPR_ORDER.
const PPR_GROUPS: std::ops::Range<usize> = 0..8;
/// The `a:rPr` groups baked (ln .. sym), as indexes of RPR_ORDER.
const RPR_GROUPS: std::ops::Range<usize> = 0..10;

const BODYPR_ATTRS: [&str; 19] = [
    "rot",
    "spcFirstLastPara",
    "vertOverflow",
    "horzOverflow",
    "vert",
    "wrap",
    "lIns",
    "tIns",
    "rIns",
    "bIns",
    "numCol",
    "spcCol",
    "rtlCol",
    "fromWordArt",
    "anchor",
    "anchorCtr",
    "forceAA",
    "upright",
    "compatLnSpc",
];

fn group_of(doc: &XmlDoc, parent: NodeId, order: &[&[&str]], g: usize) -> Option<NodeId> {
    doc.elements(parent)
        .find(|&c| rank(order, doc.local(c)) == g)
}

/// Grafted nodes whose relationship ids still name relationships of
/// another part (a picture bullet, a picture background), fixed at the end.
struct Writer {
    pending: Vec<(NodeId, String)>,
    count: usize,
}

impl Writer {
    fn graft(
        &mut self,
        d: &mut XmlDoc,
        parent: NodeId,
        order: &[&[&str]],
        from: &At,
        node: NodeId,
    ) -> NodeId {
        let at = slot(d, parent, order, from.doc.local(node));
        let n = graft(d, parent, Some(at), &from.doc, node);
        if !rids_in(d, n).is_empty() {
            self.pending.push((n, from.part.clone()));
        }
        self.count += 1;
        n
    }
}

/// The text-style levels a shape's paragraphs at level `n` (1-based) draw
/// from, highest priority first.
struct TextChain {
    /// (shape list style, owner list styles..., master text style, default text style, defPPr)
    lists: Vec<At>,
}

impl TextChain {
    fn levels(&self, n: usize) -> Vec<At> {
        let name = format!("lvl{n}pPr");
        let mut out = vec![];
        for l in &self.lists {
            let child = if l.doc.local(l.node) == "defPPr" {
                Some(l.node)
            } else {
                l.doc.child(l.node, A, &name)
            };
            if let Some(c) = child {
                out.push(At {
                    doc: l.doc.clone(),
                    part: l.part.clone(),
                    node: c,
                });
            }
        }
        out
    }
}

fn list_at(doc: &Arc<XmlDoc>, part: &str, node: Option<NodeId>) -> Option<At> {
    node.map(|n| At {
        doc: doc.clone(),
        part: part.to_string(),
        node: n,
    })
}

/// The presentation's `p:defaultTextStyle` (and its `a:defPPr`).
fn default_lists(engine: &PptxEngine) -> Result<Vec<At>> {
    let main = engine.main_part().to_string();
    let doc = engine.doc(&main)?;
    let mut out = vec![];
    if let Some(d) = doc.child(doc.root(), P, "defaultTextStyle") {
        out.extend(list_at(&doc, &main, Some(d)));
        out.extend(list_at(&doc, &main, doc.child(d, A, "defPPr")));
    }
    Ok(out)
}

fn master_list(engine: &PptxEngine, master: Option<&str>, category: &str) -> Result<Option<At>> {
    let Some(m) = master else { return Ok(None) };
    let doc = engine.doc(m)?;
    let node = doc
        .child(doc.root(), P, "txStyles")
        .and_then(|t| doc.child(t, P, category));
    Ok(list_at(&doc, m, node))
}

/// Keys (attribute names, `g{N}` for a child group) that some level sets.
fn keys(
    levels: &[At],
    attrs: &[&str],
    order: &[&[&str]],
    groups: std::ops::Range<usize>,
    run: bool,
) -> BTreeSet<String> {
    let mut out = BTreeSet::new();
    for l in levels {
        let node = if run {
            match l.doc.child(l.node, A, "defRPr") {
                Some(d) => d,
                None => continue,
            }
        } else {
            l.node
        };
        for a in attrs {
            if l.doc.attr(node, NS_NONE, a).is_some() {
                out.insert(a.to_string());
            }
        }
        for g in groups.clone() {
            if group_of(&l.doc, node, order, g).is_some() {
                out.insert(format!("g{g}"));
            }
        }
    }
    out
}

/// What this deck's chain gives an ordinary shape's text at each level.
struct DestKeys {
    para: Vec<BTreeSet<String>>,
    run: Vec<BTreeSet<String>>,
}

fn dest_keys(engine: &PptxEngine, layout: &str) -> Result<DestKeys> {
    let master = engine.master_of(layout)?;
    let mut lists = vec![];
    lists.extend(master_list(engine, master.as_deref(), "otherStyle")?);
    lists.extend(default_lists(engine)?);
    let chain = TextChain { lists };
    let rattrs: Vec<&str> = RPR_ATTRS.iter().map(|a| a.0).collect();
    let mut para = vec![];
    let mut run = vec![];
    for n in 1..=9 {
        let lv = chain.levels(n);
        para.push(keys(&lv, &PPR_ATTRS, PPR_ORDER, PPR_GROUPS, false));
        run.push(keys(&lv, &rattrs, RPR_ORDER, RPR_GROUPS, true));
    }
    Ok(DestKeys { para, run })
}

/// A default element for a paragraph group this deck sets and the source
/// leaves to PowerPoint.
fn default_ppr_group(d: &mut XmlDoc, ppr: NodeId, g: usize) {
    let name = PPR_ORDER[g][0];
    let local = match name {
        "buClrTx" | "buSzTx" | "buFontTx" => name,
        "buNone" => "buNone",
        other => other,
    };
    let e = put_new(d, ppr, PPR_ORDER, A, local, "a");
    match local {
        "lnSpc" => {
            let c = d.new_element(e, A, "spcPct", "a");
            d.append(e, c);
            d.set_attr(c, NS_NONE, "val", "", "100000");
        }
        "spcBef" | "spcAft" => {
            let c = d.new_element(e, A, "spcPts", "a");
            d.append(e, c);
            d.set_attr(c, NS_NONE, "val", "", "0");
        }
        _ => {}
    }
}

#[allow(clippy::too_many_arguments)]
fn bake_props(
    d: &mut XmlDoc,
    w: &mut Writer,
    target: NodeId,
    own: Option<(&XmlDoc, NodeId)>,
    levels: &[At],
    attrs: &[(&str, &str)],
    order: &[&[&str]],
    groups: std::ops::Range<usize>,
    dest: &BTreeSet<String>,
    skip_group: &dyn Fn(usize) -> bool,
) {
    for (a, default) in attrs {
        if own.is_some_and(|(od, on)| od.attr(on, NS_NONE, a).is_some()) {
            continue;
        }
        match levels.iter().find_map(|l| l.doc.attr(l.node, NS_NONE, a)) {
            Some(v) => d.set_attr(target, NS_NONE, a, "", &v),
            None if dest.contains(*a) => d.set_attr(target, NS_NONE, a, "", default),
            None => continue,
        }
        w.count += 1;
    }
    for g in groups {
        if skip_group(g) {
            continue;
        }
        if own.is_some_and(|(od, on)| group_of(od, on, order, g).is_some()) {
            continue;
        }
        if group_of(d, target, order, g).is_some() {
            continue;
        }
        if let Some((l, n)) = levels
            .iter()
            .find_map(|l| group_of(&l.doc, l.node, order, g).map(|n| (l, n)))
        {
            w.graft(d, target, order, l, n);
        } else if dest.contains(&format!("g{g}")) && std::ptr::eq(order, PPR_ORDER) {
            default_ppr_group(d, target, g);
            w.count += 1;
        }
    }
}

/// `a:pPr` of a paragraph, created as its first child when missing.
fn ensure_ppr(d: &mut XmlDoc, p: NodeId) -> NodeId {
    match d.child(p, A, "pPr") {
        Some(x) => x,
        None => {
            let e = d.new_element(p, A, "pPr", "a");
            d.insert(p, 0, e);
            e
        }
    }
}

/// `a:rPr` of a run, field or break, created as its first child when missing.
fn ensure_rpr(d: &mut XmlDoc, r: NodeId) -> NodeId {
    match d.child(r, A, "rPr") {
        Some(x) => x,
        None => {
            let e = d.new_element(r, A, "rPr", "a");
            d.insert(r, 0, e);
            e
        }
    }
}

/// The levels as their `a:defRPr` children.
fn run_levels(levels: &[At]) -> Vec<At> {
    levels
        .iter()
        .filter_map(|l| {
            l.doc.child(l.node, A, "defRPr").map(|n| At {
                doc: l.doc.clone(),
                part: l.part.clone(),
                node: n,
            })
        })
        .collect()
}

/// The text of a `p:txBody` (in the new slide) baked from its source twin.
#[allow(clippy::too_many_arguments)]
fn bake_text(
    d: &mut XmlDoc,
    w: &mut Writer,
    sdoc: &Arc<XmlDoc>,
    sbody: NodeId,
    nbody: NodeId,
    chain: &TextChain,
    font_ref: Option<NodeId>,
    dest: &DestKeys,
) {
    let sparas: Vec<NodeId> = sdoc
        .elements(sbody)
        .filter(|&p| sdoc.is(p, A, "p"))
        .collect();
    let nparas: Vec<NodeId> = d.elements(nbody).filter(|&p| d.is(p, A, "p")).collect();
    for (sp, np) in sparas.into_iter().zip(nparas) {
        let sppr = sdoc.child(sp, A, "pPr");
        let lvl = sppr
            .and_then(|p| sdoc.attr(p, NS_NONE, "lvl"))
            .and_then(|v| v.parse::<usize>().ok())
            .unwrap_or(0)
            .min(8);
        let levels = chain.levels(lvl + 1);
        // the bullet the paragraph shows: no bullet colors or sizes to
        // write for a paragraph without one
        let bullet = sppr
            .and_then(|p| group_of(sdoc, p, PPR_ORDER, 6).map(|n| sdoc.local(n).to_string()))
            .or_else(|| {
                levels.iter().find_map(|l| {
                    group_of(&l.doc, l.node, PPR_ORDER, 6).map(|n| l.doc.local(n).to_string())
                })
            });
        let no_bullet = bullet.as_deref().is_none_or(|b| b == "buNone");
        let had_ppr = d.child(np, A, "pPr").is_some();
        let ppr = ensure_ppr(d, np);
        let pattrs: Vec<(&str, &str)> = PPR_DEFAULTS.to_vec();
        bake_props(
            d,
            w,
            ppr,
            sppr.map(|p| (sdoc.as_ref(), p)),
            &levels,
            &pattrs,
            PPR_ORDER,
            PPR_GROUPS,
            &dest.para[lvl],
            &|g| no_bullet && (3..=5).contains(&g),
        );
        if !had_ppr && d.elements(ppr).next().is_none() && d.el(ppr).attrs.is_empty() {
            d.detach(ppr);
        }
        let rlevels = run_levels(&levels);
        // runs, fields and breaks of the source paragraph, with their twins
        let sitems: Vec<NodeId> = sdoc
            .elements(sp)
            .filter(|&c| matches!(sdoc.local(c), "r" | "fld" | "br" | "endParaRPr"))
            .collect();
        let nitems: Vec<NodeId> = d
            .elements(np)
            .filter(|&c| matches!(d.local(c), "r" | "fld" | "br" | "endParaRPr"))
            .collect();
        let mut items: Vec<(Option<NodeId>, NodeId)> = sitems
            .iter()
            .zip(nitems.iter())
            .map(|(s, n)| (Some(*s), *n))
            .collect();
        let has_text = sitems.iter().any(|&c| matches!(sdoc.local(c), "r" | "fld"));
        if !has_text && !sitems.iter().any(|&c| sdoc.local(c) == "endParaRPr") {
            // an empty paragraph: its end mark decides its height
            let e = d.new_element(np, A, "endParaRPr", "a");
            let ext = d.elements(np).find(|&c| d.local(c) == "extLst");
            match ext {
                Some(x) => d.insert_before(x, e),
                None => d.append(np, e),
            }
            items.push((None, e));
        }
        for (s, n) in items {
            let (own, target) = if d.local(n) == "endParaRPr" {
                (s.map(|s| (sdoc.as_ref(), s)), n)
            } else {
                let srpr = s.and_then(|s| sdoc.child(s, A, "rPr"));
                (srpr.map(|r| (sdoc.as_ref(), r)), ensure_rpr(d, n))
            };
            if let Some(fr) = font_ref {
                // a shape style's font and text color sit below the
                // placeholder and list styles, above the master's
                bake_font_ref(d, w, target, own, sdoc, fr, &rlevels);
            }
            let rattrs: Vec<(&str, &str)> = RPR_ATTRS.to_vec();
            bake_props(
                d,
                w,
                target,
                own,
                &rlevels,
                &rattrs,
                RPR_ORDER,
                RPR_GROUPS,
                &dest.run[lvl],
                &|_| false,
            );
        }
    }
}

/// A shape style's `a:fontRef`: its font (major/minor) and color, written
/// when neither the run nor a list style above the master sets them.
#[allow(clippy::too_many_arguments)]
fn bake_font_ref(
    d: &mut XmlDoc,
    w: &mut Writer,
    target: NodeId,
    own: Option<(&XmlDoc, NodeId)>,
    sdoc: &Arc<XmlDoc>,
    fr: NodeId,
    levels: &[At],
) {
    // levels above the master text style: the shape's and its owners' list styles
    let above: Vec<&At> = levels
        .iter()
        .filter(|l| {
            l.doc.ancestor(l.node, P, "txStyles").is_none()
                && l.doc.ancestor(l.node, P, "defaultTextStyle").is_none()
        })
        .collect();
    let sets = |g: usize| {
        own.is_some_and(|(od, on)| group_of(od, on, RPR_ORDER, g).is_some())
            || above
                .iter()
                .any(|l| group_of(&l.doc, l.node, RPR_ORDER, g).is_some())
            || group_of(d, target, RPR_ORDER, g).is_some()
    };
    let (latin_set, fill_set) = (sets(6), sets(1));
    let which = sdoc.attr(fr, NS_NONE, "idx").unwrap_or_default();
    let face = match which.as_str() {
        "major" => Some("+mj-lt"),
        "minor" => Some("+mn-lt"),
        _ => None,
    };
    if let Some(face) = face {
        if !latin_set {
            let e = put_new(d, target, RPR_ORDER, A, "latin", "a");
            d.set_attr(e, NS_NONE, "typeface", "", face);
            w.count += 1;
        }
    }
    if let Some(color) = sdoc.elements(fr).next() {
        if !fill_set {
            let fill = put_new(d, target, RPR_ORDER, A, "solidFill", "a");
            graft(d, fill, None, sdoc, color);
            w.count += 1;
        }
    }
}

/// Fill, line or effects a shape style draws from the theme, as an element
/// grafted into `sppr` (with the style's color in place of `phClr`).
#[allow(clippy::too_many_arguments)]
fn bake_style_ref(
    d: &mut XmlDoc,
    w: &mut Writer,
    sppr: NodeId,
    look: &Look,
    theme_part: &str,
    sdoc: &Arc<XmlDoc>,
    style_ref: NodeId,
    kind: &str,
) {
    let idx: usize = sdoc
        .attr(style_ref, NS_NONE, "idx")
        .and_then(|v| v.parse().ok())
        .unwrap_or(0);
    let Some(theme) = look.theme.clone() else {
        return;
    };
    let (group, entry) = match kind {
        "fillRef" => (
            "solidFill",
            if idx >= 1001 {
                look.style_entry("bgFillStyleLst", idx - 1000)
            } else {
                look.style_entry("fillStyleLst", idx)
            },
        ),
        "lnRef" => ("ln", look.style_entry("lnStyleLst", idx)),
        _ => (
            "effectLst",
            look.style_entry("effectStyleLst", idx).and_then(|e| {
                theme
                    .elements(e)
                    .find(|&c| matches!(theme.local(c), "effectLst" | "effectDag"))
            }),
        ),
    };
    if group_child(d, sppr, SPPR_ORDER, group).is_some() {
        return;
    }
    let from = At {
        doc: theme.clone(),
        part: theme_part.to_string(),
        node: theme.root(),
    };
    let n = match (kind, idx, entry) {
        ("fillRef", 0, _) => put_new(d, sppr, SPPR_ORDER, A, "noFill", "a"),
        (_, 0, _) => return,
        (_, _, Some(e)) => w.graft(d, sppr, SPPR_ORDER, &from, e),
        _ => return,
    };
    let color = sdoc.elements(style_ref).next();
    let ph: Vec<NodeId> = d
        .descendants(n)
        .into_iter()
        .filter(|&c| {
            d.is(c, A, "schemeClr") && d.attr(c, NS_NONE, "val").as_deref() == Some("phClr")
        })
        .collect();
    for p in ph {
        if let Some(c) = color {
            let parent = d.parent(p).expect("attached");
            let at = d.index_in_parent(p).expect("attached");
            // keep the theme entry's own transforms of phClr
            let new = graft(d, parent, Some(at), sdoc, c);
            let kids: Vec<NodeId> = d.children(p).to_vec();
            for k in kids {
                d.detach(k);
                d.append(new, k);
            }
        }
        d.detach(p);
    }
}

/// Background: the one the slide showed, as its own `p:bg` with an
/// explicit fill.
fn bake_background(
    src: &PptxEngine,
    src_part: &str,
    d: &mut XmlDoc,
    w: &mut Writer,
    look: &Look,
) -> Result<Option<&'static str>> {
    let ncsld = d.child(d.root(), P, "cSld");
    let Some(ncsld) = ncsld else { return Ok(None) };
    let mut from: Option<(At, &'static str)> = None;
    let mut out = None;
    let layout = src.layout_of(src_part)?;
    let master = match &layout {
        Some(l) => src.master_of(l)?,
        None => None,
    };
    if d.child(ncsld, P, "bg").is_none() {
        for (p, what) in [(layout.clone(), "layout"), (master.clone(), "master")] {
            let Some(p) = p else { continue };
            let doc = src.doc(&p)?;
            if let Some(bg) = doc
                .child(doc.root(), P, "cSld")
                .and_then(|c| doc.child(c, P, "bg"))
            {
                from = Some((
                    At {
                        doc: doc.clone(),
                        part: p.clone(),
                        node: bg,
                    },
                    what,
                ));
                break;
            }
        }
        match &from {
            Some((at, what)) => {
                w.graft(d, ncsld, CSLD_ORDER, at, at.node);
                out = Some(*what);
            }
            None => return Ok(None),
        }
    }
    let bg = d.child(ncsld, P, "bg").expect("there now");
    if let Some(r) = d.child(bg, P, "bgRef") {
        let idx: usize = d
            .attr(r, NS_NONE, "idx")
            .and_then(|v| v.parse().ok())
            .unwrap_or(0);
        let entry = if idx >= 1001 {
            look.style_entry("bgFillStyleLst", idx - 1000)
        } else {
            look.style_entry("fillStyleLst", idx)
        };
        if let (Some(e), Some(theme)) = (entry, look.theme.clone()) {
            let theme_part = theme_part_of(src, master.as_deref())?;
            let pr = d.new_element(bg, P, "bgPr", "p");
            d.insert_before(r, pr);
            let from = At {
                doc: theme.clone(),
                part: theme_part,
                node: e,
            };
            let fill = w.graft(d, pr, &[], &from, e);
            let color = d.elements(r).next();
            let ph: Vec<NodeId> = d
                .descendants(fill)
                .into_iter()
                .filter(|&c| {
                    d.is(c, A, "schemeClr") && d.attr(c, NS_NONE, "val").as_deref() == Some("phClr")
                })
                .collect();
            for p in ph {
                if let Some(c) = color {
                    let copy = d.deep_clone(c);
                    d.insert_before(p, copy);
                    let kids: Vec<NodeId> = d.children(p).to_vec();
                    for k in kids {
                        d.detach(k);
                        d.append(copy, k);
                    }
                }
                d.detach(p);
            }
            let eff = d.new_element(pr, A, "effectLst", "a");
            d.append(pr, eff);
            d.detach(r);
            out = Some(out.unwrap_or("theme"));
        }
    }
    Ok(out)
}

fn theme_part_of(src: &PptxEngine, master: Option<&str>) -> Result<String> {
    Ok(match master {
        Some(m) => src.theme_of(m)?.unwrap_or_default(),
        None => String::new(),
    })
}

/// Shapes of the source's layout and master that draw on every slide
/// (logos, bars), which the slide leaves behind.
fn decorations(src: &PptxEngine, src_part: &str) -> Result<usize> {
    let mut n = 0;
    let Some(layout) = src.layout_of(src_part)? else {
        return Ok(0);
    };
    let ld = src.doc(&layout)?;
    let shows_master = !matches!(
        ld.attr(ld.root(), NS_NONE, "showMasterSp").as_deref(),
        Some("0" | "false")
    );
    let sd = src.doc(src_part)?;
    let slide_shows = !matches!(
        sd.attr(sd.root(), NS_NONE, "showMasterSp").as_deref(),
        Some("0" | "false")
    );
    if !slide_shows {
        return Ok(0);
    }
    let count = |doc: &XmlDoc| {
        shapes::tree(doc).map_or(0, |t| {
            t.shapes
                .iter()
                .filter(|s| s.ph.is_none() && s.parent.is_none())
                .count()
        })
    };
    n += count(&ld);
    if shows_master {
        if let Some(m) = src.master_of(&layout)? {
            let md = src.doc(&m)?;
            n += count(&md);
        }
    }
    Ok(n)
}

pub(super) fn bake(
    engine: &mut PptxEngine,
    src: &PptxEngine,
    src_part: &str,
    copied: &Copied,
    layout: &str,
    label: &str,
    ctx: &mut OpCtx,
) -> Result<()> {
    let new_part = copied.root.clone();
    let look = Look::of_slide(src, src_part)?;
    let sdoc = src.doc(src_part)?;
    let Some(stree) = shapes::tree(&sdoc) else {
        return Ok(());
    };
    let src_layout = src.layout_of(src_part)?;
    let src_master = match &src_layout {
        Some(l) => src.master_of(l)?,
        None => None,
    };
    let theme_part = theme_part_of(src, src_master.as_deref())?;
    let defaults = default_lists(src)?;
    let dest = dest_keys(engine, layout)?;

    // per shape: its owners (layout and master placeholders) and text chain
    struct Plan {
        index: usize,
        owners: Vec<At>,
        chain: TextChain,
        font_ref: Option<NodeId>,
        style_refs: Vec<(NodeId, String)>,
        own_xfrm: bool,
        eff_xfrm: Option<shapes::Xfrm>,
        was: Option<serde_json::Value>,
    }
    let mut plans = vec![];
    for (i, s) in stree.shapes.iter().enumerate() {
        let mut owners = vec![];
        if let Some(ph) = &s.ph {
            let chain = src.placeholder_chain(src_part, ph)?;
            for r in [chain.layout, chain.master].into_iter().flatten() {
                owners.push(At {
                    doc: src.doc(&r.part)?,
                    part: r.part.clone(),
                    node: r.node,
                });
            }
        }
        let mut lists = vec![];
        if let Some(tb) = s.txbody {
            lists.extend(list_at(&sdoc, src_part, sdoc.child(tb, A, "lstStyle")));
        }
        for o in &owners {
            let tb = o.doc.child(o.node, P, "txBody");
            lists.extend(list_at(
                &o.doc,
                &o.part,
                tb.and_then(|t| o.doc.child(t, A, "lstStyle")),
            ));
        }
        let category = text_style_for(s.ph.as_ref());
        lists.extend(master_list(src, src_master.as_deref(), category)?);
        lists.extend(defaults.iter().cloned());
        let style = sdoc.child(s.node, P, "style");
        let font_ref = style.and_then(|st| sdoc.child(st, A, "fontRef"));
        let style_refs = style
            .map(|st| {
                ["fillRef", "lnRef", "effectRef"]
                    .into_iter()
                    .filter_map(|k| sdoc.child(st, A, k).map(|n| (n, k.to_string())))
                    .collect()
            })
            .unwrap_or_default();
        let own_xfrm = s.xfrm.and_then(|x| x.rect()).is_some();
        let eff_xfrm = if own_xfrm || s.ph.is_none() {
            None
        } else {
            src.effective_xfrm(src_part, &stree, i)?.map(|(x, _)| x)
        };
        plans.push(Plan {
            index: i,
            owners,
            chain: TextChain { lists },
            font_ref,
            style_refs,
            own_xfrm,
            eff_xfrm,
            was: s.ph.as_ref().map(|p| json!({"type": p.ty, "idx": p.idx})),
        });
    }

    let mut w = Writer {
        pending: vec![],
        count: 0,
    };
    let mut notes = vec![];
    let bg_from;
    {
        let d = engine.doc_mut(&new_part)?;
        let Some(ntree) = shapes::tree(d) else {
            return Ok(());
        };
        for plan in &plans {
            let s = &stree.shapes[plan.index];
            let n = &ntree.shapes[plan.index];
            let before = w.count;
            let sppr = match s.kind {
                Kind::Group => d.child(n.node, P, "grpSpPr"),
                Kind::Table
                | Kind::Chart
                | Kind::Diagram
                | Kind::Ole
                | Kind::Graphic
                | Kind::Ink => None,
                _ => d.child(n.node, P, "spPr"),
            };
            if let Some(ph) = &n.ph {
                d.detach(ph.node);
                if let Some(sppr) = sppr {
                    if !plan.own_xfrm {
                        if let Some(x) = &plan.eff_xfrm {
                            write_xfrm(d, sppr, x);
                            w.count += 1;
                        }
                    }
                    let ssppr = sdoc.child(s.node, P, "spPr");
                    for g in 1..7 {
                        if ssppr.is_some_and(|sp| group_of(&sdoc, sp, SPPR_ORDER, g).is_some()) {
                            continue;
                        }
                        if group_of(d, sppr, SPPR_ORDER, g).is_some() {
                            continue;
                        }
                        let hit = plan.owners.iter().find_map(|o| {
                            o.doc
                                .child(o.node, P, "spPr")
                                .and_then(|sp| group_of(&o.doc, sp, SPPR_ORDER, g))
                                .map(|x| (o, x))
                        });
                        match hit {
                            Some((o, x)) => {
                                w.graft(d, sppr, SPPR_ORDER, o, x);
                            }
                            None if g == 1 => {
                                super::xml::ensure_geometry(d, sppr);
                            }
                            None => {}
                        }
                    }
                }
                if let (Some(stb), Some(ntb)) = (s.txbody, n.txbody) {
                    if let (Some(sb), Some(nb)) =
                        (sdoc.child(stb, A, "bodyPr"), d.child(ntb, A, "bodyPr"))
                    {
                        let obody: Vec<At> = plan
                            .owners
                            .iter()
                            .filter_map(|o| {
                                o.doc
                                    .child(o.node, P, "txBody")
                                    .and_then(|t| o.doc.child(t, A, "bodyPr"))
                                    .map(|b| At {
                                        doc: o.doc.clone(),
                                        part: o.part.clone(),
                                        node: b,
                                    })
                            })
                            .collect();
                        let battrs: Vec<(&str, &str)> =
                            BODYPR_ATTRS.iter().map(|a| (*a, "")).collect();
                        for (a, _) in &battrs {
                            if sdoc.attr(sb, NS_NONE, a).is_some() {
                                continue;
                            }
                            if let Some(v) =
                                obody.iter().find_map(|l| l.doc.attr(l.node, NS_NONE, a))
                            {
                                d.set_attr(nb, NS_NONE, a, "", &v);
                                w.count += 1;
                            }
                        }
                        for g in 0..4 {
                            if group_of(&sdoc, sb, BODYPR_ORDER, g).is_some() {
                                continue;
                            }
                            if let Some((l, x)) = obody.iter().find_map(|l| {
                                group_of(&l.doc, l.node, BODYPR_ORDER, g).map(|x| (l, x))
                            }) {
                                w.graft(d, nb, BODYPR_ORDER, l, x);
                            }
                        }
                    }
                }
            }
            if let Some(sppr) = sppr {
                for (r, kind) in &plan.style_refs {
                    bake_style_ref(d, &mut w, sppr, &look, &theme_part, &sdoc, *r, kind);
                }
            }
            if let (Some(stb), Some(ntb)) = (s.txbody, n.txbody) {
                bake_text(
                    d,
                    &mut w,
                    &sdoc,
                    stb,
                    ntb,
                    &plan.chain,
                    plan.font_ref,
                    &dest,
                );
            }
            if w.count > before || plan.was.is_some() {
                let mut after = json!({"values_written": w.count - before});
                if let Some(was) = &plan.was {
                    after["was_placeholder"] = was.clone();
                    after["now"] = json!("an ordinary shape (its text stays editable)");
                }
                notes.push((format!("{label}/{}", n.key()), after));
            }
        }
        bg_from = bake_background(src, src_part, d, &mut w, &look)?;
    }
    // relationships of grafted pictures (bullets, backgrounds)
    for (node, owner) in std::mem::take(&mut w.pending) {
        let rids = {
            let d = engine.doc(&new_part)?;
            rids_in(&d, node)
        };
        let policy = |_: &Edge| Policy::Copy;
        let (map, _) = copy_rels_for(
            engine,
            &new_part,
            &src.pkg,
            &owner,
            &rids,
            &CopyOptions {
                policy: &policy,
                dedup_binaries: true,
            },
        )?;
        let d = engine.doc_mut(&new_part)?;
        remap_rids(d, node, &map);
    }
    let (colors, fonts) = {
        let d = engine.doc_mut(&new_part)?;
        let root = d.root();
        (fix_colors(d, root, &look), fix_fonts(d, root, &look))
    };
    let mut charts = 0;
    for p in copied.added() {
        if engine
            .content_type(p)?
            .is_some_and(|c| c.ends_with("drawingml.chart+xml"))
        {
            let d = engine.doc_mut(p)?;
            let root = d.root();
            fix_colors(d, root, &look);
            fix_fonts(d, root, &look);
            charts += 1;
        }
    }
    for (at, after) in notes {
        ctx.side_effect(at, "look_written", None, Some(after));
    }
    let mut summary = json!({"theme_colors_fixed": colors, "theme_fonts_fixed": fonts});
    if let Some(b) = bg_from {
        summary["background"] = json!(format!("written from the source {b}"));
    }
    ctx.side_effect(label.to_string(), "look_written", None, Some(summary));
    let deco = decorations(src, src_part)?;
    if deco > 0 {
        ctx.warn(format!(
            "{label}: the source's layout or master draws {deco} shape(s) on its slides (a logo, a band...); keep_look brings the slide's own shapes, not those"
        ));
    }
    if charts > 0 {
        ctx.warn(format!(
            "{label}: chart colors the chart states were fixed; colors a chart picks automatically follow this deck's theme"
        ));
    }
    if stree.shapes.iter().any(|s| s.kind == Kind::Table) {
        ctx.warn(format!(
            "{label}: table style colors follow this deck's theme; cell formatting the table states was kept"
        ));
    }
    Ok(())
}
