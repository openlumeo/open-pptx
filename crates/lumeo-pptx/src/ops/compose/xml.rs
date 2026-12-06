//! Tree helpers for composition: copying an element from one part's tree
//! into another's, inserting a child at its schema position, and resolving
//! theme colors and fonts the way the source deck shows them.

use crate::names::{A, NS_NONE, P};
use crate::PptxEngine;
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::Result;
use std::collections::BTreeMap;
use std::sync::Arc;

/// The URI a prefix is bound to at `node` of `doc` (its own declarations
/// and its ancestors').
fn declared_uri(doc: &XmlDoc, node: NodeId, prefix: &str) -> Option<String> {
    let want = if prefix.is_empty() {
        "xmlns".to_string()
    } else {
        format!("xmlns:{prefix}")
    };
    let mut cur = Some(node);
    while let Some(c) = cur {
        if let Some(e) = doc.try_el(c) {
            if let Some(a) = e.attrs.iter().find(|a| a.name == want) {
                return Some(a.value());
            }
        }
        cur = doc.parent(c);
    }
    None
}

/// Copy element `node` of `src` (with its subtree) into `dst` as child
/// number `at` of `parent` (appended when `None`). Names take the prefix
/// `dst` binds at `parent` for their namespace; a namespace `dst` does not
/// bind there is declared on the copied element with the source's prefix.
pub fn graft(
    dst: &mut XmlDoc,
    parent: NodeId,
    at: Option<usize>,
    src: &XmlDoc,
    node: NodeId,
) -> NodeId {
    let e = src.el(node);
    let ns = e.ns;
    let src_prefix = e.prefix().to_string();
    let bound = dst.prefix_for(parent, ns).is_some();
    let el = if ns == NS_NONE || bound {
        dst.new_element(parent, ns, e.local(), &src_prefix)
    } else {
        let name = if src_prefix.is_empty() {
            e.local().to_string()
        } else {
            format!("{src_prefix}:{}", e.local())
        };
        dst.new_element_q(&name, ns)
    };
    match at {
        Some(i) => dst.insert(parent, i, el),
        None => dst.append(parent, el),
    }
    if ns != NS_NONE && !bound {
        if let Some(uri) = declared_uri(src, node, &src_prefix) {
            let q = if src_prefix.is_empty() {
                "xmlns".to_string()
            } else {
                format!("xmlns:{src_prefix}")
            };
            dst.set_attr_q(el, &q, NS_NONE, &uri);
        }
    }
    let attrs: Vec<(u8, String, String, String)> = e
        .attrs
        .iter()
        .filter(|a| !a.name.starts_with("xmlns"))
        .map(|a| {
            let prefix = a.name.split_once(':').map(|p| p.0).unwrap_or("");
            (a.ns, a.local().to_string(), prefix.to_string(), a.value())
        })
        .collect();
    for (ans, local, prefix, value) in attrs {
        if ans == NS_NONE {
            dst.set_attr_q(el, &local, NS_NONE, &value);
            continue;
        }
        if dst.prefix_for(el, ans).is_none() {
            if let Some(uri) = declared_uri(src, node, &prefix) {
                dst.set_attr_q(el, &format!("xmlns:{prefix}"), NS_NONE, &uri);
            }
        }
        dst.set_attr(el, ans, &local, &prefix, &value);
    }
    let kids: Vec<NodeId> = src.elements(node).collect();
    if kids.is_empty() {
        let t = src.own_text(node);
        if !t.is_empty() {
            let tn = dst.new_text(&t);
            dst.append(el, tn);
        }
    }
    for k in kids {
        graft(dst, el, None, src, k);
    }
    el
}

/// Position of a local name in a schema order (groups of names that share
/// a position). Names not listed sort last.
pub fn rank(order: &[&[&str]], local: &str) -> usize {
    order
        .iter()
        .position(|g| g.contains(&local))
        .unwrap_or(order.len())
}

/// The child index at which an element named `local` goes in `parent`.
pub fn slot(doc: &XmlDoc, parent: NodeId, order: &[&[&str]], local: &str) -> usize {
    let r = rank(order, local);
    let kids = doc.children(parent).to_vec();
    kids.iter()
        .position(|&c| doc.is_element(c) && rank(order, doc.local(c)) > r)
        .unwrap_or(kids.len())
}

/// The child of `parent` in the group of `local` (same schema position).
pub fn group_child(doc: &XmlDoc, parent: NodeId, order: &[&[&str]], local: &str) -> Option<NodeId> {
    let r = rank(order, local);
    if r == order.len() {
        return None;
    }
    doc.elements(parent)
        .find(|&c| rank(order, doc.local(c)) == r)
}

/// A new element in namespace `ns` inserted into `parent` at its schema
/// position.
pub fn put_new(
    doc: &mut XmlDoc,
    parent: NodeId,
    order: &[&[&str]],
    ns: u8,
    local: &str,
    prefix: &str,
) -> NodeId {
    let at = slot(doc, parent, order, local);
    let e = doc.new_element(parent, ns, local, prefix);
    doc.insert(parent, at, e);
    e
}

/// The child `local` of `parent`, created at its schema position when
/// missing.
pub fn ensure_child(
    doc: &mut XmlDoc,
    parent: NodeId,
    order: &[&[&str]],
    ns: u8,
    local: &str,
    prefix: &str,
) -> NodeId {
    match doc.child(parent, ns, local) {
        Some(c) => c,
        None => put_new(doc, parent, order, ns, local, prefix),
    }
}

/// `p:presentation` child order.
pub const PRESENTATION_ORDER: &[&[&str]] = &[
    &["sldMasterIdLst"],
    &["notesMasterIdLst"],
    &["handoutMasterIdLst"],
    &["sldIdLst"],
    &["sldSz"],
    &["notesSz"],
    &["smartTags"],
    &["embeddedFontLst"],
    &["custShowLst"],
    &["photoAlbum"],
    &["custDataLst"],
    &["kinsoku"],
    &["defaultTextStyle"],
    &["modifyVerifier"],
    &["extLst"],
];

/// `p:sldMaster` child order.
pub const MASTER_ORDER: &[&[&str]] = &[
    &["cSld"],
    &["clrMap"],
    &["sldLayoutIdLst"],
    &["transition"],
    &["timing"],
    &["hf"],
    &["txStyles"],
    &["extLst"],
];

/// `p:cSld` child order.
pub const CSLD_ORDER: &[&[&str]] = &[
    &["bg"],
    &["spTree"],
    &["custDataLst"],
    &["controls"],
    &["extLst"],
];

/// `p:spPr` (CT_ShapeProperties) child order.
pub const SPPR_ORDER: &[&[&str]] = &[
    &["xfrm"],
    &["custGeom", "prstGeom"],
    &[
        "noFill",
        "solidFill",
        "gradFill",
        "blipFill",
        "pattFill",
        "grpFill",
    ],
    &["ln"],
    &["effectLst", "effectDag"],
    &["scene3d"],
    &["sp3d"],
    &["extLst"],
];

/// `a:bodyPr` child order.
pub const BODYPR_ORDER: &[&[&str]] = &[
    &["prstTxWarp"],
    &["noAutofit", "normAutofit", "spAutoFit"],
    &["scene3d"],
    &["sp3d", "flatTx"],
    &["extLst"],
];

/// `a:pPr` (and `a:lvlNpPr`) child order.
pub const PPR_ORDER: &[&[&str]] = &[
    &["lnSpc"],
    &["spcBef"],
    &["spcAft"],
    &["buClrTx", "buClr"],
    &["buSzTx", "buSzPct", "buSzPts"],
    &["buFontTx", "buFont"],
    &["buNone", "buAutoNum", "buChar", "buBlip"],
    &["tabLst"],
    &["defRPr"],
    &["extLst"],
];

/// `a:rPr` (`a:defRPr`, `a:endParaRPr`) child order.
pub const RPR_ORDER: &[&[&str]] = &[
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
    &["rtl"],
    &["extLst"],
];

/// The look a deck gives a slide: its theme (colors through the color map,
/// fonts) as the slide sees it.
#[derive(Clone)]
pub struct Look {
    pub theme: Option<Arc<XmlDoc>>,
    /// Scheme color name -> RRGGBB in the theme.
    colors: BTreeMap<String, String>,
    /// bg1/tx1/bg2/tx2/... -> theme color name.
    map: BTreeMap<String, String>,
    /// (major, minor) typefaces of latin, ea, cs.
    fonts: [(Option<String>, Option<String>); 3],
}

fn clr_map_attrs(doc: &XmlDoc, node: NodeId, into: &mut BTreeMap<String, String>) {
    if let Some(e) = doc.try_el(node) {
        for a in &e.attrs {
            if a.ns == NS_NONE && !a.name.starts_with("xmlns") {
                into.insert(a.local().to_string(), a.value());
            }
        }
    }
}

/// `p:clrMapOvr/a:overrideClrMapping` of a slide or layout tree.
fn override_map(doc: &XmlDoc) -> Option<NodeId> {
    let ovr = doc.child(doc.root(), P, "clrMapOvr")?;
    doc.child(ovr, A, "overrideClrMapping")
}

impl Look {
    /// The look of a slide (or layout) part of `engine`: its master's theme
    /// and color map, with the layout's and slide's overrides.
    pub fn of_slide(engine: &PptxEngine, part: &str) -> Result<Look> {
        let doc = engine.doc(part)?;
        let local = doc.local(doc.root()).to_string();
        let (layout, slide) = if local == "sldLayout" {
            (Some(part.to_string()), None)
        } else {
            (engine.layout_of(part)?, Some(part.to_string()))
        };
        let master = match &layout {
            Some(l) => engine.master_of(l)?,
            None => None,
        };
        let mut map = BTreeMap::new();
        if let Some(m) = &master {
            let md = engine.doc(m)?;
            if let Some(cm) = md.child(md.root(), P, "clrMap") {
                clr_map_attrs(&md, cm, &mut map);
            }
        }
        for p in [layout.clone(), slide].into_iter().flatten() {
            let d = engine.doc(&p)?;
            if let Some(o) = override_map(&d) {
                map.clear();
                clr_map_attrs(&d, o, &mut map);
            }
        }
        let theme = match &master {
            Some(m) => match engine.theme_of(m)? {
                Some(t) => Some(engine.doc(&t)?),
                None => None,
            },
            None => None,
        };
        Ok(Look::new(theme, map))
    }

    fn new(theme: Option<Arc<XmlDoc>>, map: BTreeMap<String, String>) -> Look {
        let mut colors = BTreeMap::new();
        let mut fonts: [(Option<String>, Option<String>); 3] = Default::default();
        if let Some(t) = &theme {
            // the theme's own schemes are the ones in a:themeElements; the
            // a:extraClrSchemeLst holds alternatives that are not shown
            let elements = t.child(t.root(), A, "themeElements");
            for n in elements
                .map(|e| t.elements(e).collect::<Vec<_>>())
                .unwrap_or_default()
            {
                if t.is(n, A, "clrScheme") {
                    for c in t.elements(n) {
                        let Some(v) = t.elements(c).next() else {
                            continue;
                        };
                        let rgb = match t.local(v) {
                            "srgbClr" => t.attr(v, NS_NONE, "val"),
                            "sysClr" => t.attr(v, NS_NONE, "lastClr"),
                            _ => None,
                        };
                        if let Some(rgb) = rgb {
                            colors.insert(t.local(c).to_string(), rgb.to_ascii_uppercase());
                        }
                    }
                }
                if t.is(n, A, "fontScheme") {
                    for (slot, which) in [(0usize, "majorFont"), (1, "minorFont")] {
                        let Some(f) = t.child(n, A, which) else {
                            continue;
                        };
                        for (i, script) in ["latin", "ea", "cs"].iter().enumerate() {
                            let face = t
                                .child(f, A, script)
                                .and_then(|e| t.attr(e, NS_NONE, "typeface"));
                            if slot == 0 {
                                fonts[i].0 = face;
                            } else {
                                fonts[i].1 = face;
                            }
                        }
                    }
                }
            }
        }
        Look {
            theme,
            colors,
            map,
            fonts,
        }
    }

    /// RRGGBB of a scheme color name (`tx1`, `accent2`), through the color
    /// map. None for `phClr` and names the theme does not define.
    pub fn rgb(&self, val: &str) -> Option<String> {
        if val == "phClr" {
            return None;
        }
        let key = self.map.get(val).map(String::as_str).unwrap_or(val);
        self.colors.get(key).cloned()
    }

    /// The typeface a theme font reference (`+mj-lt`, `+mn-ea`...) stands
    /// for; other typefaces are returned as they are. None when the theme
    /// gives an empty name.
    pub fn font(&self, face: &str) -> Option<String> {
        let (major, script) = match face {
            "+mj-lt" => (true, 0),
            "+mj-ea" => (true, 1),
            "+mj-cs" => (true, 2),
            "+mn-lt" => (false, 0),
            "+mn-ea" => (false, 1),
            "+mn-cs" => (false, 2),
            other => return Some(other.to_string()),
        };
        let f = &self.fonts[script];
        let v = if major { &f.0 } else { &f.1 };
        v.clone().filter(|s| !s.is_empty())
    }

    /// The `n`th (1-based) entry of a theme style list (`fillStyleLst`,
    /// `lnStyleLst`, `effectStyleLst`, `bgFillStyleLst`).
    pub fn style_entry(&self, list: &str, n: usize) -> Option<NodeId> {
        let t = self.theme.as_ref()?;
        let lst = t
            .descendants(t.root())
            .into_iter()
            .find(|&e| t.is(e, A, list))?;
        t.elements(lst).nth(n.checked_sub(1)?)
    }
}

/// Replace every `a:schemeClr` under `root` (outside `p:style`, whose
/// colors are references by design) with the `a:srgbClr` the look gives it,
/// keeping its color transforms. Returns how many were replaced.
pub fn fix_colors(doc: &mut XmlDoc, root: NodeId, look: &Look) -> usize {
    let mut nodes = vec![root];
    nodes.extend(doc.descendants(root));
    let hits: Vec<(NodeId, String)> = nodes
        .into_iter()
        .filter(|&n| doc.is(n, A, "schemeClr"))
        .filter(|&n| doc.ancestor(n, P, "style").is_none())
        .filter_map(|n| {
            let v = doc.attr(n, NS_NONE, "val")?;
            look.rgb(&v).map(|rgb| (n, rgb))
        })
        .collect();
    for (n, rgb) in &hits {
        let s = doc.new_element(*n, A, "srgbClr", "a");
        doc.set_attr(s, NS_NONE, "val", "", rgb);
        let kids: Vec<NodeId> = doc.children(*n).to_vec();
        for k in kids {
            doc.detach(k);
            doc.append(s, k);
        }
        doc.insert_before(*n, s);
        doc.detach(*n);
    }
    hits.len()
}

/// Write a transform as the `a:xfrm` of a `p:spPr` (replacing one there).
pub fn write_xfrm(doc: &mut XmlDoc, sppr: NodeId, x: &crate::shapes::Xfrm) -> Option<NodeId> {
    let (ox, oy, cx, cy) = x.rect()?;
    if let Some(old) = doc.child(sppr, A, "xfrm") {
        doc.detach(old);
    }
    let e = put_new(doc, sppr, SPPR_ORDER, A, "xfrm", "a");
    if x.rot != 0 {
        doc.set_attr(e, NS_NONE, "rot", "", &x.rot.to_string());
    }
    if x.flip_h {
        doc.set_attr(e, NS_NONE, "flipH", "", "1");
    }
    if x.flip_v {
        doc.set_attr(e, NS_NONE, "flipV", "", "1");
    }
    let off = doc.new_element(e, A, "off", "a");
    doc.append(e, off);
    doc.set_attr(off, NS_NONE, "x", "", &ox.to_string());
    doc.set_attr(off, NS_NONE, "y", "", &oy.to_string());
    let ext = doc.new_element(e, A, "ext", "a");
    doc.append(e, ext);
    doc.set_attr(ext, NS_NONE, "cx", "", &cx.to_string());
    doc.set_attr(ext, NS_NONE, "cy", "", &cy.to_string());
    Some(e)
}

/// Give a `p:spPr` without a geometry a plain rectangle.
pub fn ensure_geometry(doc: &mut XmlDoc, sppr: NodeId) -> bool {
    if group_child(doc, sppr, SPPR_ORDER, "prstGeom").is_some() {
        return false;
    }
    let g = put_new(doc, sppr, SPPR_ORDER, A, "prstGeom", "a");
    doc.set_attr(g, NS_NONE, "prst", "", "rect");
    let av = doc.new_element(g, A, "avLst", "a");
    doc.append(g, av);
    true
}

/// Replace theme font references (`+mn-lt`...) in `latin`/`ea`/`cs`/`sym`
/// elements under `root` with the typefaces the look names. A reference the
/// theme leaves empty is removed. Returns how many changed.
pub fn fix_fonts(doc: &mut XmlDoc, root: NodeId, look: &Look) -> usize {
    let mut nodes = vec![root];
    nodes.extend(doc.descendants(root));
    let hits: Vec<(NodeId, Option<String>)> = nodes
        .into_iter()
        .filter(|&n| {
            doc.ns(n) == A && matches!(doc.local(n), "latin" | "ea" | "cs" | "sym" | "buFont")
        })
        .filter_map(|n| {
            let f = doc.attr(n, NS_NONE, "typeface")?;
            f.starts_with('+').then(|| (n, look.font(&f)))
        })
        .collect();
    for (n, face) in &hits {
        match face {
            Some(f) => doc.set_attr(*n, NS_NONE, "typeface", "", f),
            None => doc.detach(*n),
        }
    }
    hits.len()
}
