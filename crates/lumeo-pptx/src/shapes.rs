//! The shape tree of a slide, layout, master or notes page.
//!
//! [`tree`] walks `p:cSld/p:spTree` in document order (= z-order, back to
//! front) and flattens it: every `p:sp`, `p:grpSp` (and the shapes inside
//! it, at any depth), `p:pic`, `p:graphicFrame`, `p:cxnSp` and
//! `p:contentPart` becomes one [`Shape`] that knows its group path. Shapes in
//! an `mc:AlternateContent` block are taken from its first `mc:Choice` (what
//! PowerPoint shows); the `mc:Fallback` copy is a duplicate for older
//! readers and is not listed.
//!
//! A shape's canonical address is its PowerPoint id (`p:cNvPr/@id`):
//! `s3/shape:7`. Names are labels the user sees in the Selection Pane and
//! may repeat.

use crate::names::{graphic, A, MC, NS_NONE, P};
use crate::units::{inches, rect_json};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use serde_json::{json, Value};

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Kind {
    /// `p:sp`: an autoshape, text box or placeholder.
    Shape,
    Group,
    Picture,
    Table,
    Chart,
    /// SmartArt.
    Diagram,
    /// Embedded or linked OLE object.
    Ole,
    /// Any other graphic frame (`a:graphicData` with another uri).
    Graphic,
    Connector,
    /// Ink (`p:contentPart`).
    Ink,
}

impl Kind {
    pub fn as_str(self) -> &'static str {
        match self {
            Kind::Shape => "shape",
            Kind::Group => "group",
            Kind::Picture => "picture",
            Kind::Table => "table",
            Kind::Chart => "chart",
            Kind::Diagram => "smartart",
            Kind::Ole => "ole_object",
            Kind::Graphic => "graphic",
            Kind::Connector => "connector",
            Kind::Ink => "ink",
        }
    }
}

/// `p:nvPr/p:ph`. A missing `type` is `obj`; a missing `idx` is 0.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Placeholder {
    pub ty: String,
    pub idx: u32,
    /// The file writes `idx` (an explicit `idx="0"` included).
    pub has_idx: bool,
    pub node: NodeId,
}

/// `a:xfrm` (or `p:xfrm` of a graphic frame) as stored, in the coordinate
/// space of the shape's parent (the slide, or the enclosing group's child
/// space).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Xfrm {
    pub node: NodeId,
    pub x: Option<i64>,
    pub y: Option<i64>,
    pub cx: Option<i64>,
    pub cy: Option<i64>,
    /// 60000ths of a degree.
    pub rot: i64,
    pub flip_h: bool,
    pub flip_v: bool,
    /// A group's child offset and extent (`a:chOff`, `a:chExt`).
    pub ch: Option<(i64, i64, i64, i64)>,
}

impl Xfrm {
    pub fn rect(&self) -> Option<(i64, i64, i64, i64)> {
        Some((self.x?, self.y?, self.cx?, self.cy?))
    }
}

#[derive(Debug, Clone)]
pub struct Shape {
    /// The shape element (`p:sp`, `p:grpSp`, ...).
    pub node: NodeId,
    /// `p:cNvPr`.
    pub nv: Option<NodeId>,
    pub id: Option<u32>,
    pub name: String,
    pub descr: Option<String>,
    pub kind: Kind,
    /// `p:cNvSpPr/@txBox="1"`.
    pub text_box: bool,
    pub hidden: bool,
    pub ph: Option<Placeholder>,
    /// Index (in [`Tree::shapes`]) of the enclosing group.
    pub parent: Option<usize>,
    /// Ids of the enclosing groups, outermost first.
    pub groups: Vec<u32>,
    /// Position among its siblings (0 = furthest back), counting every
    /// shape element of the same tree or group.
    pub z: usize,
    /// Inside an `mc:AlternateContent` choice.
    pub alternate: bool,
    pub xfrm: Option<Xfrm>,
    /// `p:txBody` of a `p:sp`.
    pub txbody: Option<NodeId>,
    /// `a:graphicData/@uri` of a graphic frame.
    pub graphic_uri: Option<String>,
}

impl Shape {
    /// `shape:7` (or `shape:?` for a shape without a numeric id).
    pub fn key(&self) -> String {
        match self.id {
            Some(id) => format!("shape:{id}"),
            None => "shape:?".to_string(),
        }
    }
}

/// The flattened shape tree of one part.
#[derive(Debug, Clone)]
pub struct Tree {
    /// `p:spTree`.
    pub root: NodeId,
    pub shapes: Vec<Shape>,
}

const SHAPE_ELEMENTS: [&str; 6] = ["sp", "grpSp", "pic", "graphicFrame", "cxnSp", "contentPart"];

/// True for an element that is a shape in a shape tree.
pub fn is_shape_element(doc: &XmlDoc, n: NodeId) -> bool {
    doc.ns(n) == P && SHAPE_ELEMENTS.contains(&doc.local(n))
}

/// `p:cSld/p:spTree` of a slide, layout, master or notes part.
pub fn sp_tree(doc: &XmlDoc) -> Option<NodeId> {
    doc.path(doc.root(), P, &["cSld", "spTree"])
}

/// The flattened shape tree, or None when the part has no `p:spTree`.
pub fn tree(doc: &XmlDoc) -> Option<Tree> {
    let root = sp_tree(doc)?;
    let mut shapes = vec![];
    walk(doc, root, None, &[], false, &mut shapes);
    Some(Tree { root, shapes })
}

/// The shape-bearing children of a tree or group, with alternate content
/// resolved to its first choice: (element, is-alternate, sibling position).
fn members(doc: &XmlDoc, container: NodeId) -> Vec<(NodeId, bool, usize)> {
    let mut out = vec![];
    let mut z = 0usize;
    for c in doc.elements(container) {
        if is_shape_element(doc, c) {
            out.push((c, false, z));
            z += 1;
        } else if doc.is(c, MC, "AlternateContent") {
            if let Some(choice) = doc.child(c, MC, "Choice") {
                for s in doc.elements(choice).filter(|&s| is_shape_element(doc, s)) {
                    out.push((s, true, z));
                }
            }
            z += 1;
        }
    }
    out
}

fn walk(
    doc: &XmlDoc,
    container: NodeId,
    parent: Option<usize>,
    groups: &[u32],
    alternate: bool,
    out: &mut Vec<Shape>,
) {
    for (node, alt, z) in members(doc, container) {
        let s = describe(doc, node, parent, groups.to_vec(), z, alternate || alt);
        let is_group = s.kind == Kind::Group;
        let id = s.id;
        out.push(s);
        if is_group {
            let me = out.len() - 1;
            let mut path = groups.to_vec();
            path.extend(id);
            walk(doc, node, Some(me), &path, alternate || alt, out);
        }
    }
}

/// The `p:nv*Pr` child of a shape element.
pub fn nv_props(doc: &XmlDoc, node: NodeId) -> Option<NodeId> {
    let local = match doc.local(node) {
        "sp" => "nvSpPr",
        "grpSp" => "nvGrpSpPr",
        "pic" => "nvPicPr",
        "graphicFrame" => "nvGraphicFramePr",
        "cxnSp" => "nvCxnSpPr",
        "contentPart" => "nvContentPartPr",
        _ => return None,
    };
    doc.child(node, P, local)
}

/// `p:cNvPr` of a shape element.
pub fn c_nv_pr(doc: &XmlDoc, node: NodeId) -> Option<NodeId> {
    doc.child(nv_props(doc, node)?, P, "cNvPr")
}

/// The transform element of a shape element.
pub fn xfrm_node(doc: &XmlDoc, node: NodeId) -> Option<NodeId> {
    match doc.local(node) {
        "graphicFrame" => doc.child(node, P, "xfrm"),
        "grpSp" => doc
            .path(node, P, &["grpSpPr"])
            .and_then(|g| doc.child(g, A, "xfrm")),
        "contentPart" => doc.child(node, P, "xfrm"),
        _ => doc
            .child(node, P, "spPr")
            .and_then(|s| doc.child(s, A, "xfrm")),
    }
}

fn num(doc: &XmlDoc, n: NodeId, attr: &str) -> Option<i64> {
    doc.attr(n, NS_NONE, attr)
        .and_then(|v| v.trim().parse().ok())
}

pub fn read_xfrm(doc: &XmlDoc, x: NodeId) -> Xfrm {
    let off = doc.elements(x).find(|&c| doc.local(c) == "off");
    let ext = doc.elements(x).find(|&c| doc.local(c) == "ext");
    let ch_off = doc.elements(x).find(|&c| doc.local(c) == "chOff");
    let ch_ext = doc.elements(x).find(|&c| doc.local(c) == "chExt");
    let flag = |a: &str| matches!(doc.attr(x, NS_NONE, a).as_deref(), Some("1" | "true"));
    Xfrm {
        node: x,
        x: off.and_then(|o| num(doc, o, "x")),
        y: off.and_then(|o| num(doc, o, "y")),
        cx: ext.and_then(|e| num(doc, e, "cx")),
        cy: ext.and_then(|e| num(doc, e, "cy")),
        rot: num(doc, x, "rot").unwrap_or(0),
        flip_h: flag("flipH"),
        flip_v: flag("flipV"),
        ch: match (ch_off, ch_ext) {
            (Some(o), Some(e)) => Some((
                num(doc, o, "x").unwrap_or(0),
                num(doc, o, "y").unwrap_or(0),
                num(doc, e, "cx").unwrap_or(0),
                num(doc, e, "cy").unwrap_or(0),
            )),
            _ => None,
        },
    }
}

/// The placeholder of a shape element (`p:nvPr/p:ph`).
pub fn placeholder(doc: &XmlDoc, node: NodeId) -> Option<Placeholder> {
    let nv = nv_props(doc, node)?;
    let ph = doc.path(nv, P, &["nvPr", "ph"])?;
    let idx = doc.attr(ph, NS_NONE, "idx");
    Some(Placeholder {
        ty: doc
            .attr(ph, NS_NONE, "type")
            .unwrap_or_else(|| "obj".to_string()),
        idx: idx.as_deref().and_then(|v| v.parse().ok()).unwrap_or(0),
        has_idx: idx.is_some(),
        node: ph,
    })
}

fn describe(
    doc: &XmlDoc,
    node: NodeId,
    parent: Option<usize>,
    groups: Vec<u32>,
    z: usize,
    alternate: bool,
) -> Shape {
    let nv = c_nv_pr(doc, node);
    let graphic_uri = (doc.local(node) == "graphicFrame")
        .then(|| {
            doc.child(node, A, "graphic")
                .and_then(|g| doc.child(g, A, "graphicData"))
                .and_then(|d| doc.attr(d, NS_NONE, "uri"))
        })
        .flatten();
    let kind = match doc.local(node) {
        "sp" => Kind::Shape,
        "grpSp" => Kind::Group,
        "pic" => Kind::Picture,
        "cxnSp" => Kind::Connector,
        "contentPart" => Kind::Ink,
        _ => match graphic_uri.as_deref() {
            Some(graphic::TABLE) => Kind::Table,
            Some(graphic::CHART) | Some(graphic::CHART_EX) => Kind::Chart,
            Some(graphic::DIAGRAM) => Kind::Diagram,
            Some(graphic::OLE) => Kind::Ole,
            _ => Kind::Graphic,
        },
    };
    let text_box = nv_props(doc, node)
        .and_then(|p| doc.child(p, P, "cNvSpPr"))
        .and_then(|c| doc.attr(c, NS_NONE, "txBox"))
        .is_some_and(|v| v == "1" || v == "true");
    Shape {
        node,
        nv,
        id: nv
            .and_then(|n| doc.attr(n, NS_NONE, "id"))
            .and_then(|v| v.trim().parse().ok()),
        name: nv
            .and_then(|n| doc.attr(n, NS_NONE, "name"))
            .unwrap_or_default(),
        descr: nv
            .and_then(|n| doc.attr(n, NS_NONE, "descr"))
            .filter(|d| !d.is_empty()),
        kind,
        text_box,
        hidden: nv
            .and_then(|n| doc.attr(n, NS_NONE, "hidden"))
            .is_some_and(|v| v == "1" || v == "true"),
        ph: placeholder(doc, node),
        parent,
        groups,
        z,
        alternate,
        xfrm: xfrm_node(doc, node).map(|x| read_xfrm(doc, x)),
        txbody: (kind == Kind::Shape)
            .then(|| doc.child(node, P, "txBody"))
            .flatten(),
        graphic_uri,
    }
}

impl Tree {
    pub fn by_id(&self, id: u32) -> Vec<usize> {
        (0..self.shapes.len())
            .filter(|&i| self.shapes[i].id == Some(id))
            .collect()
    }

    pub fn index_of(&self, node: NodeId) -> Option<usize> {
        self.shapes.iter().position(|s| s.node == node)
    }

    /// Indexes of every shape inside shape `i` (a group), at any depth.
    pub fn descendants(&self, i: usize) -> Vec<usize> {
        let mut out = vec![];
        for j in i + 1..self.shapes.len() {
            let mut p = self.shapes[j].parent;
            while let Some(q) = p {
                if q == i {
                    out.push(j);
                    break;
                }
                p = self.shapes[q].parent;
            }
        }
        out
    }

    /// Map a rectangle from the child space of shape `i`'s parent group(s)
    /// to slide space. Returns None when a group on the way has no usable
    /// transform. Rotation and flips of groups are not applied
    /// (`approximate` is set then).
    pub fn to_slide_space(
        &self,
        i: usize,
        rect: (i64, i64, i64, i64),
        approximate: &mut bool,
    ) -> Option<(i64, i64, i64, i64)> {
        let (mut x, mut y, mut cx, mut cy) =
            (rect.0 as f64, rect.1 as f64, rect.2 as f64, rect.3 as f64);
        let mut p = self.shapes[i].parent;
        while let Some(g) = p {
            let gx = self.shapes[g].xfrm?;
            let (ox, oy, ocx, ocy) = gx.rect()?;
            let (chx, chy, chcx, chcy) = gx.ch.unwrap_or((ox, oy, ocx, ocy));
            if gx.rot != 0 || gx.flip_h || gx.flip_v {
                *approximate = true;
            }
            let sx = if chcx == 0 {
                1.0
            } else {
                ocx as f64 / chcx as f64
            };
            let sy = if chcy == 0 {
                1.0
            } else {
                ocy as f64 / chcy as f64
            };
            x = ox as f64 + (x - chx as f64) * sx;
            y = oy as f64 + (y - chy as f64) * sy;
            cx *= sx;
            cy *= sy;
            p = self.shapes[g].parent;
        }
        Some((
            x.round() as i64,
            y.round() as i64,
            cx.round() as i64,
            cy.round() as i64,
        ))
    }

    /// The inverse of [`Tree::to_slide_space`]: a slide-space rectangle in
    /// the coordinate space shape `i` stores its transform in.
    pub fn from_slide_space(
        &self,
        i: usize,
        rect: (i64, i64, i64, i64),
    ) -> Option<(i64, i64, i64, i64)> {
        let mut chain = vec![];
        let mut p = self.shapes[i].parent;
        while let Some(g) = p {
            chain.push(g);
            p = self.shapes[g].parent;
        }
        let (mut x, mut y, mut cx, mut cy) =
            (rect.0 as f64, rect.1 as f64, rect.2 as f64, rect.3 as f64);
        // outermost group first
        for &g in chain.iter().rev() {
            let gx = self.shapes[g].xfrm?;
            let (ox, oy, ocx, ocy) = gx.rect()?;
            let (chx, chy, chcx, chcy) = gx.ch.unwrap_or((ox, oy, ocx, ocy));
            let sx = if ocx == 0 {
                1.0
            } else {
                chcx as f64 / ocx as f64
            };
            let sy = if ocy == 0 {
                1.0
            } else {
                chcy as f64 / ocy as f64
            };
            x = chx as f64 + (x - ox as f64) * sx;
            y = chy as f64 + (y - oy as f64) * sy;
            cx *= sx;
            cy *= sy;
        }
        Some((
            x.round() as i64,
            y.round() as i64,
            cx.round() as i64,
            cy.round() as i64,
        ))
    }

    /// `["Account diagram", "Inner group"]`: names of the enclosing groups.
    pub fn group_names(&self, i: usize) -> Vec<String> {
        let mut out = vec![];
        let mut p = self.shapes[i].parent;
        while let Some(g) = p {
            out.push(self.shapes[g].name.clone());
            p = self.shapes[g].parent;
        }
        out.reverse();
        out
    }
}

/// The plain text of a shape: every `a:t` under it, paragraphs joined with
/// a line feed (table cells and group members included).
pub fn shape_text(doc: &XmlDoc, node: NodeId) -> String {
    let mut paras: Vec<String> = vec![];
    for p in doc.descendants(node) {
        if doc.is(p, A, "p") {
            paras.push(crate::text::para_text(doc, p));
        }
    }
    paras.join("\n")
}

/// A short JSON summary of a geometry: inches and EMU.
pub fn geometry_json(rect: (i64, i64, i64, i64), rot: i64) -> Value {
    let mut v = rect_json(rect.0, rect.1, rect.2, rect.3);
    if rot != 0 {
        v["rotation"] = json!((rot as f64 / 60000.0 * 100.0).round() / 100.0);
    }
    v["emu"] = json!([rect.0, rect.1, rect.2, rect.3]);
    let _ = inches;
    v
}
