//! Shape structure: z-order, copy a shape with its relationships, replace an
//! image without touching its other uses, group-aware targeting.
//!
//! | file         | op              |
//! |--------------|-----------------|
//! | `arrange.rs` | `arrange_shape` (stacking order among the shape's siblings) |
//! | `copy.rs`    | `copy_shape` (to this or another slide, with its picture, chart and workbook, links) |
//! | `image.rs`   | `replace_image` (a picture gets a new image part; its other users keep the old one) |
//!
//! Group-aware everywhere: a shape inside a group is targeted like any other
//! (by id, name or text); its stacking order is among the members of its
//! group; a copy of it lands on the slide's top level in slide coordinates.
//! A shape PowerPoint stores in `mc:AlternateContent` moves and copies with
//! its fallback twin.

mod arrange;
mod copy;
mod image;

use super::OpSpec;
use crate::names::{A, MC, NS_NONE, P};
use crate::shapes::{self, is_shape_element};
use crate::{unsupported, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{Fingerprint, Result};
use std::collections::{BTreeMap, BTreeSet};

pub(super) const OPS: &[OpSpec] = &[arrange::SPEC, copy::SPEC, image::SPEC];

/// The node that stands for a shape among its siblings: the shape element,
/// or the `mc:AlternateContent` block whose choice holds it.
pub(crate) fn unit_of(doc: &XmlDoc, node: NodeId) -> NodeId {
    match doc.parent(node) {
        Some(c) if doc.is(c, MC, "Choice") => doc.parent(c).unwrap_or(node),
        _ => node,
    }
}

/// True for a child of a shape tree or group that is one shape in z-order.
pub(crate) fn is_unit(doc: &XmlDoc, n: NodeId) -> bool {
    is_shape_element(doc, n)
        || (doc.is(n, MC, "AlternateContent")
            && doc
                .child(n, MC, "Choice")
                .is_some_and(|c| doc.elements(c).any(|s| is_shape_element(doc, s))))
}

/// The z-ordered members of a shape tree or group, back to front.
pub(crate) fn units(doc: &XmlDoc, container: NodeId) -> Vec<NodeId> {
    doc.elements(container)
        .filter(|&c| is_unit(doc, c))
        .collect()
}

/// The shape element a unit shows (the first shape of an `mc:Choice`).
pub(crate) fn unit_shape(doc: &XmlDoc, unit: NodeId) -> NodeId {
    if doc.is(unit, MC, "AlternateContent") {
        if let Some(s) = doc
            .child(unit, MC, "Choice")
            .and_then(|c| doc.elements(c).find(|&s| is_shape_element(doc, s)))
        {
            return s;
        }
    }
    unit
}

/// Put `unit` in front of every shape of the slide's top level (after the
/// last shape, before `p:extLst`).
pub(crate) fn insert_front(doc: &mut XmlDoc, tree: NodeId, unit: NodeId) {
    let members = units(doc, tree);
    if let Some(&last) = members.last() {
        doc.insert_after(last, unit);
        return;
    }
    let head = doc
        .elements(tree)
        .rfind(|&c| doc.is(c, P, "nvGrpSpPr") || doc.is(c, P, "grpSpPr"));
    match head {
        Some(h) => doc.insert_after(h, unit),
        None => doc.insert(tree, 0, unit),
    }
}

/// A GUID-shaped id derived from stable inputs (no clock, no randomness).
pub(crate) fn stable_guid(seed: &str) -> String {
    let h = Fingerprint::of(seed.as_bytes()).0;
    let h: String = h
        .chars()
        .filter(|c| c.is_ascii_hexdigit())
        .collect::<String>()
        .to_ascii_uppercase();
    format!(
        "{{{}-{}-4{}-8{}-{}}}",
        &h[0..8],
        &h[8..12],
        &h[13..16],
        &h[17..20],
        &h[20..32]
    )
}

/// Namespace declarations in scope at `node`: prefix -> URI ("" is the
/// default namespace).
fn scope(doc: &XmlDoc, node: NodeId) -> BTreeMap<String, String> {
    let mut chain = vec![node];
    chain.extend(doc.ancestors(node));
    let mut out = BTreeMap::new();
    for n in chain.into_iter().rev() {
        if let Some(e) = doc.try_el(n) {
            for a in &e.attrs {
                if a.name == "xmlns" {
                    out.insert(String::new(), a.value());
                } else if let Some(p) = a.name.strip_prefix("xmlns:") {
                    out.insert(p.to_string(), a.value());
                }
            }
        }
    }
    out
}

fn prefix_of(qname: &str) -> &str {
    qname.split_once(':').map_or("", |(p, _)| p)
}

/// Copy the subtree `node` of `src` into `dst`, detached, for insertion at
/// `context`. Prefixes keep their spelling; a namespace the destination does
/// not declare there is declared on the copy. Refused when the destination
/// binds one of the prefixes to another namespace.
pub(crate) fn import(
    dst: &mut XmlDoc,
    context: NodeId,
    src: &XmlDoc,
    node: NodeId,
) -> Result<NodeId> {
    let have = scope(src, node);
    let want = scope(dst, context);
    let mut used: BTreeSet<String> = BTreeSet::new();
    free_prefixes(src, node, &BTreeSet::new(), &mut used);
    let mut declare = vec![];
    for p in &used {
        let Some(uri) = have.get(p) else { continue };
        match want.get(p) {
            Some(u) if u == uri => {}
            Some(u) => {
                return Err(unsupported(format!(
                    "the prefix '{p}' means {uri} where the shape comes from but {u} where it goes; the engine does not rename prefixes"
                )))
            }
            None => declare.push((p.clone(), uri.clone())),
        }
    }
    let copy = copy_node(dst, src, node);
    for (p, uri) in declare {
        let name = if p.is_empty() {
            "xmlns".to_string()
        } else {
            format!("xmlns:{p}")
        };
        dst.set_attr_q(copy, &name, NS_NONE, &uri);
    }
    Ok(copy)
}

/// Prefixes used in the subtree `n` (element and attribute names, and the
/// prefixes `mc:Ignorable` / `mc:Requires` name) that no element of the
/// subtree on the way down declares.
fn free_prefixes(src: &XmlDoc, n: NodeId, declared: &BTreeSet<String>, out: &mut BTreeSet<String>) {
    let Some(e) = src.try_el(n) else { return };
    let mut here = declared.clone();
    for a in &e.attrs {
        if a.name == "xmlns" {
            here.insert(String::new());
        } else if let Some(p) = a.name.strip_prefix("xmlns:") {
            here.insert(p.to_string());
        }
    }
    let mut need = |p: &str| {
        if p != "xml" && !here.contains(p) {
            out.insert(p.to_string());
        }
    };
    need(prefix_of(&e.name));
    for a in &e.attrs {
        if a.name == "xmlns" || a.name.starts_with("xmlns:") {
            continue;
        }
        let p = prefix_of(&a.name);
        if !p.is_empty() {
            need(p);
        }
        let lists_prefixes = (a.ns == MC
            && matches!(a.local(), "Ignorable" | "ProcessContent" | "MustUnderstand"))
            || (e.ns == MC && a.name == "Requires");
        if lists_prefixes {
            for w in a.value().split_whitespace() {
                // Ignorable / Requires list prefixes; ProcessContent qualified names
                need(w.split_once(':').map_or(w, |(p, _)| p));
            }
        }
    }
    for k in src.elements(n).collect::<Vec<_>>() {
        free_prefixes(src, k, &here, out);
    }
}

fn copy_node(dst: &mut XmlDoc, src: &XmlDoc, node: NodeId) -> NodeId {
    let e = src.el(node);
    let copy = dst.new_element_q(&e.name, e.ns);
    for a in &e.attrs {
        dst.set_attr_q(copy, &a.name, a.ns, &a.value());
    }
    let kids: Vec<NodeId> = src.children(node).to_vec();
    if kids.iter().all(|&k| !src.is_element(k)) {
        let t = src.own_text(node);
        if !t.is_empty() {
            dst.set_text(copy, &t);
        }
    } else {
        for k in kids.into_iter().filter(|&k| src.is_element(k)) {
            let c = copy_node(dst, src, k);
            dst.append(copy, c);
        }
    }
    copy
}

/// The `off`/`ext`/`chOff`/`chExt` child of a transform, created at its
/// schema position when missing.
fn xfrm_child(doc: &mut XmlDoc, x: NodeId, local: &str) -> NodeId {
    const ORDER: [&str; 4] = ["off", "ext", "chOff", "chExt"];
    if let Some(c) = doc.elements(x).find(|&c| doc.local(c) == local) {
        return c;
    }
    let ns = doc.ns(x);
    let c = doc.new_element(x, ns, local, "a");
    let rank = ORDER.iter().position(|l| *l == local).unwrap_or(0);
    let before = doc.elements(x).find(|&c| {
        ORDER
            .iter()
            .position(|l| *l == doc.local(c))
            .is_none_or(|r| r > rank)
    });
    match before {
        Some(b) => doc.insert_before(b, c),
        None => doc.append(x, c),
    }
    c
}

fn set_num(doc: &mut XmlDoc, n: NodeId, k: &str, v: i64) {
    doc.set_attr(n, NS_NONE, k, "", &v.to_string());
}

/// Give a shape element this stored rectangle (its parent's coordinate
/// space), creating the transform when it has none. A group keeps its child
/// space, so its members move and scale with it.
pub(crate) fn write_rect(
    doc: &mut XmlDoc,
    node: NodeId,
    rect: (i64, i64, i64, i64),
    label: &str,
) -> Result<()> {
    let x = match shapes::xfrm_node(doc, node) {
        Some(x) => x,
        None => {
            let local = doc.local(node).to_string();
            let (holder, ns, prefix) = match local.as_str() {
                "graphicFrame" | "contentPart" => (node, P, "p"),
                "grpSp" => {
                    return Err(unsupported(format!(
                        "{label} is a group without a transform; its members' positions cannot be moved as one"
                    )))
                }
                _ => (
                    doc.child(node, P, "spPr")
                        .ok_or_else(|| unsupported(format!("{label} has no p:spPr")))?,
                    A,
                    "a",
                ),
            };
            let x = doc.new_element(holder, ns, "xfrm", prefix);
            if ns == A && doc.prefix_for(holder, A).is_none() {
                doc.set_attr_q(x, "xmlns:a", NS_NONE, crate::names::uri::A);
            }
            if holder == node {
                let nv = shapes::nv_props(doc, node);
                match nv {
                    Some(nv) => doc.insert_after(nv, x),
                    None => doc.insert(node, 0, x),
                }
            } else {
                doc.insert(holder, 0, x);
            }
            x
        }
    };
    if doc.local(node) == "grpSp" {
        let old = shapes::read_xfrm(doc, x);
        if old.ch.is_none() {
            let (ox, oy, ocx, ocy) = old.rect().ok_or_else(|| {
                unsupported(format!(
                    "{label} is a group without a complete transform; its members cannot be placed"
                ))
            })?;
            let co = xfrm_child(doc, x, "chOff");
            set_num(doc, co, "x", ox);
            set_num(doc, co, "y", oy);
            let ce = xfrm_child(doc, x, "chExt");
            set_num(doc, ce, "cx", ocx);
            set_num(doc, ce, "cy", ocy);
        }
    }
    let off = xfrm_child(doc, x, "off");
    set_num(doc, off, "x", rect.0);
    set_num(doc, off, "y", rect.1);
    let ext = xfrm_child(doc, x, "ext");
    set_num(doc, ext, "cx", rect.2);
    set_num(doc, ext, "cy", rect.3);
    Ok(())
}

impl PptxEngine {
    /// Shape ids used by `p:timing` targets of a part (`p:spTgt/@spid`).
    pub(crate) fn animated_ids(&self, part: &str) -> Result<std::collections::BTreeSet<u32>> {
        let doc = self.doc(part)?;
        let Some(t) = doc.child(doc.root(), P, "timing") else {
            return Ok(Default::default());
        };
        Ok(doc
            .descendants(t)
            .into_iter()
            .filter(|&n| doc.is(n, P, "spTgt"))
            .filter_map(|n| doc.attr(n, NS_NONE, "spid"))
            .filter_map(|v| v.parse().ok())
            .collect())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::names::classify;

    fn parse(xml: &str) -> XmlDoc {
        XmlDoc::parse(xml, classify).unwrap()
    }

    #[test]
    fn a_shape_imported_from_another_part_brings_the_declarations_it_needs() {
        let src = parse(
            r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:q="urn:extra"><p:cSld><p:spTree><p:sp q:mark="1"><p:spPr><a:xfrm/></p:spPr><p:txBody><a:p><a:r><a:t>Tide &amp; wind</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>"#,
        );
        let sp = src
            .descendants(src.root())
            .into_iter()
            .find(|&n| src.is(n, P, "sp"))
            .unwrap();
        let mut dst = parse(
            r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree/></p:cSld></p:sld>"#,
        );
        let tree = shapes::sp_tree(&dst).unwrap();
        let c = import(&mut dst, tree, &src, sp).unwrap();
        insert_front(&mut dst, tree, c);
        let xml = dst.outer_xml(c);
        assert!(
            xml.contains(r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main""#),
            "{xml}"
        );
        assert!(xml.contains(r#"xmlns:q="urn:extra""#), "{xml}");
        assert!(!xml.contains("xmlns:p="), "{xml}");
        assert!(xml.contains("Tide &amp; wind"), "{xml}");
        // a prefix bound to another namespace is refused
        let mut clash = parse(
            r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="urn:not-drawingml"><p:cSld><p:spTree/></p:cSld></p:sld>"#,
        );
        let tree = shapes::sp_tree(&clash).unwrap();
        assert!(import(&mut clash, tree, &src, sp).is_err());
    }

    #[test]
    fn a_prefix_declared_on_one_element_is_still_declared_for_its_siblings() {
        let src = parse(
            r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p:cSld><p:spTree><mc:AlternateContent><mc:Choice Requires="p14"><p:sp><p:spPr><a:xfrm xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/></p:spPr><p:txBody><a:p/></p:txBody></p:sp></mc:Choice></mc:AlternateContent></p:spTree></p:cSld></p:sld>"#,
        );
        let ac = src
            .descendants(src.root())
            .into_iter()
            .find(|&n| src.is(n, MC, "AlternateContent"))
            .unwrap();
        let mut dst = parse(
            r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree/></p:cSld></p:sld>"#,
        );
        let tree = shapes::sp_tree(&dst).unwrap();
        let c = import(&mut dst, tree, &src, ac).unwrap();
        let xml = dst.outer_xml(c);
        for p in ["a", "mc", "p14"] {
            assert!(xml.contains(&format!("xmlns:{p}=")), "{p}: {xml}");
        }
    }

    #[test]
    fn stable_guids_look_like_guids_and_repeat_for_the_same_seed() {
        let g = stable_guid("ppt/slides/slide1.xml|7");
        assert_eq!(g.len(), 38);
        assert_eq!(g, stable_guid("ppt/slides/slide1.xml|7"));
        assert_ne!(g, stable_guid("ppt/slides/slide1.xml|8"));
    }
}
