//! Placeholder inheritance: which layout placeholder a slide placeholder
//! takes its defaults from, and which master placeholder that one takes its
//! defaults from. This is the skeleton later lookups of inherited
//! geometry, text styles and formatting walk.
//!
//! The rules PowerPoint applies:
//! - slide -> layout: the layout placeholder with the same `idx`; when
//!   there is none (or the slide placeholder has no `idx`), the first layout
//!   placeholder of the same type. Title types (`title`, `ctrTitle`) match
//!   each other.
//! - layout -> master: by type only. A master has one placeholder per kind:
//!   `title` (for `title` and `ctrTitle`), `body` (for `body`, `subTitle`,
//!   `obj` and the content types `chart`, `tbl`, `clipArt`, `dgm`, `media`,
//!   `pic`), and `dt`, `ftr`, `sldNum`. Notes pages map to the notes master
//!   the same way (`sldImg`, `body`, `hdr`, `dt`, `ftr`, `sldNum`).
//!
//! Effective text formatting additionally falls back to the master's
//! `p:txStyles` (`titleStyle` for titles, `bodyStyle` for body-family
//! placeholders, `otherStyle` for shapes that are not placeholders) and the
//! presentation's `p:defaultTextStyle`; [`text_style_for`] names the one
//! that applies.

use crate::shapes::{self, Placeholder, Tree, Xfrm};
use crate::PptxEngine;
use lumeo_core::xmltree::NodeId;
use lumeo_core::Result;

/// A shape in another part.
#[derive(Debug, Clone)]
pub struct ShapeRef {
    pub part: String,
    /// Index in that part's [`Tree::shapes`].
    pub index: usize,
    pub node: NodeId,
    pub id: Option<u32>,
    pub name: String,
}

/// The placeholders a placeholder inherits from.
#[derive(Debug, Clone, Default)]
pub struct Chain {
    pub layout: Option<ShapeRef>,
    pub master: Option<ShapeRef>,
}

fn is_title(ty: &str) -> bool {
    matches!(ty, "title" | "ctrTitle")
}

/// The master placeholder type a placeholder type maps to.
pub fn master_type(ty: &str) -> &str {
    match ty {
        "title" | "ctrTitle" => "title",
        "body" | "subTitle" | "obj" | "chart" | "tbl" | "clipArt" | "dgm" | "media" | "pic" => {
            "body"
        }
        other => other,
    }
}

/// The layout placeholder `ph` (on a slide) inherits from, in `layout`.
pub fn match_in_layout(layout: &Tree, ph: &Placeholder) -> Option<usize> {
    let phs = |f: &dyn Fn(&Placeholder) -> bool| {
        layout
            .shapes
            .iter()
            .position(|s| s.ph.as_ref().is_some_and(f))
    };
    if is_title(&ph.ty) {
        if let Some(i) = phs(&|p| is_title(&p.ty)) {
            return Some(i);
        }
    }
    if ph.has_idx || ph.idx != 0 {
        if let Some(i) = phs(&|p| p.idx == ph.idx && (p.has_idx || p.idx != 0)) {
            return Some(i);
        }
    }
    phs(&|p| p.ty == ph.ty)
}

/// The master placeholder a layout (or notes page) placeholder of type `ty`
/// inherits from.
pub fn match_in_master(master: &Tree, ty: &str) -> Option<usize> {
    let want = master_type(ty);
    master
        .shapes
        .iter()
        .position(|s| s.ph.as_ref().is_some_and(|p| master_type(&p.ty) == want))
}

/// Which `p:txStyles` child applies to a shape: `titleStyle`, `bodyStyle`
/// or `otherStyle`.
pub fn text_style_for(ph: Option<&Placeholder>) -> &'static str {
    match ph.map(|p| master_type(&p.ty)) {
        Some("title") => "titleStyle",
        Some("body") => "bodyStyle",
        _ => "otherStyle",
    }
}

impl PptxEngine {
    fn shape_ref(
        &self,
        part: &str,
        pick: impl Fn(&Tree) -> Option<usize>,
    ) -> Result<Option<ShapeRef>> {
        let doc = self.doc(part)?;
        let Some(tree) = shapes::tree(&doc) else {
            return Ok(None);
        };
        Ok(pick(&tree).map(|i| ShapeRef {
            part: part.to_string(),
            index: i,
            node: tree.shapes[i].node,
            id: tree.shapes[i].id,
            name: tree.shapes[i].name.clone(),
        }))
    }

    /// The inheritance chain of a placeholder on a slide, layout or notes
    /// page. `part` is the part the placeholder is on.
    pub fn placeholder_chain(&self, part: &str, ph: &Placeholder) -> Result<Chain> {
        let mut chain = Chain::default();
        let doc = self.doc(part)?;
        let root = doc.local(doc.root()).to_string();
        drop(doc);
        match root.as_str() {
            "sld" => {
                let Some(layout) = self.layout_of(part)? else {
                    return Ok(chain);
                };
                chain.layout = self.shape_ref(&layout, |t| match_in_layout(t, ph))?;
                let ty = match &chain.layout {
                    Some(l) => {
                        let d = self.doc(&l.part)?;
                        shapes::placeholder(&d, l.node).map_or(ph.ty.clone(), |p| p.ty)
                    }
                    None => ph.ty.clone(),
                };
                if let Some(master) = self.master_of(&layout)? {
                    chain.master = self.shape_ref(&master, |t| match_in_master(t, &ty))?;
                }
            }
            "sldLayout" => {
                if let Some(master) = self.master_of(part)? {
                    chain.master = self.shape_ref(&master, |t| match_in_master(t, &ph.ty))?;
                }
            }
            "notes" => {
                if let Some(master) = self.related(part, "notesMaster")?.into_iter().next() {
                    chain.master = self.shape_ref(&master, |t| match_in_master(t, &ph.ty))?;
                }
            }
            _ => {}
        }
        Ok(chain)
    }

    /// The transform a shape shows with: its own, else the one it inherits
    /// from its layout placeholder, else from the master placeholder.
    /// Returns the transform and where it came from ("own", "layout",
    /// "master").
    pub fn effective_xfrm(
        &self,
        part: &str,
        tree: &Tree,
        index: usize,
    ) -> Result<Option<(Xfrm, &'static str)>> {
        let s = &tree.shapes[index];
        if let Some(x) = s.xfrm.filter(|x| x.rect().is_some()) {
            return Ok(Some((x, "own")));
        }
        let Some(ph) = &s.ph else {
            return Ok(None);
        };
        let chain = self.placeholder_chain(part, ph)?;
        for (r, from) in [(chain.layout, "layout"), (chain.master, "master")] {
            let Some(r) = r else { continue };
            let d = self.doc(&r.part)?;
            if let Some(x) = shapes::xfrm_node(&d, r.node).map(|n| shapes::read_xfrm(&d, n)) {
                if x.rect().is_some() {
                    return Ok(Some((x, from)));
                }
            }
        }
        Ok(None)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn master_types() {
        assert_eq!(master_type("ctrTitle"), "title");
        assert_eq!(master_type("subTitle"), "body");
        assert_eq!(master_type("obj"), "body");
        assert_eq!(master_type("sldNum"), "sldNum");
        assert_eq!(text_style_for(None), "otherStyle");
    }
}
