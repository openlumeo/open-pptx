//! Fresh identifiers: shape ids, slide ids, master/layout ids, relationship
//! ids and part names. Every op that creates something takes its ids here,
//! so two things never get the same one.
//!
//! - Shape ids (`p:cNvPr/@id`) are unique per slide (per part): [`ShapeIds`]
//!   hands out ids above every id the part uses, the group tree's own id and
//!   ids inside `mc:Fallback` copies included.
//! - Slide ids (`p:sldId/@id`) are at least 256 and below 2147483648, unique
//!   in the presentation: [`next_slide_id`].
//! - Master and layout ids (`p:sldMasterId/@id`, `p:sldLayoutId/@id`) share
//!   one space of at least 2147483648, unique across the deck:
//!   [`next_master_layout_id`] (the caller passes every master's tree).
//! - Relationship ids: [`next_rel_id`] (`rId` + one more than the largest).
//! - Part names: [`free_partname`] (`dir/stemN.ext`, never an existing name,
//!   case-insensitively, deleted parts included).

use crate::names::{NS_NONE, P};
use lumeo_core::rels::Relationship;
use lumeo_core::xmltree::XmlDoc;
use lumeo_core::Package;

/// Next free `rIdN` for a part with these relationships. Ids that are not
/// `rId` + a number (`R5a38...`) never collide with it.
pub fn next_rel_id(existing: &[Relationship]) -> String {
    let max = existing
        .iter()
        .filter_map(|r| r.id.strip_prefix("rId").and_then(|n| n.parse::<u64>().ok()))
        .max()
        .unwrap_or(0);
    let mut n = max + 1;
    while existing.iter().any(|r| r.id == format!("rId{n}")) {
        n += 1;
    }
    format!("rId{n}")
}

/// Shape ids for one part: [`ShapeIds::take`] returns ids never used in it.
#[derive(Debug, Clone)]
pub struct ShapeIds {
    next: u32,
}

impl ShapeIds {
    /// Ids above the largest `p:cNvPr/@id` (and any other `cNvPr`) in the part.
    pub fn of(doc: &XmlDoc) -> ShapeIds {
        let max = doc
            .descendants(doc.root())
            .into_iter()
            .filter(|&n| doc.local(n) == "cNvPr")
            .filter_map(|n| doc.attr(n, NS_NONE, "id"))
            .filter_map(|v| v.trim().parse::<u32>().ok())
            .max()
            .unwrap_or(1);
        ShapeIds {
            next: max.saturating_add(1).max(2),
        }
    }
    pub fn take(&mut self) -> u32 {
        self.next += 1;
        self.next - 1
    }
}

/// The next `p:sldId/@id` for a presentation tree: one above the largest
/// (at least 256). `None` when the id space (below 2147483648) is used up
/// at the top; then the lowest free id is returned instead, if any.
pub fn next_slide_id(pres: &XmlDoc) -> Option<u32> {
    let used: Vec<u32> = pres
        .descendants(pres.root())
        .into_iter()
        .filter(|&n| pres.is(n, P, "sldId"))
        .filter_map(|n| pres.attr(n, NS_NONE, "id"))
        .filter_map(|v| v.parse::<u32>().ok())
        .collect();
    let max = used.iter().copied().max().unwrap_or(255).max(255);
    if max < 2_147_483_647 {
        return Some(max + 1);
    }
    (256..2_147_483_648u32).find(|i| !used.contains(i))
}

/// The next master/layout id: one above every `p:sldMasterId/@id` of the
/// presentation and every `p:sldLayoutId/@id` of the given master trees
/// (at least 2147483648).
pub fn next_master_layout_id(pres: &XmlDoc, masters: &[&XmlDoc]) -> u32 {
    let mut max: u32 = 2_147_483_647;
    let mut scan = |d: &XmlDoc, local: &str| {
        for n in d.descendants(d.root()) {
            if d.is(n, P, local) {
                if let Some(v) = d.attr(n, NS_NONE, "id").and_then(|v| v.parse::<u32>().ok()) {
                    max = max.max(v);
                }
            }
        }
    };
    scan(pres, "sldMasterId");
    for m in masters {
        scan(m, "sldLayoutId");
    }
    max.saturating_add(1)
}

/// A part name `dir/stemN.ext` the package does not have, with the smallest
/// N >= 1. `dir` has no trailing slash.
pub fn free_partname(pkg: &Package, dir: &str, stem: &str, ext: &str) -> String {
    let taken = |name: &str| {
        let lower = name.to_ascii_lowercase();
        pkg.parts_info()
            .iter()
            .any(|i| i.name.to_ascii_lowercase() == lower)
    };
    let mut n = 1usize;
    loop {
        let name = format!("{dir}/{stem}{n}.{ext}");
        if !taken(&name) {
            return name;
        }
        n += 1;
    }
}

/// `(dir, stem, ext)` of a part name: `ppt/media/image12.png` ->
/// (`ppt/media`, `image`, `png`). A name that is all digits keeps them.
pub fn split_partname(name: &str) -> (String, String, String) {
    let (dir, file) = match name.rfind('/') {
        Some(i) => (&name[..i], &name[i + 1..]),
        None => ("", name),
    };
    let (base, ext) = match file.rfind('.') {
        Some(i) => (&file[..i], &file[i + 1..]),
        None => (file, ""),
    };
    let stem = base.trim_end_matches(|c: char| c.is_ascii_digit());
    let stem = if stem.is_empty() { base } else { stem };
    (dir.to_string(), stem.to_string(), ext.to_string())
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::names::classify;

    #[test]
    fn ids_never_collide() {
        let d = XmlDoc::parse(
            r#"<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/></p:nvGrpSpPr><p:sp><p:nvSpPr><p:cNvPr id="7" name="a"/></p:nvSpPr></p:sp></p:spTree></p:cSld></p:sld>"#,
            classify,
        )
        .unwrap();
        let mut ids = ShapeIds::of(&d);
        assert_eq!(ids.take(), 8);
        assert_eq!(ids.take(), 9);
        let p = XmlDoc::parse(
            r#"<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldMasterIdLst><p:sldMasterId id="2147483650"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256"/><p:sldId id="300"/></p:sldIdLst></p:presentation>"#,
            classify,
        )
        .unwrap();
        assert_eq!(next_slide_id(&p), Some(301));
        assert_eq!(next_master_layout_id(&p, &[]), 2_147_483_651);
        assert_eq!(
            split_partname("ppt/media/image12.png"),
            ("ppt/media".into(), "image".into(), "png".into())
        );
        assert_eq!(split_partname("ppt/x/12.bin").1, "12");
    }
}
