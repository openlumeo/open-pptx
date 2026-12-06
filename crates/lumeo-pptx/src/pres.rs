//! The presentation model, read on demand from `ppt/presentation.xml` and
//! the relationships of the parts it reaches.
//!
//! - [`Pres`]: slides in show order (`p:sldIdLst`), slide masters
//!   (`p:sldMasterIdLst`), the notes master, slide and notes size, sections
//!   (`p14:sectionLst` in the presentation's `p:extLst`) and custom shows
//!   (`p:custShowLst`).
//! - The chain of a slide: slide -> layout (`slideLayout` relationship) ->
//!   master (`slideMaster`) -> theme (`theme`); a slide's notes page
//!   (`notesSlide`), which points back at the slide (`slide`) and at the
//!   notes master (`notesMaster`).
//!
//! Nothing here is cached: every call reads the trees the engine holds, so
//! an op sees the edits of the ops before it.

use crate::names::{NS_NONE, P, P14, R};
use crate::shapes::{self, Kind};
use crate::PptxEngine;
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::Result;

#[derive(Debug, Clone)]
pub struct SlideRef {
    /// 1-based position in the show (`s3` is position 3).
    pub index: usize,
    /// `p:sldId/@id` (stable across moves; sections refer to it).
    pub id: u32,
    /// `p:sldId/@r:id` in the presentation's relationships.
    pub rid: String,
    pub part: String,
    /// The `p:sldId` element.
    pub node: NodeId,
}

impl SlideRef {
    pub fn address(&self) -> String {
        format!("s{}", self.index)
    }
}

#[derive(Debug, Clone)]
pub struct MasterRef {
    /// 1-based position (`master:1`).
    pub index: usize,
    pub id: Option<u32>,
    pub rid: String,
    pub part: String,
}

#[derive(Debug, Clone)]
pub struct LayoutRef {
    pub part: String,
    /// `p:cSld/@name`.
    pub name: String,
    /// `p:sldLayout/@type` (`title`, `obj`, `twoObj`, `cust`...).
    pub ty: Option<String>,
    pub master: String,
    /// 1-based position of its master.
    pub master_index: usize,
}

#[derive(Debug, Clone)]
pub struct Section {
    pub name: String,
    pub id: String,
    pub slide_ids: Vec<u32>,
}

#[derive(Debug, Clone)]
pub struct CustomShow {
    pub name: String,
    pub id: String,
    /// Relationship ids of the presentation, one per slide in show order.
    pub slide_rids: Vec<String>,
}

#[derive(Debug, Clone)]
pub struct Pres {
    pub slides: Vec<SlideRef>,
    pub masters: Vec<MasterRef>,
    pub notes_master: Option<String>,
    pub slide_size: Option<(i64, i64)>,
    pub notes_size: Option<(i64, i64)>,
    pub sections: Vec<Section>,
    pub custom_shows: Vec<CustomShow>,
    /// `p:sldId` entries whose relationship or part is missing: "id 260 (rId9)".
    pub broken: Vec<String>,
}

impl Pres {
    pub fn slide_by_id(&self, id: u32) -> Option<&SlideRef> {
        self.slides.iter().find(|s| s.id == id)
    }
    pub fn slide_by_part(&self, part: &str) -> Option<&SlideRef> {
        self.slides
            .iter()
            .find(|s| s.part.eq_ignore_ascii_case(part))
    }
    pub fn section_of(&self, slide_id: u32) -> Option<&Section> {
        self.sections
            .iter()
            .find(|s| s.slide_ids.contains(&slide_id))
    }
}

/// Where a slide's title comes from.
#[derive(Debug, Clone)]
pub struct Title {
    pub text: String,
    /// "placeholder" (a title placeholder) or "name" (a shape named like a
    /// title, for decks whose titles are plain text boxes).
    pub source: &'static str,
    pub shape: Option<u32>,
}

fn size(doc: &XmlDoc, n: Option<NodeId>) -> Option<(i64, i64)> {
    let n = n?;
    Some((
        doc.attr(n, NS_NONE, "cx")?.parse().ok()?,
        doc.attr(n, NS_NONE, "cy")?.parse().ok()?,
    ))
}

/// The `p14:sectionLst` of a presentation tree.
pub fn section_list(doc: &XmlDoc) -> Option<NodeId> {
    let ext_lst = doc.child(doc.root(), P, "extLst")?;
    doc.elements(ext_lst)
        .filter_map(|e| doc.child(e, P14, "sectionLst"))
        .next()
}

/// True for a word "title" or "heading" in a shape name ("Title 1",
/// "Slide Title 4", "Heading"), not "Subtitle".
fn named_like_a_title(name: &str) -> bool {
    name.split(|c: char| !c.is_alphanumeric())
        .any(|w| w.eq_ignore_ascii_case("title") || w.eq_ignore_ascii_case("heading"))
}

impl PptxEngine {
    /// The presentation model as the engine holds it now.
    pub fn pres(&self) -> Result<Pres> {
        let doc = self.doc(&self.main)?;
        let root = doc.root();
        let rels = self.rels(&self.main)?;
        let target = |rid: &str| {
            rels.iter()
                .find(|r| r.id == rid && !r.external)
                .and_then(|r| r.target_part.clone())
                .and_then(|p| self.pkg.resolve(&p).map(str::to_string))
        };
        let mut slides = vec![];
        let mut broken = vec![];
        if let Some(lst) = doc.child(root, P, "sldIdLst") {
            for n in doc.elements(lst).filter(|&n| doc.is(n, P, "sldId")) {
                let id = doc
                    .attr(n, NS_NONE, "id")
                    .and_then(|v| v.parse().ok())
                    .unwrap_or(0);
                let rid = doc.attr(n, R, "id").unwrap_or_default();
                match target(&rid) {
                    Some(part) => slides.push(SlideRef {
                        index: slides.len() + 1,
                        id,
                        rid,
                        part,
                        node: n,
                    }),
                    None => broken.push(format!("slide id {id} ({rid})")),
                }
            }
        }
        let mut masters = vec![];
        if let Some(lst) = doc.child(root, P, "sldMasterIdLst") {
            for n in doc.elements(lst).filter(|&n| doc.is(n, P, "sldMasterId")) {
                let rid = doc.attr(n, R, "id").unwrap_or_default();
                if let Some(part) = target(&rid) {
                    masters.push(MasterRef {
                        index: masters.len() + 1,
                        id: doc.attr(n, NS_NONE, "id").and_then(|v| v.parse().ok()),
                        rid,
                        part,
                    });
                }
            }
        }
        let notes_master = doc
            .child(root, P, "notesMasterIdLst")
            .and_then(|l| doc.child(l, P, "notesMasterId"))
            .and_then(|n| doc.attr(n, R, "id"))
            .and_then(|rid| target(&rid));
        let mut sections = vec![];
        if let Some(lst) = section_list(&doc) {
            for s in doc.elements(lst).filter(|&s| doc.is(s, P14, "section")) {
                let ids = doc
                    .child(s, P14, "sldIdLst")
                    .map(|l| {
                        doc.elements(l)
                            .filter_map(|i| doc.attr(i, NS_NONE, "id"))
                            .filter_map(|v| v.parse().ok())
                            .collect()
                    })
                    .unwrap_or_default();
                sections.push(Section {
                    name: doc.attr(s, NS_NONE, "name").unwrap_or_default(),
                    id: doc.attr(s, NS_NONE, "id").unwrap_or_default(),
                    slide_ids: ids,
                });
            }
        }
        let mut custom_shows = vec![];
        if let Some(lst) = doc.child(root, P, "custShowLst") {
            for c in doc.elements(lst).filter(|&c| doc.is(c, P, "custShow")) {
                let rids = doc
                    .child(c, P, "sldLst")
                    .map(|l| {
                        doc.elements(l)
                            .filter_map(|s| doc.attr(s, R, "id"))
                            .collect()
                    })
                    .unwrap_or_default();
                custom_shows.push(CustomShow {
                    name: doc.attr(c, NS_NONE, "name").unwrap_or_default(),
                    id: doc.attr(c, NS_NONE, "id").unwrap_or_default(),
                    slide_rids: rids,
                });
            }
        }
        Ok(Pres {
            slides,
            masters,
            notes_master,
            slide_size: size(&doc, doc.child(root, P, "sldSz")),
            notes_size: size(&doc, doc.child(root, P, "notesSz")),
            sections,
            custom_shows,
            broken,
        })
    }

    /// The slide a presentation relationship id names.
    pub fn slide_of_rid(&self, pres: &Pres, rid: &str) -> Option<usize> {
        pres.slides.iter().position(|s| s.rid == rid)
    }

    /// Every layout of every master, in master order then layout-list order.
    pub fn layouts(&self, pres: &Pres) -> Result<Vec<LayoutRef>> {
        let mut out = vec![];
        for m in &pres.masters {
            let doc = self.doc(&m.part)?;
            let rels = self.rels(&m.part)?;
            let mut listed: Vec<String> = vec![];
            if let Some(lst) = doc.child(doc.root(), P, "sldLayoutIdLst") {
                for n in doc.elements(lst) {
                    if let Some(rid) = doc.attr(n, R, "id") {
                        if let Some(p) = rels
                            .iter()
                            .find(|r| r.id == rid && !r.external)
                            .and_then(|r| r.target_part.clone())
                        {
                            listed.push(p);
                        }
                    }
                }
            }
            // layouts related but not listed still belong to the master
            for r in &rels {
                if r.short_type() == "slideLayout" && !r.external {
                    if let Some(p) = &r.target_part {
                        if !listed.iter().any(|l| l.eq_ignore_ascii_case(p)) {
                            listed.push(p.clone());
                        }
                    }
                }
            }
            for part in listed {
                let Some(canon) = self.pkg.resolve(&part).map(str::to_string) else {
                    continue;
                };
                let ld = self.doc(&canon)?;
                let cs = ld.child(ld.root(), P, "cSld");
                out.push(LayoutRef {
                    name: cs
                        .and_then(|c| ld.attr(c, NS_NONE, "name"))
                        .unwrap_or_default(),
                    ty: ld.attr(ld.root(), NS_NONE, "type"),
                    part: canon,
                    master: m.part.clone(),
                    master_index: m.index,
                });
            }
        }
        Ok(out)
    }

    /// The layout of a slide.
    pub fn layout_of(&self, slide_part: &str) -> Result<Option<String>> {
        Ok(self.related(slide_part, "slideLayout")?.into_iter().next())
    }

    /// The master of a layout.
    pub fn master_of(&self, layout_part: &str) -> Result<Option<String>> {
        Ok(self.related(layout_part, "slideMaster")?.into_iter().next())
    }

    /// The theme of a master (or of the notes master).
    pub fn theme_of(&self, master_part: &str) -> Result<Option<String>> {
        Ok(self.related(master_part, "theme")?.into_iter().next())
    }

    /// The notes page of a slide (never created by reading).
    pub fn notes_of(&self, slide_part: &str) -> Result<Option<String>> {
        Ok(self.related(slide_part, "notesSlide")?.into_iter().next())
    }

    /// The name of a layout part (`p:cSld/@name`).
    pub fn layout_name(&self, layout_part: &str) -> Result<String> {
        let d = self.doc(layout_part)?;
        Ok(d.child(d.root(), P, "cSld")
            .and_then(|c| d.attr(c, NS_NONE, "name"))
            .unwrap_or_default())
    }

    /// `p:sld/@show="0"`: hidden in the slide show.
    pub fn slide_hidden(&self, slide_part: &str) -> Result<bool> {
        let d = self.doc(slide_part)?;
        Ok(matches!(
            d.attr(d.root(), NS_NONE, "show").as_deref(),
            Some("0" | "false")
        ))
    }

    /// The title of a slide: the text of its title placeholder (`title` or
    /// `ctrTitle`); for a slide without one, the text of a shape named like
    /// a title ("Title 2", "Slide Title 4", "Heading"). None when neither
    /// has text.
    pub fn slide_title(&self, slide_part: &str) -> Result<Option<Title>> {
        let doc = self.doc(slide_part)?;
        let Some(tree) = shapes::tree(&doc) else {
            return Ok(None);
        };
        let text_of = |i: usize| shapes::shape_text(&doc, tree.shapes[i].node);
        for (i, s) in tree.shapes.iter().enumerate() {
            if s.ph
                .as_ref()
                .is_some_and(|p| p.ty == "title" || p.ty == "ctrTitle")
            {
                let t = text_of(i);
                if !t.trim().is_empty() {
                    return Ok(Some(Title {
                        text: t,
                        source: "placeholder",
                        shape: s.id,
                    }));
                }
            }
        }
        for (i, s) in tree.shapes.iter().enumerate() {
            if s.kind == Kind::Shape && s.ph.is_none() && named_like_a_title(&s.name) {
                let t = text_of(i);
                if !t.trim().is_empty() {
                    return Ok(Some(Title {
                        text: t,
                        source: "name",
                        shape: s.id,
                    }));
                }
            }
        }
        Ok(None)
    }
}

#[cfg(test)]
mod tests {
    use super::named_like_a_title;

    #[test]
    fn title_names() {
        assert!(named_like_a_title("Title 1"));
        assert!(named_like_a_title("Slide Title 4"));
        assert!(named_like_a_title("Heading"));
        assert!(!named_like_a_title("Subtitle 2"));
        assert!(!named_like_a_title("Entitled box"));
    }
}
