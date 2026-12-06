//! Part-graph copy: copy a part and the parts it reaches into this deck,
//! from this deck or from another one. Clone slide, import slide, append
//! deck and copy shape are built on it.
//!
//! What a copy does:
//! - every copied part gets a fresh part name in the same folder as its
//!   source (`ppt/slides/slide3.xml` -> `ppt/slides/slide7.xml`), never one
//!   the destination has or had;
//! - its relationships part is rewritten with the same relationship ids (the
//!   XML inside refers to them) and the new targets; external targets
//!   (hyperlinks, linked files) are kept as they are;
//! - its content type is added (a `Default` for a binary extension the
//!   destination has none for, else an `Override`);
//! - for every internal relationship the caller's [`Policy`] decides: copy
//!   the target too (deep), share it (same deck only), point at a part the
//!   destination already has (stop and remap: a slide's layout in another
//!   deck), or drop the relationship;
//! - a part reached twice is copied once (a notes page pointing back at the
//!   slide being copied points at the copy);
//! - with `dedup_binaries`, a copied part that has no relationships of its
//!   own (a picture, a workbook) and whose bytes and content type equal a
//!   part the destination already has is shared instead of copied.
//!
//! What a copy does not do: register the root anywhere. The caller adds the
//! relationship that makes the copy reachable (presentation -> new slide,
//! with a fresh id from [`PptxEngine::add_rel`]) and the XML that refers to
//! it (`p:sldId`, with [`crate::alloc::next_slide_id`]).
//!
//! ```ignore
//! let src = engine.snapshot()?; // the deck as it is now: a same-deck copy
//! let policy = |e: &Edge| default_policy(e, true);
//! let copied = copy_graph(engine, &src, "ppt/slides/slide3.xml",
//!                         &CopyOptions { policy: &policy, dedup_binaries: false })?;
//! // copied.root is the new slide part
//! ```
//!
//! For one shape copied into another slide, [`copy_rels_for`] copies only
//! the targets of the relationship ids the shape uses and returns the map
//! from old to new ids; [`crate::pkg::remap_rids`] rewrites the copied XML.

use crate::alloc::{free_partname, split_partname};
use crate::{refuse, PptxEngine};
use lumeo_core::content_types::ContentTypes;
use lumeo_core::rels::{relationships, rels_part_for, Relationship};
use lumeo_core::{Fingerprint, Package, RefusalKind, Result};
use std::collections::{BTreeMap, BTreeSet};

/// What to do with the target of one relationship of a copied part.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Policy {
    /// Copy the target (and what it reaches) under a fresh name.
    Copy,
    /// Point at the same part (the destination must be the source deck).
    Share,
    /// Point at this part of the destination instead.
    Map(String),
    /// Leave the relationship out. Only for relationships no XML of the
    /// copied part refers to (or the caller removes the references).
    Drop,
}

/// One internal relationship of a part being copied.
#[derive(Debug, Clone, Copy)]
pub struct Edge<'a> {
    /// The source part that has the relationship.
    pub source: &'a str,
    pub rel: &'a Relationship,
    /// Its resolved target in the source package.
    pub target: &'a str,
}

impl Edge<'_> {
    pub fn short_type(&self) -> &str {
        self.rel.short_type()
    }
}

pub struct CopyOptions<'a> {
    pub policy: &'a dyn Fn(&Edge) -> Policy,
    pub dedup_binaries: bool,
}

/// What a copy did.
#[derive(Debug, Clone, Default)]
pub struct Copied {
    /// The new name of the root part.
    pub root: String,
    /// Source part -> new part, for every part copied.
    pub parts: BTreeMap<String, String>,
    /// Source parts the copies point at unchanged (Share), or the
    /// destination part they were mapped to: (source target, destination).
    pub linked: Vec<(String, String)>,
    /// Parts shared instead of copied because an identical one existed:
    /// (source part, destination part).
    pub deduped: Vec<(String, String)>,
    /// Relationships left out: (new part, relationship id).
    pub dropped: Vec<(String, String)>,
}

impl Copied {
    /// Every part added to the destination.
    pub fn added(&self) -> Vec<&String> {
        let deduped: BTreeSet<&String> = self.deduped.iter().map(|d| &d.1).collect();
        self.parts
            .values()
            .filter(|p| !deduped.contains(p))
            .collect()
    }
}

/// The policy clone, append and import start from:
/// - same deck: the layout, the notes master, other slides (hyperlinks to
///   them) and pictures/media are shared; notes pages, charts and their
///   workbooks and styles, SmartArt data, OLE objects and everything else
///   are copied (a chart must stay editable on its own);
/// - another deck: everything is copied except other slides (dropped: a
///   link to a slide that is not imported has nowhere to point) and
///   masters/layouts/themes, which the caller must map ([`Policy::Map`])
///   or copy explicitly; this default copies them.
pub fn default_policy(e: &Edge, same_deck: bool) -> Policy {
    match (e.short_type(), same_deck) {
        ("slideLayout" | "slideMaster" | "notesMaster" | "theme", true) => Policy::Share,
        ("image" | "media" | "video" | "audio", true) => Policy::Share,
        ("slide", true) => Policy::Share,
        ("slide", false) => Policy::Drop,
        _ => Policy::Copy,
    }
}

struct Copier<'a, 'b> {
    dst: &'a mut PptxEngine,
    src: &'a Package,
    src_types: ContentTypes,
    same_deck: bool,
    opts: &'a CopyOptions<'b>,
    out: Copied,
    /// Fingerprints of destination binaries (for dedup), filled on demand.
    binaries: Option<Vec<(String, Fingerprint)>>,
}

fn rels_xml(rels: &[(String, String, String, bool)]) -> String {
    let mut s = String::from("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
    for (id, ty, target, external) in rels {
        s.push_str(&format!(
            "<Relationship Id=\"{}\" Type=\"{}\" Target=\"{}\"{}/>",
            lumeo_core::xml::escape_attr(id),
            lumeo_core::xml::escape_attr(ty),
            lumeo_core::xml::escape_attr(target),
            if *external {
                " TargetMode=\"External\""
            } else {
                ""
            }
        ));
    }
    s.push_str("</Relationships>");
    s
}

impl Copier<'_, '_> {
    fn content_type(&self, part: &str) -> Result<String> {
        self.src_types
            .type_of(part)
            .map(str::to_string)
            .ok_or_else(|| {
                refuse(
                    RefusalKind::MissingPart,
                    format!(
                        "the source package gives {part} no content type, so it cannot be copied"
                    ),
                )
                .at(part.to_string())
            })
    }

    fn twin(&mut self, part: &str, bytes: &[u8], ct: &str) -> Result<Option<String>> {
        if !self.opts.dedup_binaries || !relationships(self.src, part)?.is_empty() {
            return Ok(None);
        }
        if self.binaries.is_none() {
            let mut v = vec![];
            for name in self.dst.pkg.part_names() {
                let lower = name.to_ascii_lowercase();
                if lower.ends_with(".xml") || lower.ends_with(".rels") {
                    continue;
                }
                v.push((name.clone(), Fingerprint::of(&self.dst.pkg.part(&name)?)));
            }
            self.binaries = Some(v);
        }
        let fp = Fingerprint::of(bytes);
        let candidates: Vec<String> = self
            .binaries
            .as_ref()
            .expect("filled above")
            .iter()
            .filter(|(_, f)| *f == fp)
            .map(|(n, _)| n.clone())
            .collect();
        for c in candidates {
            if self.dst.content_type(&c)?.as_deref() == Some(ct)
                && self.dst.pkg.part(&c)?.as_slice() == bytes
            {
                return Ok(Some(c));
            }
        }
        Ok(None)
    }

    /// Copy one source part (once), returning its destination name.
    fn copy_part(&mut self, part: &str) -> Result<String> {
        if let Some(done) = self.out.parts.get(part) {
            return Ok(done.clone());
        }
        let bytes = self.src.part(part)?;
        let ct = self.content_type(part)?;
        if let Some(t) = self.twin(part, &bytes, &ct)? {
            self.out.parts.insert(part.to_string(), t.clone());
            self.out.deduped.push((part.to_string(), t.clone()));
            return Ok(t);
        }
        let (dir, stem, ext) = split_partname(part);
        let name = free_partname(&self.dst.pkg, &dir, &stem, &ext);
        self.out.parts.insert(part.to_string(), name.clone());
        self.dst.add_part(&name, bytes.as_ref().clone(), &ct)?;
        if let Some(b) = self.binaries.as_mut() {
            if !ext.eq_ignore_ascii_case("xml") {
                b.push((name.clone(), Fingerprint::of(&bytes)));
            }
        }
        let mut out_rels: Vec<(String, String, String, bool)> = vec![];
        for r in relationships(self.src, part)? {
            if r.external {
                out_rels.push((r.id.clone(), r.rel_type.clone(), r.target.clone(), true));
                continue;
            }
            let target = r.target_part.clone().unwrap_or_default();
            let Some(canon) = self.src.resolve(&target).map(str::to_string) else {
                // already dangling in the source: written as it was
                out_rels.push((r.id.clone(), r.rel_type.clone(), r.target.clone(), false));
                continue;
            };
            let edge = Edge {
                source: part,
                rel: &r,
                target: &canon,
            };
            let to = match (self.opts.policy)(&edge) {
                Policy::Copy => self.copy_part(&canon)?,
                Policy::Share => {
                    if let Some(done) = self.out.parts.get(&canon) {
                        done.clone()
                    } else {
                        if !self.same_deck || !self.dst.pkg.has_part(&canon) {
                            return Err(refuse(
                                RefusalKind::UnsupportedStructure,
                                format!(
                                    "{part} links to {canon} ({}), which cannot be shared with a deck that does not have it",
                                    r.short_type()
                                ),
                            ));
                        }
                        self.out.linked.push((canon.clone(), canon.clone()));
                        canon.clone()
                    }
                }
                Policy::Map(p) => {
                    self.out.linked.push((canon.clone(), p.clone()));
                    p
                }
                Policy::Drop => {
                    self.out.dropped.push((name.clone(), r.id.clone()));
                    continue;
                }
            };
            out_rels.push((
                r.id.clone(),
                r.rel_type.clone(),
                crate::pkg::relative_target(&name, &to),
                false,
            ));
        }
        if !out_rels.is_empty() {
            let rels_name = rels_part_for(&name);
            self.dst.add_part(
                &rels_name,
                rels_xml(&out_rels).into_bytes(),
                "application/vnd.openxmlformats-package.relationships+xml",
            )?;
        }
        Ok(name)
    }
}

impl PptxEngine {
    /// The package with every pending tree edit written: the source to hand
    /// [`copy_graph`] for a copy within this deck.
    pub fn snapshot(&mut self) -> Result<Package> {
        self.flush()?;
        Ok(self.pkg.clone())
    }
}

/// Copy `root` of `src` (and what it reaches, per the policy) into `dst`.
/// `src` may be a snapshot of `dst` itself ([`PptxEngine::snapshot`]).
pub fn copy_graph(
    dst: &mut PptxEngine,
    src: &Package,
    root: &str,
    opts: &CopyOptions,
) -> Result<Copied> {
    dst.flush()?;
    let same_deck = src.source_fingerprint() == dst.pkg.source_fingerprint();
    let root = src
        .resolve(root)
        .ok_or_else(|| refuse(RefusalKind::MissingPart, "no such part in the source").at(root))?
        .to_string();
    let mut c = Copier {
        src_types: ContentTypes::load(src)?,
        dst,
        src,
        same_deck,
        opts,
        out: Copied::default(),
        binaries: None,
    };
    let new_root = c.copy_part(&root)?;
    let mut out = c.out;
    out.root = new_root;
    Ok(out)
}

/// Give `dst_part` (in `dst`) relationships equivalent to the ones `rids`
/// name on `src_part` (in `src`), copying targets per the policy. Returns
/// old id -> new id (fresh ids of `dst_part`) and what was copied.
pub fn copy_rels_for(
    dst: &mut PptxEngine,
    dst_part: &str,
    src: &Package,
    src_part: &str,
    rids: &BTreeSet<String>,
    opts: &CopyOptions,
) -> Result<(BTreeMap<String, String>, Copied)> {
    dst.flush()?;
    let same_deck = src.source_fingerprint() == dst.pkg.source_fingerprint();
    let rels = relationships(src, src_part)?;
    let mut c = Copier {
        src_types: ContentTypes::load(src)?,
        dst,
        src,
        same_deck,
        opts,
        out: Copied::default(),
        binaries: None,
    };
    let mut map = BTreeMap::new();
    for rid in rids {
        let Some(r) = rels.iter().find(|r| &r.id == rid) else {
            continue;
        };
        let new_id = if r.external {
            c.dst.add_rel(dst_part, &r.rel_type, &r.target, true)?
        } else {
            let Some(canon) = r
                .target_part
                .as_deref()
                .and_then(|t| src.resolve(t))
                .map(str::to_string)
            else {
                continue;
            };
            let edge = Edge {
                source: src_part,
                rel: r,
                target: &canon,
            };
            let to = match (opts.policy)(&edge) {
                Policy::Copy => c.copy_part(&canon)?,
                Policy::Share => canon.clone(),
                Policy::Map(p) => p,
                Policy::Drop => continue,
            };
            c.dst.add_rel(dst_part, &r.rel_type, &to, false)?
        };
        map.insert(rid.clone(), new_id);
    }
    Ok((map, c.out))
}
