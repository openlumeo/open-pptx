//! Package plumbing: relationships, content types, adding, removing and
//! pruning parts.
//!
//! Relationship parts and `[Content_Types].xml` are edited as trees through
//! the engine (so their other entries stay as written) and read back from
//! those trees, which makes an entry added earlier in the same op visible at
//! once. Every op that adds or drops parts goes through these functions.

use crate::names::{CT, NS_NONE, R, REL};
use crate::{refuse, PptxEngine};
use lumeo_core::content_types::PART as CT_PART;
use lumeo_core::rels::{parse_rels, rels_part_for, source_for_rels, Relationship};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{RefusalKind, Result};
use std::collections::{BTreeSet, VecDeque};

const EMPTY_RELS: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"></Relationships>";

/// `target` as written in the relationships of `source`: relative to the
/// folder of the source part.
pub fn relative_target(source: &str, target: &str) -> String {
    let dir: Vec<&str> = match source.rfind('/') {
        Some(i) => source[..i].split('/').collect(),
        None => vec![],
    };
    let to: Vec<&str> = target.split('/').collect();
    let common = dir
        .iter()
        .zip(to.iter())
        .take_while(|(a, b)| a == b)
        .count()
        .min(to.len().saturating_sub(1));
    let mut out: Vec<&str> = vec![".."; dir.len() - common];
    out.extend(&to[common..]);
    out.join("/")
}

/// Set the relationship-id attribute `r:LOCAL` of an element the caller
/// just made: spelled with the prefix bound there to the relationships
/// namespace, else `r` declared on the element itself (files from other
/// tools declare it on each element instead of on the root).
pub fn set_rel_attr(doc: &mut XmlDoc, el: NodeId, local: &str, rid: &str) {
    match doc.prefix_for(el, R).filter(|p| !p.is_empty()) {
        Some(p) => doc.set_attr_q(el, &format!("{p}:{local}"), R, rid),
        None => {
            doc.set_attr_q(el, "xmlns:r", NS_NONE, crate::names::uri::R);
            doc.set_attr_q(el, &format!("r:{local}"), R, rid);
        }
    }
}

/// Every relationship-id attribute (`r:id`, `r:embed`, `r:link`, `r:dm`...)
/// in the subtree of `node`, including `node` itself.
pub fn rids_in(doc: &XmlDoc, node: NodeId) -> BTreeSet<String> {
    let mut out = BTreeSet::new();
    let mut nodes = vec![node];
    nodes.extend(doc.descendants(node));
    for n in nodes {
        if let Some(e) = doc.try_el(n) {
            for a in &e.attrs {
                if a.ns == R && !a.name.starts_with("xmlns") {
                    out.insert(a.value());
                }
            }
        }
    }
    out
}

/// Rewrite relationship-id attributes in a subtree: every `r:*` attribute
/// whose value is a key of `map` gets the mapped id.
pub fn remap_rids(
    doc: &mut XmlDoc,
    node: NodeId,
    map: &std::collections::BTreeMap<String, String>,
) {
    let mut nodes = vec![node];
    nodes.extend(doc.descendants(node));
    for n in nodes {
        let hits: Vec<(String, String)> = doc
            .try_el(n)
            .map(|e| {
                e.attrs
                    .iter()
                    .filter(|a| a.ns == R && !a.name.starts_with("xmlns"))
                    .filter_map(|a| map.get(&a.value()).map(|v| (a.name.clone(), v.clone())))
                    .collect()
            })
            .unwrap_or_default();
        for (q, v) in hits {
            doc.set_attr_q(n, &q, R, &v);
        }
    }
}

impl PptxEngine {
    /// Relationships of `source` ("" = the package root) as the engine holds
    /// them now (edits not yet flushed included).
    pub fn rels(&self, source: &str) -> Result<Vec<Relationship>> {
        let name = rels_part_for(source);
        if !self.pkg.has_part(&name) {
            return Ok(vec![]);
        }
        let xml = if self.is_dirty(&name) {
            self.doc(&name)?.serialize()
        } else {
            self.pkg.part_str(&name)?
        };
        parse_rels(&xml, source).map_err(|r| r.at(name))
    }

    fn is_dirty(&self, part: &str) -> bool {
        self.dirty.iter().any(|d| d.eq_ignore_ascii_case(part))
    }

    /// The relationship of `source` with this id.
    pub fn rel(&self, source: &str, rid: &str) -> Result<Option<Relationship>> {
        Ok(self.rels(source)?.into_iter().find(|r| r.id == rid))
    }

    /// Internal targets of `source` with this short type that exist.
    pub fn related(&self, source: &str, short: &str) -> Result<Vec<String>> {
        Ok(self
            .rels(source)?
            .into_iter()
            .filter(|r| r.short_type() == short && !r.external)
            .filter_map(|r| r.target_part)
            .filter_map(|p| self.pkg.resolve(&p).map(str::to_string))
            .collect())
    }

    /// Add a relationship to `source` and return its id (`rId` + the next
    /// free number). `target` is a part name for an internal relationship
    /// (written relative to the source) or a URL for an external one.
    pub fn add_rel(
        &mut self,
        source: &str,
        rel_type: &str,
        target: &str,
        external: bool,
    ) -> Result<String> {
        let name = rels_part_for(source);
        if !self.pkg.has_part(&name) {
            self.pkg.add_part(&name, EMPTY_RELS.as_bytes().to_vec())?;
            self.invalidate(&name);
            self.ensure_rels_default()?;
        }
        let id = crate::alloc::next_rel_id(&self.rels(source)?);
        let written = if external {
            target.to_string()
        } else {
            relative_target(source, target)
        };
        let rels = self.doc_mut(&name)?;
        let root = rels.root();
        let rel = rels.new_element(root, REL, "Relationship", "");
        rels.set_attr(rel, NS_NONE, "Id", "", &id);
        rels.set_attr(rel, NS_NONE, "Type", "", rel_type);
        rels.set_attr(rel, NS_NONE, "Target", "", &written);
        if external {
            rels.set_attr(rel, NS_NONE, "TargetMode", "", "External");
        }
        rels.append(root, rel);
        Ok(id)
    }

    /// The id of an internal relationship of `source` to `part` with this
    /// type, adding one when there is none.
    pub fn rel_to(&mut self, source: &str, rel_type: &str, part: &str) -> Result<String> {
        if let Some(r) = self.rels(source)?.into_iter().find(|r| {
            !r.external
                && r.rel_type == rel_type
                && r.target_part
                    .as_deref()
                    .is_some_and(|p| p.eq_ignore_ascii_case(part))
        }) {
            return Ok(r.id);
        }
        self.add_rel(source, rel_type, part, false)
    }

    /// Remove relationship `rid` of `source`. Returns the removed
    /// relationship (None when there was none).
    pub fn remove_rel(&mut self, source: &str, rid: &str) -> Result<Option<Relationship>> {
        let Some(found) = self.rel(source, rid)? else {
            return Ok(None);
        };
        let name = rels_part_for(source);
        let rels = self.doc_mut(&name)?;
        let root = rels.root();
        let hit: Vec<NodeId> = rels
            .elements(root)
            .filter(|&e| rels.attr(e, NS_NONE, "Id").as_deref() == Some(rid))
            .collect();
        for h in hit {
            rels.detach(h);
        }
        Ok(Some(found))
    }

    /// Point relationship `rid` of `source` at another internal part.
    pub fn retarget_rel(&mut self, source: &str, rid: &str, part: &str) -> Result<()> {
        let name = rels_part_for(source);
        let written = relative_target(source, part);
        let rels = self.doc_mut(&name)?;
        let root = rels.root();
        let hit = rels
            .elements(root)
            .find(|&e| rels.attr(e, NS_NONE, "Id").as_deref() == Some(rid))
            .ok_or_else(|| {
                refuse(
                    RefusalKind::MissingPart,
                    format!("{source} has no relationship {rid}"),
                )
                .at(name.clone())
            })?;
        rels.set_attr(hit, NS_NONE, "Target", "", &written);
        rels.remove_attr(hit, NS_NONE, "TargetMode");
        Ok(())
    }

    /// Content type the package gives a part now (override, else default).
    pub fn content_type(&self, part: &str) -> Result<Option<String>> {
        let doc = self.doc(CT_PART)?;
        let root = doc.root();
        let lower = format!("/{}", part.trim_start_matches('/')).to_ascii_lowercase();
        for e in doc.elements(root) {
            if doc.is(e, CT, "Override")
                && doc
                    .attr(e, NS_NONE, "PartName")
                    .is_some_and(|p| p.to_ascii_lowercase() == lower)
            {
                return Ok(doc.attr(e, NS_NONE, "ContentType"));
            }
        }
        let ext = part.rsplit('.').next().unwrap_or("").to_ascii_lowercase();
        for e in doc.elements(root) {
            if doc.is(e, CT, "Default")
                && doc
                    .attr(e, NS_NONE, "Extension")
                    .is_some_and(|x| x.to_ascii_lowercase() == ext)
            {
                return Ok(doc.attr(e, NS_NONE, "ContentType"));
            }
        }
        Ok(None)
    }

    fn ensure_rels_default(&mut self) -> Result<()> {
        if self.content_type("x.rels")?.is_some() {
            return Ok(());
        }
        self.add_ct_entry(
            "Default",
            "Extension",
            "rels",
            "application/vnd.openxmlformats-package.relationships+xml",
        )
    }

    fn add_ct_entry(&mut self, el: &str, key: &str, value: &str, ct: &str) -> Result<()> {
        let doc = self.doc_mut(CT_PART)?;
        let root = doc.root();
        let e = doc.new_element(root, CT, el, "");
        doc.set_attr(e, NS_NONE, key, "", value);
        doc.set_attr(e, NS_NONE, "ContentType", "", ct);
        // defaults first, as Office writes them
        let first_override = doc.elements(root).find(|&c| doc.is(c, CT, "Override"));
        match (el, first_override) {
            ("Default", Some(o)) => doc.insert_before(o, e),
            _ => doc.append(root, e),
        }
        Ok(())
    }

    /// Make sure the package gives `part` this content type: nothing when it
    /// already does, a `Default` for a binary extension that has none yet
    /// (pictures, workbooks), else an `Override` for the part.
    pub fn ensure_type(&mut self, part: &str, content_type: &str) -> Result<()> {
        if self.content_type(part)?.as_deref() == Some(content_type) {
            return Ok(());
        }
        let ext = part.rsplit('.').next().unwrap_or("").to_ascii_lowercase();
        let no_default = self.content_type(&format!("x.{ext}"))?.is_none();
        if no_default && !ext.is_empty() && ext != "xml" && !content_type.ends_with("+xml") {
            return self.add_ct_entry("Default", "Extension", &ext, content_type);
        }
        self.remove_override(part)?;
        let name = format!("/{}", part.trim_start_matches('/'));
        self.add_ct_entry("Override", "PartName", &name, content_type)
    }

    fn remove_override(&mut self, part: &str) -> Result<()> {
        let lower = format!("/{}", part.trim_start_matches('/')).to_ascii_lowercase();
        let doc = self.doc(CT_PART)?;
        let root = doc.root();
        let hits: Vec<NodeId> = doc
            .elements(root)
            .filter(|&e| {
                doc.is(e, CT, "Override")
                    && doc
                        .attr(e, NS_NONE, "PartName")
                        .is_some_and(|p| p.to_ascii_lowercase() == lower)
            })
            .collect();
        drop(doc);
        if hits.is_empty() {
            return Ok(());
        }
        let doc = self.doc_mut(CT_PART)?;
        for h in hits {
            doc.detach(h);
        }
        Ok(())
    }

    /// Add a part with its content type.
    pub fn add_part(&mut self, name: &str, bytes: Vec<u8>, content_type: &str) -> Result<()> {
        self.pkg.add_part(name, bytes)?;
        self.invalidate(name);
        self.ensure_type(name, content_type)
    }

    /// Remove a part, its relationships part and its content-type override.
    pub fn remove_part(&mut self, part: &str) -> Result<()> {
        let rels = rels_part_for(part);
        for name in [part.to_string(), rels] {
            if self.pkg.has_part(&name) {
                self.invalidate(&name);
                self.pkg.remove_part(&name)?;
            }
        }
        self.remove_override(part)
    }

    /// Every internal relationship (source, relationship) that points at
    /// `part`, from parts that exist.
    pub fn incoming(&self, part: &str) -> Result<Vec<(String, Relationship)>> {
        let mut out = vec![];
        for name in self.pkg.part_names() {
            if !name.ends_with(".rels") {
                continue;
            }
            let Some(source) = source_for_rels(&name) else {
                continue;
            };
            if !source.is_empty() && !self.pkg.has_part(&source) {
                continue;
            }
            for r in self.rels(&source)? {
                if !r.external
                    && r.target_part
                        .as_deref()
                        .is_some_and(|t| t.eq_ignore_ascii_case(part))
                {
                    out.push((source.clone(), r));
                }
            }
        }
        Ok(out)
    }

    /// Parts reachable from the package root through internal relationships.
    pub fn reachable(&self) -> Result<BTreeSet<String>> {
        let mut seen: BTreeSet<String> = BTreeSet::new();
        let mut queue: VecDeque<String> = VecDeque::from([String::new()]);
        while let Some(src) = queue.pop_front() {
            for r in self.rels(&src)? {
                let Some(t) = r.target_part.filter(|_| !r.external) else {
                    continue;
                };
                let Some(canon) = self.pkg.resolve(&t).map(str::to_string) else {
                    continue;
                };
                if seen.insert(canon.clone()) {
                    queue.push_back(canon);
                }
            }
        }
        Ok(seen)
    }

    /// After relationships were removed: drop every part in `candidates`
    /// (and everything only they reach) that is no longer reachable from the
    /// package root. Parts that were unreachable before and are not among
    /// the candidates' targets are left alone. Returns the removed parts.
    pub fn prune(&mut self, candidates: &[String]) -> Result<Vec<String>> {
        let live = self.reachable()?;
        let mut doomed: BTreeSet<String> = BTreeSet::new();
        let mut queue: VecDeque<String> = candidates
            .iter()
            .filter_map(|c| self.pkg.resolve(c).map(str::to_string))
            .collect();
        while let Some(p) = queue.pop_front() {
            if live.contains(&p) || !doomed.insert(p.clone()) {
                continue;
            }
            for r in self.rels(&p)? {
                if let Some(t) = r.target_part.filter(|_| !r.external) {
                    if let Some(c) = self.pkg.resolve(&t) {
                        queue.push_back(c.to_string());
                    }
                }
            }
        }
        for p in &doomed {
            self.remove_part(p)?;
        }
        Ok(doomed.into_iter().collect())
    }

    /// Remove the relationships of `part` whose ids no XML in the part uses
    /// any more, among `rids`. Relationships Office keeps without an XML
    /// reference (layout, notes, comments, tags...) are not in `rids` and so
    /// are never touched. Returns the internal targets of the removed ones.
    pub fn drop_unused_rels(&mut self, part: &str, rids: &BTreeSet<String>) -> Result<Vec<String>> {
        let doc = self.doc(part)?;
        let still = rids_in(&doc, doc.root());
        drop(doc);
        let mut targets = vec![];
        for rid in rids {
            if still.contains(rid) {
                continue;
            }
            if let Some(r) = self.remove_rel(part, rid)? {
                if let Some(t) = r.target_part.filter(|_| !r.external) {
                    targets.push(t);
                }
            }
        }
        Ok(targets)
    }
}

#[cfg(test)]
mod tests {
    use super::relative_target;

    #[test]
    fn targets_are_written_relative_to_the_source_folder() {
        assert_eq!(
            relative_target("ppt/slides/slide1.xml", "ppt/media/image1.png"),
            "../media/image1.png"
        );
        assert_eq!(
            relative_target("ppt/presentation.xml", "ppt/slides/slide2.xml"),
            "slides/slide2.xml"
        );
        assert_eq!(
            relative_target("ppt/slides/slide1.xml", "ppt/slides/slide2.xml"),
            "slide2.xml"
        );
        assert_eq!(
            relative_target("", "ppt/presentation.xml"),
            "ppt/presentation.xml"
        );
    }
}
