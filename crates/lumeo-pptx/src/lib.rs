//! lumeo-pptx: the PowerPoint engine of Lumeo Office.
//!
//! Parts are edited as lossless trees ([`lumeo_core::xmltree`]): a part that
//! no op touches is never rewritten, and inside a part that is edited every
//! element, attribute, prefix and namespace declaration the op did not mean
//! to change is written back exactly as it was read.
//!
//! Layout (one module per concern; `DESIGN.md` explains how they fit and how
//! to add an op, a read target or a check):
//! - [`names`]    namespace classes, relationship and content types
//! - [`units`]    inches, cm, pt and EMU
//! - [`pkg`]      relationships, content types, adding and pruning parts
//! - [`alloc`]    fresh shape ids, slide ids, relationship ids, part names
//! - [`pres`]     the presentation: slides, masters, layouts, sections, custom shows
//! - [`shapes`]   the shape tree of a slide, layout, master or notes page
//! - [`text`]     text bodies, paragraphs, runs, and run-preserving edits
//! - [`inherit`]  placeholder inheritance (slide -> layout -> master)
//! - [`address`]  addresses (`s3/shape:7/p2`) and anchors (`{"slide", "shape", "text"}`)
//! - [`copy`]     part-graph copy within a deck or between decks
//! - [`normalize`] folded text matching (the rule Word's engine uses)
//! - `ops/`       the op table, one file per feature area
//! - `read/`      read targets and verify checks, one file per feature area

pub mod address;
pub mod alloc;
pub mod copy;
pub mod inherit;
pub mod names;
pub mod normalize;
pub mod pkg;
pub mod pres;
pub mod shapes;
pub mod text;
pub mod units;

mod find;
mod ops;
mod outline;
mod read;
mod verify;

pub use ops::{op_fields, op_schema, OpCtx, OpSpec};
pub use read::diff::compare_decks;

use lumeo_core::xmltree::XmlDoc;
use lumeo_core::{Check, FormatEngine, Package, Receipt, Refusal, RefusalKind, Result};
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};
use std::sync::{Arc, Mutex, OnceLock};

/// PowerPoint engine. Cheap to clone: the package shares its original bytes
/// and parsed parts are behind `Arc`s that are copied only when edited.
pub struct PptxEngine {
    pub(crate) pkg: Package,
    /// Parsed parts, filled on first use.
    docs: Mutex<BTreeMap<String, Arc<XmlDoc>>>,
    /// Parts whose tree changed since the last [`PptxEngine::flush`].
    dirty: BTreeSet<String>,
    /// The presentation part (normally `ppt/presentation.xml`).
    main: String,
    /// Problems the deck already had when it was opened; verify reports
    /// those as warnings instead of failing the edit for them.
    pub(crate) baseline: Arc<OnceLock<verify::Baseline>>,
}

impl Clone for PptxEngine {
    fn clone(&self) -> Self {
        PptxEngine {
            pkg: self.pkg.clone(),
            docs: Mutex::new(self.docs.lock().unwrap_or_else(|e| e.into_inner()).clone()),
            dirty: self.dirty.clone(),
            main: self.main.clone(),
            baseline: self.baseline.clone(),
        }
    }
}

impl std::fmt::Debug for PptxEngine {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("PptxEngine")
            .field("main", &self.main)
            .finish()
    }
}

pub(crate) fn refuse(kind: RefusalKind, why: impl Into<String>) -> Refusal {
    Refusal::new(kind, why)
}

pub(crate) fn invalid(why: impl Into<String>) -> Refusal {
    Refusal::new(RefusalKind::InvalidOp, why)
}

pub(crate) fn unsupported(why: impl Into<String>) -> Refusal {
    Refusal::new(RefusalKind::UnsupportedStructure, why)
}

pub(crate) fn not_found(why: impl Into<String>) -> Refusal {
    Refusal::new(RefusalKind::TargetNotFound, why)
}

impl PptxEngine {
    pub fn from_package(pkg: Package) -> Result<PptxEngine> {
        let main = lumeo_core::rels::relationships(&pkg, "")?
            .into_iter()
            .find(|r| r.short_type() == "officeDocument")
            .and_then(|r| r.target_part)
            .ok_or_else(|| {
                refuse(
                    RefusalKind::MissingPart,
                    "the package has no main document relationship",
                )
                .at("_rels/.rels")
            })?;
        let engine = PptxEngine {
            pkg,
            docs: Mutex::new(BTreeMap::new()),
            dirty: BTreeSet::new(),
            main,
            baseline: Arc::new(OnceLock::new()),
        };
        let doc = engine.doc(&engine.main)?;
        let root = doc.root();
        if !doc.is(root, names::P, "presentation") {
            return Err(unsupported(format!(
                "{} is not a PowerPoint presentation (its root is <{}>, not a p:presentation)",
                engine.main,
                doc.el(root).name
            ))
            .at(engine.main.clone()));
        }
        Ok(engine)
    }

    /// Name of the presentation part.
    pub fn main_part(&self) -> &str {
        &self.main
    }

    /// The package as it is now (edits flushed by the dispatcher).
    pub fn package_ref(&self) -> &Package {
        &self.pkg
    }

    /// The package for direct byte edits (binary parts). Call
    /// [`PptxEngine::invalidate`] for any XML part written this way.
    pub fn package_mut(&mut self) -> &mut Package {
        &mut self.pkg
    }

    /// The parsed tree of a part (parsed once, then shared).
    pub fn doc(&self, part: &str) -> Result<Arc<XmlDoc>> {
        let canon = self
            .pkg
            .resolve(part)
            .ok_or_else(|| {
                refuse(RefusalKind::MissingPart, "no such part in the package").at(part)
            })?
            .to_string();
        let mut docs = self.docs.lock().unwrap_or_else(|e| e.into_inner());
        if let Some(d) = docs.get(&canon) {
            return Ok(d.clone());
        }
        let text = self.pkg.part_str(&canon)?;
        let parsed = XmlDoc::parse(&text, names::classify).map_err(|e| {
            refuse(RefusalKind::InvalidXml, format!("could not parse XML: {e}")).at(canon.clone())
        })?;
        let arc = Arc::new(parsed);
        docs.insert(canon, arc.clone());
        Ok(arc)
    }

    /// The tree of a part for editing. The part is written back to the
    /// package by [`PptxEngine::flush`] (the op dispatcher calls it after
    /// every op), and only if its text really changed.
    pub fn doc_mut(&mut self, part: &str) -> Result<&mut XmlDoc> {
        let arc = self.doc(part)?;
        let canon = self
            .pkg
            .resolve(part)
            .expect("doc() resolved it")
            .to_string();
        drop(arc);
        self.dirty.insert(canon.clone());
        let docs = self.docs.get_mut().unwrap_or_else(|e| e.into_inner());
        Ok(Arc::make_mut(
            docs.get_mut(&canon).expect("doc() cached it"),
        ))
    }

    /// Put a freshly built tree in the cache for a part that exists in the
    /// package (a new part added with placeholder bytes, then edited as a tree).
    pub fn set_doc(&mut self, part: &str, doc: XmlDoc) -> Result<()> {
        let canon = self
            .pkg
            .resolve(part)
            .ok_or_else(|| {
                refuse(RefusalKind::MissingPart, "no such part in the package").at(part)
            })?
            .to_string();
        self.dirty.insert(canon.clone());
        self.docs
            .get_mut()
            .unwrap_or_else(|e| e.into_inner())
            .insert(canon, Arc::new(doc));
        Ok(())
    }

    /// Serialize edited trees into the package. Parts whose text did not
    /// change are left alone, so they stay byte-identical in the saved file.
    /// A part that started with a byte-order mark keeps it.
    pub fn flush(&mut self) -> Result<()> {
        for name in std::mem::take(&mut self.dirty) {
            let docs = self.docs.get_mut().unwrap_or_else(|e| e.into_inner());
            let Some(doc) = docs.get(&name) else { continue };
            if !self.pkg.has_part(&name) {
                continue;
            }
            let text = doc.serialize();
            let old = self.pkg.part(&name)?;
            let bom = old.starts_with("\u{feff}".as_bytes());
            let body = if bom { &old[3..] } else { &old[..] };
            if body != text.as_bytes() {
                let mut bytes = Vec::with_capacity(text.len() + 3);
                if bom {
                    bytes.extend_from_slice("\u{feff}".as_bytes());
                }
                bytes.extend_from_slice(text.as_bytes());
                self.pkg.set_part(&name, bytes)?;
            }
        }
        Ok(())
    }

    /// Forget the parsed tree of a part (after writing its bytes directly or
    /// removing it).
    pub fn invalidate(&mut self, part: &str) {
        let docs = self.docs.get_mut().unwrap_or_else(|e| e.into_inner());
        docs.retain(|k, _| !k.eq_ignore_ascii_case(part));
        self.dirty.retain(|k| !k.eq_ignore_ascii_case(part));
    }
}

/// Options are ready-to-run ops: drop those that the deck as it was before
/// op `index` refuses as an invalid op (each option is tried on a copy). An
/// option built for one problem of the op can still trip over another (a
/// bad value next to an ambiguous target), or be a no-op (a clamped position
/// that is where the slide already is); a model should never be handed
/// those. An option refused for another reason (it picks a layout, and the
/// placeholders on that layout are then ambiguous) is kept: it is a step
/// through a chain of choices, and its refusal offers the next one.
fn runnable_options(before: &PptxEngine, index: usize, r: &mut Refusal) {
    if r.options.iter().all(|o| o.ops.is_empty()) {
        return;
    }
    r.options.retain(|o| {
        let mut trial = before.clone();
        let mut scratch = Receipt::new("pptx", true, before.pkg.source_fingerprint().clone());
        for op in &o.ops {
            if let Err(e) =
                ops::apply_op(&mut trial, op, index, &mut scratch).and_then(|()| trial.flush())
            {
                return e.kind != RefusalKind::InvalidOp;
            }
        }
        true
    });
}

impl FormatEngine for PptxEngine {
    fn format(&self) -> &'static str {
        "pptx"
    }
    fn package(&self) -> &Package {
        &self.pkg
    }
    fn outline(&self, budget_tokens: usize) -> Result<Value> {
        outline::outline(self, budget_tokens)
    }
    fn read(&self, target: &str, offset: usize, limit: usize) -> Result<Value> {
        read::read(self, target, offset, limit)
    }
    fn find(&self, query: &str, options: &Value) -> Result<Value> {
        find::find(self, query, options)
    }
    fn explain(&self, target: &str) -> Result<Value> {
        read::explain(self, target)
    }
    fn apply(&mut self, ops: &[Value], receipt: &mut Receipt) -> Result<()> {
        // what was already wrong is not blamed on the edit
        if self.baseline.get().is_none() {
            let base = verify::Baseline::of(self);
            self.baseline.get_or_init(|| base);
        }
        for (i, op) in ops.iter().enumerate() {
            // the deck before this op (cheap: parts and trees are shared),
            // to try the fixes a refusal offers
            let before = self.clone();
            let done = ops::apply_op(self, op, i, receipt).and_then(|()| self.flush());
            done.map_err(|mut r| {
                runnable_options(&before, i, &mut r);
                let w = match op.get("id").and_then(|v| v.as_str()) {
                    Some(id) => format!("ops[{i}] (id {id})"),
                    None => format!("ops[{i}]"),
                };
                r.location = Some(match r.location.take() {
                    Some(l) => format!("{w}: {l}"),
                    None => w,
                });
                r
            })?;
        }
        Ok(())
    }
    fn verify(&self) -> Result<Vec<Check>> {
        verify::verify(self)
    }
    fn op_schema(&self) -> Value {
        ops::op_schema()
    }
    fn box_clone(&self) -> Box<dyn FormatEngine> {
        Box::new(self.clone())
    }
}
