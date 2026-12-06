//! Composition across decks: `import_slide` brings one slide of another
//! deck into this one, `append_deck` brings all of them. The source file is
//! read, never written.
//!
//! What comes along with a slide: its notes page (on this deck's notes
//! master, or a copy of the source's when this deck has none), its pictures
//! (an identical picture already in this deck is shared), charts with their
//! own copy of the embedded workbook, SmartArt, OLE objects, media, tags,
//! hyperlinks to web pages, and the definitions of table styles this deck
//! lacks. Links to other slides of the source deck point at their imported
//! copies when `append_deck` brings those too, and are removed (with a
//! warning) otherwise; comments are not brought (their authors live in the
//! source's presentation).
//!
//! The appearance mode is required, because PowerPoint users choose it
//! every time they paste a slide from another deck:
//!
//! | `appearance`         | layout, master, theme | formatting |
//! |----------------------|-----------------------|------------|
//! | `source_template`    | the source's, copied once per template (PowerPoint's "Keep Source Formatting") | as in the source |
//! | `destination_layout` | a layout of this deck (`layout`, else the one named like the source's) ("Use Destination Theme") | direct formatting kept; inherited formatting follows this deck |
//! | `keep_look`          | a layout of this deck (`layout`, else its Blank layout) | everything the slide showed is written on the slide, so it keeps its look under a later theme change |
//!
//! Submodules: `templates` (source_template), `rebind` (placeholders onto a
//! destination layout), `bake` (keep_look), `xml` (tree helpers).

mod bake;
mod rebind;
mod templates;
mod xml;

use super::{OpCtx, OpSpec};
use crate::copy::{copy_graph, Copied, CopyOptions, Edge, Policy};
use crate::names::{rel, A, NS_NONE, P, P14, R};
use crate::pres::{section_list, LayoutRef, Pres, SlideRef};
use crate::{invalid, not_found, refuse, unsupported, PptxEngine};
use lumeo_core::{Fingerprint, FixOption, Package, RefusalKind, Result};
use serde_json::{json, Map, Value};
use std::collections::{BTreeMap, BTreeSet};

pub(super) const OPS: &[OpSpec] = &[
    OpSpec {
        name: "import_slide",
        required: &["source", "slide", "appearance"],
        optional: &["layout", "placeholders", "after"],
        run: import_slide,
        example: r#"{"op":"import_slide","source":"orchard-review.pptx","slide":"Spring yields","appearance":"destination_layout","layout":"Title and Content"}"#,
        note: "Copies one slide of another deck (\"source\": its path; \"slide\": s3, 3 or its title there) to the end of this deck, or after this deck's slide \"after\". \"appearance\" is required: \"source_template\" keeps the source's layout, master and theme (one copy per source template, shared by later imports); \"destination_layout\" puts it on this deck's \"layout\" (default: the layout named like the source's), placeholders moving to the layout's (\"placeholders\": {source shape: layout placeholder id or name, or \"none\"} when that is ambiguous); \"keep_look\" writes every inherited font, size, color, position and the background onto the slide over this deck's \"layout\" (default Blank), so it keeps its look when this deck's theme changes. Notes, pictures, charts (with their own workbook) and links come along; the new slide joins the section of the slide before it.",
    },
    OpSpec {
        name: "append_deck",
        required: &["source", "appearance"],
        optional: &["layout", "after"],
        run: append_deck,
        example: r#"{"op":"append_deck","source":"field-notes.pptx","appearance":"source_template"}"#,
        note: "Copies every slide of another deck, in its order, to the end of this deck (or after slide \"after\"), as import_slide does for one; \"appearance\" and \"layout\" as there. With \"source_template\", slides that share a source layout or master share one copy of it. Links between the copied slides keep working. The source's sections and custom shows are not copied.",
    },
];

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Mode {
    SourceTemplate,
    DestinationLayout,
    KeepLook,
}

impl Mode {
    fn name(self) -> &'static str {
        match self {
            Mode::SourceTemplate => "source_template",
            Mode::DestinationLayout => "destination_layout",
            Mode::KeepLook => "keep_look",
        }
    }
}

fn without(op: &Value, field: &str) -> Value {
    let mut o = op.clone();
    if let Some(m) = o.as_object_mut() {
        m.remove(field);
    }
    o
}

fn mode_of(op: &Value) -> Result<Mode> {
    let modes = [
        Mode::SourceTemplate,
        Mode::DestinationLayout,
        Mode::KeepLook,
    ];
    let given = op["appearance"].as_str().unwrap_or("");
    let Some(mode) = modes.iter().copied().find(|m| m.name() == given.trim()) else {
        let mut r = invalid(format!(
            "\"appearance\" is one of \"source_template\" (keep the source's layout, master and theme), \"destination_layout\" (use a layout of this deck; inherited formatting follows this deck) or \"keep_look\" (use a layout of this deck but write the slide's look onto it), got {}",
            op["appearance"]
        ))
        .at("appearance");
        for m in modes {
            let mut o = op.clone();
            o["appearance"] = json!(m.name());
            if m == Mode::SourceTemplate {
                o = without(&o, "layout");
            }
            if m != Mode::DestinationLayout {
                o = without(&o, "placeholders");
            }
            r = r.with_option(FixOption::ops(format!("Use {}", m.name()), vec![o]));
        }
        return Err(r);
    };
    if mode == Mode::SourceTemplate && op.get("layout").is_some() {
        return Err(invalid(
            "\"layout\" picks a layout of this deck, so it goes with \"destination_layout\" or \"keep_look\"; \"source_template\" brings the source's own layout",
        )
        .at("layout")
        .with_option(FixOption::ops("Keep the source's layout", vec![without(op, "layout")]))
        .with_option(FixOption::ops("Use that layout of this deck", vec![{
            let mut o = op.clone();
            o["appearance"] = json!("destination_layout");
            o
        }])));
    }
    if mode != Mode::DestinationLayout && op.get("placeholders").is_some() {
        return Err(invalid(
            "\"placeholders\" says which layout placeholder each source placeholder moves to, so it goes with \"destination_layout\"",
        )
        .at("placeholders")
        .with_option(FixOption::ops("Without \"placeholders\"", vec![without(op, "placeholders")])));
    }
    if let Some(l) = op.get("layout") {
        if !(l.is_string() || l.is_object()) {
            return Err(invalid(format!(
                "\"layout\" is a layout name of this deck (\"Title and Content\", \"master:2/layout:NAME\"), its part name, or {{\"slide\": S}} for the layout slide S of this deck uses; got {l}"
            ))
            .at("layout"));
        }
    }
    Ok(mode)
}

/// Open the deck an op names in `source`.
fn open_source(engine: &PptxEngine, op: &Value) -> Result<(PptxEngine, String)> {
    let path = op["source"]
        .as_str()
        .map(str::trim)
        .filter(|p| !p.is_empty())
        .ok_or_else(|| {
            invalid(format!(
                "\"source\" must be the path of a .pptx file, got {}",
                op["source"]
            ))
            .at("source")
        })?;
    let pkg = Package::open_path_with(path, engine.pkg.limits()).map_err(|mut r| {
        r.why = format!("the source deck {path} could not be opened: {}", r.why);
        r.at("source")
    })?;
    let src = PptxEngine::from_package(pkg).map_err(|mut r| {
        r.why = format!(
            "the source {path} cannot be read as a PowerPoint deck: {}",
            r.why
        );
        r.at("source")
    })?;
    if src.pkg.source_fingerprint() == engine.pkg.source_fingerprint() {
        return Err(invalid(format!(
            "the source {path} is this deck itself; importing copies slides from another deck (to copy a slide within this deck, clone it)"
        ))
        .at("source"));
    }
    Ok((src, path.to_string()))
}

/// Pictures of this deck by content, so an imported picture identical to
/// one already here is shared instead of copied again.
#[derive(Clone, Default)]
pub(super) struct Images {
    by_print: BTreeMap<String, Vec<(String, String)>>,
}

fn is_image_type(ct: &str) -> bool {
    ct.starts_with("image/")
}

impl Images {
    fn of(engine: &PptxEngine) -> Result<Images> {
        let mut out = Images::default();
        for name in engine.pkg.part_names() {
            let Some(ct) = engine.content_type(&name)? else {
                continue;
            };
            if is_image_type(&ct) {
                let fp = Fingerprint::of(&engine.pkg.part(&name)?).0;
                out.by_print.entry(fp).or_default().push((name, ct));
            }
        }
        Ok(out)
    }

    /// Share an identical picture this deck has, else copy it.
    pub(super) fn policy(&self, src: &PptxEngine, e: &Edge) -> Policy {
        let Ok(bytes) = src.pkg.part(e.target) else {
            return Policy::Copy;
        };
        let ct = src
            .content_type(e.target)
            .ok()
            .flatten()
            .unwrap_or_default();
        let fp = Fingerprint::of(&bytes).0;
        match self
            .by_print
            .get(&fp)
            .and_then(|v| v.iter().find(|(_, c)| *c == ct))
        {
            Some((part, _)) => Policy::Map(part.clone()),
            None => Policy::Copy,
        }
    }

    /// Note the pictures a copy added.
    pub(super) fn learn(&mut self, engine: &PptxEngine, copied: &Copied) -> Result<()> {
        for p in copied.added() {
            let Some(ct) = engine.content_type(p)? else {
                continue;
            };
            if is_image_type(&ct) {
                let fp = Fingerprint::of(&engine.pkg.part(p)?).0;
                self.by_print
                    .entry(fp)
                    .or_default()
                    .push((p.to_string(), ct));
            }
        }
        Ok(())
    }
}

/// The slides of this deck that use each layout part.
fn layout_users(engine: &PptxEngine, pres: &Pres) -> Result<BTreeMap<String, Vec<String>>> {
    let mut users: BTreeMap<String, Vec<String>> = BTreeMap::new();
    for s in &pres.slides {
        if let Some(l) = engine.layout_of(&s.part)? {
            users.entry(l).or_default().push(s.address());
        }
    }
    Ok(users)
}

/// A layout as an option value that names it alone: its name; when
/// another layout has the same name, `{"slide": S}` of a slide using it,
/// `master:N/layout:NAME` when the other is in another master, else its
/// part name.
fn layout_choice(all: &[LayoutRef], users: &BTreeMap<String, Vec<String>>, l: &LayoutRef) -> Value {
    let same: Vec<&LayoutRef> = all
        .iter()
        .filter(|o| o.name.trim().eq_ignore_ascii_case(l.name.trim()))
        .collect();
    if same.len() == 1 {
        return json!(l.name);
    }
    if let Some(s) = users.get(&l.part).and_then(|u| u.first()) {
        return json!({"slide": s});
    }
    if same
        .iter()
        .filter(|o| o.master_index == l.master_index)
        .count()
        == 1
    {
        return json!(format!("master:{}/layout:{}", l.master_index, l.name));
    }
    json!(l.part)
}

fn describe_layout(l: &LayoutRef, users: &BTreeMap<String, Vec<String>>) -> String {
    let used = users
        .get(&l.part)
        .map(|u| format!(", used by {}", u.join(", ")))
        .unwrap_or_default();
    format!(
        "'{}' ({}master {}, {}{used})",
        l.name,
        l.ty.as_deref()
            .map(|t| format!("{t}, "))
            .unwrap_or_default(),
        l.master_index,
        l.part
    )
}

fn layout_options(engine: &PptxEngine, pres: &Pres, op: &Value) -> Result<Vec<FixOption>> {
    let all = engine.layouts(pres)?;
    let users = layout_users(engine, pres)?;
    Ok(all
        .iter()
        .take(12)
        .map(|l| {
            let mut o = op.clone();
            o["layout"] = layout_choice(&all, &users, l);
            FixOption::ops(
                format!("Use layout {}", describe_layout(l, &users)),
                vec![o],
            )
        })
        .collect())
}

/// A layout of this deck: its name (`NAME`, `layout:NAME`,
/// `master:N/layout:NAME`), its part name, or `{"slide": S}` (the layout
/// slide S of this deck uses).
fn pick_layout(engine: &PptxEngine, pres: &Pres, spec: &Value, op: &Value) -> Result<LayoutRef> {
    let all = engine.layouts(pres)?;
    let users = layout_users(engine, pres)?;
    if let Some(m) = spec.as_object() {
        let Some(s) = m.get("slide").filter(|_| m.len() == 1) else {
            return Err(invalid(format!(
                "\"layout\" is a layout name, or {{\"slide\": S}} for the layout slide S of this deck uses, got {spec}"
            ))
            .at("layout"));
        };
        let slide = engine.resolve_slide(pres, s, op, "layout.slide")?;
        let part = engine.layout_of(&slide.part)?;
        return all
            .iter()
            .find(|l| Some(&l.part) == part.as_ref())
            .cloned()
            .ok_or_else(|| {
                not_found(format!(
                    "slide {} of this deck has no layout of a listed master to reuse",
                    slide.address()
                ))
                .at("layout.slide")
            });
    }
    let text = spec.as_str().unwrap_or("").trim();
    if let Some(l) = all
        .iter()
        .find(|l| l.part.eq_ignore_ascii_case(text.trim_start_matches('/')))
    {
        return Ok(l.clone());
    }
    let (master, name) = match text.split_once("/layout:") {
        Some((m, n)) => (
            m.trim()
                .strip_prefix("master:")
                .and_then(|v| v.trim().parse::<usize>().ok()),
            n.trim(),
        ),
        None => (None, text.strip_prefix("layout:").unwrap_or(text).trim()),
    };
    let fit: Vec<&LayoutRef> = all
        .iter()
        .filter(|l| master.is_none_or(|m| l.master_index == m))
        .filter(|l| l.name.trim().eq_ignore_ascii_case(name))
        .collect();
    match fit.as_slice() {
        [one] => Ok((*one).clone()),
        [] => {
            let mut r = not_found(format!(
                "this deck has no layout named '{name}'{}; its layouts: {}",
                master
                    .map(|m| format!(" in master {m}"))
                    .unwrap_or_default(),
                all.iter()
                    .map(|l| format!("'{}'", l.name))
                    .collect::<Vec<_>>()
                    .join(", ")
            ))
            .at("layout");
            for o in layout_options(engine, pres, op)? {
                r = r.with_option(o);
            }
            Err(r)
        }
        many => {
            let mut r = refuse(
                RefusalKind::AmbiguousTarget,
                format!(
                    "{} layouts of this deck are named '{name}': {}; name one by a slide that uses it ({{\"slide\": \"s4\"}}) or by its part",
                    many.len(),
                    many.iter()
                        .map(|l| describe_layout(l, &users))
                        .collect::<Vec<_>>()
                        .join("; ")
                ),
            )
            .at("layout");
            for l in many {
                let mut o = op.clone();
                o["layout"] = layout_choice(&all, &users, l);
                r = r.with_option(FixOption::ops(
                    format!("Use {}", describe_layout(l, &users)),
                    vec![o],
                ));
            }
            Err(r)
        }
    }
}

/// The destination layout of a slide imported in `mode`.
fn destination_layout(
    engine: &PptxEngine,
    src: &PptxEngine,
    src_layout: &str,
    mode: Mode,
    op: &Value,
) -> Result<LayoutRef> {
    let pres = engine.pres()?;
    if let Some(spec) = op.get("layout") {
        return pick_layout(engine, &pres, spec, op);
    }
    let all = engine.layouts(&pres)?;
    if mode == Mode::KeepLook {
        if let Some(l) = all.iter().find(|l| l.ty.as_deref() == Some("blank")) {
            return Ok(l.clone());
        }
        let mut r = not_found(
            "this deck has no Blank layout for the slide to keep its look on; name one of its layouts in \"layout\"",
        )
        .at("layout");
        for o in layout_options(engine, &pres, op)? {
            r = r.with_option(o);
        }
        return Err(r);
    }
    let name = src.layout_name(src_layout)?;
    let same: Vec<&LayoutRef> = all
        .iter()
        .filter(|l| l.name.trim().eq_ignore_ascii_case(name.trim()))
        .collect();
    match same.as_slice() {
        [one] => Ok((*one).clone()),
        [] => {
            let mut r = not_found(format!(
                "this deck has no layout named '{name}' (the source slide's layout); name one of its layouts in \"layout\""
            ))
            .at("layout");
            for o in layout_options(engine, &pres, op)? {
                r = r.with_option(o);
            }
            Err(r)
        }
        _ => pick_layout(engine, &pres, &json!(name), op),
    }
}

/// This deck's notes master, or a copy of the source's (registered) when
/// this deck has none.
fn notes_master_for(
    engine: &mut PptxEngine,
    src: &PptxEngine,
    src_nm: &str,
    images: &mut Images,
    ctx: &mut OpCtx,
) -> Result<String> {
    if let Some(n) = engine.pres()?.notes_master {
        return Ok(n);
    }
    let main = engine.main_part().to_string();
    if let Some(existing) = engine.related(&main, "notesMaster")?.into_iter().next() {
        // a notes master the presentation relates to but does not list
        let rid = engine.rel_to(&main, rel::NOTES_MASTER, &existing)?;
        register_notes_master(engine, &rid)?;
        ctx.side_effect(
            existing.clone(),
            "notes_master_listed",
            None,
            Some(json!({"why": "the deck's notes master was not in its notes master list; the imported speaker notes use it"})),
        );
        return Ok(existing);
    }
    let index = images.clone();
    let policy = |e: &Edge| match e.short_type() {
        "image" => index.policy(src, e),
        _ => Policy::Copy,
    };
    let copied = copy_graph(
        engine,
        &src.pkg,
        src_nm,
        &CopyOptions {
            policy: &policy,
            dedup_binaries: false,
        },
    )?;
    images.learn(engine, &copied)?;
    let rid = engine.add_rel(&main, rel::NOTES_MASTER, &copied.root, false)?;
    register_notes_master(engine, &rid)?;
    ctx.side_effect(
        copied.root.clone(),
        "notes_master_added",
        None,
        Some(json!({"from": src_nm, "why": "this deck had no notes master for the imported speaker notes"})),
    );
    Ok(copied.root)
}

/// List a notes master (by its presentation relationship id) in
/// `p:notesMasterIdLst`.
fn register_notes_master(engine: &mut PptxEngine, rid: &str) -> Result<()> {
    let main = engine.main_part().to_string();
    let doc = engine.doc_mut(&main)?;
    let root = doc.root();
    let lst = xml::ensure_child(
        doc,
        root,
        xml::PRESENTATION_ORDER,
        P,
        "notesMasterIdLst",
        "p",
    );
    let n = doc.new_element(lst, P, "notesMasterId", "p");
    doc.append(lst, n);
    crate::pkg::set_rel_attr(doc, n, "id", rid);
    Ok(())
}

/// Register a slide part in the show after the slide with id `after` (or
/// at the end), and in that slide's section. Returns (slide id, rId).
fn insert_slide(engine: &mut PptxEngine, part: &str, after: Option<u32>) -> Result<(u32, String)> {
    let pres = engine.pres()?;
    let prev = after.or_else(|| pres.slides.last().map(|s| s.id));
    let main = engine.main_part().to_string();
    let rid = engine.add_rel(&main, rel::SLIDE, part, false)?;
    let doc = engine.doc_mut(&main)?;
    let root = doc.root();
    let id = crate::alloc::next_slide_id(doc).ok_or_else(|| {
        unsupported("the deck has used up every slide id PowerPoint allows").at("after")
    })?;
    let lst = xml::ensure_child(doc, root, xml::PRESENTATION_ORDER, P, "sldIdLst", "p");
    let n = doc.new_element(lst, P, "sldId", "p");
    let anchor = after.and_then(|a| {
        doc.elements(lst)
            .find(|&s| doc.attr(s, NS_NONE, "id").and_then(|v| v.parse().ok()) == Some(a))
    });
    match anchor {
        Some(a) => doc.insert_after(a, n),
        None => doc.append(lst, n),
    }
    doc.set_attr(n, NS_NONE, "id", "", &id.to_string());
    crate::pkg::set_rel_attr(doc, n, "id", &rid);
    if let Some(sections) = section_list(doc) {
        let mut placed = false;
        let secs: Vec<_> = doc
            .elements(sections)
            .filter(|&s| doc.is(s, P14, "section"))
            .collect();
        if let Some(prev) = prev {
            for s in &secs {
                let Some(ids) = doc.child(*s, P14, "sldIdLst") else {
                    continue;
                };
                let hit = doc.elements(ids).find(|&i| {
                    doc.attr(i, NS_NONE, "id").and_then(|v| v.parse().ok()) == Some(prev)
                });
                if let Some(h) = hit {
                    let e = doc.new_element(ids, P14, "sldId", "p14");
                    doc.insert_after(h, e);
                    doc.set_attr(e, NS_NONE, "id", "", &id.to_string());
                    placed = true;
                    break;
                }
            }
        }
        if !placed {
            if let Some(first) = secs.first().copied() {
                let ids = match doc.child(first, P14, "sldIdLst") {
                    Some(l) => l,
                    None => {
                        let l = doc.new_element(first, P14, "sldIdLst", "p14");
                        doc.insert(first, 0, l);
                        l
                    }
                };
                let e = doc.new_element(ids, P14, "sldId", "p14");
                doc.insert(ids, 0, e);
                doc.set_attr(e, NS_NONE, "id", "", &id.to_string());
            }
        }
    }
    Ok((id, rid))
}

/// Remove the hyperlink elements of `part` that use relationship `rid`
/// (a link to a slide that was not imported). Returns how many.
fn unlink(engine: &mut PptxEngine, part: &str, rid: &str) -> Result<usize> {
    let doc = engine.doc_mut(part)?;
    let hits: Vec<_> = doc
        .descendants(doc.root())
        .into_iter()
        .filter(|&n| {
            doc.ns(n) == A
                && matches!(doc.local(n), "hlinkClick" | "hlinkHover" | "hlinkMouseOver")
                && doc.attr(n, R, "id").as_deref() == Some(rid)
        })
        .collect();
    for h in &hits {
        doc.detach(*h);
    }
    Ok(hits.len())
}

/// Copy the table style definitions an imported slide uses and this deck's
/// `tableStyles.xml` lacks.
fn bring_table_styles(
    engine: &mut PptxEngine,
    src: &PptxEngine,
    part: &str,
    ctx: &mut OpCtx,
) -> Result<()> {
    let doc = engine.doc(part)?;
    let used: BTreeSet<String> = doc
        .descendants(doc.root())
        .into_iter()
        .filter(|&n| doc.is(n, A, "tableStyleId"))
        .map(|n| doc.own_text(n).trim().to_string())
        .filter(|s| !s.is_empty())
        .collect();
    drop(doc);
    if used.is_empty() {
        return Ok(());
    }
    let main = engine.main_part().to_string();
    let Some(dst) = engine.related(&main, "tableStyles")?.into_iter().next() else {
        return Ok(());
    };
    let Some(from) = src
        .related(src.main_part(), "tableStyles")?
        .into_iter()
        .next()
    else {
        return Ok(());
    };
    let have: BTreeSet<String> = {
        let d = engine.doc(&dst)?;
        d.elements(d.root())
            .filter_map(|s| d.attr(s, NS_NONE, "styleId"))
            .collect()
    };
    let sdoc = src.doc(&from)?;
    for id in used.difference(&have) {
        let Some(def) = sdoc
            .elements(sdoc.root())
            .find(|&s| sdoc.attr(s, NS_NONE, "styleId").as_deref() == Some(id.as_str()))
        else {
            continue;
        };
        let name = sdoc.attr(def, NS_NONE, "styleName").unwrap_or_default();
        let d = engine.doc_mut(&dst)?;
        let root = d.root();
        xml::graft(d, root, None, &sdoc, def);
        ctx.side_effect(
            dst.clone(),
            "table_style_added",
            None,
            Some(json!({"style": name, "id": id})),
        );
    }
    Ok(())
}

/// One imported slide.
struct Imported {
    part: String,
    id: u32,
    /// Links to other source slides that were left out: (new part, rId,
    /// source slide part).
    links: Vec<(String, String, String)>,
}

#[allow(clippy::too_many_arguments)]
fn import_one(
    engine: &mut PptxEngine,
    src: &PptxEngine,
    path: &str,
    sslide: &SlideRef,
    mode: Mode,
    after: Option<u32>,
    op: &Value,
    images: &mut Images,
    ctx: &mut OpCtx,
) -> Result<Imported> {
    let src_layout = src.layout_of(&sslide.part)?.ok_or_else(|| {
        unsupported(format!(
            "slide {} of {path} has no layout, which PowerPoint requires; it cannot be imported",
            sslide.index
        ))
        .at("slide")
    })?;
    let (layout, layout_name) = match mode {
        Mode::SourceTemplate => {
            let l = templates::layout_for(engine, src, &src_layout, images, ctx)?;
            let n = engine.layout_name(&l)?;
            (l, n)
        }
        _ => {
            let l = destination_layout(engine, src, &src_layout, mode, op)?;
            (l.part, l.name)
        }
    };
    let notes_master = match src.notes_of(&sslide.part)? {
        Some(n) => match src.related(&n, "notesMaster")?.into_iter().next() {
            Some(m) => Some(notes_master_for(engine, src, &m, images, ctx)?),
            None => None,
        },
        None => None,
    };
    let index = images.clone();
    let root = sslide.part.clone();
    let to_layout = layout.clone();
    let policy = |e: &Edge| match e.short_type() {
        "slideLayout" => Policy::Map(to_layout.clone()),
        "notesMaster" => match &notes_master {
            Some(n) => Policy::Map(n.clone()),
            None => Policy::Drop,
        },
        "slide" if e.target.eq_ignore_ascii_case(&root) => Policy::Copy,
        "slide" | "comments" | "commentAuthors" => Policy::Drop,
        "image" => index.policy(src, e),
        _ => Policy::Copy,
    };
    let copied = copy_graph(
        engine,
        &src.pkg,
        &sslide.part,
        &CopyOptions {
            policy: &policy,
            dedup_binaries: false,
        },
    )?;
    images.learn(engine, &copied)?;
    let reverse: BTreeMap<&String, &String> = copied.parts.iter().map(|(s, d)| (d, s)).collect();
    let mut links = vec![];
    for (new_part, rid) in &copied.dropped {
        let Some(src_part) = reverse.get(new_part) else {
            continue;
        };
        let Some(r) = src.rel(src_part, rid)? else {
            continue;
        };
        match r.short_type() {
            "slide" => {
                if let Some(t) = r.target_part.as_deref().and_then(|t| src.pkg.resolve(t)) {
                    links.push((new_part.clone(), rid.clone(), t.to_string()));
                }
            }
            "comments" => ctx.warn(format!(
                "the comments on slide {} of {path} were not brought along (their authors belong to the source deck)",
                sslide.index
            )),
            _ => {}
        }
    }
    let (id, _rid) = insert_slide(engine, &copied.root, after)?;
    let label = engine
        .pres()?
        .slide_by_id(id)
        .map(|s| s.address())
        .unwrap_or_else(|| copied.root.clone());
    match mode {
        Mode::SourceTemplate => {}
        Mode::DestinationLayout => rebind::rebind(
            engine,
            src,
            &sslide.part,
            &copied.root,
            &layout,
            op,
            &label,
            ctx,
        )?,
        Mode::KeepLook => bake::bake(engine, src, &sslide.part, &copied, &layout, &label, ctx)?,
    }
    bring_table_styles(engine, src, &copied.root, ctx)?;
    let title = src.slide_title(&sslide.part)?.map(|t| t.text);
    let shared: Vec<&String> = copied.deduped.iter().map(|d| &d.1).collect();
    let mut after_v = json!({
        "from": format!("{path} s{}", sslide.index),
        "appearance": mode.name(),
        "layout": layout_name,
        "slide_id": id,
        "part": copied.root,
    });
    if let Some(t) = title {
        after_v["title"] = json!(t);
    }
    if src.slide_hidden(&sslide.part)? {
        after_v["hidden"] = json!(true);
    }
    let added: Vec<&String> = copied
        .added()
        .into_iter()
        .filter(|p| **p != copied.root)
        .collect();
    if !added.is_empty() {
        after_v["parts_added"] = json!(added);
    }
    let pictures_shared: Vec<&String> = copied
        .linked
        .iter()
        .filter(|(s, _)| {
            src.content_type(s)
                .ok()
                .flatten()
                .is_some_and(|c| is_image_type(&c))
        })
        .map(|(_, d)| d)
        .chain(shared)
        .collect();
    if !pictures_shared.is_empty() {
        after_v["pictures_shared"] = json!(pictures_shared);
    }
    ctx.requested(label, "slide_imported", None, Some(after_v));
    Ok(Imported {
        part: copied.root,
        id,
        links,
    })
}

/// The slide of this deck an op's `after` names (its id).
fn after_of(engine: &PptxEngine, op: &Value) -> Result<Option<u32>> {
    match op.get("after") {
        None | Some(Value::Null) => Ok(None),
        Some(v) => {
            let pres = engine.pres()?;
            Ok(Some(engine.resolve_slide(&pres, v, op, "after")?.id))
        }
    }
}

fn size_warning(engine: &PptxEngine, src: &PptxEngine, path: &str, ctx: &mut OpCtx) -> Result<()> {
    let (a, b) = (engine.pres()?.slide_size, src.pres()?.slide_size);
    if let (Some(a), Some(b)) = (a, b) {
        if a != b {
            ctx.warn(format!(
                "{path} has {:.2} x {:.2} in slides and this deck {:.2} x {:.2} in; the imported shapes keep their positions and sizes (PowerPoint would offer to scale them)",
                crate::units::inches(b.0),
                crate::units::inches(b.1),
                crate::units::inches(a.0),
                crate::units::inches(a.1)
            ));
        }
    }
    Ok(())
}

/// Record the slides of this deck whose position changed.
fn record_shifts(engine: &PptxEngine, before: &Pres, ctx: &mut OpCtx) -> Result<()> {
    let now = engine.pres()?;
    for s in &before.slides {
        if let Some(n) = now.slide_by_id(s.id) {
            if n.index != s.index {
                ctx.shifted(
                    s.address(),
                    "slide_position",
                    Some(json!(s.address())),
                    Some(json!(n.address())),
                );
            }
        }
    }
    Ok(())
}

/// The source slide an op's `slide` names, refused with the source's
/// slides as options.
fn source_slide(src: &PptxEngine, path: &str, op: &Value) -> Result<SlideRef> {
    let pres = src.pres()?;
    src.resolve_slide(&pres, &op["slide"], op, "slide")
        .map_err(|mut r| {
            r.why = format!("in the source deck {path}: {}", r.why);
            r.options.retain(|o| !o.ops.is_empty());
            if r.options.is_empty() {
                for s in pres.slides.iter().take(10) {
                    let t = src
                        .slide_title(&s.part)
                        .ok()
                        .flatten()
                        .map(|t| format!(" '{}'", crate::address::clip(&t.text, 50)))
                        .unwrap_or_default();
                    let mut o = op.clone();
                    o["slide"] = json!(s.address());
                    r = r.clone().with_option(FixOption::ops(
                        format!("Import {}{t}", s.address()),
                        vec![o],
                    ));
                }
            }
            r
        })
}

fn import_slide(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let mode = mode_of(op)?;
    if let Some(p) = op.get("placeholders") {
        if !p.is_object() {
            return Err(invalid(format!(
                "\"placeholders\" maps source placeholders to layout placeholders, like {{\"Body text\": \"Content Placeholder 2\"}} or {{\"3\": 4}} (\"none\" makes it an ordinary shape), got {p}"
            ))
            .at("placeholders"));
        }
    }
    let (src, path) = open_source(engine, op)?;
    let sslide = source_slide(&src, &path, op)?;
    let after = after_of(engine, op)?;
    let before = engine.pres()?;
    size_warning(engine, &src, &path, ctx)?;
    let mut images = Images::of(engine)?;
    let imp = import_one(
        engine,
        &src,
        &path,
        &sslide,
        mode,
        after,
        op,
        &mut images,
        ctx,
    )?;
    for (part, rid, _) in &imp.links {
        if unlink(engine, part, rid)? > 0 {
            ctx.warn(format!(
                "a link on the imported slide pointed at another slide of {path}, which was not imported; the link was removed (the text stays)"
            ));
        }
    }
    record_shifts(engine, &before, ctx)
}

fn append_deck(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let mode = mode_of(op)?;
    let (src, path) = open_source(engine, op)?;
    let spres = src.pres()?;
    if spres.slides.is_empty() {
        return Err(invalid(format!("{path} has no slides to append")).at("source"));
    }
    let mut after = after_of(engine, op)?;
    let before = engine.pres()?;
    let after_index = after.and_then(|a| before.slide_by_id(a)).map(|s| s.index);
    size_warning(engine, &src, &path, ctx)?;
    let mut images = Images::of(engine)?;
    let mut map: BTreeMap<String, String> = BTreeMap::new();
    let mut links = vec![];
    for s in &spres.slides {
        let imp = import_one(engine, &src, &path, s, mode, after, op, &mut images, ctx)
            .map_err(|r| per_slide_refusal(r, op, &spres, s, after_index))?;
        after = Some(imp.id);
        map.insert(s.part.to_ascii_lowercase(), imp.part.clone());
        links.extend(imp.links);
    }
    // per part: links to slides not brought go first, then every other link
    // gets its new relationship and the ids are rewritten in one pass (a new
    // id may be one another link of the part still uses until it is renumbered)
    let mut by_part: BTreeMap<String, Vec<(String, String)>> = BTreeMap::new();
    for (part, rid, target) in links {
        by_part.entry(part).or_default().push((rid, target));
    }
    // receipt labels of the slides and notes pages (part name, lowercase)
    let mut labels: BTreeMap<String, String> = BTreeMap::new();
    for s in &engine.pres()?.slides {
        labels.insert(s.part.to_ascii_lowercase(), s.address());
        if let Some(n) = engine.notes_of(&s.part)? {
            labels.insert(n.to_ascii_lowercase(), format!("{}/notes", s.address()));
        }
    }
    let address = |part: &str| -> String {
        labels
            .get(&part.to_ascii_lowercase())
            .cloned()
            .unwrap_or_else(|| part.to_string())
    };
    let mut retargeted = vec![];
    for (part, links) in by_part {
        let mut remap = BTreeMap::new();
        for (rid, target) in &links {
            if !map.contains_key(&target.to_ascii_lowercase()) && unlink(engine, &part, rid)? > 0 {
                ctx.warn(format!(
                    "a link on {} pointed at a slide of {path} that is not in its show, so it was not appended; the link was removed (the text stays)",
                    address(&part)
                ));
            }
        }
        for (rid, target) in links {
            if let Some(to) = map.get(&target.to_ascii_lowercase()) {
                let new_rid = engine.add_rel(&part, rel::SLIDE, to, false)?;
                remap.insert(rid, new_rid);
                let from = spres
                    .slide_by_part(&target)
                    .map(|s| format!("{path} {}", s.address()))
                    .unwrap_or_else(|| target.clone());
                retargeted.push((address(&part), from, address(to)));
            }
        }
        if !remap.is_empty() {
            let doc = engine.doc_mut(&part)?;
            let root = doc.root();
            crate::pkg::remap_rids(doc, root, &remap);
        }
    }
    for (at, from, to) in retargeted {
        ctx.repaired(at, "link_target", Some(json!(from)), Some(json!(to)));
    }
    if !spres.sections.is_empty() || !spres.custom_shows.is_empty() {
        ctx.warn(format!(
            "{path} has sections or custom shows; the appended slides joined this deck's section of the slide before them, and the source's sections and custom shows were not copied"
        ));
    }
    record_shifts(engine, &before, ctx)
}

/// A refusal about one slide of an `append_deck`: its options become the
/// whole deck as `import_slide` ops, the troubled slide carrying the fix.
fn per_slide_refusal(
    mut r: lumeo_core::Refusal,
    op: &Value,
    spres: &Pres,
    slide: &SlideRef,
    after_index: Option<usize>,
) -> lumeo_core::Refusal {
    r.why = format!("slide {} of the source: {}", slide.address(), r.why);
    let fixes: Vec<FixOption> = std::mem::take(&mut r.options);
    for f in fixes {
        let Some(fixed) = f.ops.first() else {
            continue;
        };
        let ops: Vec<Value> = spres
            .slides
            .iter()
            .map(|s| {
                let mut o = Map::new();
                o.insert("op".into(), json!("import_slide"));
                for k in ["source", "appearance", "layout"] {
                    if let Some(v) = op.get(k) {
                        o.insert(k.into(), v.clone());
                    }
                }
                o.insert("slide".into(), json!(s.address()));
                if s.id == slide.id {
                    for k in ["layout", "placeholders", "appearance"] {
                        if let Some(v) = fixed.get(k) {
                            o.insert(k.into(), v.clone());
                        }
                    }
                }
                Value::Object(o)
            })
            .collect();
        let mut ops = ops;
        if let Some(k) = after_index {
            for (i, o) in ops.iter_mut().enumerate() {
                o["after"] = json!(format!("s{}", k + i));
            }
        }
        r = r.with_option(FixOption::ops(f.label, ops));
    }
    r
}
