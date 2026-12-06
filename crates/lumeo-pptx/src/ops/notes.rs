//! `set_notes`: a slide's speaker notes.
//!
//! A slide with a notes page gets its notes body rewritten (like
//! `set_text`). A slide without one gets a new notes page, made the way
//! PowerPoint makes one: placeholders for the slide image, the notes body
//! and the slide number, copied from the notes master's placeholders (their
//! geometry and styles stay inherited), the `notesSlide` relationship from
//! the slide, `slide` and `notesMaster` relationships from the page, and its
//! content type. A deck without a notes master gets one first (with a copy
//! of the first slide master's theme). No other slide is touched; reading
//! notes never creates them.

use super::text::{new_paragraphs, write_body};
use super::{OpCtx, OpSpec};
use crate::address::{notes_body, BodyTarget, Place};
use crate::alloc::free_partname;
use crate::copy::{copy_graph, CopyOptions, Policy};
use crate::names::{ct, rel, uri, NS_NONE, P};
use crate::pres::SlideRef;
use crate::shapes;
use crate::{invalid, unsupported, PptxEngine};
use lumeo_core::{Fingerprint, Result};
use serde_json::{json, Value};

pub(super) const OPS: &[OpSpec] = &[OpSpec {
    name: "set_notes",
    required: &["slide"],
    optional: &["text", "paragraphs"],
    run: set_notes,
    example: r#"{"op":"set_notes","slide":"Harbor expansion","text":"Mention the dredging permit first."}"#,
    note: "Writes the speaker notes of one slide (\"slide\": \"s3\", 3, or the slide's title). \"text\" (each \\n starts a paragraph) or \"paragraphs\" as in set_text; existing notes keep their paragraph and run formatting where the text stays the same, as in set_text. A slide without notes gets a notes page built from the notes master (and the deck a notes master if it has none); no other slide changes. To change a few words of existing notes, replace_text with {\"text\", \"slide\", \"shape\": \"notes\"} is narrower.",
}];

fn set_notes(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let paras = new_paragraphs(op)?;
    let pres = engine.pres()?;
    let slide = match &op["slide"] {
        Value::Object(m) => match m.get("slide") {
            Some(v) if m.len() == 1 => engine.resolve_slide(&pres, v, op, "slide.slide")?,
            _ => {
                return Err(
                    invalid("\"slide\" is a position (3 or \"s3\") or the slide's title")
                        .at("slide"),
                )
            }
        },
        v => engine.resolve_slide(&pres, v, op, "slide")?,
    };
    let target = match engine.notes_target(&slide)? {
        Some(t) => t,
        None => {
            let t = create_notes_page(engine, &slide, ctx)?;
            ctx.side_effect(
                format!("{}/notes", slide.address()),
                "notes_page",
                None,
                Some(json!(t.place.part)),
            );
            t
        }
    };
    if target.body.is_none() {
        return Err(unsupported(format!(
            "the notes page of {} ({}) has no notes body placeholder to write into",
            slide.address(),
            target.place.part
        ))
        .at("slide"));
    }
    write_body(engine, &target, &paras, ctx)
}

/// A GUID-shaped id derived from a part name (no clock, no randomness: the
/// same edit gives the same file).
pub(super) fn stable_guid(seed: &str) -> String {
    let h = Fingerprint::of(seed.as_bytes()).0;
    let h: String = h.chars().filter(|c| c.is_ascii_hexdigit()).collect();
    let h = h.to_ascii_uppercase();
    format!(
        "{{{}-{}-4{}-8{}-{}}}",
        &h[0..8],
        &h[8..12],
        &h[13..16],
        &h[17..20],
        &h[20..32]
    )
}

const NOTES_MASTER: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="{IMG_X}" y="{IMG_Y}"/><a:ext cx="{IMG_CX}" cy="{IMG_CY}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="{BODY_X}" y="{BODY_Y}"/><a:ext cx="{BODY_CX}" cy="{BODY_CY}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle/><a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master text styles</a:t></a:r></a:p></p:txBody></p:sp><p:sp><p:nvSpPr><p:cNvPr id="4" name="Slide Number Placeholder 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="5"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="{NUM_X}" y="{NUM_Y}"/><a:ext cx="{NUM_CX}" cy="{NUM_CY}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="b"/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle><a:p><a:fld id="{FLD}" type="slidenum"><a:rPr lang="en-US"/><a:t>&lt;#&gt;</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:notesStyle><a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:notesStyle></p:notesMaster>"#;

/// Make a notes master (with a copy of the first slide master's theme) and
/// register it in the presentation. Returns its part name.
fn create_notes_master(engine: &mut PptxEngine, ctx: &mut OpCtx) -> Result<String> {
    let pres = engine.pres()?;
    let theme_src = match pres.masters.first() {
        Some(m) => engine.theme_of(&m.part)?,
        None => None,
    };
    let Some(theme_src) = theme_src else {
        return Err(unsupported(
            "the deck has no notes master and no slide master theme to build one from, so speaker notes cannot be added",
        ));
    };
    let (w, h) = pres.notes_size.unwrap_or((6_858_000, 9_144_000));
    let fill = |s: &str, k: &str, v: i64| s.replace(&format!("{{{k}}}"), &v.to_string());
    let mut xml = NOTES_MASTER.to_string();
    for (k, v) in [
        ("IMG_X", w / 8),
        ("IMG_Y", h / 12),
        ("IMG_CX", w * 3 / 4),
        ("IMG_CY", h * 3 / 8),
        ("BODY_X", w / 10),
        ("BODY_Y", h / 2),
        ("BODY_CX", w * 4 / 5),
        ("BODY_CY", h * 2 / 5),
        ("NUM_X", w / 2),
        ("NUM_Y", h * 19 / 20),
        ("NUM_CX", w * 2 / 5),
        ("NUM_CY", h / 20),
    ] {
        xml = fill(&xml, k, v);
    }
    xml = xml.replace("{FLD}", &stable_guid("notesMaster"));
    let part = free_partname(&engine.pkg, "ppt/notesMasters", "notesMaster", "xml");
    engine.add_part(&part, xml.into_bytes(), ct::NOTES_MASTER)?;
    let src = engine.snapshot()?;
    let policy = |_: &crate::copy::Edge| Policy::Copy;
    let theme = copy_graph(
        engine,
        &src,
        &theme_src,
        &CopyOptions {
            policy: &policy,
            dedup_binaries: true,
        },
    )?;
    // the copy keeps the theme's folder; a notes master's theme is a theme
    engine.add_rel(&part, rel::THEME, &theme.root, false)?;
    let main = engine.main_part().to_string();
    let rid = engine.add_rel(&main, rel::NOTES_MASTER, &part, false)?;
    let doc = engine.doc_mut(&main)?;
    let root = doc.root();
    let lst = doc.new_element(root, P, "notesMasterIdLst", "p");
    let id = doc.new_element(root, P, "notesMasterId", "p");
    let r_prefix = doc.prefix_for(root, crate::names::R);
    match &r_prefix {
        Some(p) if !p.is_empty() => doc.set_attr_q(id, &format!("{p}:id"), crate::names::R, &rid),
        _ => {
            doc.set_attr_q(id, "xmlns:r", NS_NONE, uri::R);
            doc.set_attr_q(id, "r:id", crate::names::R, &rid);
        }
    }
    doc.append(lst, id);
    // after p:sldMasterIdLst (CT_Presentation order)
    match doc.child(root, P, "sldMasterIdLst") {
        Some(m) => doc.insert_after(m, lst),
        None => doc.insert(root, 0, lst),
    }
    ctx.side_effect(
        "notes master",
        "part_added",
        None,
        Some(json!({"notes_master": part, "theme": theme.root})),
    );
    Ok(part)
}

/// Make the notes page of a slide that has none.
fn create_notes_page(
    engine: &mut PptxEngine,
    slide: &SlideRef,
    ctx: &mut OpCtx,
) -> Result<BodyTarget> {
    let pres = engine.pres()?;
    let master = match pres.notes_master.clone() {
        Some(m) => m,
        None => create_notes_master(engine, ctx)?,
    };
    // the master's placeholders the page takes (attributes copied, so the
    // page inherits their geometry and styles)
    let mdoc = engine.doc(&master)?;
    let mtree = shapes::tree(&mdoc);
    let ph_attrs = |ty: &str| -> Option<String> {
        let t = mtree.as_ref()?;
        let s = t
            .shapes
            .iter()
            .find(|s| s.ph.as_ref().is_some_and(|p| p.ty == ty))?;
        let ph = &s.ph.as_ref()?.node;
        let mut a = format!(" type=\"{ty}\"");
        for k in ["sz", "idx"] {
            if let Some(v) = mdoc.attr(*ph, NS_NONE, k) {
                a.push_str(&format!(" {k}=\"{}\"", lumeo_core::xml::escape_attr(&v)));
            }
        }
        Some(a)
    };
    let img = ph_attrs("sldImg").unwrap_or_else(|| " type=\"sldImg\"".into());
    let body = ph_attrs("body").unwrap_or_else(|| " type=\"body\" idx=\"1\"".into());
    let num = ph_attrs("sldNum");
    drop(mdoc);
    let part = free_partname(&engine.pkg, "ppt/notesSlides", "notesSlide", "xml");
    let mut xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="{}" xmlns:r="{}" xmlns:p="{}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph{img}/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph{body}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>"#,
        uri::A,
        uri::R,
        uri::P
    );
    if let Some(num) = num {
        xml.push_str(&format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="4" name="Slide Number Placeholder 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph{num}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{}" type="slidenum"><a:rPr lang="en-US"/><a:t>{}</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>"#,
            stable_guid(&part),
            slide.index
        ));
    }
    xml.push_str(
        r#"</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>"#,
    );
    engine.add_part(&part, xml.into_bytes(), ct::NOTES_SLIDE)?;
    engine.add_rel(&part, rel::NOTES_MASTER, &master, false)?;
    engine.add_rel(&part, rel::SLIDE, &slide.part, false)?;
    engine.add_rel(&slide.part, rel::NOTES_SLIDE, &part, false)?;
    let place = Place {
        part: part.clone(),
        label: format!("{}/notes", slide.address()),
        slide: Some(slide.clone()),
        notes: true,
    };
    let doc = engine.doc(&part)?;
    let found = notes_body(&doc).map(|f| f.1);
    drop(doc);
    let t = engine.notes_target(slide)?.unwrap_or(BodyTarget {
        label: place.label.clone(),
        shape: None,
        body: found,
        place,
    });
    Ok(t)
}

#[cfg(test)]
mod tests {
    #[test]
    fn guids_are_stable_and_shaped() {
        let g = super::stable_guid("ppt/notesSlides/notesSlide3.xml");
        assert_eq!(g, super::stable_guid("ppt/notesSlides/notesSlide3.xml"));
        assert_eq!(g.len(), 38);
        assert_eq!(&g[15..16], "4");
    }
}
