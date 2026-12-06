//! `replace_image`: one picture shows a new image; every other picture that
//! showed the same image part keeps it.

use crate::address::ShapeTarget;
use crate::names::{A, MC, NS_NONE, P, R};
use crate::ops::{OpCtx, OpSpec};
use crate::shapes::{self, Kind};
use crate::{invalid, refuse, unsupported, PptxEngine};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::{Fingerprint, FixOption, RefusalKind, Result};
use serde_json::{json, Value};
use std::collections::BTreeSet;

use crate::read::shapes::{pixels, sniff, Format};

pub(super) const SPEC: OpSpec = OpSpec {
    name: "replace_image",
    required: &["target"],
    optional: &["path", "data"],
    run: replace_image,
    example: r#"{"op":"replace_image","target":{"slide":"s2","shape":"Harbor photo"},"path":"harbor-2025.jpg"}"#,
    note: "Gives one picture a new image: \"path\" (a PNG, JPEG, GIF, BMP, TIFF, EMF or WMF file; relative paths are from the working directory) or \"data\" (the file as base64). The file is embedded as it is, in its own format. Size, position, crop, border, effects, name and alt text stay. Other pictures that showed the same image (on this slide or others) keep the old one: the picture gets an image part and a relationship of its own. An image part nothing shows any more is removed.",
};

fn base64_decode(s: &str) -> std::result::Result<Vec<u8>, String> {
    let mut out = Vec::with_capacity(s.len() * 3 / 4);
    let (mut acc, mut bits) = (0u32, 0u32);
    for (i, c) in s.bytes().enumerate() {
        let v = match c {
            b'A'..=b'Z' => c - b'A',
            b'a'..=b'z' => c - b'a' + 26,
            b'0'..=b'9' => c - b'0' + 52,
            b'+' | b'-' => 62,
            b'/' | b'_' => 63,
            b'=' | b'\n' | b'\r' | b' ' | b'\t' => continue,
            other => return Err(format!("character {:?} at position {i}", other as char)),
        };
        acc = (acc << 6) | u32::from(v);
        bits += 6;
        if bits >= 8 {
            bits -= 8;
            out.push((acc >> bits) as u8);
            acc &= (1 << bits) - 1;
        }
    }
    Ok(out)
}

fn load(engine: &PptxEngine, op: &Value) -> Result<(Vec<u8>, &'static str)> {
    let path = op.get("path").filter(|v| !v.is_null());
    let data = op.get("data").filter(|v| !v.is_null());
    match (path, data) {
        (Some(Value::String(p)), None) => {
            let io = |e: std::io::Error| {
                refuse(RefusalKind::IoError, format!("cannot read '{p}': {e}")).at("path")
            };
            let meta = std::fs::metadata(p).map_err(io)?;
            if !meta.is_file() {
                return Err(
                    refuse(RefusalKind::IoError, format!("'{p}' is not a file")).at("path")
                );
            }
            let max = engine.pkg.limits().max_part_bytes;
            if meta.len() > max {
                return Err(refuse(
                    RefusalKind::PartTooLarge,
                    format!("'{p}' is {} bytes; one part may hold {max}", meta.len()),
                )
                .at("path"));
            }
            Ok((std::fs::read(p).map_err(io)?, "path"))
        }
        (None, Some(Value::String(d))) => Ok((
            base64_decode(d)
                .map_err(|e| invalid(format!("\"data\" is not valid base64: {e}")).at("data"))?,
            "data",
        )),
        (Some(_), Some(_)) => Err(invalid("give either \"path\" or \"data\", not both").at("data")),
        (None, None) => Err(invalid(
            "the new image is missing: give \"path\" (an image file) or \"data\" (the file as base64)",
        )
        .at("path")),
        (Some(_), None) => Err(invalid("\"path\" is a file path as a string").at("path")),
        (None, Some(_)) => Err(invalid("\"data\" is the file as a base64 string").at("data")),
    }
}

/// Pictures inside a group, or on the slide, as ready-to-run options.
fn picture_options(t: &ShapeTarget, op: &Value, within: Option<usize>) -> Vec<FixOption> {
    let candidates: Vec<usize> = match within {
        Some(g) => t.tree.descendants(g),
        None => (0..t.tree.shapes.len()).collect(),
    };
    candidates
        .into_iter()
        .filter(|&i| t.tree.shapes[i].kind == Kind::Picture)
        .take(8)
        .map(|i| {
            let s = &t.tree.shapes[i];
            let mut o = op.clone();
            o["target"] = json!(format!("{}/{}", t.place.label, s.key()));
            FixOption::ops(format!("The picture {} '{}'", s.key(), s.name), vec![o])
        })
        .collect()
}

/// The picture's `a:blip`.
fn blip_of(doc: &XmlDoc, pic: NodeId) -> Option<NodeId> {
    doc.child(pic, P, "blipFill")
        .and_then(|f| doc.child(f, A, "blip"))
}

/// The fallback copy of a picture in an `mc:AlternateContent` block (same id).
fn fallback_twin(doc: &XmlDoc, pic: NodeId) -> Option<NodeId> {
    let choice = doc.parent(pic).filter(|&c| doc.is(c, MC, "Choice"))?;
    let ac = doc.parent(choice)?;
    let fb = doc.child(ac, MC, "Fallback")?;
    let id = shapes::c_nv_pr(doc, pic).and_then(|c| doc.attr(c, NS_NONE, "id"));
    doc.elements(fb).find(|&s| {
        doc.is(s, P, "pic")
            && shapes::c_nv_pr(doc, s).and_then(|c| doc.attr(c, NS_NONE, "id")) == id
    })
}

/// Uses of relationship `rid` in the part outside the given subtrees.
fn uses_elsewhere(doc: &XmlDoc, rid: &str, mine: &[NodeId]) -> usize {
    doc.descendants(doc.root())
        .into_iter()
        .filter(|&n| !mine.iter().any(|&m| doc.is_ancestor_or_self(m, n)))
        .filter(|&n| {
            doc.try_el(n).is_some_and(|e| {
                e.attrs
                    .iter()
                    .any(|a| a.ns == R && !a.name.starts_with("xmlns") && a.value() == rid)
            })
        })
        .count()
}

/// The part extension for a format: the first one the package already maps
/// to its content type, else the usual one.
fn extension(engine: &PptxEngine, f: &Format) -> Result<&'static str> {
    for e in f.ext {
        if engine.content_type(&format!("x.{e}"))?.as_deref() == Some(f.content_type) {
            return Ok(e);
        }
    }
    Ok(f.ext[0])
}

fn replace_image(engine: &mut PptxEngine, op: &Value, ctx: &mut OpCtx) -> Result<()> {
    let (bytes, from) = load(engine, op)?;
    if bytes.is_empty() {
        return Err(invalid("the new image is empty").at(from));
    }
    let head = String::from_utf8_lossy(&bytes[..bytes.len().min(256)]).to_ascii_lowercase();
    if head.contains("<svg") {
        return Err(unsupported(
            "the new image is an SVG; PowerPoint shows an SVG only with a PNG copy beside it. Give a PNG (or JPEG) of it instead",
        )
        .at(from));
    }
    let Some(format) = sniff(&bytes) else {
        let first: Vec<String> = bytes.iter().take(8).map(|b| format!("{b:02x}")).collect();
        return Err(invalid(format!(
            "the new image is not a PNG, JPEG, GIF, BMP, TIFF, EMF or WMF file (first bytes: {})",
            first.join(" ")
        ))
        .at(from));
    };
    let t = engine.resolve_shape_target(&op["target"], op, "target")?;
    let label = t.label();
    let s = t.shape().clone();
    if s.kind != Kind::Picture {
        let (why, within) = match s.kind {
            Kind::Group => (
                format!("{label} is a group; name the picture inside it"),
                Some(t.index),
            ),
            Kind::Ole => (
                format!(
                    "{label} is an embedded object; its picture is a preview the object redraws"
                ),
                None,
            ),
            k => (format!("{label} is a {}, not a picture", k.as_str()), None),
        };
        let mut r = invalid(why).at("target");
        for o in picture_options(&t, op, within) {
            r = r.with_option(o);
        }
        return Err(r);
    }
    let part = t.place.part.clone();
    let doc = engine.doc(&part)?;
    let blip = blip_of(&doc, s.node)
        .ok_or_else(|| unsupported(format!("{label} has no p:blipFill/a:blip")).at("target"))?;
    let Some(rid) = doc.attr(blip, R, "embed").filter(|r| !r.is_empty()) else {
        return Err(unsupported(if doc.attr(blip, R, "link").is_some() {
            format!("{label} shows a linked image file outside the deck; replace the file it links to, or relink it in PowerPoint")
        } else {
            format!("{label} names no image")
        })
        .at("target"));
    };
    // extensions of the blip that hold other images
    let mut svg: Vec<(NodeId, String)> = vec![];
    if let Some(ext_lst) = doc.child(blip, A, "extLst") {
        for ext in doc.elements(ext_lst) {
            let inner = crate::pkg::rids_in(&doc, ext);
            if inner.is_empty() {
                continue;
            }
            let is_svg = doc
                .descendants(ext)
                .into_iter()
                .any(|n| doc.local(n) == "svgBlip");
            if !is_svg {
                return Err(unsupported(format!(
                    "{label} has picture effects computed from its current image (an image layer in the blip's extensions); reset the picture in PowerPoint first"
                ))
                .at("target"));
            }
            for r in inner {
                svg.push((ext, r));
            }
        }
    }
    let twin = fallback_twin(&doc, s.node);
    let twin_blip = twin.and_then(|p| blip_of(&doc, p));
    let rel = engine.rel(&part, &rid)?.ok_or_else(|| {
        refuse(
            RefusalKind::MissingPart,
            format!(
                "{label} shows relationship {rid}, which {} does not define",
                t.place.label
            ),
        )
        .at("target")
    })?;
    let old_part = rel
        .target_part
        .clone()
        .filter(|_| !rel.external)
        .and_then(|p| engine.pkg.resolve(&p).map(str::to_string));
    let old_bytes = match &old_part {
        Some(p) => Some(engine.pkg.part(p)?),
        None => None,
    };
    if old_bytes
        .as_ref()
        .is_some_and(|b| b.as_slice() == bytes.as_slice())
    {
        return Err(invalid(format!(
            "nothing to change: {label} already shows exactly this image ({})",
            old_part.clone().unwrap_or_default()
        ))
        .at(from));
    }
    let mut mine = vec![s.node];
    mine.extend(twin);
    let shared_rel = uses_elsewhere(&doc, &rid, &mine) > 0;
    drop(doc);
    // the new image part (an identical one already in the deck is reused)
    let fp = Fingerprint::of(&bytes);
    let mut new_part = None;
    for name in engine.pkg.part_names() {
        let lower = name.to_ascii_lowercase();
        if lower.ends_with(".xml") || lower.ends_with(".rels") {
            continue;
        }
        if engine.content_type(&name)?.as_deref() != Some(format.content_type) {
            continue;
        }
        let b = engine.pkg.part(&name)?;
        if Fingerprint::of(&b) == fp && b.as_slice() == bytes.as_slice() {
            new_part = Some(name.clone());
            break;
        }
    }
    let reused = new_part.is_some();
    let new_part = match new_part {
        Some(p) => p,
        None => {
            let ext = extension(engine, format)?;
            let name = crate::alloc::free_partname(&engine.pkg, "ppt/media", "image", ext);
            engine.add_part(&name, bytes.clone(), format.content_type)?;
            name
        }
    };
    // point this picture (and only it) at the new part
    let new_rid = if shared_rel {
        let id = engine.rel_to(&part, &rel.rel_type, &new_part)?;
        let doc = engine.doc_mut(&part)?;
        for b in std::iter::once(blip).chain(twin_blip) {
            if doc.attr(b, R, "embed").as_deref() == Some(rid.as_str()) {
                doc.set_attr(b, R, "embed", "r", &id);
            }
        }
        id
    } else {
        engine.retarget_rel(&part, &rid, &new_part)?;
        rid.clone()
    };
    let mut doomed: Vec<String> = old_part.iter().cloned().collect();
    // a fallback copy that names its own relationship follows too
    if let Some(tb) = twin_blip {
        let theirs = engine.doc(&part)?.attr(tb, R, "embed");
        if let Some(other) = theirs.filter(|r| *r != rid && *r != new_rid) {
            engine
                .doc_mut(&part)?
                .set_attr(tb, R, "embed", "r", &new_rid);
            doomed.extend(engine.drop_unused_rels(&part, &BTreeSet::from([other]))?);
        }
    }
    // an SVG version of the old image would still be shown
    if !svg.is_empty() {
        let doc = engine.doc_mut(&part)?;
        let mut rids = BTreeSet::new();
        for (ext, r) in &svg {
            if doc.parent(*ext).is_some() {
                doc.detach(*ext);
            }
            rids.insert(r.clone());
        }
        if let Some(l) = doc.child(blip, A, "extLst") {
            if doc.elements(l).next().is_none() {
                doc.detach(l);
            }
        }
        if let Some(tb) = twin_blip {
            if let Some(l) = doc.child(tb, A, "extLst") {
                let gone: Vec<NodeId> = doc
                    .elements(l)
                    .filter(|&e| crate::pkg::rids_in(doc, e).iter().any(|r| rids.contains(r)))
                    .collect();
                for e in gone {
                    doc.detach(e);
                }
            }
        }
        doomed.extend(engine.drop_unused_rels(&part, &rids)?);
        ctx.side_effect(
            label.clone(),
            "svg_version_removed",
            Some(json!("an SVG version of the old image")),
            None,
        );
    }
    let new_px = pixels(&bytes);
    let old_px = old_bytes.as_deref().and_then(|b| pixels(b));
    let mut after = json!({
        "part": new_part,
        "content_type": format.content_type,
        "bytes": bytes.len(),
        "relationship": new_rid,
    });
    if let Some((w, h)) = new_px {
        after["pixels"] = json!([w, h]);
    }
    let mut before = json!({"part": old_part, "relationship": rid});
    if let Some(b) = &old_bytes {
        before["bytes"] = json!(b.len());
    }
    if let Some((w, h)) = old_px {
        before["pixels"] = json!([w, h]);
    }
    ctx.requested(label.clone(), "image", Some(before), Some(after));
    if reused {
        ctx.warn(format!(
            "the deck already had this image as {new_part}; {label} now shows that part"
        ));
    }
    let removed = engine.prune(&doomed)?;
    for p in &removed {
        ctx.side_effect(p.clone(), "part_removed", Some(json!(p)), None);
    }
    if let Some(old) = old_part.filter(|p| !removed.contains(p)) {
        let users: BTreeSet<String> = engine
            .incoming(&old)?
            .into_iter()
            .map(|(src, _)| src)
            .collect();
        if !users.is_empty() {
            ctx.side_effect(
                old.clone(),
                "image_unshared",
                None,
                Some(json!(format!(
                    "kept for the pictures that still show it, in {}",
                    users.into_iter().collect::<Vec<_>>().join(", ")
                ))),
            );
        }
    }
    if let (Some((ow, oh)), Some((nw, nh))) = (old_px, new_px) {
        let (a, b) = (ow as f64 / oh.max(1) as f64, nw as f64 / nh.max(1) as f64);
        if (a - b).abs() / a.max(f64::MIN_POSITIVE) > 0.01 {
            ctx.warn(format!(
                "the new image is {nw} x {nh} px, the old one {ow} x {oh}: in the same frame and crop it is stretched. set_geometry changes the frame"
            ));
        }
    }
    if let Some(d) = s.descr.filter(|d| !d.trim().is_empty()) {
        ctx.warn(format!(
            "{label} keeps its alt text '{}', written for the old image",
            crate::address::clip(&d, 60)
        ));
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn formats_and_sizes_are_read_from_the_first_bytes() {
        let mut png = b"\x89PNG\r\n\x1a\n\0\0\0\x0dIHDR".to_vec();
        png.extend_from_slice(&640u32.to_be_bytes());
        png.extend_from_slice(&480u32.to_be_bytes());
        assert_eq!(sniff(&png).unwrap().label, "PNG");
        assert_eq!(pixels(&png), Some((640, 480)));
        let gif = b"GIF89a\x20\x00\x10\x00rest";
        assert_eq!(pixels(gif), Some((32, 16)));
        // JPEG: SOI, an APP0 segment, then SOF0 with height 300 and width 600
        let jpeg = [
            0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x04, 0x4A, 0x46, 0xFF, 0xC0, 0x00, 0x11, 0x08, 0x01,
            0x2C, 0x02, 0x58, 0x03, 0, 0, 0, 0,
        ];
        assert_eq!(sniff(&jpeg).unwrap().content_type, "image/jpeg");
        assert_eq!(pixels(&jpeg), Some((600, 300)));
        assert!(sniff(b"plain text").is_none());
        assert_eq!(base64_decode("aGk=").unwrap(), b"hi");
        assert!(base64_decode("a*").is_err());
    }
}
