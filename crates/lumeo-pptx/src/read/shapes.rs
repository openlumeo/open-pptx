//! Reads of the shape-structure area (agent C): every picture with its
//! image, crop and the other pictures that share the image; the check that
//! shape trees keep their schema order (z-order edits move shapes only
//! among shapes).

use super::{CheckSpec, ReadCtx, ReadTarget};
use crate::address::Place;
use crate::names::{A, MC, NS_NONE, P, R};
use crate::shapes::{self, Kind};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use lumeo_core::Result;
use serde_json::{json, Value};
use std::collections::BTreeMap;

pub(crate) const TARGETS: &[ReadTarget] = &[ReadTarget {
    name: "pictures",
    about: "every picture shape: its image part, format, pixel size, crop, and the other pictures that show the same image",
    list: pictures,
    summary: None,
}];

pub(crate) const CHECKS: &[CheckSpec] = &[CheckSpec {
    name: "pptx.shape_tree_order",
    ok: "every shape tree and group lists its properties first, then its shapes, then its extensions",
    failed: "shape trees out of schema order (PowerPoint repairs the file)",
    warn_only: false,
    run: check_tree_order,
}];

/// A recognised image file.
pub(crate) struct Format {
    pub ext: &'static [&'static str],
    pub content_type: &'static str,
    pub label: &'static str,
}

const PNG: Format = Format {
    ext: &["png"],
    content_type: "image/png",
    label: "PNG",
};
const JPEG: Format = Format {
    ext: &["jpeg", "jpg"],
    content_type: "image/jpeg",
    label: "JPEG",
};
const GIF: Format = Format {
    ext: &["gif"],
    content_type: "image/gif",
    label: "GIF",
};
const BMP: Format = Format {
    ext: &["bmp"],
    content_type: "image/bmp",
    label: "BMP",
};
const TIFF: Format = Format {
    ext: &["tiff", "tif"],
    content_type: "image/tiff",
    label: "TIFF",
};
const EMF: Format = Format {
    ext: &["emf"],
    content_type: "image/x-emf",
    label: "EMF",
};
const WMF: Format = Format {
    ext: &["wmf"],
    content_type: "image/x-wmf",
    label: "WMF",
};

/// What a file is, by its first bytes.
pub(crate) fn sniff(b: &[u8]) -> Option<&'static Format> {
    if b.starts_with(b"\x89PNG\r\n\x1a\n") {
        Some(&PNG)
    } else if b.starts_with(&[0xFF, 0xD8, 0xFF]) {
        Some(&JPEG)
    } else if b.starts_with(b"GIF87a") || b.starts_with(b"GIF89a") {
        Some(&GIF)
    } else if b.starts_with(b"BM") && b.len() > 26 {
        Some(&BMP)
    } else if b.starts_with(b"II*\0") || b.starts_with(b"MM\0*") {
        Some(&TIFF)
    } else if b.len() > 44 && &b[40..44] == b" EMF" {
        Some(&EMF)
    } else if b.starts_with(&[0xD7, 0xCD, 0xC6, 0x9A]) {
        Some(&WMF)
    } else {
        None
    }
}

/// Width and height in pixels, for the formats that say so up front.
pub(crate) fn pixels(b: &[u8]) -> Option<(u32, u32)> {
    let be16 = |i: usize| Some(u16::from_be_bytes([*b.get(i)?, *b.get(i + 1)?]) as u32);
    let be32 = |i: usize| Some(u32::from_be_bytes(b.get(i..i + 4)?.try_into().ok()?));
    let le16 = |i: usize| Some(u16::from_le_bytes([*b.get(i)?, *b.get(i + 1)?]) as u32);
    let le32 = |i: usize| Some(i32::from_le_bytes(b.get(i..i + 4)?.try_into().ok()?));
    match sniff(b)?.label {
        "PNG" => Some((be32(16)?, be32(20)?)),
        "GIF" => Some((le16(6)?, le16(8)?)),
        "BMP" => Some((le32(18)?.unsigned_abs(), le32(22)?.unsigned_abs())),
        "JPEG" => {
            let mut i = 2;
            while i + 9 < b.len() {
                if b[i] != 0xFF {
                    i += 1;
                    continue;
                }
                let m = b[i + 1];
                if m == 0xFF || m == 0x01 || (0xD0..=0xD7).contains(&m) {
                    i += if m == 0xFF { 1 } else { 2 };
                    continue;
                }
                let len = be16(i + 2)? as usize;
                if matches!(m, 0xC0..=0xCF) && !matches!(m, 0xC4 | 0xC8 | 0xCC) {
                    return Some((be16(i + 7)?, be16(i + 5)?));
                }
                i += 2 + len;
            }
            None
        }
        _ => None,
    }
}

/// Every slide, layout and master as a place.
fn places(ctx: &ReadCtx) -> Vec<Place> {
    let mut out: Vec<Place> = ctx
        .pres
        .slides
        .iter()
        .map(|s| Place {
            part: s.part.clone(),
            label: s.address(),
            slide: Some(s.clone()),
            notes: false,
        })
        .collect();
    if let Ok(ls) = ctx.engine.layouts(&ctx.pres) {
        out.extend(ls.into_iter().map(|l| Place {
            label: format!("layout:{}", l.name),
            part: l.part,
            slide: None,
            notes: false,
        }));
    }
    out.extend(ctx.pres.masters.iter().map(|m| Place {
        label: format!("master:{}", m.index),
        part: m.part.clone(),
        slide: None,
        notes: false,
    }));
    out
}

/// `a:srcRect` as percentages (only the sides that are cropped).
fn crop(doc: &XmlDoc, pic: NodeId) -> Option<Value> {
    let r = doc
        .child(pic, P, "blipFill")
        .and_then(|f| doc.child(f, A, "srcRect"))?;
    let mut v = serde_json::Map::new();
    for (k, name) in [("l", "left"), ("t", "top"), ("r", "right"), ("b", "bottom")] {
        if let Some(n) = doc.attr(r, NS_NONE, k).and_then(|x| x.parse::<i64>().ok()) {
            if n != 0 {
                v.insert(name.into(), json!(n as f64 / 1000.0));
            }
        }
    }
    (!v.is_empty()).then_some(Value::Object(v))
}

fn pictures(ctx: &ReadCtx) -> Result<Vec<Value>> {
    let e = ctx.engine;
    let mut out = vec![];
    // image part -> addresses that show it
    let mut by_image: BTreeMap<String, Vec<String>> = BTreeMap::new();
    for place in places(ctx) {
        let doc = e.doc(&place.part)?;
        let Some(tree) = shapes::tree(&doc) else {
            continue;
        };
        for (i, s) in tree.shapes.iter().enumerate() {
            if s.kind != Kind::Picture {
                continue;
            }
            let at = format!("{}/{}", place.label, s.key());
            let mut v = json!({"picture": at, "name": s.name});
            let groups = tree.group_names(i);
            if !groups.is_empty() {
                v["group"] = json!(groups);
            }
            let blip = doc
                .child(s.node, P, "blipFill")
                .and_then(|f| doc.child(f, A, "blip"));
            if let Some(b) = blip {
                if let Some(rid) = doc.attr(b, R, "embed").filter(|r| !r.is_empty()) {
                    if let Some(r) = e.rel(&place.part, &rid)? {
                        if let Some(p) = r.target_part.filter(|_| !r.external) {
                            v["image"] = json!(p);
                            if e.package_ref().has_part(&p) {
                                let bytes = e.package_ref().part(&p)?;
                                v["bytes"] = json!(bytes.len());
                                if let Some(f) = sniff(&bytes) {
                                    v["format"] = json!(f.label);
                                }
                                if let Some((w, h)) = pixels(&bytes) {
                                    v["pixels"] = json!([w, h]);
                                }
                            }
                            by_image.entry(p).or_default().push(at.clone());
                        }
                    }
                } else if let Some(rid) = doc.attr(b, R, "link") {
                    if let Some(r) = e.rel(&place.part, &rid)? {
                        v["linked"] = json!(r.target);
                    }
                }
                if doc
                    .descendants(b)
                    .into_iter()
                    .any(|n| doc.local(n) == "svgBlip")
                {
                    v["svg"] = json!(true);
                }
            }
            if let Some(c) = crop(&doc, s.node) {
                v["crop_percent"] = c;
            }
            if let Some(d) = &s.descr {
                v["alt_text"] = json!(crate::address::clip(d, 80));
            }
            out.push(v);
        }
    }
    for v in &mut out {
        let Some(img) = v["image"].as_str().map(str::to_string) else {
            continue;
        };
        let me = v["picture"].as_str().unwrap_or_default().to_string();
        let others: Vec<&String> = by_image
            .get(&img)
            .map(|u| u.iter().filter(|a| **a != me).collect())
            .unwrap_or_default();
        if !others.is_empty() {
            v["shared_with"] = json!(others);
        }
    }
    Ok(out)
}

/// Problems in the child order of one `p:spTree` / `p:grpSp`.
fn order_problems(doc: &XmlDoc, container: NodeId, label: &str, out: &mut Vec<String>) {
    let kids: Vec<NodeId> = doc.elements(container).collect();
    let rank = |n: NodeId| -> u8 {
        if doc.is(n, P, "nvGrpSpPr") {
            0
        } else if doc.is(n, P, "grpSpPr") {
            1
        } else if doc.is(n, P, "extLst") {
            3
        } else {
            2
        }
    };
    let mut last = 0u8;
    for &k in &kids {
        let r = rank(k);
        if r < last {
            out.push(format!(
                "{label}: <{}> comes after {} in {}",
                doc.el(k).name,
                match last {
                    3 => "the extension list",
                    2 => "the shapes",
                    _ => "the group properties",
                },
                if doc.is(container, P, "spTree") {
                    "the shape tree".to_string()
                } else {
                    let name = shapes::c_nv_pr(doc, container)
                        .and_then(|c| doc.attr(c, NS_NONE, "name"))
                        .unwrap_or_default();
                    format!("the group '{name}'")
                }
            ));
            break;
        }
        last = r;
    }
    for k in kids {
        if doc.is(k, P, "grpSp") {
            order_problems(doc, k, label, out);
        } else if doc.is(k, MC, "AlternateContent") {
            for branch in doc.elements(k) {
                for g in doc.elements(branch).filter(|&g| doc.is(g, P, "grpSp")) {
                    order_problems(doc, g, label, out);
                }
            }
        }
    }
}

fn check_tree_order(ctx: &ReadCtx) -> Vec<String> {
    let mut out = vec![];
    let mut all = places(ctx);
    for s in &ctx.pres.slides {
        if let Ok(Some(n)) = ctx.engine.notes_of(&s.part) {
            all.push(Place {
                part: n,
                label: format!("{}/notes", s.address()),
                slide: Some(s.clone()),
                notes: true,
            });
        }
    }
    for place in all {
        let Ok(doc) = ctx.engine.doc(&place.part) else {
            continue;
        };
        if let Some(t) = shapes::sp_tree(&doc) {
            order_problems(&doc, t, &place.label, &mut out);
        }
    }
    out
}
