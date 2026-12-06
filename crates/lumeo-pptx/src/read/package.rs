//! The package: parts, and the checks that the part graph is whole
//! (every part reachable, every relationship id the XML uses defined).
//! `package.relationships` (targets exist) and `package.content_types`
//! (every part typed) come from lumeo-core's checks.

use super::{CheckSpec, ReadCtx, ReadTarget};
use crate::pkg::rids_in;
use crate::PptxEngine;
use lumeo_core::Result;
use serde_json::{json, Value};

pub(crate) const TARGETS: &[ReadTarget] = &[ReadTarget {
    name: "parts",
    about: "every part of the package with its size and content type",
    list: parts,
    summary: None,
}];

pub(crate) const CHECKS: &[CheckSpec] = &[
    CheckSpec {
        name: "pptx.reachable",
        ok: "every part is reachable from the package root",
        failed: "parts nothing points at (PowerPoint drops or repairs them)",
        warn_only: false,
        run: check_reachable,
    },
    CheckSpec {
        name: "pptx.relationship_ids",
        ok: "every relationship id used in the XML is defined, once, by its part",
        failed: "relationship ids used in the XML but not defined, or defined twice",
        warn_only: false,
        run: check_rids,
    },
    CheckSpec {
        name: "pptx.part_types",
        ok:
            "slides, layouts, masters, notes, themes and charts have their PowerPoint content types",
        failed: "parts whose content type is not the one PowerPoint reads them by",
        warn_only: false,
        run: check_part_types,
    },
    CheckSpec {
        name: "pptx.xml_namespaces",
        ok: "every prefix used in the XML is declared",
        failed: "XML uses prefixes no enclosing element declares (PowerPoint cannot read the part)",
        warn_only: false,
        run: check_prefixes,
    },
];

const OD: &str = "application/vnd.openxmlformats-officedocument";

/// The content type PowerPoint needs for the target of a relationship of this
/// short type (the same in strict OOXML), when there is exactly one.
fn expected_type(short: &str) -> Option<String> {
    let pml = |t: &str| Some(format!("{OD}.presentationml.{t}+xml"));
    match short {
        "slide" => pml("slide"),
        "slideLayout" => pml("slideLayout"),
        "slideMaster" => pml("slideMaster"),
        "notesSlide" => pml("notesSlide"),
        "notesMaster" => pml("notesMaster"),
        "handoutMaster" => pml("handoutMaster"),
        "theme" => Some(format!("{OD}.theme+xml")),
        "chart" => Some(format!("{OD}.drawingml.chart+xml")),
        _ => None,
    }
}

fn check_part_types(ctx: &ReadCtx) -> Vec<String> {
    let e = ctx.engine;
    let mut out = vec![];
    let mut seen = std::collections::BTreeSet::new();
    let mut sources = vec![String::new()];
    sources.extend(
        e.package_ref()
            .part_names()
            .into_iter()
            .filter(|n| !n.ends_with(".rels") && n != lumeo_core::content_types::PART),
    );
    for source in sources {
        let Ok(rels) = e.rels(&source) else { continue };
        for r in rels {
            let Some(target) = r.target_part.clone() else {
                continue;
            };
            if r.external || !e.package_ref().has_part(&target) || !seen.insert(target.clone()) {
                continue;
            }
            let short = r.short_type();
            let actual = e.content_type(&target).ok().flatten();
            let ok = match short {
                // .pptx, .pptm, .potx, .ppsx...: any PresentationML main part type
                "officeDocument" => actual.as_deref().is_some_and(|t| {
                    t.ends_with(".main+xml")
                        && (t.contains(".presentationml.")
                            || t.starts_with("application/vnd.ms-powerpoint"))
                }),
                _ => match expected_type(short) {
                    Some(want) => actual.as_deref() == Some(want.as_str()),
                    None => continue,
                },
            };
            if !ok {
                let want = expected_type(short)
                    .unwrap_or_else(|| format!("{OD}.presentationml.presentation.main+xml"));
                out.push(format!(
                    "{target} is a {short} part but its content type is {} (PowerPoint expects {want})",
                    actual.as_deref().unwrap_or("missing")
                ));
            }
        }
    }
    out
}

fn parts(ctx: &ReadCtx) -> Result<Vec<Value>> {
    let e = ctx.engine;
    let mut out = vec![];
    for info in e.package_ref().parts_info() {
        if info.state == "deleted" {
            continue;
        }
        let mut v = json!({"part": info.name, "bytes": info.size});
        if let Ok(Some(ct)) = e.content_type(&info.name) {
            v["content_type"] = json!(ct);
        }
        if info.state != "original" {
            v["state"] = json!(info.state);
        }
        out.push(v);
    }
    Ok(out)
}

fn check_reachable(ctx: &ReadCtx) -> Vec<String> {
    let e = ctx.engine;
    let Ok(live) = e.reachable() else {
        return vec!["the relationship graph could not be read".into()];
    };
    e.package_ref()
        .part_names()
        .into_iter()
        .filter(|n| {
            !n.ends_with(".rels")
                && n != lumeo_core::content_types::PART
                && !n.ends_with('/')
                && !live.contains(n)
        })
        .map(|n| format!("{n} is not reached by any relationship"))
        .collect()
}

fn check_rids(ctx: &ReadCtx) -> Vec<String> {
    let e = ctx.engine;
    let mut out = duplicate_rids(e);
    for name in e.package_ref().part_names() {
        let lower = name.to_ascii_lowercase();
        if !lower.ends_with(".xml")
            || lower.ends_with(".rels")
            || name == lumeo_core::content_types::PART
        {
            continue;
        }
        let Ok(doc) = e.doc(&name) else { continue };
        let used = rids_in(&doc, doc.root());
        if used.is_empty() {
            continue;
        }
        let defined: Vec<String> = e
            .rels(&name)
            .unwrap_or_default()
            .into_iter()
            .map(|r| r.id)
            .collect();
        for rid in used {
            if !rid.is_empty() && !defined.contains(&rid) {
                out.push(format!(
                    "{name} uses relationship {rid}, which it does not define"
                ));
            }
        }
    }
    out
}

/// Relationship ids a part defines more than once (the OPC requires them to be
/// unique in a part; which target such an id means is not defined).
fn duplicate_rids(e: &PptxEngine) -> Vec<String> {
    let mut out = vec![];
    let mut sources = vec![String::new()];
    sources.extend(
        e.package_ref()
            .part_names()
            .into_iter()
            .filter(|n| !n.ends_with(".rels") && n != lumeo_core::content_types::PART),
    );
    for source in sources {
        let Ok(rels) = e.rels(&source) else { continue };
        let mut seen = std::collections::BTreeMap::<&str, usize>::new();
        for r in &rels {
            *seen.entry(r.id.as_str()).or_default() += 1;
        }
        for (rid, n) in seen {
            if n > 1 {
                let owner = if source.is_empty() {
                    "the package root"
                } else {
                    source.as_str()
                };
                out.push(format!(
                    "{owner} defines relationship {rid} {n} times in its .rels; the file is malformed and which target {rid} means is undefined"
                ));
            }
        }
    }
    out
}

/// Element and attribute prefixes that no enclosing element declares: the
/// tree keeps names as written, so this is what the saved part says (an
/// attribute set with a namespace class but an unbound prefix is a
/// relationship id in memory and a meaningless attribute on disk).
fn check_prefixes(ctx: &ReadCtx) -> Vec<String> {
    let e = ctx.engine;
    let mut out = vec![];
    for name in e.package_ref().part_names() {
        let lower = name.to_ascii_lowercase();
        if !(lower.ends_with(".xml") || lower.ends_with(".rels")) {
            continue;
        }
        let Ok(doc) = e.doc(&name) else { continue };
        let mut bad = std::collections::BTreeSet::new();
        let mut scope: Vec<String> = vec![];
        undeclared(&doc, doc.root(), &mut scope, &mut bad);
        for p in bad {
            out.push(format!("{name} uses the prefix {p}: without declaring it"));
        }
    }
    out
}

fn undeclared(
    doc: &lumeo_core::xmltree::XmlDoc,
    n: lumeo_core::xmltree::NodeId,
    scope: &mut Vec<String>,
    bad: &mut std::collections::BTreeSet<String>,
) {
    let Some(el) = doc.try_el(n) else { return };
    let before = scope.len();
    for a in &el.attrs {
        if let Some(p) = a.name.strip_prefix("xmlns:") {
            scope.push(p.to_string());
        }
    }
    let used = std::iter::once(el.name.as_str())
        .chain(el.attrs.iter().map(|a| a.name.as_str()))
        .filter_map(|q| q.split_once(':').map(|(p, _)| p));
    for p in used {
        if p != "xmlns" && p != "xml" && !scope.iter().any(|s| s == p) {
            bad.insert(p.to_string());
        }
    }
    for &c in doc.children(n) {
        undeclared(doc, c, scope, bad);
    }
    scope.truncate(before);
}

pub(crate) fn explain_part(engine: &PptxEngine, part: &str) -> Result<Value> {
    let out: Vec<Value> = engine
        .rels(part)?
        .into_iter()
        .map(|r| {
            let exists = r
                .target_part
                .as_deref()
                .is_some_and(|t| engine.package_ref().has_part(t));
            json!({
                "rid": r.id,
                "type": r.short_type(),
                "target": r.target_part.clone().unwrap_or(r.target.clone()),
                "external": r.external,
                "exists": r.external || exists,
            })
        })
        .collect();
    let incoming: Vec<Value> = if part.is_empty() {
        vec![]
    } else {
        engine
            .incoming(part)?
            .into_iter()
            .map(|(s, r)| json!({"from": if s.is_empty() { "(package root)".to_string() } else { s }, "rid": r.id, "type": r.short_type()}))
            .collect()
    };
    Ok(json!({
        "part": if part.is_empty() { "(package root)" } else { part },
        "content_type": if part.is_empty() { None } else { engine.content_type(part)? },
        "relationships_out": out,
        "relationships_in": incoming,
    }))
}
