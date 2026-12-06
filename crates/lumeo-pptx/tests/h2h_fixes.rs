//! Weaknesses found by the head-to-head with paper-pptx
//! (bench/office-h2h/PPTX-H2H.md), each with the behaviour that fixes it.

mod common;
use common::*;
use lumeo_core::CheckStatus;
use serde_json::json;

fn check(s: &lumeo_core::Session, name: &str) -> (CheckStatus, Vec<String>) {
    let c = s
        .verify()
        .unwrap()
        .checks
        .into_iter()
        .find(|c| c.name == name)
        .unwrap_or_else(|| panic!("no check {name}"));
    (c.status, c.locations)
}

/// A slide whose .rels defines one relationship id twice: the OPC requires ids
/// to be unique in a part, so which target `rId2` means is not defined.
fn deck_with_duplicate_rel_id() -> Vec<u8> {
    let bytes = deck()
        .slide_with(
            &pic(3, "Logo", "rId2"),
            &[("rId2", "image", "../media/image1.png")],
        )
        .part("ppt/media/image1.png", "image/png", PNG, &[])
        .part("ppt/media/image2.png", "image/png", PNG2, &[])
        .build();
    let mut p = parts(&bytes);
    let rels = "ppt/slides/_rels/slide1.xml.rels";
    let xml = String::from_utf8(p[rels].clone()).unwrap().replace(
        "</Relationships>",
        r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.png"/></Relationships>"#,
    );
    p.insert(rels.to_string(), xml.into_bytes());
    let mut w = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for (name, body) in p {
        w.start_file(name.as_str(), zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut w, &body).unwrap();
    }
    w.finish().unwrap().into_inner()
}

#[test]
fn a_relationship_id_defined_twice_is_reported_by_verify() {
    let s = session(deck_with_duplicate_rel_id());
    let (status, locations) = check(&s, "pptx.relationship_ids");
    assert_eq!(status, CheckStatus::Warn, "{locations:?}");
    assert!(
        locations
            .iter()
            .any(|l| l.contains("ppt/slides/slide1.xml") && l.contains("rId2 2 times")),
        "{locations:?}"
    );
    // an edit elsewhere still works, and the problem stays a warning (it was there before)
    let mut s = s;
    commit(
        &mut s,
        json!({"op": "rename_shape", "target": "s1/shape:3", "name": "Brand mark"}),
    );
    assert!(s.verify().unwrap().passed);
}

/// A body that PowerPoint shrinks to fit, at the scale it computed for the
/// text it holds now.
fn shrunk_deck(body_pr: &str) -> Vec<u8> {
    let shape = ph(
        3,
        "Content Placeholder 2",
        "body",
        Some(1),
        &para("Short point"),
    )
    .replace("<a:bodyPr/>", body_pr);
    deck().slide(&shape).build()
}

fn stale_scale_warnings(r: &lumeo_core::Receipt) -> Vec<&String> {
    r.warnings
        .iter()
        .filter(|w| w.contains("s1/shape:3") && w.contains("freeze_autofit"))
        .collect()
}

#[test]
fn editing_text_that_powerpoint_shrinks_warns_that_the_stored_scale_is_stale() {
    let shrunk =
        r#"<a:bodyPr><a:normAutofit fontScale="62500" lnSpcReduction="20000"/></a:bodyPr>"#;
    let long = "Short point that now runs on for much longer than the box was sized for";
    let mut s = session(shrunk_deck(shrunk));
    let r = commit(
        &mut s,
        json!({"op": "replace_text", "target": {"text": "Short point"}, "with": long}),
    );
    let w = stale_scale_warnings(&r);
    assert_eq!(w.len(), 1, "{:?}", r.warnings);
    assert!(w[0].contains("62.5%"), "{w:?}");
    // whole in the CLI's compact report, which cuts warnings after 400 characters
    assert!(
        w[0].chars().count() <= 400,
        "{} chars: {w:?}",
        w[0].chars().count()
    );
    // set_text too
    let mut s = session(shrunk_deck(shrunk));
    let r = commit(
        &mut s,
        json!({"op": "set_text", "target": "s1/shape:3", "text": "One\nTwo"}),
    );
    assert_eq!(stale_scale_warnings(&r).len(), 1, "{:?}", r.warnings);
    // no stored scale (PowerPoint has not shrunk it), no warning
    for bp in [
        "<a:bodyPr><a:normAutofit/></a:bodyPr>",
        "<a:bodyPr/>",
        r#"<a:bodyPr><a:normAutofit fontScale="100000"/></a:bodyPr>"#,
    ] {
        let mut s = session(shrunk_deck(bp));
        let r = commit(
            &mut s,
            json!({"op": "replace_text", "target": {"text": "Short point"}, "with": long}),
        );
        assert!(
            stale_scale_warnings(&r).is_empty(),
            "{bp}: {:?}",
            r.warnings
        );
    }
}

/// Rewrites one part of a built deck.
fn with_part(bytes: &[u8], name: &str, edit: impl Fn(String) -> String) -> Vec<u8> {
    let mut p = parts(bytes);
    let xml = edit(String::from_utf8(p[name].clone()).unwrap());
    p.insert(name.to_string(), xml.into_bytes());
    let mut w = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    for (n, body) in p {
        w.start_file(n.as_str(), zip::write::SimpleFileOptions::default())
            .unwrap();
        std::io::Write::write_all(&mut w, &body).unwrap();
    }
    w.finish().unwrap().into_inner()
}

#[test]
fn a_slide_typed_as_plain_xml_is_reported_by_verify() {
    let good = deck().slide(&sp(3, "Note", &para("fifty"))).build();
    // the slide's Override is gone: the part falls back to the xml Default (application/xml)
    let bad = with_part(&good, "[Content_Types].xml", |x| {
        x.replace(
            r#"<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>"#,
            "",
        )
    });
    assert_ne!(good, bad);
    let (status, _) = check(&session(good), "pptx.part_types");
    assert_eq!(status, CheckStatus::Pass);
    let s = session(bad);
    let (status, locations) = check(&s, "pptx.part_types");
    assert_eq!(status, CheckStatus::Warn, "{locations:?}");
    assert!(
        locations.iter().any(|l| l.contains("ppt/slides/slide1.xml")
            && l.contains("application/xml")
            && l.contains("presentationml.slide+xml")),
        "{locations:?}"
    );
}
