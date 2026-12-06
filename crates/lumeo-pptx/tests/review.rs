//! Bugs found by the phase 4 correctness review (crates/lumeo-pptx/REVIEW.md),
//! one test per finding, on generated decks.

mod common;
use common::*;
use serde_json::json;
use std::io::{Cursor, Write};
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

/// A package with some text replaced in some parts.
fn rewrite(bytes: &[u8], edits: &[(&str, &str, &str)]) -> Vec<u8> {
    let mut w = ZipWriter::new(Cursor::new(Vec::new()));
    for (name, body) in parts(bytes) {
        let mut body = body;
        for (part, from, to) in edits {
            if *part == name {
                let s = String::from_utf8(body).unwrap();
                assert!(s.contains(from), "{part} has no {from}");
                body = s.replace(from, to).into_bytes();
            }
        }
        w.start_file(name.as_str(), SimpleFileOptions::default())
            .unwrap();
        w.write_all(&body).unwrap();
    }
    w.finish().unwrap().into_inner()
}

/// One entrance effect on shape `spid` (and its build entry).
fn timing(spid: u32) -> String {
    format!(
        r#"<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst><p:bldP spid="{spid}" grpId="0"/></p:bldLst></p:timing>"#
    )
}

/// The generated deck with a second layout, "Title Only" (a title and
/// nothing else).
fn with_title_only(d: Deck) -> Vec<u8> {
    let layout = format!(
        r#"{XML}<p:sldLayout {NS} type="titleOnly"><p:cSld name="Title Only"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"#,
        ph(2, "Title 1", "title", None, "<a:p/>")
    );
    let bytes = d
        .part(
            "ppt/slideLayouts/slideLayout2.xml",
            "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
            layout.as_bytes(),
            &[("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")],
        )
        .build();
    rewrite(
        &bytes,
        &[
            (
                "ppt/slideMasters/slideMaster1.xml",
                r#"<p:sldLayoutId id="2147483649" r:id="rId1"/>"#,
                r#"<p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId3"/>"#,
            ),
            (
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                "</Relationships>",
                r#"<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/></Relationships>"#,
            ),
        ],
    )
}

/// apply_layout removes an empty placeholder that has no counterpart on
/// the new layout; an animation on it must go too, or the slide's timing
/// names a shape that is not there (PowerPoint repairs the file).
#[test]
fn apply_layout_drops_the_animation_of_a_removed_placeholder() {
    let d = deck()
        .slide(&format!(
            "{}{}",
            ph(2, "Title 1", "title", None, &para("Crane rota")),
            ph(3, "Content Placeholder 2", "body", Some(1), "<a:p/>")
        ))
        .after_tree(&timing(3));
    let mut s = session(with_title_only(d));
    let r = commit(
        &mut s,
        json!({"op": "apply_layout", "slide": "s1", "layout": "Title Only"}),
    );
    let xml = part_text(&s, "ppt/slides/slide1.xml");
    assert!(!xml.contains(r#"id="3""#), "{xml}");
    assert!(
        !xml.contains(r#"spid="3""#),
        "dangling animation target: {xml}"
    );
    assert!(
        r.items.iter().any(|c| c.what == "animation_removed"),
        "{:?}",
        r.items.iter().map(|c| &c.what).collect::<Vec<_>>()
    );
    reopen(&s);
}

/// add_section in a deck without sections puts the slides before the new
/// section into a "Default Section"; when the new section is itself named
/// "Default Section", both got the same id.
#[test]
fn add_section_never_gives_two_sections_the_same_id() {
    let mut s = session(
        deck()
            .slide(&sp(2, "A", &para("One")))
            .slide(&sp(2, "B", &para("Two")))
            .build(),
    );
    commit(
        &mut s,
        json!({"op": "add_section", "name": "Default Section", "slide": "s2"}),
    );
    let xml = part_text(&s, "ppt/presentation.xml");
    let ids: Vec<&str> = xml
        .split("<p14:section ")
        .skip(1)
        .filter_map(|t| t.split("id=\"").nth(1))
        .filter_map(|t| t.split('"').next())
        .collect();
    assert_eq!(ids.len(), 2, "{xml}");
    assert_ne!(ids[0], ids[1], "{xml}");
    reopen(&s);
}

/// keep_look writes the colours the source theme gives; a theme with an
/// extra colour scheme (`a:extraClrSchemeLst`) must use its main scheme,
/// not the last scheme in the file.
#[test]
fn keep_look_uses_the_main_color_scheme_not_an_extra_one() {
    let dir = tempfile::tempdir().unwrap();
    let run = r#"<a:p><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:rPr><a:t>Quay depth</a:t></a:r></a:p>"#;
    let extra = r#"</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst><a:extraClrScheme><a:clrScheme name="Alt"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="111111"/></a:dk2><a:lt2><a:srgbClr val="EEEEEE"/></a:lt2><a:accent1><a:srgbClr val="FF0000"/></a:accent1><a:accent2><a:srgbClr val="00FF00"/></a:accent2><a:accent3><a:srgbClr val="0000FF"/></a:accent3><a:accent4><a:srgbClr val="FFFF00"/></a:accent4><a:accent5><a:srgbClr val="00FFFF"/></a:accent5><a:accent6><a:srgbClr val="FF00FF"/></a:accent6><a:hlink><a:srgbClr val="123456"/></a:hlink><a:folHlink><a:srgbClr val="654321"/></a:folHlink></a:clrScheme><a:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></a:extraClrScheme></a:extraClrSchemeLst>"#;
    let src = rewrite(
        &deck().slide(&sp(2, "Depth", run)).build(),
        &[("ppt/theme/theme1.xml", "</a:themeElements>", extra)],
    );
    let p = dir.path().join("quay.pptx");
    std::fs::write(&p, src).unwrap();
    let mut s = session(deck().slide(&sp(2, "Cover", &para("Cover"))).build());
    commit(
        &mut s,
        json!({"op": "import_slide", "source": p.display().to_string(), "slide": 1, "appearance": "keep_look", "layout": "Title and Content"}),
    );
    let xml = part_text(&s, "ppt/slides/slide2.xml");
    assert!(xml.contains(r#"<a:srgbClr val="4472C4"/>"#), "{xml}");
    assert!(!xml.contains("FF0000"), "{xml}");
    reopen(&s);
}

/// delete_shape on a shape PowerPoint stores in `mc:AlternateContent`
/// removes the whole block, its fallback copy too; the picture only the
/// fallback copy showed must not stay behind in the package.
#[test]
fn delete_shape_cleans_up_what_the_fallback_copy_used() {
    let alt = format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">{}</mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>"#,
        pic(7, "Model view", "rId2"),
        pic(7, "Model view", "rId3")
    );
    let mut s = session(
        deck()
            .slide_with(
                &format!("{}{alt}", sp(2, "Caption", &para("Hull model"))),
                &[
                    ("rId2", "image", "../media/image1.png"),
                    ("rId3", "image", "../media/image2.png"),
                ],
            )
            .part("ppt/media/image1.png", "image/png", PNG, &[])
            .part("ppt/media/image2.png", "image/png", PNG2, &[])
            .build(),
    );
    commit(
        &mut s,
        json!({"op": "delete_shape", "target": "s1/shape:7"}),
    );
    let xml = part_text(&s, "ppt/slides/slide1.xml");
    assert!(!xml.contains("AlternateContent"), "{xml}");
    let saved = s.engine().to_bytes().unwrap();
    let names = parts(&saved);
    assert!(!names.contains_key("ppt/media/image1.png"));
    assert!(
        !names.contains_key("ppt/media/image2.png"),
        "the fallback's picture stayed: {:?}",
        names.keys().collect::<Vec<_>>()
    );
    let rels = String::from_utf8(names["ppt/slides/_rels/slide1.xml.rels"].clone()).unwrap();
    assert!(!rels.contains("rId3"), "{rels}");
    reopen(&s);
}

/// The target of relationship `rid` of `part` in a saved package.
fn rel_target(bytes: &[u8], part: &str, rid: &str) -> String {
    let (dir, file) = part.rsplit_once('/').unwrap();
    let rels =
        String::from_utf8(parts(bytes)[&format!("{dir}/_rels/{file}.rels")].clone()).unwrap();
    rels.split(&format!("Id=\"{rid}\""))
        .nth(1)
        .and_then(|t| t.split("Target=\"").nth(1))
        .and_then(|t| t.split('"').next())
        .unwrap_or_else(|| panic!("no {rid} in {rels}"))
        .to_string()
}

/// append_deck points links between the appended slides at their copies.
/// Two links whose relationships are listed out of numeric order (rId3
/// before rId2) must each keep their own target: the first one renumbered
/// must not take an id the second one still uses.
#[test]
fn append_deck_keeps_each_link_on_its_own_slide() {
    let dir = tempfile::tempdir().unwrap();
    let links = r#"<a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId2" action="ppaction://hlinksldjump"/></a:rPr><a:t>Tide tables</a:t></a:r><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId3" action="ppaction://hlinksldjump"/></a:rPr><a:t>Moorings</a:t></a:r></a:p>"#;
    let src = deck()
        .slide_with(
            &sp(2, "Contents", links),
            &[
                ("rId3", "slide", "slide3.xml"),
                ("rId2", "slide", "slide2.xml"),
            ],
        )
        .slide(&sp(2, "Tides", &para("Tide tables")))
        .slide(&sp(2, "Berths", &para("Moorings")))
        .build();
    let p = dir.path().join("harbor.pptx");
    std::fs::write(&p, src).unwrap();
    let mut s = session(deck().slide(&sp(2, "Cover", &para("Cover"))).build());
    commit(
        &mut s,
        json!({"op": "append_deck", "source": p.display().to_string(), "appearance": "source_template"}),
    );
    let out = s.engine().to_bytes().unwrap();
    let xml = part_text(&s, "ppt/slides/slide2.xml");
    let rid_of = |text: &str| -> String {
        let before = xml.split(&format!("<a:t>{text}</a:t>")).next().unwrap();
        let last = before.rsplit("hlinkClick r:id=\"").next().unwrap();
        last.split('"').next().unwrap().to_string()
    };
    // slide 3 of this deck is the copy of "Tides", slide 4 of "Berths"
    assert_eq!(
        rel_target(&out, "ppt/slides/slide2.xml", &rid_of("Tide tables")),
        "slide3.xml",
        "{xml}"
    );
    assert_eq!(
        rel_target(&out, "ppt/slides/slide2.xml", &rid_of("Moorings")),
        "slide4.xml",
        "{xml}"
    );
    reopen(&s);
}

/// append_deck rewrites a link between appended slides to point at the
/// copy; the receipt says so (cause: repaired), as it does for every other
/// reference the engine rewrites.
#[test]
fn append_deck_reports_the_links_it_retargets() {
    let dir = tempfile::tempdir().unwrap();
    let link = r#"<a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId2" action="ppaction://hlinksldjump"/></a:rPr><a:t>Tide tables</a:t></a:r></a:p>"#;
    let src = deck()
        .slide_with(&sp(2, "Contents", link), &[("rId2", "slide", "slide2.xml")])
        .slide(&sp(2, "Tides", &para("Tide tables")))
        .build();
    let p = dir.path().join("tides.pptx");
    std::fs::write(&p, src).unwrap();
    let mut s = session(deck().slide(&sp(2, "Cover", &para("Cover"))).build());
    let r = commit(
        &mut s,
        json!({"op": "append_deck", "source": p.display().to_string(), "appearance": "source_template"}),
    );
    let hit = r
        .items
        .iter()
        .find(|i| i.what == "link_target")
        .unwrap_or_else(|| {
            panic!(
                "no link_target item: {:?}",
                r.items.iter().map(|i| &i.what).collect::<Vec<_>>()
            )
        });
    assert_eq!(hit.cause, lumeo_core::Cause::Repaired);
    assert_eq!(hit.location, "s2");
    assert_eq!(hit.after, Some(json!("s3")));
    reopen(&s);
}
