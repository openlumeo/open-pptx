//! Between decks: import_slide and append_deck in their three appearance
//! modes, on generated decks and on Paper's MIT eval fixtures.

mod common;
use common::*;
use lumeo_core::{Cause, RefusalKind, Session};
use serde_json::{json, Value};
use std::io::{Cursor, Write};
use std::path::Path;
use zip::write::SimpleFileOptions;
use zip::ZipWriter;

const ALPHA: &str = "pptx--whole-deck-append-template-dedup--template_alpha.pptx";
const BETA: &str = "pptx--whole-deck-append-template-dedup--template_beta.pptx";
const PAIR_SRC: &str = "cross-deck-slide-import--eval_fixture_pair_source.pptx";
const PAIR_DST: &str = "cross-deck-slide-import--eval_fixture_pair_destination.pptx";
const PARTNER: &str = "pptx--appearance-preserving-slide-handoff--partner-launch.pptx";
const LEADERSHIP: &str = "appearance-preserving-slide-handoff--leadership-review.pptx";

fn path(name: &str) -> String {
    corpus(name).display().to_string()
}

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

fn write(dir: &Path, name: &str, bytes: &[u8]) -> String {
    let p = dir.join(name);
    std::fs::write(&p, bytes).unwrap();
    p.display().to_string()
}

fn saved(s: &Session) -> Vec<u8> {
    s.engine().to_bytes().unwrap()
}

fn count(bytes: &[u8], prefix: &str) -> usize {
    parts(bytes)
        .keys()
        .filter(|k| k.starts_with(prefix) && k.ends_with(".xml"))
        .count()
}

fn rels_of(bytes: &[u8], part: &str) -> String {
    let (dir, file) = part.rsplit_once('/').unwrap();
    String::from_utf8(parts(bytes)[&format!("{dir}/_rels/{file}.rels")].clone()).unwrap()
}

fn slide_part(s: &Session, n: usize) -> String {
    let pres = part_text(s, "ppt/presentation.xml");
    let rels = part_text(s, "ppt/_rels/presentation.xml.rels");
    let rid = pres
        .split("<p:sldId ")
        .nth(n)
        .and_then(|t| t.split("r:id=\"").nth(1))
        .and_then(|t| t.split('"').next())
        .unwrap()
        .to_string();
    let target = rels
        .split(&format!("Id=\"{rid}\""))
        .nth(1)
        .and_then(|t| t.split("Target=\"").nth(1))
        .and_then(|t| t.split('"').next())
        .unwrap();
    format!("ppt/{target}")
}

#[test]
fn a_whole_deck_appended_with_its_template_shares_one_copy_of_it() {
    let alpha = std::fs::read(corpus(ALPHA)).unwrap();
    let beta = std::fs::read(corpus(BETA)).unwrap();
    let mut s = session(alpha.clone());
    let r = commit(
        &mut s,
        json!({"op": "append_deck", "source": path(BETA), "appearance": "source_template"}),
    );
    let out = saved(&s);
    // one master and theme for the four slides, one layout per layout used
    assert_eq!(count(&out, "ppt/slideMasters/"), 2);
    assert_eq!(count(&out, "ppt/theme/"), 2);
    assert_eq!(count(&out, "ppt/slideLayouts/slideLayout"), 11 + 4);
    let imported: Vec<_> = r
        .items
        .iter()
        .filter(|i| i.what == "slide_imported")
        .collect();
    assert_eq!(imported.len(), 4);
    assert_eq!(imported[0].location, "s4");
    assert_eq!(imported[0].cause, Cause::Requested);
    assert_eq!(
        r.items
            .iter()
            .filter(|i| i.what == "slide_master_added")
            .count(),
        1
    );
    // the destination's own parts are untouched
    let changed = changed_parts(&alpha, &out);
    for p in &changed {
        assert!(
            !parts(&alpha).contains_key(p)
                || [
                    "ppt/presentation.xml",
                    "ppt/_rels/presentation.xml.rels",
                    "[Content_Types].xml"
                ]
                .contains(&p.as_str()),
            "{p} changed"
        );
    }
    // the new master lists exactly the layouts it got, with fresh ids
    let master =
        String::from_utf8(parts(&out)["ppt/slideMasters/slideMaster2.xml"].clone()).unwrap();
    assert_eq!(master.matches("<p:sldLayoutId ").count(), 4);
    // the chart keeps its own workbook
    assert!(parts(&out).contains_key("ppt/embeddings/Microsoft_Excel_Sheet1.xlsx"));
    let mut again = reopen(&s);
    assert_eq!(again.engine().outline(10_000).unwrap()["slide_count"], 7);
    // a later import of a slide of the same template reuses the copy
    commit(
        &mut again,
        json!({"op": "import_slide", "source": path(BETA), "slide": 2, "appearance": "source_template"}),
    );
    let out2 = saved(&again);
    assert_eq!(count(&out2, "ppt/slideMasters/"), 2);
    assert_eq!(count(&out2, "ppt/slideLayouts/slideLayout"), 15);
    // the source file was only read
    assert_eq!(std::fs::read(corpus(BETA)).unwrap(), beta);
}

#[test]
fn a_slide_from_a_deck_on_the_same_template_lands_on_the_existing_layout() {
    let dir = tempfile::tempdir().unwrap();
    let src = deck()
        .slide(&ph(2, "Title 1", "title", None, &para("Orchard yields")))
        .build();
    let src = write(dir.path(), "orchard.pptx", &src);
    let dst = deck().slide(&sp(2, "Note", &para("Cover"))).build();
    let mut s = session(dst.clone());
    let r = commit(
        &mut s,
        json!({"op": "import_slide", "source": src, "slide": "Orchard yields", "appearance": "source_template"}),
    );
    assert!(r
        .items
        .iter()
        .all(|i| i.what != "slide_master_added" && i.what != "slide_layout_added"));
    let out = saved(&s);
    assert_eq!(count(&out, "ppt/slideMasters/"), 1);
    assert!(rels_of(&out, "ppt/slides/slide2.xml").contains("../slideLayouts/slideLayout1.xml"));
    reopen(&s);
}

#[test]
fn a_slide_imported_onto_a_house_layout_moves_its_placeholders_there() {
    let mut s = open_corpus(PAIR_DST);
    let base = json!({"op": "import_slide", "source": path(PAIR_SRC), "slide": "Partner growth plan", "appearance": "destination_layout"});
    // the source's layout name is used twice here: refused with each
    let r = refused(&s, base.clone());
    assert_eq!(r.kind, RefusalKind::AmbiguousTarget, "{}", r.why);
    let values: Vec<&Value> = r.options.iter().map(|o| &o.ops[0]["layout"]).collect();
    assert!(values.contains(&&json!({"slide": "s4"})), "{values:?}");
    assert!(
        values.contains(&&json!("ppt/slideLayouts/slideLayout2.xml")),
        "{values:?}"
    );
    // on Financial summary's layout, the body could go left or right
    let mut op = base.clone();
    op["layout"] = json!({"slide": "Financial summary"});
    let r = refused(&s, op.clone());
    assert_eq!(r.kind, RefusalKind::AmbiguousTarget, "{}", r.why);
    assert_eq!(r.location.as_deref().unwrap_or(""), "ops[0]: placeholders");
    assert_eq!(r.options.len(), 3, "two slots and none");
    assert_eq!(
        r.options[0].ops[0]["placeholders"],
        json!({"Growth actions": "Content Placeholder 2"})
    );
    let rec = commit(&mut s, r.options[0].ops[0].clone());
    assert!(rec
        .items
        .iter()
        .any(|i| i.what == "placeholder_moved" && i.location == "s6/shape:3"));
    let out = saved(&s);
    let part = slide_part(&s, 6);
    let xml = String::from_utf8(parts(&out)[&part].clone()).unwrap();
    assert!(xml.contains(r#"<p:ph idx="4" sz="half"/>"#), "{xml}");
    // the body takes the layout's position; the chart and picture keep theirs
    assert!(!xml.contains(r#"<a:off x="640080" y="1463040"/>"#));
    assert!(xml.contains(r#"<a:off x="640080" y="3474720"/>"#));
    let rels = rels_of(&out, &part);
    assert!(rels.contains("../slideLayouts/slideLayout4.xml"), "{rels}");
    assert!(rels.contains("../charts/chart2.xml"), "{rels}");
    assert!(rels.contains("notesSlide"), "{rels}");
    assert!(rels_of(&out, "ppt/charts/chart2.xml").contains("Microsoft_Excel_Sheet2.xlsx"));
    // it joined the section of the slide before it
    let sections = s.engine().read("sections", 0, 0).unwrap().to_string();
    assert!(sections.contains("s6"), "{sections}");
    reopen(&s);
}

#[test]
fn keep_look_writes_the_slide_look_and_brings_no_template() {
    let before = std::fs::read(corpus(LEADERSHIP)).unwrap();
    let mut s = session(before.clone());
    commit(
        &mut s,
        json!({"op": "import_slide", "source": path(PARTNER), "slide": 1, "appearance": "keep_look"}),
    );
    let out = saved(&s);
    for dir in [
        "ppt/slideMasters/",
        "ppt/slideLayouts/",
        "ppt/theme/",
        "ppt/notesMasters/",
    ] {
        assert_eq!(count(&out, dir), count(&before, dir), "{dir}");
    }
    let xml = String::from_utf8(parts(&out)["ppt/slides/slide3.xml"].clone()).unwrap();
    assert!(
        !xml.contains("<p:ph"),
        "placeholders became ordinary shapes"
    );
    assert!(!xml.contains("schemeClr"), "{xml}");
    assert!(xml.contains(r#"<a:latin typeface="Georgia"/>"#), "{xml}");
    assert!(xml.contains(r#"<a:srgbClr val="126B5E"/>"#), "{xml}");
    assert!(
        xml.contains(r#"<a:off x="640080" y="457200"/>"#),
        "the title's inherited position"
    );
    assert!(
        rels_of(&out, "ppt/slides/slide3.xml").contains("slideLayout7.xml"),
        "the Blank layout"
    );
    // the notes master the deck had but did not list is listed now
    assert!(part_text(&s, "ppt/presentation.xml").contains("<p:notesMasterIdLst>"));
    for p in ["ppt/slides/slide1.xml", "ppt/slides/slide2.xml"] {
        assert_eq!(parts(&out)[p], parts(&before)[p]);
    }
    reopen(&s);
}

#[test]
fn keep_look_resolves_theme_colors_fonts_and_inherited_positions() {
    let dir = tempfile::tempdir().unwrap();
    let run = r#"<a:p><a:r><a:rPr lang="en-US"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:rPr><a:t>Harvest totals</a:t></a:r></a:p>"#;
    let src = deck()
        .slide(&format!(
            "{}{}",
            ph(2, "Title 1", "title", None, &para("Harvest")),
            sp(3, "Totals", run)
        ))
        .build();
    let src = write(dir.path(), "harvest.pptx", &src);
    // this deck's theme differs, and it has no Blank layout
    let dst = rewrite(
        &deck().slide(&sp(2, "Note", &para("Cover"))).build(),
        &[
            ("ppt/theme/theme1.xml", "4472C4", "112233"),
            ("ppt/theme/theme1.xml", "Calibri Light", "Georgia"),
        ],
    );
    let mut s = session(dst);
    let op = json!({"op": "import_slide", "source": src, "slide": 1, "appearance": "keep_look"});
    let r = refused(&s, op.clone());
    assert_eq!(r.kind, RefusalKind::TargetNotFound);
    assert_eq!(r.options[0].ops[0]["layout"], "Title and Content");
    commit(&mut s, r.options[0].ops[0].clone());
    let xml = part_text(&s, "ppt/slides/slide2.xml");
    assert!(xml.contains(r#"<a:srgbClr val="4472C4"/>"#), "{xml}");
    assert!(
        xml.contains(r#"<a:latin typeface="Calibri Light"/>"#),
        "{xml}"
    );
    assert!(!xml.contains("schemeClr"), "{xml}");
    // the title inherited its place from the source master
    assert!(xml.contains(r#"<a:off x="838200" y="365125"/>"#), "{xml}");
    assert!(!xml.contains("<p:ph"));
    reopen(&s);
}

#[test]
fn links_between_appended_slides_keep_working_and_others_are_removed() {
    let dir = tempfile::tempdir().unwrap();
    let link = r#"<a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId7" action="ppaction://hlinksldjump"/></a:rPr><a:t>See the map</a:t></a:r></a:p>"#;
    let src = deck()
        .slide_with(&sp(2, "Jump", link), &[("rId7", "slide", "slide2.xml")])
        .slide(&sp(2, "Map", &para("Trail map")))
        .build();
    let src = write(dir.path(), "trails.pptx", &src);
    let dst = deck().slide(&sp(2, "Note", &para("Cover"))).build();

    let mut s = session(dst.clone());
    commit(
        &mut s,
        json!({"op": "append_deck", "source": src, "appearance": "source_template"}),
    );
    let out = saved(&s);
    let rels = rels_of(&out, "ppt/slides/slide2.xml");
    assert!(rels.contains(r#"Target="slide3.xml""#), "{rels}");
    let xml = part_text(&s, "ppt/slides/slide2.xml");
    let rid = xml
        .split("hlinkClick r:id=\"")
        .nth(1)
        .unwrap()
        .split('"')
        .next()
        .unwrap();
    assert!(rels.contains(&format!("Id=\"{rid}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide\"")), "{rels} {rid}");
    reopen(&s);

    let mut one = session(dst);
    let r = commit(
        &mut one,
        json!({"op": "import_slide", "source": src, "slide": 1, "appearance": "source_template"}),
    );
    assert!(!part_text(&one, "ppt/slides/slide2.xml").contains("hlinkClick"));
    assert!(part_text(&one, "ppt/slides/slide2.xml").contains("See the map"));
    assert!(
        r.warnings.iter().any(|w| w.contains("link")),
        "{:?}",
        r.warnings
    );
    reopen(&one);
}

#[test]
fn a_picture_identical_to_one_here_is_shared_and_notes_get_a_notes_master() {
    let dir = tempfile::tempdir().unwrap();
    let src = deck()
        .slide_with(
            &pic(4, "Logo", "rId2"),
            &[("rId2", "image", "../media/image1.png")],
        )
        .notes(&para("Mention the logo."))
        .part("ppt/media/image1.png", "image/png", PNG, &[])
        .build();
    let src = write(dir.path(), "brand.pptx", &src);
    let dst = deck()
        .without_notes_master()
        .slide_with(
            &pic(4, "Mark", "rId2"),
            &[("rId2", "image", "../media/image7.png")],
        )
        .part("ppt/media/image7.png", "image/png", PNG, &[])
        .build();
    let mut s = session(dst);
    let r = commit(
        &mut s,
        json!({"op": "import_slide", "source": src, "slide": "s1", "appearance": "destination_layout"}),
    );
    let out = saved(&s);
    let pngs = parts(&out).keys().filter(|k| k.ends_with(".png")).count();
    assert_eq!(pngs, 1, "the picture is shared");
    assert!(rels_of(&out, "ppt/slides/slide2.xml").contains("../media/image7.png"));
    assert!(r.items.iter().any(|i| i.what == "notes_master_added"));
    assert!(part_text(&s, "ppt/presentation.xml").contains("<p:notesMasterIdLst>"));
    let notes = s.engine().read("s2/notes", 0, 0).unwrap().to_string();
    assert!(notes.contains("Mention the logo."), "{notes}");
    reopen(&s);
}

#[test]
fn after_puts_the_slide_in_the_middle_and_in_that_slide_section() {
    let dir = tempfile::tempdir().unwrap();
    let src = deck()
        .slide(&ph(2, "Title 1", "title", None, &para("Pollinators")))
        .build();
    let src = write(dir.path(), "bees.pptx", &src);
    let dst = deck()
        .slide(&ph(2, "Title 1", "title", None, &para("One")))
        .slide(&ph(2, "Title 1", "title", None, &para("Two")))
        .slide(&ph(2, "Title 1", "title", None, &para("Three")))
        .sections(r#"<p14:section name="Start" id="{11111111-1111-4111-8111-111111111111}"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section><p14:section name="Rest" id="{22222222-2222-4222-8222-222222222222}"><p14:sldIdLst><p14:sldId id="257"/><p14:sldId id="258"/></p14:sldIdLst></p14:section>"#)
        .build();
    let mut s = session(dst);
    let r = commit(
        &mut s,
        json!({"op": "import_slide", "source": src, "slide": 1, "appearance": "source_template", "after": "One"}),
    );
    assert!(r
        .items
        .iter()
        .any(|i| i.what == "slide_imported" && i.location == "s2"));
    let shifted: Vec<_> = r
        .items
        .iter()
        .filter(|i| i.cause == Cause::Shifted)
        .collect();
    assert_eq!(shifted.len(), 2);
    let pres = part_text(&s, "ppt/presentation.xml");
    assert!(pres.contains(r#"<p14:sldId id="256"/><p14:sldId id="259"/></p14:sldIdLst></p14:section><p14:section name="Rest""#), "{pres}");
    let titles = s.engine().read("slides", 0, 0).unwrap().to_string();
    assert!(titles.find("One").unwrap() < titles.find("Pollinators").unwrap());
    assert!(titles.find("Pollinators").unwrap() < titles.find("Two").unwrap());
    reopen(&s);
}

#[test]
fn refusals_name_the_fix() {
    let dir = tempfile::tempdir().unwrap();
    let src = deck()
        .slide(&ph(2, "Title 1", "title", None, &para("Seed bank")))
        .build();
    let dst = deck().slide(&sp(2, "Note", &para("Cover"))).build();
    let srcp = write(dir.path(), "seeds.pptx", &src);
    let s = session(dst.clone());

    let r = refused(
        &s,
        json!({"op": "import_slide", "source": srcp, "slide": 1, "appearance": "keep_formatting"}),
    );
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    assert_eq!(r.options.len(), 3);
    let r = refused(
        &s,
        json!({"op": "import_slide", "source": srcp, "slide": 1, "appearance": "source_template", "layout": "Title and Content"}),
    );
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    assert!(r.options[0].ops[0].get("layout").is_none());
    let r = refused(
        &s,
        json!({"op": "import_slide", "source": srcp, "slide": 1, "appearance": "keep_look", "placeholders": {"Title 1": "none"}}),
    );
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    let r = refused(
        &s,
        json!({"op": "import_slide", "source": srcp, "slide": "Seed vault", "appearance": "source_template"}),
    );
    assert_eq!(r.kind, RefusalKind::TargetNotFound);
    assert!(r.why.contains("source deck"), "{}", r.why);
    assert_eq!(r.options[0].ops[0]["slide"], "s1");
    let r = refused(
        &s,
        json!({"op": "import_slide", "source": dir.path().join("missing.pptx").display().to_string(), "slide": 1, "appearance": "source_template"}),
    );
    assert!(r.why.contains("could not be opened"), "{}", r.why);
    let same = write(dir.path(), "same.pptx", &dst);
    let r = refused(
        &s,
        json!({"op": "append_deck", "source": same, "appearance": "source_template"}),
    );
    assert!(r.why.contains("this deck itself"), "{}", r.why);
    let r = refused(
        &s,
        json!({"op": "import_slide", "source": srcp, "slide": 1, "appearance": "destination_layout", "layout": "Comparison"}),
    );
    assert_eq!(r.kind, RefusalKind::TargetNotFound);
    assert_eq!(r.options[0].ops[0]["layout"], "Title and Content");
}

#[test]
fn a_placeholder_without_a_slot_on_the_layout_is_refused_with_none() {
    let dir = tempfile::tempdir().unwrap();
    let src = deck()
        .slide(&format!(
            "{}{}",
            ph(2, "Title 1", "title", None, &para("Ferns")),
            ph(3, "Caption 2", "pic", Some(13), &para("Fronds"))
        ))
        .build();
    let src = write(dir.path(), "ferns.pptx", &src);
    let dst = deck().slide(&sp(2, "Note", &para("Cover"))).build();
    let mut s = session(dst);
    // the picture placeholder fits the layout's content placeholder (same
    // family); the title its title
    commit(
        &mut s,
        json!({"op": "import_slide", "source": src, "slide": 1, "appearance": "destination_layout"}),
    );
    let xml = part_text(&s, "ppt/slides/slide2.xml");
    assert!(xml.contains(r#"<p:ph type="body" idx="1"/>"#), "{xml}");
    reopen(&s);

    let src2 = deck()
        .slide(&format!(
            "{}{}{}",
            ph(2, "Title 1", "title", None, &para("Mosses")),
            ph(3, "Left", "body", Some(1), &para("Damp")),
            ph(4, "Right", "body", Some(2), &para("Shade"))
        ))
        .build();
    let src2 = write(dir.path(), "mosses.pptx", &src2);
    let r = refused(
        &s,
        json!({"op": "import_slide", "source": src2, "slide": 1, "appearance": "destination_layout"}),
    );
    assert_eq!(r.kind, RefusalKind::TargetNotFound, "{}", r.why);
    let last = r.options.last().unwrap();
    assert_eq!(last.ops[0]["placeholders"], json!({"Right": "none"}));
    commit(&mut s, last.ops[0].clone());
    let xml = part_text(&s, "ppt/slides/slide3.xml");
    assert_eq!(xml.matches("<p:ph").count(), 2);
    reopen(&s);
}
