//! Agent E: effective formatting (`read format:ADDRESS`), `freeze_autofit`
//! and deck comparison (`compare_decks`).

mod common;

use common::*;
use lumeo_core::{Package, RefusalKind};
use serde_json::{json, Value};

/// Replace text in parts of a built deck: (part, find, replace).
fn patch(bytes: Vec<u8>, edits: &[(&str, &str, &str)]) -> Vec<u8> {
    let mut pkg = Package::open_bytes(bytes).unwrap();
    for (part, find, with) in edits {
        let s = pkg.part_str(part).unwrap();
        assert!(s.contains(find), "{part} has no {find}");
        pkg.set_part(part, s.replacen(find, with, 1).into_bytes())
            .unwrap();
    }
    pkg.to_bytes().unwrap()
}

const MASTER: &str = "ppt/slideMasters/slideMaster1.xml";
const LAYOUT: &str = "ppt/slideLayouts/slideLayout1.xml";
const SLIDE: &str = "ppt/slides/slide1.xml";

/// A body placeholder whose text inherits from the layout, the master's
/// body style and the theme, on a slide that remaps tx1; a text box with a
/// shape style; a text box in a system color.
fn styled_deck() -> Vec<u8> {
    let body = ph(
        4,
        "Ferry notes",
        "body",
        Some(1),
        r#"<a:p><a:r><a:rPr lang="en-US"/><a:t>Ferry timetable</a:t></a:r></a:p><a:p><a:pPr lvl="1"/><a:r><a:rPr lang="en-US"/><a:t>Pier repairs</a:t></a:r></a:p><a:p><a:pPr lvl="1"/><a:r><a:rPr lang="en-US" sz="3000"/><a:t>Dredging</a:t></a:r></a:p><a:p><a:pPr lvl="1"/></a:p><a:p><a:pPr lvl="1"/><a:r><a:rPr lang="en-US"/><a:t>Harbor </a:t></a:r><a:r><a:rPr lang="en-US" b="1"/><a:t>lights</a:t></a:r></a:p>"#,
    );
    let styled = r#"<p:sp><p:nvSpPr><p:cNvPr id="5" name="Tide badge"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="100" y="100"/><a:ext cx="1000" cy="1000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:style><a:lnRef idx="2"><a:schemeClr val="accent6"/></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="major"><a:schemeClr val="lt1"/></a:fontRef></p:style><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>High tide</a:t></a:r></a:p></p:txBody></p:sp>"#;
    let system = sp(
        6,
        "Buoy legend",
        r#"<a:p><a:r><a:rPr lang="en-US"><a:solidFill><a:sysClr val="windowText" lastClr="000000"/></a:solidFill><a:latin typeface="+mj-cs"/></a:rPr><a:t>Red buoys mark the channel</a:t></a:r></a:p>"#,
    );
    let bytes = deck().slide(&format!("{body}{styled}{system}")).build();
    patch(
        bytes,
        &[
            (
                MASTER,
                "</p:sldLayoutIdLst>",
                r#"</p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="4000"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:buFont typeface="Arial"/><a:buChar char="–"/><a:defRPr sz="2800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr><a:lvl2pPr><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:buSzPct val="50000"/><a:buAutoNum type="alphaLcParenR" startAt="2"/><a:defRPr sz="2000"><a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl2pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr></p:otherStyle></p:txStyles>"#,
            ),
            (
                LAYOUT,
                r#"<p:cNvPr id="3" name="Content Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr>"#,
                r#"<p:cNvPr id="3" name="Content Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:solidFill><a:srgbClr val="FAFAF0"/></a:solidFill>"#,
            ),
            (
                LAYOUT,
                "<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp></p:spTree>",
                r#"<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="2400"/></a:lvl1pPr></a:lstStyle><a:p/></p:txBody></p:sp></p:spTree>"#,
            ),
            (
                SLIDE,
                "</p:cSld>",
                r#"</p:cSld><p:clrMapOvr><a:overrideClrMapping bg1="lt1" tx1="dk2" bg2="lt2" tx2="dk1" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>"#,
            ),
        ],
    )
}

fn read(s: &lumeo_core::Session, target: &str) -> Value {
    s.engine().read(target, 0, 0).unwrap()
}

#[test]
fn paragraphs_resolve_through_layout_master_theme_and_color_map() {
    let s = session(styled_deck());
    let v = read(&s, "format:s1/shape:4");
    let p = &v["paragraphs"];
    // level 1: size from the layout, font and color from the master's body
    // style, tx1 shown through the slide's override as dk2
    assert_eq!(p[0]["size_pt"], 24.0, "{v:#}");
    assert!(p[0]["from"]["size_pt"]
        .as_str()
        .unwrap()
        .starts_with("layout:Title and Content/shape:3"));
    assert_eq!(p[0]["font"], "Calibri");
    assert_eq!(p[0]["color_rgb"], "1F2A44");
    assert!(p[0]["color"]["via"]
        .as_str()
        .unwrap()
        .contains("tx1 -> dk2"));
    assert_eq!(
        p[0]["bullet"],
        json!({"kind": "character", "marker": "–", "font": "Arial", "size_pt": 24.0, "color_rgb": "1F2A44", "from": p[0]["bullet"]["from"]})
    );
    // level 2: accent2 darker 25% (what PowerPoint's palette shows: C55A11),
    // numbered from b), half the text size, the master's line spacing
    assert_eq!(p[1]["color_rgb"], "C55A11");
    assert_eq!(p[1]["bullet"]["kind"], "numbered");
    assert_eq!(p[1]["bullet"]["marker"], "b)");
    assert_eq!(p[1]["bullet"]["label"], "b)");
    assert_eq!(p[1]["bullet"]["size_pt"], 10.0);
    assert_eq!(p[1]["line_spacing"]["percent"], 90.0);
    // the run's own size, and the bullet follows it
    assert_eq!(p[2]["size_pt"], 30.0);
    assert_eq!(p[2]["bullet"]["label"], "c)");
    assert_eq!(p[2]["bullet"]["size_pt"], 15.0);
    // an empty paragraph does not interrupt the numbering
    assert_eq!(p[4]["bullet"]["label"], "d)");
    assert_eq!(p[4]["bullet"]["marker"], "b)");
    // mixed runs: bold differs, the runs are listed
    assert_eq!(p[4]["mixed"], json!(["bold"]));
    assert_eq!(p[4]["runs"][1]["text"], "lights");
    assert_eq!(p[4]["runs"][1]["bold"], true);
    // the placeholder's fill comes from the layout placeholder
    assert_eq!(v["fill"]["rgb"], "FAFAF0");
    assert!(v["fill"]["from"].as_str().unwrap().starts_with("layout:"));
    // one paragraph
    let one = read(&s, "format:s1/shape:4/p2");
    assert_eq!(one["bullet"]["label"], "b)");
}

#[test]
fn style_references_and_system_colors() {
    let s = session(styled_deck());
    let v = read(&s, "format:s1/shape:5");
    assert_eq!(v["fill"]["type"], "solid");
    assert_eq!(v["fill"]["rgb"], "4472C4");
    assert!(v["fill"]["from"].as_str().unwrap().contains("fillRef"));
    assert_eq!(v["line"]["rgb"], "70AD47");
    assert_eq!(v["line"]["width_pt"], 1.0);
    // text: the style's font reference (major font, lt1)
    let p = &v["paragraphs"][0];
    assert_eq!(p["font"], "Calibri Light");
    assert_eq!(p["color_rgb"], "FFFFFF");
    assert_eq!(p["size_pt"], 14.0, "otherStyle");
    let v = read(&s, "format:s1/shape:6");
    let p = &v["paragraphs"][0];
    assert_eq!(p["color_rgb"], Value::Null);
    assert_eq!(p["color"]["last_rgb"], "000000");
    assert!(p["color"]["why"].as_str().unwrap().contains("system color"));
    assert_eq!(p["font"], Value::Null, "the theme names no major cs font");
    assert_eq!(p["bullet"]["kind"], "none");
    assert_eq!(v["fill"]["type"], "none");
    // the whole slide, paged
    let all = read(&s, "format:s1");
    assert_eq!(all["total"], 3);
    // a bad address is refused with a usable message
    let r = s.engine().read("format:shape 4", 0, 0).unwrap_err();
    assert_eq!(r.kind, RefusalKind::InvalidOp);
}

#[test]
fn template_audit_fixture_reads_like_powerpoint_shows_it() {
    let s = open_corpus("pptx--template-format-audit--account-template.pptx");
    let v = read(&s, "format:s1/shape:3");
    let p = &v["paragraphs"];
    assert_eq!(p[0]["color_rgb"], "2E5B9A");
    assert_eq!(p[0]["bullet"]["font"], "Aptos Display");
    assert_eq!(p[0]["bullet"]["size_pt"], 18.7);
    assert_eq!(p[1]["bullet"]["marker"], "3.");
    assert_eq!(p[1]["bullet"]["size_pt"], 16.0);
    assert_eq!(p[2]["color_rgb"], "2F6F52");
    let v = read(&s, "format:s2/shape:5");
    assert_eq!(v["fill"]["rgb"], "E5EDF0");
    assert_eq!(v["line"]["rgb"], "7A2455");
    let v = read(&s, "format:s2/shape:7");
    assert_eq!(v["fill"]["type"], "gradient");
    assert_eq!(v["fill"]["rgb"], Value::Null);
    assert_eq!(v["line"]["type"], "none");
}

/// A shrink-on-overflow text box: two paragraphs, one with its own line
/// spacing, runs with and without sizes, a field and a line break.
fn shrunk_deck(fit: &str) -> Vec<u8> {
    let paras = r#"<a:p><a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-US" sz="2000" b="1"/><a:t>Tide tables</a:t></a:r><a:br><a:rPr lang="en-US" sz="2000"/></a:br><a:r><a:rPr lang="en-US"/><a:t>for the outer harbor</a:t></a:r></a:p><a:p><a:fld id="{5C1D2E3F-0000-4000-8000-000000000001}" type="slidenum"><a:rPr lang="en-US" sz="1800"/><a:t>1</a:t></a:fld><a:r><a:t> berths</a:t></a:r></a:p>"#;
    let box_ =
        sp(4, "Tide notes", paras).replace("<a:bodyPr/>", &format!("<a:bodyPr>{fit}</a:bodyPr>"));
    let other = sp(5, "Berth list", &para("North quay"));
    let bytes = deck().slide(&format!("{box_}{other}")).build();
    patch(
        bytes,
        &[(
            MASTER,
            "</p:sldLayoutIdLst>",
            r#"</p:sldLayoutIdLst><p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle><a:lvl1pPr><a:defRPr sz="1600"/></a:lvl1pPr></p:otherStyle></p:txStyles>"#,
        )],
    )
}

#[test]
fn freeze_autofit_writes_the_shown_sizes_and_spacing() {
    let before = shrunk_deck(r#"<a:normAutofit fontScale="50000" lnSpcReduction="10000"/>"#);
    let mut s = session(before.clone());
    let r = commit(
        &mut s,
        json!({"op": "freeze_autofit", "target": {"slide": "s1", "shape": "Tide notes"}, "min_size": "9pt"}),
    );
    let xml = part_text(&s, SLIDE);
    assert!(
        xml.contains("<a:noAutofit/>") && !xml.contains("normAutofit"),
        "{xml}"
    );
    // 20 pt shown at 50% -> 10; the inherited 16 pt -> 8, raised to the 9 pt minimum
    assert!(
        xml.contains(r#"<a:rPr lang="en-US" sz="1000" b="1"/>"#),
        "{xml}"
    );
    assert!(xml.contains(r#"<a:br><a:rPr lang="en-US" sz="1000"/></a:br>"#));
    assert!(xml.contains(r#"<a:r><a:rPr lang="en-US" sz="900"/><a:t>for the outer harbor"#));
    // the field (18 -> 9) and a run without rPr (16 -> 9)
    assert!(xml.contains(r#"<a:rPr lang="en-US" sz="900"/><a:t>1</a:t></a:fld>"#));
    assert!(
        xml.contains(r#"<a:r><a:rPr sz="900"/><a:t> berths</a:t></a:r>"#),
        "{xml}"
    );
    // line spacing: 150% less 10% = 135%; the default 100% -> 90%
    assert!(xml.contains(r#"<a:lnSpc><a:spcPct val="135000"/></a:lnSpc>"#));
    assert!(
        xml.contains(r#"<a:pPr><a:lnSpc><a:spcPct val="90000"/></a:lnSpc></a:pPr><a:fld"#),
        "{xml}"
    );
    // text, the other shape and every other part are unchanged
    assert!(xml.contains("Tide tables") && xml.contains(r#"<a:t>North quay</a:t>"#));
    let after = s.engine().to_bytes().unwrap();
    assert_eq!(changed_parts(&before, &after), vec![SLIDE.to_string()]);
    assert!(r.warnings.iter().any(|w| w.contains("raised to it")));
    assert!(r.items.iter().any(|i| i.what == "autofit"));
    let again = reopen(&s);
    let v = read(&again, "format:s1/shape:4");
    assert_eq!(v["text_fit"]["mode"], "none");
    assert_eq!(v["paragraphs"][0]["line_spacing"]["percent"], 135.0);
}

#[test]
fn freeze_autofit_never_raises_text_above_its_unshrunk_size() {
    let before = shrunk_deck(r#"<a:normAutofit/>"#);
    let mut s = session(before);
    commit(
        &mut s,
        json!({"op": "freeze_autofit", "target": "s1/shape:4", "min_size": 30}),
    );
    let xml = part_text(&s, SLIDE);
    // at 100% nothing shrank: sizes stay what they were (written down), and
    // the line spacing is not touched
    assert!(xml.contains(r#"sz="2000" b="1""#));
    assert!(xml.contains(r#"<a:rPr lang="en-US" sz="1600"/><a:t>for the outer harbor"#));
    assert!(xml.contains(r#"<a:spcPct val="150000"/>"#));
    assert!(!xml.contains("90000"));
}

#[test]
fn freeze_autofit_refusals() {
    let s = session(shrunk_deck("<a:noAutofit/>"));
    let r = refused(&s, json!({"op": "freeze_autofit", "target": "s1/shape:4"}));
    assert_eq!(r.kind, RefusalKind::InvalidOp);
    assert!(r.why.contains("already does not autofit"), "{}", r.why);
    let r = refused(
        &s,
        json!({"op": "freeze_autofit", "target": "s1/shape:4", "min_size": "big"}),
    );
    assert!(r.location.as_deref().unwrap().ends_with("min_size"));
    // exact line spacing with a reduction: not guessed
    let s = session(
        shrunk_deck(r#"<a:normAutofit fontScale="80000" lnSpcReduction="10000"/>"#)
            .replace_bytes(r#"<a:spcPct val="150000"/>"#, r#"<a:spcPts val="2400"/>"#),
    );
    let r = refused(&s, json!({"op": "freeze_autofit", "target": "s1/shape:4"}));
    assert_eq!(r.kind, RefusalKind::UnsupportedStructure);
    // a group: one option per member with text
    let g = grp(
        7,
        "Tide group",
        0,
        0,
        914400,
        914400,
        &sp(8, "Inner", &para("Slack water")).replace(
            "<a:bodyPr/>",
            "<a:bodyPr><a:normAutofit fontScale=\"90000\"/></a:bodyPr>",
        ),
    );
    let s = session(deck().slide(&g).build());
    let r = refused(&s, json!({"op": "freeze_autofit", "target": "s1/shape:7"}));
    assert_eq!(r.options[0].ops[0]["target"], "s1/shape:8");
}

trait ReplaceBytes {
    fn replace_bytes(self, find: &str, with: &str) -> Vec<u8>;
}

impl ReplaceBytes for Vec<u8> {
    fn replace_bytes(self, find: &str, with: &str) -> Vec<u8> {
        patch(self, &[(SLIDE, find, with)])
    }
}

/// Two slides: a heading text box and a body text box each; the second
/// slide has two overlapping boxes and notes.
fn review_deck(order: [&str; 2], body: &str, overlap_front: &str) -> Vec<u8> {
    let heading = |id: u32, t: &str| sp(id, "Heading", &para(t));
    let s1 = format!("{}{}", heading(2, "Harbor plan"), sp(3, "Summary", body));
    let a = sp(4, "Map", &para("Map")).replace(
        r#"<a:off x="914400" y="1828800"/>"#,
        r#"<a:off x="914400" y="914400"/>"#,
    );
    let b = sp(5, "Legend", &para("Legend")).replace(
        r#"<a:off x="914400" y="2286000"/>"#,
        r#"<a:off x="914400" y="1000000"/>"#,
    );
    let (back, front) = if overlap_front == "Legend" {
        (a, b)
    } else {
        (b, a)
    };
    let s2 = format!("{}{back}{front}", heading(2, "Dredging"));
    let bytes = deck()
        .slide(&s1)
        .slide(&s2)
        .notes(&para("Ask the pilots"))
        .build();
    if order == ["s1", "s2"] {
        return bytes;
    }
    patch(
        bytes,
        &[(
            "ppt/presentation.xml",
            r#"<p:sldId id="256" r:id="rId10"/><p:sldId id="257" r:id="rId11"/>"#,
            r#"<p:sldId id="257" r:id="rId11"/><p:sldId id="256" r:id="rId10"/>"#,
        )],
    )
}

#[test]
fn compare_decks_reports_what_a_reviewer_sees() {
    let before = review_deck(["s1", "s2"], &para("Berths open in May"), "Legend");
    let after = review_deck(
        ["s2", "s1"],
        r#"<a:p><a:r><a:rPr lang="en-US"/><a:t>Berths open </a:t></a:r><a:r><a:rPr lang="en-US"/><a:t>in June</a:t></a:r></a:p>"#,
        "Map",
    );
    let v = lumeo_pptx::compare_decks(&engine(before.clone()), &engine(after)).unwrap();
    let kinds: Vec<&str> = v["changes"]
        .as_array()
        .unwrap()
        .iter()
        .map(|c| c["kind"].as_str().unwrap())
        .collect();
    // slide changes follow the show order of the deck after
    assert_eq!(kinds, ["slide_order", "stacking", "text"], "{v:#}");
    let c = &v["changes"];
    assert_eq!(c[0]["before"], json!(["Harbor plan", "Dredging"]));
    assert_eq!(c[0]["after"], json!(["Dredging", "Harbor plan"]));
    assert_eq!(c[1]["slide_title"], "Dredging");
    assert_eq!(c[1]["overlapping_pairs"], json!([[5, 4]]));
    assert_eq!(c[2]["slide_title"], "Harbor plan");
    assert_eq!(c[2]["slide"], "s2");
    assert_eq!(c[2]["shape_id"], 3);
    assert_eq!(c[2]["before"], json!(["Berths open in May"]));
    assert_eq!(c[2]["after"], json!(["Berths open in June"]));
    // the same deck: nothing
    let same = lumeo_pptx::compare_decks(&engine(before.clone()), &engine(before)).unwrap();
    assert_eq!(same["same_content"], true);
    assert_eq!(same["not_shown"], json!([]));
}

#[test]
fn compare_decks_sets_aside_what_does_not_show() {
    let before = deck()
        .slide(&format!(
            "{}{}{}",
            sp(2, "Heading", &para("Harbor plan")),
            sp(3, "Summary", &para("Berths open in May")),
            sp(4, "Footer", &para("Draft")),
        ))
        .notes(&para("Ask the pilots"))
        .build();
    // renamed, re-split into runs, reordered (they do not overlap), notes edited,
    // a bullet added to the footer
    let after = patch(
        before.clone(),
        &[
            (SLIDE, r#"name="Summary"/>"#, r#"name="Opening summary"/>"#),
            (
                SLIDE,
                r#"<a:r><a:rPr lang="en-US"/><a:t>Berths open in May</a:t></a:r>"#,
                r#"<a:r><a:rPr lang="en-US"/><a:t>Berths open </a:t></a:r><a:r><a:rPr lang="en-US"/><a:t>in May</a:t></a:r>"#,
            ),
            (
                SLIDE,
                r#"<a:p><a:r><a:rPr lang="en-US"/><a:t>Draft</a:t></a:r></a:p>"#,
                r#"<a:p><a:pPr><a:buChar char="•"/></a:pPr><a:r><a:rPr lang="en-US"/><a:t>Draft</a:t></a:r></a:p>"#,
            ),
            (
                "ppt/notesSlides/notesSlide1.xml",
                "Ask the pilots",
                "Ask the harbor master",
            ),
        ],
    );
    let v = lumeo_pptx::compare_decks(&engine(before), &engine(after)).unwrap();
    let kinds: Vec<&str> = v["changes"]
        .as_array()
        .unwrap()
        .iter()
        .map(|c| c["kind"].as_str().unwrap())
        .collect();
    assert_eq!(kinds, ["notes", "list"], "{v:#}");
    assert_eq!(v["changes"][0]["after"], "Ask the harbor master");
    assert_eq!(v["changes"][1]["before"][0]["kind"], "none");
    assert_eq!(v["changes"][1]["after"][0]["kind"], "character");
    assert_eq!(v["changes"][1]["after"][0]["marker"], "•");
    let hidden: Vec<&str> = v["not_shown"]
        .as_array()
        .unwrap()
        .iter()
        .map(|c| c["kind"].as_str().unwrap())
        .collect();
    assert_eq!(hidden, ["renamed", "runs_resplit"], "{v:#}");
}

#[test]
fn handoff_fixture_has_no_visible_change() {
    let a = std::fs::read(corpus("pptx--revision-review--handoff-before.pptx")).unwrap();
    let b = std::fs::read(corpus("pptx--revision-review--handoff-after.pptx")).unwrap();
    let v = lumeo_pptx::compare_decks(&engine(a), &engine(b)).unwrap();
    assert_eq!(v["changes"], json!([]), "{v:#}");
    assert_eq!(v["not_shown"].as_array().unwrap().len(), 3);
    assert_eq!(v["slides_after"][0]["title"], "Account coverage");
}
