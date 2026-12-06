//! add_slide on a layout no other slide uses: the warning compares the new
//! slide's title and body with the deck's reference slide and gives the
//! duplicate_slide + set_text ops that copy its look.

mod common;
use common::*;
use lumeo_core::{FormatEngine, Package, Session};
use lumeo_pptx::names::rel;
use serde_json::{json, Value};

const MASTER: &str = "ppt/slideMasters/slideMaster1.xml";
const LAYOUT2: &str = "ppt/slideLayouts/slideLayout2.xml";
const CT_LAYOUT: &str =
    "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml";

/// The master's text styles: titles in the major font at 44 pt, body text
/// in the minor font at 28 pt with character bullets.
const TX_STYLES: &str = r#"<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="4400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr marL="228600" indent="-228600"><a:buFont typeface="Arial"/><a:buChar char="&#8226;"/><a:defRPr sz="2800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:otherStyle></p:txStyles>"#;

/// A paragraph with explicit run formatting (Arial, this size, dark blue,
/// bold or not) and no bullet.
fn explicit(text: &str, size: u32, bold: bool) -> String {
    format!(
        r#"<a:p><a:pPr marL="0" indent="0"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="{}"{}><a:solidFill><a:srgbClr val="1F2A44"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>{text}</a:t></a:r></a:p>"#,
        size * 100,
        if bold { r#" b="1""# } else { "" }
    )
}

fn title(text: &str) -> String {
    ph(2, "Title 1", "title", None, &explicit(text, 28, true))
}

fn text_box(id: u32, name: &str, lines: &[&str]) -> String {
    let paras: String = lines.iter().map(|l| explicit(l, 22, false)).collect();
    sp(id, name, &paras)
}

/// A deck whose slides use these shapes, all on a "Title Only" layout,
/// with an unused "Title and Content" layout (the common deck's layout 1)
/// whose body follows the master's bulleted body style.
fn on_title_only(slides: &[String]) -> Vec<u8> {
    let mut d = deck();
    for s in slides {
        d = d.slide(s);
    }
    let mut e = engine(d.build());
    let xml = format!(
        r#"{XML}<p:sldLayout {NS} type="titleOnly"><p:cSld name="Title Only"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"#,
        ph(2, "Title 1", "title", None, "<a:p/>")
    );
    e.add_part(LAYOUT2, xml.into_bytes(), CT_LAYOUT).unwrap();
    e.add_rel(LAYOUT2, rel::SLIDE_MASTER, MASTER, false)
        .unwrap();
    let rid = e
        .add_rel(MASTER, rel::SLIDE_LAYOUT, LAYOUT2, false)
        .unwrap();
    for n in 1..=slides.len() {
        let part = format!("ppt/slides/slide{n}.xml");
        e.retarget_rel(&part, "rId1", LAYOUT2).unwrap();
    }
    e.flush().unwrap();
    let mut pkg = Package::open_bytes(e.to_bytes().unwrap()).unwrap();
    let m = pkg.part_str(MASTER).unwrap();
    let m = m
        .replace(
            r#"<p:sldLayoutId id="2147483649" r:id="rId1"/>"#,
            &format!(
                r#"<p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="{rid}"/>"#
            ),
        )
        .replace("</p:sldMaster>", &format!("{TX_STYLES}</p:sldMaster>"));
    pkg.set_part(MASTER, m.into_bytes()).unwrap();
    pkg.to_bytes().unwrap()
}

/// A cover with two text boxes, then two slides with a title and one text
/// box (the reference is the first of those, s2).
fn styled_deck() -> Vec<u8> {
    on_title_only(&[
        format!(
            "{}{}{}",
            title("Harbor review"),
            text_box(3, "Presenter", &["Dock office"]),
            text_box(4, "Date line", &["Spring season"]),
        ),
        format!(
            "{}{}",
            title("Berth plan"),
            text_box(3, "Summary", &["Three berths open", "Two under repair"])
        ),
        format!(
            "{}{}",
            title("Tug crews"),
            text_box(3, "Summary", &["Four crews on call"])
        ),
    ])
}

/// What the warning compares, read back through `read format:`.
fn look(s: &Session, at: &str) -> Value {
    let v = s.engine().read(&format!("format:{at}"), 0, 0).unwrap();
    let p = &v["paragraphs"][0];
    json!([
        p["font"],
        p["size_pt"],
        p["color_rgb"],
        p["bold"],
        p["bullet"]["kind"]
    ])
}

fn texts(s: &Session, at: &str) -> Vec<String> {
    s.engine().read(at, 0, 0).unwrap()["paragraphs"]
        .as_array()
        .unwrap()
        .iter()
        .map(|p| p["text"].as_str().unwrap().to_string())
        .collect()
}

/// Every op in the warnings that carry ops, in order.
fn advised_ops(warnings: &[String]) -> Vec<Value> {
    let mut ops = vec![];
    for w in warnings
        .iter()
        .filter(|w| w.starts_with("instead of this add_slide"))
    {
        let (_, json) = w.split_once(": ").unwrap();
        match serde_json::from_str::<Value>(json).unwrap() {
            Value::Array(a) => ops.extend(a),
            one => ops.push(one),
        }
    }
    ops
}

#[test]
fn a_slide_on_an_unused_layout_that_looks_different_gets_the_differences_and_the_ops() {
    let base = styled_deck();
    let mut s = session(base.clone());
    let r = commit(
        &mut s,
        json!({"op": "add_slide", "layout": "Title and Content", "title": "Ferry timetable", "body": ["Morning crossings", "Evening crossings"], "after": "s2"}),
    );
    let w: Vec<String> = r
        .warnings
        .iter()
        .filter(|w| !w.starts_with("new revision"))
        .cloned()
        .collect();
    println!("{w:#?}");
    assert_eq!(w.len(), 2, "{w:#?}");
    assert!(w.iter().all(|x| x.chars().count() <= 400), "{w:#?}");
    assert!(
        w[0].starts_with("no other slide uses layout 'Title and Content'"),
        "{w:#?}"
    );
    assert!(w[0].contains("s2 (\"Berth plan\")"), "{w:#?}");
    assert!(
        w[0].contains("title Calibri Light 44pt #000000 vs Arial 28pt #1F2A44 bold;"),
        "{w:#?}"
    );
    assert!(
        w[0].contains(
            "body Calibri 28pt #000000, bullets vs Arial 22pt #1F2A44, no bullets ('Summary')"
        ),
        "{w:#?}"
    );
    assert!(!w[0].contains("template's default look"), "{w:#?}");
    // the new slide really looks like that
    assert_eq!(
        look(&s, "s3/shape:3"),
        json!(["Calibri", 28.0, "000000", null, "character"])
    );
    let ops = advised_ops(&w);
    assert_eq!(
        ops,
        vec![
            json!({"op": "duplicate_slide", "slide": "s2", "position": 3}),
            json!({"op": "set_text", "target": "s3/shape:2", "text": "Ferry timetable"}),
            json!({"op": "set_text", "target": "s3/shape:3", "paragraphs": ["Morning crossings", "Evening crossings"]}),
        ]
    );
    // the ops, on the deck as it was, give a slide that looks like s2
    let mut alt = session(base);
    alt.plan(&ops).expect("the advised ops plan");
    commit(&mut alt, json!(ops));
    assert_eq!(texts(&alt, "s3/shape:2"), ["Ferry timetable"]);
    assert_eq!(
        texts(&alt, "s3/shape:3"),
        ["Morning crossings", "Evening crossings"]
    );
    for shape in ["shape:2", "shape:3"] {
        assert_eq!(
            look(&alt, &format!("s3/{shape}")),
            look(&alt, &format!("s2/{shape}")),
            "{shape}"
        );
    }
    assert_eq!(
        look(&alt, "s3/shape:3"),
        json!(["Arial", 22.0, "1F2A44", null, "none"])
    );
    reopen(&alt);
    reopen(&s);
}

#[test]
fn long_text_puts_each_advised_op_in_its_own_warning() {
    let base = styled_deck();
    let s = session(base.clone());
    let body: Vec<String> = (1..=6)
        .map(|i| format!("Crossing {i} leaves the north pier at the top of the hour"))
        .collect();
    let r = s
        .plan(&[json!({"op": "add_slide", "layout": "Title and Content", "body": body, "position": "end", "title": "Ferries"})])
        .unwrap();
    let w = &r.warnings;
    assert_eq!(w.len(), 4, "{w:#?}");
    assert!(w[1].contains("op 1 of 3"), "{w:#?}");
    let ops = advised_ops(w);
    assert_eq!(
        ops[0],
        json!({"op": "duplicate_slide", "slide": "s2", "position": 4})
    );
    assert_eq!(ops[2]["target"], "s4/shape:3");
    let mut alt = session(base);
    commit(&mut alt, json!(ops));
    assert_eq!(texts(&alt, "s4/shape:3"), body);
    assert_eq!(look(&alt, "s4/shape:3"), look(&alt, "s2/shape:3"));
}

#[test]
fn a_title_only_add_compares_only_the_title() {
    let s = session(styled_deck());
    let r = s
        .plan(&[json!({"op": "add_slide", "layout": "Title and Content", "title": "Ferries"})])
        .unwrap();
    let w = &r.warnings;
    assert_eq!(w.len(), 2, "{w:#?}");
    assert!(w[0].contains("title Calibri Light"), "{w:#?}");
    assert!(!w[0].contains("body "), "{w:#?}");
    assert_eq!(advised_ops(w).len(), 2, "{w:#?}");
}

#[test]
fn a_slide_on_an_unused_layout_that_already_matches_gets_no_warning() {
    // the deck's slides take their look from the master too: a title and a
    // body placeholder without formatting of their own
    let base = on_title_only(&[format!(
        "{}{}",
        ph(2, "Title 1", "title", None, &para("Berth plan")),
        ph(
            3,
            "Text Placeholder 2",
            "body",
            Some(1),
            &para("Three berths open")
        )
    )]);
    let s = session(base);
    let r = s
        .plan(&[json!({"op": "add_slide", "layout": "Title and Content", "title": "Ferries", "body": "Morning crossings"})])
        .unwrap();
    assert!(
        !r.warnings.iter().any(|w| w.contains("no other slide uses")),
        "{:#?}",
        r.warnings
    );
}

#[test]
fn without_a_reference_slide_the_general_warning_stays() {
    // slides with a title and no other text
    let base = on_title_only(&[title("Harbor review"), title("Questions")]);
    let s = session(base);
    let r = s
        .plan(&[json!({"op": "add_slide", "layout": "Title and Content", "title": "Ferries", "body": "Morning crossings"})])
        .unwrap();
    assert_eq!(r.warnings.len(), 1, "{:#?}", r.warnings);
    assert!(
        r.warnings[0]
            .starts_with("no other slide uses layout 'Title and Content' (they use 'Title Only')")
            && r.warnings[0].contains("duplicate_slide it and set_text its title and body"),
        "{:#?}",
        r.warnings
    );
}

#[test]
fn the_fallback_reference_is_the_first_titled_slide_and_its_largest_text_shape() {
    // no slide has exactly one other text shape: the first slide with a
    // title and text is the reference, its larger text box the body
    let big = text_box(4, "Details", &["Pier work in May"]).replace(
        r#"<a:ext cx="2743200" cy="457200"/>"#,
        r#"<a:ext cx="8000000" cy="3000000"/>"#,
    );
    let base = on_title_only(&[
        title("Harbor review"),
        format!(
            "{}{}{}",
            title("Berth plan"),
            text_box(3, "Caption", &["North quay"]),
            big
        ),
    ]);
    let s = session(base);
    let r = s
        .plan(&[json!({"op": "add_slide", "layout": "Title and Content", "title": "Ferries", "body": "Morning crossings"})])
        .unwrap();
    let w = &r.warnings;
    assert!(w[0].contains("s2 (\"Berth plan\")"), "{w:#?}");
    assert!(w[0].contains("('Details')"), "{w:#?}");
    let ops = advised_ops(w);
    assert_eq!(ops[2]["target"], "s3/shape:4");
}

#[test]
fn hidden_slides_and_title_slides_are_never_the_reference() {
    let cover = ph(
        2,
        "Title 1",
        "ctrTitle",
        None,
        &explicit("Harbor review", 40, true),
    );
    let base = on_title_only(&[
        format!("{cover}{}", text_box(3, "Subtitle", &["Spring season"])),
        format!(
            "{}{}",
            title("Old berth plan"),
            text_box(3, "Summary", &["Retired"])
        ),
        format!(
            "{}{}",
            title("Tug crews"),
            text_box(5, "Crew list", &["Four crews on call"])
        ),
    ]);
    let mut pkg = Package::open_bytes(base).unwrap();
    let hidden = pkg.part_str("ppt/slides/slide2.xml").unwrap().replacen(
        "<p:sld xmlns",
        r#"<p:sld show="0" xmlns"#,
        1,
    );
    pkg.set_part("ppt/slides/slide2.xml", hidden.into_bytes())
        .unwrap();
    let s = session(pkg.to_bytes().unwrap());
    let r = s
        .plan(&[json!({"op": "add_slide", "layout": "Title and Content", "title": "Ferries", "body": "Morning crossings"})])
        .unwrap();
    let w = &r.warnings;
    assert!(w[0].contains("s3 (\"Tug crews\")"), "{w:#?}");
    assert!(w[0].contains("('Crew list')"), "{w:#?}");
    let ops = advised_ops(w);
    assert_eq!(ops[0]["slide"], "s3");
    assert_eq!(ops[2]["target"], "s4/shape:5");
}
