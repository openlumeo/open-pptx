//! The part-graph copy machinery and the id allocators, used the way clone
//! slide, import slide and copy shape will use them.

mod common;
use common::*;
use lumeo_core::{FormatEngine, Session};
use lumeo_pptx::alloc::{next_slide_id, ShapeIds};
use lumeo_pptx::copy::{copy_graph, copy_rels_for, default_policy, CopyOptions, Edge, Policy};
use lumeo_pptx::names::{rel, NS_NONE, P, R};
use lumeo_pptx::pkg::remap_rids;
use lumeo_pptx::{shapes, PptxEngine};

const CT_CHART: &str = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";

fn source() -> Vec<u8> {
    deck()
        .slide_with(
            &format!(
                "{}{}{}",
                ph(2, "Title 1", "title", None, &para("Harbor volumes")),
                pic(4, "Logo", "rId2"),
                chart_frame(6, "Volumes", "rId4")
            ),
            &[
                ("rId2", "image", "../media/image1.png"),
                ("rId4", "chart", "../charts/chart1.xml"),
                ("rId5", "hyperlink", "https://example.com/harbor"),
            ],
        )
        .notes(&para("Read the volumes aloud."))
        .part("ppt/media/image1.png", "image/png", PNG, &[])
        .part(
            "ppt/charts/chart1.xml",
            CT_CHART,
            CHART.as_bytes(),
            &[("rId1", "package", "../embeddings/Book1.xlsx")],
        )
        .part(
            "ppt/embeddings/Book1.xlsx",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            XLSX,
            &[],
        )
        .build()
}

/// Register a copied slide part at the end of the show.
fn append_slide(e: &mut PptxEngine, part: &str) -> u32 {
    let main = e.main_part().to_string();
    let rid = e.add_rel(&main, rel::SLIDE, part, false).unwrap();
    let doc = e.doc_mut(&main).unwrap();
    let id = next_slide_id(doc).unwrap();
    let lst = doc.child(doc.root(), P, "sldIdLst").unwrap();
    let n = doc.new_element(lst, P, "sldId", "p");
    doc.set_attr(n, NS_NONE, "id", "", &id.to_string());
    doc.set_attr(n, R, "id", "r", &rid);
    doc.append(lst, n);
    e.flush().unwrap();
    id
}

#[test]
fn a_slide_copied_within_the_deck_gets_its_own_chart_and_notes_and_shares_its_picture() {
    let mut e = engine(source());
    let src = e.snapshot().unwrap();
    let policy = |edge: &Edge| default_policy(edge, true);
    let copied = copy_graph(
        &mut e,
        &src,
        "ppt/slides/slide1.xml",
        &CopyOptions {
            policy: &policy,
            dedup_binaries: false,
        },
    )
    .unwrap();
    assert_eq!(copied.root, "ppt/slides/slide2.xml");
    assert_eq!(
        copied.parts["ppt/charts/chart1.xml"],
        "ppt/charts/chart2.xml"
    );
    assert_eq!(
        copied.parts["ppt/embeddings/Book1.xlsx"],
        "ppt/embeddings/Book2.xlsx"
    );
    assert_eq!(
        copied.parts["ppt/notesSlides/notesSlide1.xml"],
        "ppt/notesSlides/notesSlide2.xml"
    );
    assert!(
        !copied.parts.contains_key("ppt/media/image1.png"),
        "pictures are shared"
    );
    let id = append_slide(&mut e, &copied.root);
    assert_eq!(id, 257);
    let pkg = e.package();
    let notes_rels = pkg
        .part_str("ppt/notesSlides/_rels/notesSlide2.xml.rels")
        .unwrap();
    assert!(
        notes_rels.contains(r#"Target="../slides/slide2.xml""#),
        "{notes_rels}"
    );
    let slide_rels = pkg.part_str("ppt/slides/_rels/slide2.xml.rels").unwrap();
    assert!(slide_rels.contains(r#"Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart2.xml""#), "{slide_rels}");
    assert!(slide_rels.contains(r#"Target="https://example.com/harbor" TargetMode="External""#));
    assert!(slide_rels.contains("../media/image1.png"));
    let ct = pkg.part_str("[Content_Types].xml").unwrap();
    assert!(ct.contains("/ppt/charts/chart2.xml") && ct.contains("/ppt/slides/slide2.xml"));
    let s = Session::new(Box::new(e), None);
    let again = reopen(&s);
    let v = again.engine().read("slides", 0, 0).unwrap();
    assert_eq!(v["slides"][1]["title"], "Harbor volumes");
    assert_eq!(
        again.engine().read("images", 0, 0).unwrap()["images"][0]["used_by"]
            .as_array()
            .unwrap()
            .len(),
        2
    );
}

#[test]
fn a_slide_copied_from_another_deck_maps_its_layout_and_dedups_identical_pictures() {
    let dst_bytes = deck()
        .slide_with(
            &pic(4, "Same logo", "rId2"),
            &[("rId2", "image", "../media/image1.png")],
        )
        .part("ppt/media/image1.png", "image/png", PNG, &[])
        .build();
    let mut e = engine(dst_bytes);
    let src = lumeo_core::Package::open_bytes(source()).unwrap();
    let policy = |edge: &Edge| match edge.short_type() {
        "slideLayout" => Policy::Map("ppt/slideLayouts/slideLayout1.xml".into()),
        "notesMaster" => Policy::Map("ppt/notesMasters/notesMaster1.xml".into()),
        _ => default_policy(edge, false),
    };
    let copied = copy_graph(
        &mut e,
        &src,
        "ppt/slides/slide1.xml",
        &CopyOptions {
            policy: &policy,
            dedup_binaries: true,
        },
    )
    .unwrap();
    assert_eq!(
        copied.deduped,
        [(
            "ppt/media/image1.png".to_string(),
            "ppt/media/image1.png".to_string()
        )]
    );
    assert_eq!(
        copied.parts["ppt/charts/chart1.xml"], "ppt/charts/chart1.xml",
        "the destination had no chart yet"
    );
    assert!(!copied.added().iter().any(|p| p.contains("slideLayout")));
    append_slide(&mut e, &copied.root);
    let s = Session::new(Box::new(e), None);
    let again = reopen(&s);
    let v = again.engine().read("layouts", 0, 0).unwrap();
    assert_eq!(v["layouts"][0]["used_by"].as_array().unwrap().len(), 2);
}

#[test]
fn a_copied_shape_gets_a_fresh_id_and_its_own_relationships() {
    let mut e = engine(source());
    let snapshot = e.snapshot().unwrap();
    let doc = e.doc("ppt/slides/slide1.xml").unwrap();
    let tree = shapes::tree(&doc).unwrap();
    let chart = tree
        .shapes
        .iter()
        .find(|s| s.name == "Volumes")
        .unwrap()
        .node;
    let rids = lumeo_pptx::pkg::rids_in(&doc, chart);
    drop(doc);
    let policy = |edge: &Edge| default_policy(edge, true);
    let (map, copied) = copy_rels_for(
        &mut e,
        "ppt/slides/slide1.xml",
        &snapshot,
        "ppt/slides/slide1.xml",
        &rids,
        &CopyOptions {
            policy: &policy,
            dedup_binaries: false,
        },
    )
    .unwrap();
    assert_eq!(map["rId4"], "rId6", "the next free id after rId5");
    assert_eq!(
        copied.parts["ppt/charts/chart1.xml"],
        "ppt/charts/chart2.xml"
    );
    let doc = e.doc_mut("ppt/slides/slide1.xml").unwrap();
    let mut ids = ShapeIds::of(doc);
    let copy = doc.deep_clone(chart);
    remap_rids(doc, copy, &map);
    let nv = shapes::c_nv_pr(doc, copy).unwrap();
    doc.set_attr(nv, NS_NONE, "id", "", &ids.take().to_string());
    let tree_root = shapes::sp_tree(doc).unwrap();
    doc.append(tree_root, copy);
    e.flush().unwrap();
    let xml = e.package().part_str("ppt/slides/slide1.xml").unwrap();
    assert!(xml.contains(r#"<p:cNvPr id="7" name="Volumes"/>"#), "{xml}");
    assert!(xml.contains(r#"r:id="rId6""#));
    let s = Session::new(Box::new(e), None);
    let again = reopen(&s);
    assert_eq!(again.engine().read("charts", 0, 0).unwrap()["total"], 2);
}
