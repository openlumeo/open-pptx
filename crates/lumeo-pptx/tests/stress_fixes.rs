//! Bugs found by bench/pptx-stress (ops x decks x invariants), one test each.

mod common;
use common::*;
use serde_json::json;

/// Paper's objects fixture declares the relationships namespace on each
/// element of presentation.xml, not on the root.
const OBJECTS: &str = "pptx--relationship-safe-shape-copy--eval_fixture_03_objects.pptx";
const GROUPS: &str = "group-aware-shape-targeting--eval_fixture_01_perception.pptx";
const BETA: &str = "pptx--whole-deck-append-template-dedup--template_beta.pptx";

fn path(name: &str) -> String {
    corpus(name).display().to_string()
}

/// The prefixes used in `xml` (element and attribute names) that no
/// enclosing element declares.
fn undeclared_prefixes(xml: &str) -> Vec<String> {
    let doc = lumeo_core::xmltree::XmlDoc::parse(xml, |_| 0).unwrap();
    let root = doc.root();
    let mut bad = vec![];
    let mut nodes = vec![root];
    nodes.extend(doc.descendants(root));
    for n in nodes {
        let Some(e) = doc.try_el(n) else { continue };
        let mut scope = vec!["xml".to_string(), "xmlns".to_string()];
        let mut chain = doc.ancestors(n);
        chain.push(n);
        for a in chain {
            if let Some(ae) = doc.try_el(a) {
                for at in &ae.attrs {
                    if let Some(p) = at.name.strip_prefix("xmlns:") {
                        scope.push(p.to_string());
                    }
                }
            }
        }
        let mut used = vec![e.prefix().to_string()];
        used.extend(
            e.attrs
                .iter()
                .filter_map(|a| a.name.split_once(':').map(|(p, _)| p.to_string())),
        );
        for p in used {
            if !p.is_empty() && !scope.contains(&p) {
                bad.push(format!("{}: {p}", e.name));
            }
        }
    }
    bad
}

#[test]
fn imported_slides_and_masters_are_listed_with_a_declared_relationship_prefix() {
    let mut s = open_corpus(OBJECTS);
    commit(
        &mut s,
        json!([
            {"op": "import_slide", "source": path(GROUPS), "slide": 2, "appearance": "source_template"},
            {"op": "append_deck", "source": path(BETA), "appearance": "source_template"}
        ]),
    );
    let pres = part_text(&s, "ppt/presentation.xml");
    assert_eq!(undeclared_prefixes(&pres), Vec::<String>::new(), "{pres}");
    for part in [
        "ppt/slideMasters/slideMaster3.xml",
        "ppt/slideMasters/slideMaster4.xml",
    ] {
        let x = part_text(&s, part);
        assert_eq!(undeclared_prefixes(&x), Vec::<String>::new(), "{part}");
    }
    let again = reopen(&s);
    assert_eq!(
        again.engine().outline(10_000).unwrap()["slide_count"],
        6 + 1 + 4
    );
    let v = again.verify().unwrap();
    let warned: Vec<_> = v
        .checks
        .iter()
        .filter(|c| c.status != lumeo_core::CheckStatus::Pass)
        .collect();
    assert!(warned.is_empty(), "{warned:?}");
}

fn status(s: &lumeo_core::Session, name: &str) -> Option<lumeo_core::CheckStatus> {
    s.verify()
        .unwrap()
        .checks
        .into_iter()
        .find(|c| c.name == name)
        .map(|c| c.status)
}

#[test]
fn verify_fails_an_edit_that_uses_an_undeclared_prefix_and_warns_about_one_the_deck_had() {
    // an edit that writes q:id without declaring q: in memory the attribute
    // is a relationship id, but the saved part does not say so
    let mut s = session(deck().slide(&sp(2, "One", &para("a"))).build());
    assert_eq!(
        status(&s, "pptx.xml_namespaces"),
        Some(lumeo_core::CheckStatus::Pass)
    );
    // an op first: the deck as opened is the baseline
    commit(
        &mut s,
        json!({"op": "rename_shape", "target": "s1/shape:2", "name": "First"}),
    );
    s.amend(|e, _| {
        let e = (e as &mut dyn std::any::Any)
            .downcast_mut::<lumeo_pptx::PptxEngine>()
            .unwrap();
        let doc = e.doc_mut("ppt/presentation.xml").unwrap();
        let root = doc.root();
        let x = doc.new_element(root, lumeo_pptx::names::P, "custDataLst", "p");
        let t = doc.new_element(root, lumeo_pptx::names::P, "tags", "p");
        doc.set_attr_q(t, "q:id", lumeo_pptx::names::R, "rId1");
        doc.append(x, t);
        doc.append(root, x);
        e.flush()
    })
    .unwrap();
    assert_eq!(
        status(&s, "pptx.xml_namespaces"),
        Some(lumeo_core::CheckStatus::Fail)
    );
    assert!(!s.verify().unwrap().passed);
    // the same file opened again: the problem is the deck's own, a warning
    let again = session(s.engine().to_bytes().unwrap());
    assert_eq!(
        status(&again, "pptx.xml_namespaces"),
        Some(lumeo_core::CheckStatus::Warn)
    );
}

const PAIR_SRC: &str = "cross-deck-slide-import--eval_fixture_pair_source.pptx";
const STRUCTURE: &str = "pptx--clone-slide-with-independent-graphs--eval_fixture_04_structure.pptx";
const TEXT: &str = "freeze-autofit-with-explicit-sizing--eval_fixture_02_text.pptx";

#[test]
fn no_option_a_refusal_offers_is_an_invalid_op() {
    let png = std::env::temp_dir().join("lumeo-stress-fixes-dot.png");
    std::fs::write(&png, PNG).unwrap();
    let png = png.display().to_string();
    let cases = [
        // two shapes and a picture share the name: only the picture can take an image
        (
            GROUPS,
            json!({"op": "replace_image", "target": {"slide": "s5", "shape": "Route label"}, "path": png}),
        ),
        // a position past the end of a one-slide deck: "end" is where the slide already is
        (
            PAIR_SRC,
            json!({"op": "move_slide", "slide": "s1", "position": 2}),
        ),
        // an unknown place: not every section can take a slide there
        (
            STRUCTURE,
            json!({"op": "duplicate_slide", "slide": "s6", "position": 99, "section": 1}),
        ),
        // a bad min_size and a shape that is not there: options must not keep the bad value
        (
            TEXT,
            json!({"op": "freeze_autofit", "target": {"slide": "s1", "shape": "No such shape"}, "min_size": 0}),
        ),
    ];
    for (deck, op) in cases {
        let s = open_corpus(deck);
        let r = refused(&s, op.clone());
        for o in &r.options {
            if o.ops.is_empty() {
                continue;
            }
            // refused for another reason is a step through a chain of
            // choices (its own refusal offers the next); invalid_op is not
            if let Err(e) = s.plan(&o.ops) {
                if e.kind != lumeo_core::RefusalKind::InvalidOp {
                    continue;
                }
                panic!(
                    "{deck}: {op}\n  option {} is refused: {:?} {}",
                    serde_json::to_string(&o.ops).unwrap(),
                    e.kind,
                    e.why
                );
            }
        }
    }
}
