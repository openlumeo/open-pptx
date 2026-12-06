//! Generated .pptx fixtures for the engine tests, and helpers to run ops.
#![allow(dead_code)]

use lumeo_core::{Package, Receipt, Refusal, Session};
use lumeo_pptx::PptxEngine;
use serde_json::Value;
use std::io::{Cursor, Read, Write};
use std::path::PathBuf;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, DateTime, ZipArchive, ZipWriter};

pub const XML: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>"#;
pub const NS: &str = r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main""#;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const OD: &str = "application/vnd.openxmlformats-officedocument";

pub const THEME: &str = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Test"><a:themeElements><a:clrScheme name="Test"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="1F2A44"/></a:dk2><a:lt2><a:srgbClr val="EEEEEE"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Test"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Test"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>"#;

const TREE_HEAD: &str =
    r#"<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>"#;

/// A text paragraph `<a:p><a:r><a:t>text</a:t></a:r></a:p>`.
pub fn para(text: &str) -> String {
    format!("<a:p><a:r><a:rPr lang=\"en-US\"/><a:t>{text}</a:t></a:r></a:p>")
}

fn xfrm(x: i64, y: i64, cx: i64, cy: i64) -> String {
    format!(r#"<a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>"#)
}

/// A text box with these paragraphs (`<a:p>` XML).
pub fn sp(id: u32, name: &str, paras: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="{name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>{}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>{paras}</p:txBody></p:sp>"#,
        xfrm(914400, 914400 * id as i64 / 2, 2743200, 457200)
    )
}

/// A placeholder of this type and idx without its own position.
pub fn ph(id: u32, name: &str, ty: &str, idx: Option<u32>, paras: &str) -> String {
    let idx = idx.map(|i| format!(" idx=\"{i}\"")).unwrap_or_default();
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="{name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="{ty}"{idx}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{paras}</p:txBody></p:sp>"#
    )
}

/// A picture showing relationship `rid`.
pub fn pic(id: u32, name: &str, rid: &str) -> String {
    format!(
        r#"<p:pic><p:nvPicPr><p:cNvPr id="{id}" name="{name}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>"#,
        xfrm(4572000, 914400, 914400, 914400)
    )
}

/// A group at (x, y) with child space equal to its own, holding `inner`.
pub fn grp(id: u32, name: &str, x: i64, y: i64, cx: i64, cy: i64, inner: &str) -> String {
    format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{id}" name="{name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/><a:chOff x="0" y="0"/><a:chExt cx="{cx}" cy="{cy}"/></a:xfrm></p:grpSpPr>{inner}</p:grpSp>"#
    )
}

/// A table of plain cell texts.
pub fn table(id: u32, name: &str, rows: &[&[&str]]) -> String {
    let cols = rows.first().map_or(0, |r| r.len());
    let mut grid = String::new();
    for _ in 0..cols {
        grid.push_str(r#"<a:gridCol w="914400"/>"#);
    }
    let mut trs = String::new();
    for r in rows {
        trs.push_str(r#"<a:tr h="370840">"#);
        for c in *r {
            trs.push_str(&format!(
                "<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>{}</a:txBody><a:tcPr/></a:tc>",
                para(c)
            ));
        }
        trs.push_str("</a:tr>");
    }
    format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{id}" name="{name}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="914400" y="3657600"/><a:ext cx="2743200" cy="741680"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"/><a:tblGrid>{grid}</a:tblGrid>{trs}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#
    )
}

/// A chart frame for relationship `rid`.
pub fn chart_frame(id: u32, name: &str, rid: &str) -> String {
    format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{id}" name="{name}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="6400800" y="914400"/><a:ext cx="3657600" cy="2743200"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="{rid}"/></a:graphicData></a:graphic></p:graphicFrame>"#
    )
}

pub const CHART: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart><c:externalData r:id="rId1"/></c:chartSpace>"#;

/// Tiny binary stand-ins (their bytes are never decoded).
pub const PNG: &[u8] = b"\x89PNG\r\n\x1a\nnot-really-a-picture-1";
pub const PNG2: &[u8] = b"\x89PNG\r\n\x1a\nnot-really-a-picture-2";
pub const XLSX: &[u8] = b"PK\x03\x04embedded-workbook-stand-in";

/// One slide: its shapes, extra relationships (id, short type, target
/// relative to ppt/slides/), and its notes body paragraphs.
#[derive(Default, Clone)]
pub struct Slide {
    pub shapes: String,
    pub rels: Vec<(String, String, String, bool)>,
    pub notes: Option<String>,
    pub after_tree: String,
}

/// (part name, content type, bytes, its relationships: id, short type, target).
pub type ExtraPart = (String, String, Vec<u8>, Vec<(String, String, String)>);

/// A deck under construction.
#[derive(Default)]
pub struct Deck {
    pub slides: Vec<Slide>,
    pub notes_master: bool,
    /// (part name, content type, bytes), plus their own relationships.
    pub parts: Vec<ExtraPart>,
    pub sections: Option<String>,
}

pub fn deck() -> Deck {
    Deck {
        notes_master: true,
        ..Deck::default()
    }
}

impl Deck {
    pub fn slide(mut self, shapes: &str) -> Deck {
        self.slides.push(Slide {
            shapes: shapes.to_string(),
            ..Slide::default()
        });
        self
    }
    pub fn slide_with(mut self, shapes: &str, rels: &[(&str, &str, &str)]) -> Deck {
        self.slides.push(Slide {
            shapes: shapes.to_string(),
            rels: rels
                .iter()
                .map(|(a, b, c)| {
                    (
                        a.to_string(),
                        b.to_string(),
                        c.to_string(),
                        c.starts_with("http"),
                    )
                })
                .collect(),
            ..Slide::default()
        });
        self
    }
    /// Notes (paragraph XML) for the last slide.
    pub fn notes(mut self, paras: &str) -> Deck {
        self.slides.last_mut().expect("a slide").notes = Some(paras.to_string());
        self
    }
    /// XML after the shape tree of the last slide (e.g. `p:timing`).
    pub fn after_tree(mut self, xml: &str) -> Deck {
        self.slides.last_mut().expect("a slide").after_tree = xml.to_string();
        self
    }
    pub fn without_notes_master(mut self) -> Deck {
        self.notes_master = false;
        self
    }
    pub fn part(mut self, name: &str, ct: &str, bytes: &[u8], rels: &[(&str, &str, &str)]) -> Deck {
        self.parts.push((
            name.to_string(),
            ct.to_string(),
            bytes.to_vec(),
            rels.iter()
                .map(|(a, b, c)| (a.to_string(), b.to_string(), c.to_string()))
                .collect(),
        ));
        self
    }
    /// `p14:section` elements for the presentation's section list.
    pub fn sections(mut self, xml: &str) -> Deck {
        self.sections = Some(xml.to_string());
        self
    }

    pub fn build(self) -> Vec<u8> {
        let mut files: Vec<(String, Vec<u8>)> = vec![];
        let mut overrides = vec![
            (
                "ppt/presentation.xml".to_string(),
                format!("{OD}.presentationml.presentation.main+xml"),
            ),
            (
                "ppt/slideMasters/slideMaster1.xml".into(),
                format!("{OD}.presentationml.slideMaster+xml"),
            ),
            (
                "ppt/slideLayouts/slideLayout1.xml".into(),
                format!("{OD}.presentationml.slideLayout+xml"),
            ),
            ("ppt/theme/theme1.xml".into(), format!("{OD}.theme+xml")),
        ];
        let rels = |entries: &[(String, String, String, bool)]| {
            let mut s = format!(
                r#"{XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#
            );
            for (id, ty, target, ext) in entries {
                s.push_str(&format!(
                    r#"<Relationship Id="{id}" Type="{REL}/{ty}" Target="{target}"{}/>"#,
                    if *ext {
                        r#" TargetMode="External""#
                    } else {
                        ""
                    }
                ));
            }
            s.push_str("</Relationships>");
            s.into_bytes()
        };
        let r =
            |id: &str, ty: &str, t: &str| (id.to_string(), ty.to_string(), t.to_string(), false);
        files.push((
            "_rels/.rels".into(),
            rels(&[r("rId1", "officeDocument", "ppt/presentation.xml")]),
        ));
        let mut pres_rels = vec![
            r("rId1", "slideMaster", "slideMasters/slideMaster1.xml"),
            r("rId2", "theme", "theme/theme1.xml"),
        ];
        let mut sld_ids = String::new();
        for (i, _) in self.slides.iter().enumerate() {
            let rid = format!("rId{}", 10 + i);
            pres_rels.push(r(&rid, "slide", &format!("slides/slide{}.xml", i + 1)));
            sld_ids.push_str(&format!(r#"<p:sldId id="{}" r:id="{rid}"/>"#, 256 + i));
        }
        let notes_master = if self.notes_master {
            pres_rels.push(r("rId3", "notesMaster", "notesMasters/notesMaster1.xml"));
            overrides.push((
                "ppt/notesMasters/notesMaster1.xml".into(),
                format!("{OD}.presentationml.notesMaster+xml"),
            ));
            overrides.push(("ppt/theme/theme2.xml".into(), format!("{OD}.theme+xml")));
            files.push((
                "ppt/theme/theme2.xml".into(),
                format!("{XML}{THEME}").into_bytes(),
            ));
            files.push((
                "ppt/notesMasters/notesMaster1.xml".into(),
                format!(r#"{XML}<p:notesMaster {NS}><p:cSld><p:spTree>{TREE_HEAD}{}{}{}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:notesMaster>"#,
                    ph(2, "Slide Image Placeholder 1", "sldImg", Some(2), "").replace("<p:txBody><a:bodyPr/><a:lstStyle/></p:txBody>", ""),
                    ph(3, "Notes Placeholder 2", "body", Some(3), &para("Notes master text")),
                    ph(4, "Slide Number Placeholder 3", "sldNum", Some(5), "<a:p/>"),
                ).into_bytes(),
            ));
            files.push((
                "ppt/notesMasters/_rels/notesMaster1.xml.rels".into(),
                rels(&[r("rId1", "theme", "../theme/theme2.xml")]),
            ));
            r#"<p:notesMasterIdLst><p:notesMasterId r:id="rId3"/></p:notesMasterIdLst>"#
        } else {
            ""
        };
        let ext = match &self.sections {
            Some(s) => format!(
                r#"<p:extLst><p:ext uri="{{521415D9-36F7-43E2-AB2F-B90AF26B5E84}}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">{s}</p14:sectionLst></p:ext></p:extLst>"#
            ),
            None => String::new(),
        };
        files.push((
            "ppt/presentation.xml".into(),
            format!(r#"{XML}<p:presentation {NS}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>{notes_master}<p:sldIdLst>{sld_ids}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>{ext}</p:presentation>"#).into_bytes(),
        ));
        files.push(("ppt/_rels/presentation.xml.rels".into(), rels(&pres_rels)));
        files.push((
            "ppt/theme/theme1.xml".into(),
            format!("{XML}{THEME}").into_bytes(),
        ));
        files.push((
            "ppt/slideMasters/slideMaster1.xml".into(),
            format!(r#"{XML}<p:sldMaster {NS}><p:cSld><p:spTree>{TREE_HEAD}{}{}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>"#,
                ph(2, "Title Placeholder 1", "title", None, &para("Master title")).replace("<p:spPr/>", &format!("<p:spPr>{}</p:spPr>", xfrm(838200, 365125, 10515600, 1325563))),
                ph(3, "Text Placeholder 2", "body", Some(1), &para("Master text")).replace("<p:spPr/>", &format!("<p:spPr>{}</p:spPr>", xfrm(838200, 1825625, 10515600, 4351338))),
            ).into_bytes(),
        ));
        files.push((
            "ppt/slideMasters/_rels/slideMaster1.xml.rels".into(),
            rels(&[
                r("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"),
                r("rId2", "theme", "../theme/theme1.xml"),
            ]),
        ));
        files.push((
            "ppt/slideLayouts/slideLayout1.xml".into(),
            format!(r#"{XML}<p:sldLayout {NS} type="obj"><p:cSld name="Title and Content"><p:spTree>{TREE_HEAD}{}{}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>"#,
                ph(2, "Title 1", "title", None, "<a:p/>"),
                ph(3, "Content Placeholder 2", "body", Some(1), "<a:p/>").replace("<p:spPr/>", &format!("<p:spPr>{}</p:spPr>", xfrm(838200, 2000000, 10515600, 4000000))),
            ).into_bytes(),
        ));
        files.push((
            "ppt/slideLayouts/_rels/slideLayout1.xml.rels".into(),
            rels(&[r("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")]),
        ));
        for (i, s) in self.slides.iter().enumerate() {
            let n = i + 1;
            let name = format!("ppt/slides/slide{n}.xml");
            overrides.push((name.clone(), format!("{OD}.presentationml.slide+xml")));
            files.push((
                name,
                format!(r#"{XML}<p:sld {NS}><p:cSld><p:spTree>{TREE_HEAD}{}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{}</p:sld>"#, s.shapes, s.after_tree).into_bytes(),
            ));
            let mut sr = vec![r("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml")];
            sr.extend(s.rels.iter().cloned());
            if let Some(notes) = &s.notes {
                sr.push(r(
                    "rIdN",
                    "notesSlide",
                    &format!("../notesSlides/notesSlide{n}.xml"),
                ));
                let np = format!("ppt/notesSlides/notesSlide{n}.xml");
                overrides.push((np.clone(), format!("{OD}.presentationml.notesSlide+xml")));
                files.push((
                    np,
                    format!(r#"{XML}<p:notes {NS}><p:cSld><p:spTree>{TREE_HEAD}{}{}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>"#,
                        ph(2, "Slide Image Placeholder 1", "sldImg", None, "").replace("<p:txBody><a:bodyPr/><a:lstStyle/></p:txBody>", ""),
                        ph(3, "Notes Placeholder 2", "body", Some(1), notes)).into_bytes(),
                ));
                files.push((
                    format!("ppt/notesSlides/_rels/notesSlide{n}.xml.rels"),
                    rels(&[
                        r("rId1", "notesMaster", "../notesMasters/notesMaster1.xml"),
                        r("rId2", "slide", &format!("../slides/slide{n}.xml")),
                    ]),
                ));
            }
            files.push((format!("ppt/slides/_rels/slide{n}.xml.rels"), rels(&sr)));
        }
        for (name, ct, bytes, prels) in &self.parts {
            if !(name.ends_with(".png") || name.ends_with(".xlsx")) {
                overrides.push((name.clone(), ct.clone()));
            }
            files.push((name.clone(), bytes.clone()));
            if !prels.is_empty() {
                let (dir, file) = name.rsplit_once('/').unwrap();
                let e: Vec<_> = prels.iter().map(|(a, b, c)| r(a, b, c)).collect();
                files.push((format!("{dir}/_rels/{file}.rels"), rels(&e)));
            }
        }
        let mut ct = format!(
            r#"{XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>"#
        );
        for (p, t) in overrides {
            ct.push_str(&format!(r#"<Override PartName="/{p}" ContentType="{t}"/>"#));
        }
        ct.push_str("</Types>");
        files.insert(0, ("[Content_Types].xml".into(), ct.into_bytes()));
        let mut w = ZipWriter::new(Cursor::new(Vec::new()));
        let opts = SimpleFileOptions::default()
            .compression_method(CompressionMethod::Deflated)
            .last_modified_time(DateTime::default());
        for (name, body) in files {
            w.start_file(name.as_str(), opts).unwrap();
            w.write_all(&body).unwrap();
        }
        w.finish().unwrap().into_inner()
    }
}

pub fn engine(bytes: Vec<u8>) -> PptxEngine {
    PptxEngine::from_package(Package::open_bytes(bytes).unwrap()).unwrap()
}

pub fn session(bytes: Vec<u8>) -> Session {
    Session::new(Box::new(engine(bytes)), None)
}

pub fn commit(s: &mut Session, ops: Value) -> Receipt {
    let ops = ops.as_array().cloned().unwrap_or_else(|| vec![ops]);
    s.commit(&ops, None).unwrap_or_else(|r| {
        panic!(
            "commit refused: {}",
            serde_json::to_string_pretty(&r.to_json()).unwrap()
        )
    })
}

pub fn refused(s: &Session, ops: Value) -> Refusal {
    let ops = ops.as_array().cloned().unwrap_or_else(|| vec![ops]);
    s.plan(&ops).expect_err("the ops should be refused")
}

/// The saved bytes, reopened as a session (and verified).
pub fn reopen(s: &Session) -> Session {
    let bytes = s.engine().to_bytes().unwrap();
    let again = session(bytes);
    let v = again.verify().unwrap();
    assert!(v.passed, "{}", serde_json::to_string_pretty(&v).unwrap());
    again
}

/// Every part of a package, by name.
pub fn parts(bytes: &[u8]) -> std::collections::BTreeMap<String, Vec<u8>> {
    let mut z = ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut out = std::collections::BTreeMap::new();
    for i in 0..z.len() {
        let mut f = z.by_index(i).unwrap();
        let mut b = vec![];
        f.read_to_end(&mut b).unwrap();
        out.insert(f.name().unwrap().to_string(), b);
    }
    out
}

pub fn part_text(s: &Session, name: &str) -> String {
    s.engine().package().part_str(name).unwrap()
}

pub fn corpus(name: &str) -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../tests/corpus/paper-evals")
        .join(name)
}

pub fn open_corpus(name: &str) -> Session {
    session(std::fs::read(corpus(name)).unwrap())
}

/// Parts whose bytes differ between two packages, plus added and removed ones.
pub fn changed_parts(a: &[u8], b: &[u8]) -> Vec<String> {
    let (pa, pb) = (parts(a), parts(b));
    let mut out = vec![];
    for (k, v) in &pa {
        if pb.get(k) != Some(v) {
            out.push(k.clone());
        }
    }
    for k in pb.keys() {
        if !pa.contains_key(k) {
            out.push(k.clone());
        }
    }
    out.sort();
    out
}
