//! Namespace classes used with [`lumeo_core::xmltree::XmlDoc`], and the
//! relationship and content types the engine writes.
//!
//! Every part is parsed with [`classify`], so `doc.is(node, P, "sp")` is true
//! for a shape whatever prefix the file binds to PresentationML (files written
//! by other tools often use `ns0:` or redeclare `a:` on every element), in the
//! transitional and in the strict (ISO) namespace alike.

use lumeo_core::xmltree::NS_OTHER;

pub use lumeo_core::xmltree::{NS_NONE, NS_XML};

/// PresentationML main (`p:`).
pub const P: u8 = 1;
/// DrawingML main (`a:`).
pub const A: u8 = 2;
/// Office relationships (`r:id`, `r:embed`).
pub const R: u8 = 3;
/// Markup compatibility (`mc:AlternateContent`).
pub const MC: u8 = 4;
/// PowerPoint 2010 (`p14:sectionLst`, `p14:creationId`).
pub const P14: u8 = 5;
/// Office drawing 2014 (`a16:creationId`).
pub const A16: u8 = 6;
/// DrawingML chart (`c:chart`, `c:chartSpace`).
pub const C: u8 = 7;
/// Package relationships (`Relationships` / `Relationship` in .rels parts).
pub const REL: u8 = 8;
/// Content types (`[Content_Types].xml`).
pub const CT: u8 = 9;
/// DrawingML picture (`pic:pic`, inside graphic data).
pub const PIC: u8 = 10;
/// PowerPoint 2012 (`p15:`).
pub const P15: u8 = 11;
/// DrawingML diagrams (SmartArt, `dgm:relIds`).
pub const DGM: u8 = 12;

pub fn classify(uri: &str) -> u8 {
    match uri {
        "http://schemas.openxmlformats.org/presentationml/2006/main"
        | "http://purl.oclc.org/ooxml/presentationml/main" => P,
        "http://schemas.openxmlformats.org/drawingml/2006/main"
        | "http://purl.oclc.org/ooxml/drawingml/main" => A,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        | "http://purl.oclc.org/ooxml/officeDocument/relationships" => R,
        "http://schemas.openxmlformats.org/markup-compatibility/2006" => MC,
        "http://schemas.microsoft.com/office/powerpoint/2010/main" => P14,
        "http://schemas.microsoft.com/office/drawing/2014/main" => A16,
        "http://schemas.openxmlformats.org/drawingml/2006/chart"
        | "http://purl.oclc.org/ooxml/drawingml/chart" => C,
        "http://schemas.openxmlformats.org/package/2006/relationships" => REL,
        "http://schemas.openxmlformats.org/package/2006/content-types" => CT,
        "http://schemas.openxmlformats.org/drawingml/2006/picture"
        | "http://purl.oclc.org/ooxml/drawingml/picture" => PIC,
        "http://schemas.microsoft.com/office/powerpoint/2012/main" => P15,
        "http://schemas.openxmlformats.org/drawingml/2006/diagram"
        | "http://purl.oclc.org/ooxml/drawingml/diagram" => DGM,
        _ => NS_OTHER,
    }
}

/// Namespace URIs, for new parts and new declarations.
pub mod uri {
    pub const P: &str = "http://schemas.openxmlformats.org/presentationml/2006/main";
    pub const A: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
    pub const R: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    pub const P14: &str = "http://schemas.microsoft.com/office/powerpoint/2010/main";
    pub const REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
}

/// Relationship types (full URIs). Compare short types with
/// [`lumeo_core::rels::Relationship::short_type`].
pub mod rel {
    pub const BASE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    pub const SLIDE: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
    pub const SLIDE_LAYOUT: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";
    pub const SLIDE_MASTER: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster";
    pub const NOTES_SLIDE: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide";
    pub const NOTES_MASTER: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster";
    pub const THEME: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
    pub const IMAGE: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
    pub const CHART: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
    pub const PACKAGE: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package";
    pub const HYPERLINK: &str =
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
}

/// Content types of the parts the engine creates.
pub mod ct {
    pub const SLIDE: &str =
        "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";
    pub const NOTES_SLIDE: &str =
        "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml";
    pub const NOTES_MASTER: &str =
        "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml";
    pub const THEME: &str = "application/vnd.openxmlformats-officedocument.theme+xml";
}

/// `uri` of `a:graphicData` for the kinds of graphic frame the engine names.
pub mod graphic {
    pub const TABLE: &str = "http://schemas.openxmlformats.org/drawingml/2006/table";
    pub const CHART: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    pub const CHART_EX: &str = "http://schemas.microsoft.com/office/drawing/2014/chartex";
    pub const DIAGRAM: &str = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    pub const OLE: &str = "http://schemas.openxmlformats.org/presentationml/2006/ole";
}
