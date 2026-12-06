//! DrawingML colors as shown: scheme colors through the color map and the
//! theme, system colors, and the color transforms (`lumMod`, `tint`, ...).
//!
//! The rules followed:
//! - `bg1`, `tx1`, `bg2`, `tx2` and the accent and link names go through the
//!   color map that applies to the part (a slide's `p:clrMapOvr` override,
//!   else its layout's, else the master's `p:clrMap`); `dk1`, `lt1`, `dk2`,
//!   `lt2` name theme slots directly. `phClr` is the color a style
//!   reference (`a:fillRef`, `a:lnRef`, `a:fontRef`) passes in.
//! - A system color (`a:sysClr`) depends on the viewer's system settings:
//!   it has no single RGB value (its `lastClr` is reported separately).
//! - Transforms are applied in document order. `lumMod`, `lumOff`, `satMod`,
//!   `satOff`, `hue`, `hueMod`, `hueOff`, `sat`, `lum` work in HSL; `tint`
//!   and `shade` mix with white and black in linear RGB; `alpha` is reported
//!   but does not change the RGB value. A transform outside this list makes
//!   the value unknown rather than guessed.

use crate::names::{A, NS_NONE};
use lumeo_core::xmltree::{NodeId, XmlDoc};
use serde_json::{json, Map, Value};
use std::collections::BTreeMap;

/// A theme slot's base value.
#[derive(Debug, Clone, PartialEq)]
pub(crate) enum Base {
    Rgb([u8; 3]),
    /// A system color with its last known value.
    System(String, Option<[u8; 3]>),
}

/// The theme colors and the color map of one part.
#[derive(Debug, Clone, Default)]
pub(crate) struct Palette {
    /// dk1, lt1, ... folHlink -> value.
    pub scheme: BTreeMap<String, Base>,
    /// bg1 -> lt1, tx1 -> dk1, accent1 -> accent1, ...
    pub map: BTreeMap<String, String>,
    /// Where the map comes from ("master:1", "the slide's override").
    pub map_from: String,
}

/// A color as shown.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct Shown {
    /// Six hex digits, or None when there is no single fixed value.
    pub rgb: Option<String>,
    /// How it was found: "accent1", "tx1 -> accent3", "system windowText".
    pub via: String,
    /// Why `rgb` is None.
    pub why: Option<String>,
    /// Opacity in percent, when not 100.
    pub alpha: Option<f64>,
    /// A system color's last known value.
    pub last: Option<String>,
}

impl Shown {
    pub fn json(&self) -> Value {
        let mut m = Map::new();
        m.insert("rgb".into(), json!(self.rgb));
        if !self.via.is_empty() {
            m.insert("via".into(), json!(self.via));
        }
        if let Some(w) = &self.why {
            m.insert("why".into(), json!(w));
        }
        if let Some(a) = self.alpha {
            m.insert("opacity_percent".into(), json!(a));
        }
        if let Some(l) = &self.last {
            m.insert("last_rgb".into(), json!(l));
        }
        Value::Object(m)
    }
}

fn hex(rgb: [u8; 3]) -> String {
    format!("{:02X}{:02X}{:02X}", rgb[0], rgb[1], rgb[2])
}

pub(crate) fn parse_hex(s: &str) -> Option<[u8; 3]> {
    let s = s.trim().trim_start_matches('#');
    if s.len() != 6 {
        return None;
    }
    let b = |i: usize| u8::from_str_radix(&s[i..i + 2], 16).ok();
    Some([b(0)?, b(2)?, b(4)?])
}

const SLOTS: [&str; 12] = [
    "dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];
const MAPPED: [&str; 12] = [
    "bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
];

impl Palette {
    /// The theme's `a:clrScheme`.
    pub fn read_scheme(theme: &XmlDoc) -> BTreeMap<String, Base> {
        let mut out = BTreeMap::new();
        let Some(scheme) = theme
            .descendants(theme.root())
            .into_iter()
            .find(|&n| theme.is(n, A, "clrScheme"))
        else {
            return out;
        };
        for slot in theme.elements(scheme) {
            let name = theme.local(slot).to_string();
            if !SLOTS.contains(&name.as_str()) {
                continue;
            }
            let Some(c) = theme.elements(slot).next() else {
                continue;
            };
            let base = match theme.local(c) {
                "srgbClr" => theme
                    .attr(c, NS_NONE, "val")
                    .and_then(|v| parse_hex(&v))
                    .map(Base::Rgb),
                "sysClr" => Some(Base::System(
                    theme.attr(c, NS_NONE, "val").unwrap_or_default(),
                    theme
                        .attr(c, NS_NONE, "lastClr")
                        .and_then(|v| parse_hex(&v)),
                )),
                _ => None,
            };
            if let Some(b) = base {
                out.insert(name, b);
            }
        }
        out
    }

    /// A color map element (`p:clrMap` or `a:overrideClrMapping`).
    pub fn read_map(doc: &XmlDoc, node: NodeId) -> BTreeMap<String, String> {
        MAPPED
            .iter()
            .filter_map(|k| doc.attr(node, NS_NONE, k).map(|v| (k.to_string(), v)))
            .collect()
    }

    /// The theme slot a scheme color name shows, and how it got there.
    fn slot(&self, name: &str) -> (String, String) {
        if MAPPED.contains(&name) {
            let to = self
                .map
                .get(name)
                .cloned()
                .unwrap_or_else(|| default_map(name).to_string());
            if to != name {
                return (to.clone(), format!("{name} -> {to} ({})", self.map_from));
            }
            return (to, name.to_string());
        }
        (name.to_string(), name.to_string())
    }

    /// The color an `a:srgbClr` / `a:schemeClr` / ... element shows.
    /// `placeholder` is the color `phClr` stands for.
    pub fn resolve(&self, doc: &XmlDoc, c: NodeId, placeholder: Option<&Shown>) -> Shown {
        let val = doc.attr(c, NS_NONE, "val").unwrap_or_default();
        let mut shown = Shown {
            rgb: None,
            via: String::new(),
            why: None,
            alpha: None,
            last: None,
        };
        let base: Option<[u8; 3]> = match doc.local(c) {
            "srgbClr" => {
                let v = parse_hex(&val);
                if v.is_none() {
                    shown.why = Some(format!("'{val}' is not a six-digit RGB value"));
                }
                v
            }
            "schemeClr" if val == "phClr" => match placeholder {
                Some(p) => {
                    shown.via = format!("phClr = {}", p.via);
                    shown.last = p.last.clone();
                    if p.rgb.is_none() {
                        shown.why = p.why.clone();
                    }
                    p.rgb.as_deref().and_then(parse_hex)
                }
                None => {
                    shown.why = Some("phClr outside a style reference".into());
                    None
                }
            },
            "schemeClr" => {
                let (slot, via) = self.slot(&val);
                shown.via = via;
                match self.scheme.get(&slot) {
                    Some(Base::Rgb(rgb)) => Some(*rgb),
                    Some(Base::System(name, last)) => {
                        shown.via = format!("{} = system {name}", shown.via);
                        shown.why = Some(format!(
                            "the theme's {slot} is the system color {name}, which depends on the viewer's settings"
                        ));
                        shown.last = last.map(hex);
                        None
                    }
                    None => {
                        shown.why = Some(format!("the theme has no {slot} color"));
                        None
                    }
                }
            }
            "sysClr" => {
                shown.via = format!("system {val}");
                shown.why = Some(format!(
                    "{val} is a system color: it depends on the viewer's settings"
                ));
                shown.last = doc
                    .attr(c, NS_NONE, "lastClr")
                    .and_then(|v| parse_hex(&v))
                    .map(hex);
                None
            }
            "prstClr" => {
                shown.via = format!("preset {val}");
                let v = preset(&val);
                if v.is_none() {
                    shown.why = Some(format!("preset color '{val}' is not in the engine's table"));
                }
                v
            }
            "scrgbClr" => {
                let pc = |k: &str| {
                    doc.attr(c, NS_NONE, k)
                        .and_then(|v| v.parse::<f64>().ok())
                        .map(|v| v / 100000.0)
                };
                match (pc("r"), pc("g"), pc("b")) {
                    (Some(r), Some(g), Some(b)) => Some(from_linear([r, g, b])),
                    _ => None,
                }
            }
            "hslClr" => {
                let n = |k: &str| doc.attr(c, NS_NONE, k).and_then(|v| v.parse::<f64>().ok());
                match (n("hue"), n("sat"), n("lum")) {
                    (Some(h), Some(s), Some(l)) => {
                        Some(hsl_to_rgb(h / 60000.0, s / 100000.0, l / 100000.0))
                    }
                    _ => None,
                }
            }
            other => {
                shown.why = Some(format!("a:{other} is not a color the engine reads"));
                None
            }
        };
        let Some(mut rgb) = base else {
            return shown;
        };
        for m in doc.elements(c) {
            let v = doc
                .attr(m, NS_NONE, "val")
                .and_then(|v| v.parse::<f64>().ok())
                .unwrap_or(0.0)
                / 100000.0;
            match apply(rgb, doc.local(m), v) {
                Some(next) => rgb = next,
                None if doc.local(m) == "alpha" => shown.alpha = Some(round2(v * 100.0)),
                None if matches!(doc.local(m), "alphaMod" | "alphaOff") => {}
                None => {
                    shown.why = Some(format!(
                        "the color transform a:{} is not one the engine applies",
                        doc.local(m)
                    ));
                    return shown;
                }
            }
        }
        shown.rgb = Some(hex(rgb));
        shown
    }
}

fn default_map(name: &str) -> &str {
    match name {
        "bg1" => "lt1",
        "tx1" => "dk1",
        "bg2" => "lt2",
        "tx2" => "dk2",
        other => other,
    }
}

pub(crate) fn round2(v: f64) -> f64 {
    (v * 100.0).round() / 100.0
}

fn to_hsl(rgb: [u8; 3]) -> (f64, f64, f64) {
    let [r, g, b] = rgb.map(|c| c as f64 / 255.0);
    let max = r.max(g).max(b);
    let min = r.min(g).min(b);
    let l = (max + min) / 2.0;
    if max == min {
        return (0.0, 0.0, l);
    }
    let d = max - min;
    let s = if l > 0.5 {
        d / (2.0 - max - min)
    } else {
        d / (max + min)
    };
    let h = if max == r {
        (g - b) / d + if g < b { 6.0 } else { 0.0 }
    } else if max == g {
        (b - r) / d + 2.0
    } else {
        (r - g) / d + 4.0
    };
    (h * 60.0, s, l)
}

fn hsl_to_rgb(h: f64, s: f64, l: f64) -> [u8; 3] {
    let h = h.rem_euclid(360.0) / 360.0;
    let s = s.clamp(0.0, 1.0);
    let l = l.clamp(0.0, 1.0);
    if s == 0.0 {
        let v = (l * 255.0).round() as u8;
        return [v, v, v];
    }
    let q = if l < 0.5 {
        l * (1.0 + s)
    } else {
        l + s - l * s
    };
    let p = 2.0 * l - q;
    let f = |t: f64| {
        let t = t.rem_euclid(1.0);
        let v = if t < 1.0 / 6.0 {
            p + (q - p) * 6.0 * t
        } else if t < 0.5 {
            q
        } else if t < 2.0 / 3.0 {
            p + (q - p) * (2.0 / 3.0 - t) * 6.0
        } else {
            p
        };
        (v * 255.0).round().clamp(0.0, 255.0) as u8
    };
    [f(h + 1.0 / 3.0), f(h), f(h - 1.0 / 3.0)]
}

fn to_linear(c: u8) -> f64 {
    let c = c as f64 / 255.0;
    if c <= 0.04045 {
        c / 12.92
    } else {
        ((c + 0.055) / 1.055).powf(2.4)
    }
}

fn from_linear(c: [f64; 3]) -> [u8; 3] {
    c.map(|v| {
        let v = v.clamp(0.0, 1.0);
        let s = if v <= 0.0031308 {
            v * 12.92
        } else {
            1.055 * v.powf(1.0 / 2.4) - 0.055
        };
        (s * 255.0).round().clamp(0.0, 255.0) as u8
    })
}

/// One transform; None when it is not a transform of the RGB value.
fn apply(rgb: [u8; 3], name: &str, v: f64) -> Option<[u8; 3]> {
    let hsl = |f: &dyn Fn(f64, f64, f64) -> (f64, f64, f64)| {
        let (h, s, l) = to_hsl(rgb);
        let (h, s, l) = f(h, s, l);
        hsl_to_rgb(h, s, l)
    };
    Some(match name {
        "lumMod" => hsl(&|h, s, l| (h, s, l * v)),
        "lumOff" => hsl(&|h, s, l| (h, s, l + v)),
        "lum" => hsl(&|h, s, _| (h, s, v)),
        "satMod" => hsl(&|h, s, l| (h, s * v, l)),
        "satOff" => hsl(&|h, s, l| (h, s + v, l)),
        "sat" => hsl(&|h, _, l| (h, v, l)),
        // hue values are in 60000ths of a degree: v = val / 100000
        "hue" => hsl(&|_, s, l| (v * 100000.0 / 60000.0, s, l)),
        "hueOff" => hsl(&|h, s, l| (h + v * 100000.0 / 60000.0, s, l)),
        "hueMod" => hsl(&|h, s, l| (h * v, s, l)),
        "comp" => hsl(&|h, s, l| (h + 180.0, s, l)),
        "inv" => rgb.map(|c| 255 - c),
        "gray" => {
            let y = (0.299 * rgb[0] as f64 + 0.587 * rgb[1] as f64 + 0.114 * rgb[2] as f64)
                .round()
                .clamp(0.0, 255.0) as u8;
            [y, y, y]
        }
        "tint" => from_linear(rgb.map(|c| to_linear(c) * v + (1.0 - v))),
        "shade" => from_linear(rgb.map(|c| to_linear(c) * v)),
        _ => return None,
    })
}

/// The preset colors PowerPoint's color picker offers most (a subset of
/// ST_PresetColorVal).
fn preset(name: &str) -> Option<[u8; 3]> {
    let hexv = match name {
        "black" => "000000",
        "white" => "FFFFFF",
        "red" => "FF0000",
        "green" => "008000",
        "lime" => "00FF00",
        "blue" => "0000FF",
        "yellow" => "FFFF00",
        "cyan" | "aqua" => "00FFFF",
        "magenta" | "fuchsia" => "FF00FF",
        "gray" | "grey" => "808080",
        "silver" => "C0C0C0",
        "maroon" => "800000",
        "navy" => "000080",
        "olive" => "808000",
        "purple" => "800080",
        "teal" => "008080",
        "orange" => "FFA500",
        "darkGray" | "darkGrey" => "A9A9A9",
        "lightGray" | "lightGrey" => "D3D3D3",
        "darkBlue" => "00008B",
        "darkRed" => "8B0000",
        "darkGreen" => "006400",
        _ => return None,
    };
    parse_hex(hexv)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn hsl_round_trip_and_transforms() {
        for c in [
            [0x44, 0x72, 0xC4],
            [0, 0, 0],
            [255, 255, 255],
            [0x2F, 0x6F, 0x52],
        ] {
            let (h, s, l) = to_hsl(c);
            assert_eq!(hsl_to_rgb(h, s, l), c);
        }
        // the 75% darker variant of Office blue PowerPoint offers: 2F5597
        assert_eq!(
            apply([0x44, 0x72, 0xC4], "lumMod", 0.75),
            Some([0x2F, 0x55, 0x97])
        );
        assert_eq!(apply([10, 20, 30], "inv", 0.0), Some([245, 235, 225]));
        assert_eq!(apply([10, 20, 30], "alpha", 0.5), None);
        assert_eq!(
            apply([0x80, 0x80, 0x80], "shade", 1.0),
            Some([0x80, 0x80, 0x80])
        );
        assert_eq!(
            apply([0x80, 0x80, 0x80], "tint", 0.0),
            Some([255, 255, 255])
        );
    }
}
