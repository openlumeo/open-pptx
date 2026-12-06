//! Lengths: English Metric Units (EMU) and what ops accept.
//!
//! An op length is a number of inches (`2.5`) or a string with a unit:
//! `"2.5in"`, `"12.5cm"`, `"40mm"`, `"40pt"`, `"914400emu"`. Reads report
//! inches rounded to 3 decimals and the exact EMU value.

use crate::invalid;
use lumeo_core::Result;
use serde_json::{json, Value};

pub const EMU_PER_INCH: i64 = 914_400;
pub const EMU_PER_CM: i64 = 360_000;
pub const EMU_PER_MM: i64 = 36_000;
pub const EMU_PER_PT: i64 = 12_700;

/// EMU from an op field value. `field` names it in refusals.
pub fn parse_length(v: &Value, field: &str) -> Result<i64> {
    let bad = |why: String| invalid(why).at(field.to_string());
    let (num, per): (f64, f64) = match v {
        Value::Number(n) => (
            n.as_f64()
                .ok_or_else(|| bad(format!("{field} is not a number")))?,
            EMU_PER_INCH as f64,
        ),
        Value::String(s) => {
            let t = s.trim().to_ascii_lowercase();
            let (digits, per) = [
                ("emu", 1.0),
                ("in", EMU_PER_INCH as f64),
                ("\"", EMU_PER_INCH as f64),
                ("cm", EMU_PER_CM as f64),
                ("mm", EMU_PER_MM as f64),
                ("pt", EMU_PER_PT as f64),
            ]
            .iter()
            .find_map(|(u, per)| t.strip_suffix(u).map(|d| (d.trim().to_string(), *per)))
            .unwrap_or((t.clone(), EMU_PER_INCH as f64));
            let n: f64 = digits.parse().map_err(|_| {
                bad(format!(
                    "{field} '{s}' is not a length: give inches as a number (2.5) or a string with a unit (\"2.5in\", \"6.35cm\", \"63.5mm\", \"180pt\", \"2286000emu\")"
                ))
            })?;
            (n, per)
        }
        other => {
            return Err(bad(format!(
                "{field} must be a number of inches or a string with a unit, got {other}"
            )))
        }
    };
    if !num.is_finite() {
        return Err(bad(format!("{field} is not a finite number")));
    }
    let emu = (num * per).round();
    if emu.abs() > 27_273_042_316_900.0 {
        return Err(bad(format!("{field} is larger than any slide can be")));
    }
    Ok(emu as i64)
}

/// Inches, rounded to 3 decimals.
pub fn inches(emu: i64) -> f64 {
    (emu as f64 / EMU_PER_INCH as f64 * 1000.0).round() / 1000.0
}

/// `{"left", "top", "width", "height"}` in inches.
pub fn rect_json(x: i64, y: i64, cx: i64, cy: i64) -> Value {
    json!({"left": inches(x), "top": inches(y), "width": inches(cx), "height": inches(cy)})
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn lengths_parse_in_every_unit() {
        assert_eq!(parse_length(&json!(1), "w").unwrap(), 914_400);
        assert_eq!(parse_length(&json!(0.5), "w").unwrap(), 457_200);
        assert_eq!(parse_length(&json!("2.54cm"), "w").unwrap(), 914_400);
        assert_eq!(parse_length(&json!("10 mm"), "w").unwrap(), 360_000);
        assert_eq!(parse_length(&json!("72pt"), "w").unwrap(), 914_400);
        assert_eq!(parse_length(&json!("12345emu"), "w").unwrap(), 12_345);
        assert_eq!(parse_length(&json!("1.5in"), "w").unwrap(), 1_371_600);
        assert_eq!(parse_length(&json!("3"), "w").unwrap(), 2_743_200);
        assert!(parse_length(&json!("wide"), "w").is_err());
        assert!(parse_length(&json!(true), "w").is_err());
        assert_eq!(inches(1_371_600), 1.5);
    }
}
