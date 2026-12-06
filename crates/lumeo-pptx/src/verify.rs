//! Verify: run every check of `read/*.rs` ([`crate::read::CheckSpec`]).
//!
//! A problem the deck already had when it was opened is reported as a
//! warning ("present before the edit"), never as a failure: an edit is not
//! refused a save for something it did not cause. A problem that appeared
//! with the edit fails, unless its check is `warn_only` (something
//! PowerPoint opens without repair, such as a workbook two charts share).

use crate::read::{checks, ReadCtx};
use crate::PptxEngine;
use lumeo_core::{Check, Result};
use std::collections::BTreeSet;

/// The problem lines of every check for the deck as it was opened.
#[derive(Debug, Clone, Default)]
pub struct Baseline {
    known: BTreeSet<(String, String)>,
}

fn problems(engine: &PptxEngine) -> std::result::Result<Vec<(&'static str, Vec<String>)>, String> {
    let ctx = ReadCtx::new(engine).map_err(|r| r.to_string())?;
    Ok(checks().map(|c| (c.name, (c.run)(&ctx))).collect())
}

impl Baseline {
    pub(crate) fn of(engine: &PptxEngine) -> Baseline {
        let mut known = BTreeSet::new();
        if let Ok(all) = problems(engine) {
            for (name, lines) in all {
                for l in lines {
                    known.insert((name.to_string(), l));
                }
            }
        }
        Baseline { known }
    }
}

pub(crate) fn verify(engine: &PptxEngine) -> Result<Vec<Check>> {
    let all = match problems(engine) {
        Ok(a) => a,
        Err(why) => return Ok(vec![Check::fail("pptx.parts", why, vec![])]),
    };
    let mut out = vec![Check::pass(
        "pptx.parts",
        "the presentation and its slide list parse",
    )];
    let baseline = engine.baseline.get();
    for (spec, (name, lines)) in checks().zip(all) {
        let (old, new): (Vec<String>, Vec<String>) = lines.into_iter().partition(|l| {
            baseline.is_some_and(|b| b.known.contains(&(name.to_string(), l.clone())))
        });
        if !new.is_empty() && (spec.warn_only || baseline.is_none()) {
            // nothing was edited yet: the file came this way
            let detail = if baseline.is_none() && !spec.warn_only {
                format!("{} (in the file as opened)", spec.failed)
            } else {
                spec.failed.to_string()
            };
            let mut lines = new;
            lines.extend(old);
            out.push(Check::warn(name, detail, lines));
        } else if !new.is_empty() {
            out.push(Check::fail(name, spec.failed, new));
        } else if !old.is_empty() {
            out.push(Check::warn(
                name,
                format!("{} (present before the edit)", spec.failed),
                old,
            ));
        } else {
            out.push(Check::pass(name, spec.ok));
        }
    }
    Ok(out)
}
