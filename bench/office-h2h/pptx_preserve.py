"""Measurement 3 (pptx): preservation. After an edit, are untouched parts byte-identical?

Decided before the first run (phase-4 rule 2).

Inputs: every .pptx under tests/corpus/ (Paper's MIT eval fixtures, used only as
realistic packages; no task is solved or graded).

Edit A, one word. The word, chosen per deck by this script before either side runs:
scan the slides in show order, each slide's a:p paragraphs in document order, split the
text on non-letters, and take the first token of 5+ ASCII letters that occurs exactly
once as a substring in all the text of the package (every a:t and c:v of every XML
part), so the target is unique for both sides. It is replaced with "Kestrel".
  paper  pptx_paper_op.py replace_one (inspect_text -> the one block -> replace_text_at,
         patch_save)
  lumeo  replace_text {target: {text: W}, with: "Kestrel"}
  Expected: only the slide part holding W changes. Pass: the edit is there (W gone from
  that slide's a:t text, "Kestrel" present) and every other part is byte-identical
  (no part added or removed).

Edit B, delete the last slide.
  paper  prs.slides.delete(last) + patch_save
  lumeo  delete_slide {slide: sN}
  Allowed to change: ppt/presentation.xml, ppt/_rels/presentation.xml.rels,
  [Content_Types].xml, docProps/app.xml, and the part (and .rels) of any part that had a
  relationship to the deleted slide other than its own notes page. Allowed to disappear:
  the parts reachable only through the deleted slide (computed on the input: reachable
  from the root minus reachable when the presentation's relationship to that slide is
  ignored). Pass: the slide is gone (one slide fewer), nothing else changed, nothing
  added, every removed part is in the allowed set, AND every allowed-to-disappear part is
  gone (no orphan left behind).

Recorded per deck, edit and side: status, the parts changed / added / removed, unexpected
changes, the pass verdict, and bytes changed (docx_common.integrity_fast).
Outputs are kept under $PPTX_WORK/preserve/out for pptx_validity.py.

Usage: PPTX_WORK=/scratch python3 -I pptx_preserve.py   -> results/pptx-preserve.json
"""

from __future__ import annotations

import re
import shutil
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_common import (A_NS, C_NS, REPO, RESULTS, WORK, integrity_fast, lumeo_apply, paper_run, rels_of,  # noqa: E402
                         slide_parts, write_json, zparts)

AQ, CQ = "{%s}" % A_NS, "{%s}" % C_NS
NEW = "Kestrel"


def all_text(parts) -> str:
    out = []
    for n, b in parts.items():
        if not n.endswith(".xml"):
            continue
        try:
            root = ET.fromstring(b)
        except ET.ParseError:
            continue
        for e in root.iter():
            if e.tag in (AQ + "t", CQ + "v"):
                out.append(e.text or "")
            elif e.tag == AQ + "p":
                out.append("\n")
    return "".join(out)


def slide_text(parts, sp) -> str:
    return "\n".join("".join(t.text or "" for t in p.iter(AQ + "t")) for p in ET.fromstring(parts[sp]).iter(AQ + "p"))


def pick_word(parts):
    text = all_text(parts)
    for sp in slide_parts(parts):
        for p in ET.fromstring(parts[sp]).iter(AQ + "p"):
            for tok in re.split(r"[^A-Za-z]+", "".join(t.text or "" for t in p.iter(AQ + "t"))):
                if len(tok) >= 5 and text.count(tok) == 1:
                    return tok, sp
    return None, None


def reachable(parts, skip=None) -> set:
    seen, todo = set(), [t for _, t, m in rels_of(parts, "").values() if m != "External"]
    while todo:
        p = todo.pop()
        if p in seen or p not in parts:
            continue
        seen.add(p)
        for rid, (ty, t, m) in rels_of(parts, p).items():
            if m == "External" or (skip and (p, t) == skip):
                continue
            todo.append(t)
    return seen


def rels_name(owner: str) -> str:
    d, f = owner.rsplit("/", 1)
    return f"{d}/_rels/{f}.rels"


def judge_delete(P0, P1, last):
    only_via = reachable(P0) - reachable(P0, skip=("ppt/presentation.xml", last))
    may_vanish = set()
    for p in only_via:
        may_vanish.add(p)
        if rels_name(p) in P0:
            may_vanish.add(rels_name(p))
    allowed_change = {"ppt/presentation.xml", "ppt/_rels/presentation.xml.rels", "[Content_Types].xml", "docProps/app.xml"}
    for o in P0:
        if o.endswith(".xml") and o not in only_via and any(t == last for _, t, _ in rels_of(P0, o).values()):
            allowed_change |= {o, rels_name(o)}
    changed = sorted(n for n in P0 if n in P1 and P0[n] != P1[n])
    added = sorted(set(P1) - set(P0))
    removed = sorted(set(P0) - set(P1))
    unexpected = [n for n in changed if n not in allowed_change] + [f"+{n}" for n in added] + [f"-{n}" for n in removed if n not in may_vanish]
    orphans = sorted(n for n in may_vanish if n in P1)
    gone = len(slide_parts(P1)) == len(slide_parts(P0)) - 1 and last not in slide_parts(P1)
    return {"changed": changed, "added": added, "removed": removed, "unexpected": unexpected, "orphans_left": orphans,
            "slide_gone": gone, "pass": gone and not unexpected and not orphans}


def judge_word(P0, P1, word, sp):
    changed = sorted(n for n in P0 if n in P1 and P0[n] != P1[n])
    added = sorted(set(P1) - set(P0))
    removed = sorted(set(P0) - set(P1))
    t = slide_text(P1, sp) if sp in P1 else ""
    present = word not in t and NEW in t
    others = [n for n in changed if n != sp] + [f"+{n}" for n in added] + [f"-{n}" for n in removed]
    return {"changed": changed, "added": added, "removed": removed, "unexpected": others, "edit_present": present,
            "pass": present and not others}


def main() -> int:
    d = WORK / "preserve"
    if d.exists():
        shutil.rmtree(d)
    (d / "out").mkdir(parents=True)
    files = sorted((REPO / "tests" / "corpus").rglob("*.pptx"))
    results = {}
    for src in files:
        P0 = zparts(src)
        word, sp = pick_word(P0)
        last = slide_parts(P0)[-1]
        n = len(slide_parts(P0))
        row = {"file": str(src.relative_to(REPO)), "word": word, "word_slide_part": sp, "slides": n}
        for edit in ("one_word", "delete_last"):
            if edit == "one_word" and word is None:
                row[edit] = {"skipped": "no unique 5+ letter word"}
                continue
            row[edit] = {}
            for side in ("paper", "lumeo"):
                out = d / "out" / f"{src.stem}.{edit}.{side}.pptx"
                if edit == "one_word":
                    r = (paper_run("replace_one", src, out, {"find": word, "new": NEW}) if side == "paper"
                         else lumeo_apply(src, [{"op": "replace_text", "target": {"text": word}, "with": NEW}], out))
                else:
                    r = (paper_run("delete_slide", src, out, {"slide": n - 1}) if side == "paper"
                         else lumeo_apply(src, [{"op": "delete_slide", "slide": f"s{n}"}], out))
                e = {"status": r["status"], "kind": r.get("kind"), "message": (str(r.get("why"))[:300] if r.get("why") else None)}
                if r["status"] == "ok" and out.exists():
                    P1 = zparts(out)
                    e.update(judge_word(P0, P1, word, sp) if edit == "one_word" else judge_delete(P0, P1, last))
                    e["bytes_changed"] = integrity_fast(src, out)["bytes_changed"]
                row[edit][side] = e
            p, lu = row[edit]["paper"], row[edit]["lumeo"]
            print(f"{src.name[:58]:58s} {edit:11s} paper {p['status']:7s} pass={p.get('pass')} {p.get('unexpected', '')} "
                  f"| lumeo {lu['status']:7s} pass={lu.get('pass')} {lu.get('unexpected', '')} {lu.get('orphans_left', '') or ''}")
        results[src.name] = row
    write_json(RESULTS / "pptx-preserve.json", results)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
