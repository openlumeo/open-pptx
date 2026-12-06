"""Measurement 1 (pptx): how much a model must read to locate what it needs.

Decided before the first run (phase-4 rule 2).

Tokens are ESTIMATED as characters / 4 (the repo's convention for outline budgets);
no tokenizer of any model is used, so the figures compare the two sides, not a model's
real cost. Characters are reported too.

Decks: every .pptx under tests/corpus/ (Paper's MIT eval fixtures, used as realistic
packages; no task is solved) and the four generated decks of pptx_make.py.

The need, per deck: find the slide and the shape that hold a phrase, then see that
slide in enough detail to edit it (shape ids, names, kinds, geometry, text).
  phrase  generated decks: pptx_make.MARKER, whose slide and shape id are known.
          corpus decks: chosen by this script before either side runs: the last slide
          (show order) with a paragraph of 3+ words whose first 3 words occur exactly once
          in all the a:t text of the deck's slides and notes; the phrase is those words,
          the shape is the slide-level shape holding it (a table's frame for a cell, the
          shape itself inside a group). Decks with no such phrase are skipped.
Each side's documented route, run as a model would type it, stdout measured:
  lumeo  locate = `outline FILE` (default --budget 2000) + `find FILE PHRASE`
         detail = `read FILE sN` (default page)
  paper  locate = `python inspect_pptx.py FILE --text` (the guide's bundled helper,
                  skill/pptx/scripts/inspect_pptx.py, run unmodified, read-only from Paper's
                  skill folder; it prints indent=2 JSON)
         detail = `python inspect_pptx.py FILE --slides N --text`
  Secondary rows (reported, not in the verdict): the same paper payloads re-serialized
  compactly (separators "," ":") so JSON white space alone does not decide anything;
  and PAPER_SCRIPT below, the shortest script I could write with paper-pptx's public API
  that prints every slide's number and title and each shape's id, name and text
  (indicative: one person's script).
Facts check (both sides): the locate output must name the phrase's slide number and
shape id (lumeo: find's "at" starts with sN/shape:ID; paper: a text block with that
shape_id under slide_number N). The detail output must contain the phrase and the shape
id. A side whose output misses a fact loses that deck's row whatever its size.
Pass rule: per deck, the side with fewer locate+detail estimated tokens is ahead, given
both have the facts. Ties within 5% are reported as ties.

Usage: PPTX_WORK=/scratch python3 -I pptx_readsize.py   -> results/pptx-readsize.json
"""

from __future__ import annotations

import json
import re
import shutil
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_common import (A_NS, HERE, P_NS, PAPER_PPTX_PY, PAPER_SKILL, REPO, RESULTS, WORK, lumeo_bin, rels_of, run,  # noqa: E402
                         slide_parts, write_json, zparts)
from pptx_make import MARKER, MARKERS  # noqa: E402

PQ, AQ = "{%s}" % P_NS, "{%s}" % A_NS
INSPECT = PAPER_SKILL / "scripts" / "inspect_pptx.py"
SHAPES = (PQ + "sp", PQ + "pic", PQ + "graphicFrame", PQ + "grpSp", PQ + "cxnSp")

PAPER_SCRIPT = '''import sys
from pptx import Presentation
p = Presentation(sys.argv[1])
def walk(shapes, d=0):
    for s in shapes:
        t = s.text_frame.text if s.has_text_frame else ""
        if getattr(s, "has_table", False) and s.has_table:
            t = " | ".join(c.text for r in s.table.rows for c in r.cells)
        print("  " * d, s.shape_id, s.name, "|", t.replace("\\n", " / "))
        if s.shape_type == 6:
            walk(s.shapes, d + 1)
for i, sl in enumerate(p.slides, 1):
    print("slide", i, sl.shapes.title.text if sl.shapes.title is not None else "")
    walk(sl.shapes)
'''


def all_text(parts: dict) -> str:
    out = []
    for n, b in parts.items():
        if re.match(r"ppt/(slides|notesSlides)/[^/]+\.xml$", n):
            out.append("\n".join("".join(t.text or "" for t in p.iter(AQ + "t")) for p in ET.fromstring(b).iter(AQ + "p")))
    return "\n".join(out)


def pick_phrase(path: Path):
    parts = zparts(path)
    text = all_text(parts)
    sl = slide_parts(parts)
    for n in range(len(sl), 0, -1):
        root = ET.fromstring(parts[sl[n - 1]])
        tree = root.find(f"{PQ}cSld/{PQ}spTree")
        for top in tree:
            if top.tag not in SHAPES:
                continue
            cands = [top] + [e for e in top.iter() if e is not top and e.tag in SHAPES]
            for sh in cands:
                own = sh if sh.tag != PQ + "grpSp" else None
                if own is None:
                    continue
                for p in sh.iter(AQ + "p"):
                    words = "".join(t.text or "" for t in p.iter(AQ + "t")).split()
                    if len(words) >= 3:
                        ph = " ".join(words[:3])
                        if text.count(ph) == 1:
                            sid = next(sh.iter(PQ + "cNvPr")).get("id")
                            return ph, n, int(sid)
    return None


def lumeo(args, cwd):
    p = run([lumeo_bin(), *args], cwd=cwd)
    return {"command": "lumeo-office " + " ".join(args), "chars": len(p.stdout), "exit": p.returncode}, p.stdout


def paper(args, cwd):
    p = run([PAPER_PPTX_PY, "-I", *args], cwd=cwd)
    return {"chars": len(p.stdout), "exit": p.returncode, "stderr_tail": p.stderr[-300:]}, p.stdout


def compact(s: str) -> int:
    try:
        return len(json.dumps(json.loads(s), separators=(",", ":"), ensure_ascii=False))
    except json.JSONDecodeError:
        return -1


def paper_has(out: str, slide: int, sid: int, phrase: str | None) -> bool:
    try:
        j = json.loads(out)
    except json.JSONDecodeError:
        return False
    for s in j.get("slides", []):
        if s.get("slide_number") != slide:
            continue
        for b in s.get("text", {}).get("blocks", []):
            if b.get("shape_id") == sid and (phrase is None or phrase in (b.get("text") or "")):
                return True
    return False


def main() -> int:
    d = WORK / "readsize"
    if d.exists():
        shutil.rmtree(d)
    d.mkdir(parents=True)
    p = run(["python3", "-I", HERE / "pptx_make.py", d])
    assert p.returncode == 0, p.stderr
    script = d / "paper_list.py"
    script.write_text(PAPER_SCRIPT)
    decks = []
    for f in sorted((REPO / "tests" / "corpus").rglob("*.pptx")):
        dst = d / f.name
        shutil.copy2(f, dst)
        decks.append((dst, pick_phrase(dst)))
    for name, (sn, sid) in MARKERS.items():
        decks.append((d / f"{name}.pptx", (MARKER, sn, sid)))
    res = {"paper_script_chars": len(PAPER_SCRIPT), "decks": {}}
    for f, pick in decks:
        row = {"bytes": f.stat().st_size}
        if pick is None:
            row["skipped"] = "no unique 3-word phrase"
            res["decks"][f.name] = row
            continue
        phrase, sn, sid = pick
        row.update(phrase=phrase, slide=sn, shape_id=sid)
        o, out_o = lumeo(["outline", f.name], d)
        fi, out_f = lumeo(["find", f.name, phrase], d)
        rd, out_r = lumeo(["read", f.name, f"s{sn}"], d)
        try:
            ats = [m["at"] for m in json.loads(out_f).get("matches", [])]
        except json.JSONDecodeError:
            ats = []
        row["lumeo"] = {"outline": o, "find": fi, "read": rd, "find_at": ats[:5],
                        "locate_facts": any(a.startswith(f"s{sn}/shape:{sid}/") or a == f"s{sn}/shape:{sid}" for a in ats),
                        "detail_facts": phrase in out_r and f'"id":{sid}' in out_r}
        row["lumeo"]["locate_chars"] = o["chars"] + fi["chars"]
        row["lumeo"]["detail_chars"] = rd["chars"]
        pl, out_pl = paper([INSPECT, f.name, "--text"], d)
        pd, out_pd = paper([INSPECT, f.name, "--slides", str(sn), "--text"], d)
        ps, out_ps = paper([script, f.name], d)
        row["paper"] = {"locate": pl, "detail": pd, "locate_chars": pl["chars"], "detail_chars": pd["chars"],
                        "locate_compact_chars": compact(out_pl), "detail_compact_chars": compact(out_pd),
                        "locate_facts": paper_has(out_pl, sn, sid, None), "detail_facts": paper_has(out_pd, sn, sid, phrase),
                        "script": {**ps, "has_phrase": phrase in out_ps}}
        lt = (row["lumeo"]["locate_chars"] + row["lumeo"]["detail_chars"]) / 4
        pt = (row["paper"]["locate_chars"] + row["paper"]["detail_chars"]) / 4
        row["est_tokens"] = {"lumeo": round(lt), "paper": round(pt),
                             "paper_compact": round((row["paper"]["locate_compact_chars"] + row["paper"]["detail_compact_chars"]) / 4),
                             "paper_script": round(ps["chars"] / 4)}
        lf = row["lumeo"]["locate_facts"] and row["lumeo"]["detail_facts"]
        pf = row["paper"]["locate_facts"] and row["paper"]["detail_facts"]
        if lf and not pf:
            ahead = "lumeo"
        elif pf and not lf:
            ahead = "paper"
        elif not lf and not pf:
            ahead = "neither"
        elif abs(lt - pt) <= 0.05 * max(lt, pt):
            ahead = "tie"
        else:
            ahead = "lumeo" if lt < pt else "paper"
        row["ahead"] = ahead
        res["decks"][f.name] = row
        print(f"{f.name[:62]:62s} lumeo {round(lt):7d} ({lf})  paper {round(pt):8d} ({pf})  compact {row['est_tokens']['paper_compact']:7d}  script {row['est_tokens']['paper_script']:6d}  -> {ahead}")
    write_json(RESULTS / "pptx-readsize.json", res)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
