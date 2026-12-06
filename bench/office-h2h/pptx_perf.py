"""Measurement 6 (pptx): speed and peak memory on large generated decks.

Decided before the first run (phase-4 rule 2); not changed after seeing results.

Decks: pptx_make.py (text300, mixed120, charts60, media40). None is a Paper input.

Each operation is one process: open, edit, save to a new path.
  paper     venvs/paper-pptx python -I pptx_paper_op.py (paper-pptx 0.2.1, guarded API,
            pptx.package.patch_save)
  lumeo     target/release/lumeo-office apply SRC --ops OPS --out OUT (default flags: size
            limits on, verify on)
  lumeo-nv  the same with --no-verify (secondary row)
If plain `lumeo` is refused for a size limit, a `lumeo-trusted` row (--trusted) is added.

Operations (P = paper call, L = Lumeo op); decks in brackets:
  replace_one   the marker "Kestrel ledger checkpoint" -> "Osprey ledger checkpoint"
                P replace_one (inspect_text + replace_text_at)  L replace_text   [all four]
  replace_all   every "budget" -> "spending" in slide text   P replace_text  L replace_text all  [text300]
  set_notes     slide 150's notes -> "Updated speaker notes."  P replace_notes_text  L set_notes  [text300]
  delete_slide  the middle slide (text300 s150, mixed120 s60, charts60 s30, media40 s20)
                P slides.delete  L delete_slide                                    [all four]
  duplicate     the same middle slide   P slides.clone  L duplicate_slide           [all four]
  chart_data    mixed120 "Chart 5" (s5), charts60 "Chart 30" (s30): categories A..E,
                one series "Plan" 1..5   P replace_data_safe  L set_chart_data     [mixed120, charts60]
  table_row     mixed120 "Table 4" (s4): a row after row 3, formatted like row 3
                P insert_row(after=2, copy_format_from=2)  L insert_table_row after 3   [mixed120]
  replace_image mixed120 "Picture 6" (s6) -> a new 64x48 PNG
                P replace_image  L replace_image                                     [mixed120]
Per (deck, operation, side): RUNS runs (default 5); median wall time and median peak RSS
from /usr/bin/time -l. The output of the last run is kept (for pptx_validity.py) and
checked, criteria fixed here:
  replace_one   no slide text holds "Kestrel ledger" and one holds "Osprey ledger checkpoint"
  replace_all   no "budget" in any slide's a:t text, "spending" as often as "budget" was
  set_notes     slide 150's notes body text is "Updated speaker notes."
  delete_slide  one slide fewer and the deleted slide's title is gone
  duplicate     one slide more; slides N and N+1 have the same title
  chart_data    that chart's caches hold A..E and 1..5 (one series)
  table_row     that table has one more row, all rows the same cell count
  replace_image that picture's image part holds the new bytes
Also recorded: parts changed (integrity_fast) of the kept output.

Usage: PPTX_WORK=/scratch python3 -I pptx_perf.py [RUNS]   -> results/pptx-perf.json
"""

from __future__ import annotations

import os
import shutil
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_common import (A_NS, C_NS, HERE, P_NS, R_NS, RESULTS, WORK, integrity_fast, lumeo_apply, paper_run, png,  # noqa: E402
                         rels_of, run, slide_parts, summarize_runs, write_json, zparts)
from pptx_make import MARKER  # noqa: E402

AQ, PQ, CQ, RQ = "{%s}" % A_NS, "{%s}" % P_NS, "{%s}" % C_NS, "{%s}" % R_NS
MID = {"text300": 150, "mixed120": 60, "charts60": 30, "media40": 20}
CATS = ["A", "B", "C", "D", "E"]


def ops_for(deck: str, new_png: Path):
    out = {}
    out["replace_one"] = (("replace_one", {"find": "Kestrel ledger", "new": "Osprey ledger"}),
                          [{"op": "replace_text", "target": {"text": "Kestrel ledger"}, "with": "Osprey ledger"}])
    m = MID[deck]
    out["delete_slide"] = (("delete_slide", {"slide": m - 1}), [{"op": "delete_slide", "slide": f"s{m}"}])
    out["duplicate"] = (("clone_slide", {"slide": m - 1}), [{"op": "duplicate_slide", "slide": f"s{m}"}])
    if deck == "text300":
        out["replace_all"] = (("replace_all", {"find": "budget", "new": "spending"}),
                              [{"op": "replace_text", "target": {"text": "budget"}, "with": "spending", "all": True}])
        out["set_notes"] = (("set_notes", {"slide": 149, "text": "Updated speaker notes."}),
                            [{"op": "set_notes", "slide": "s150", "text": "Updated speaker notes."}])
    if deck in ("mixed120", "charts60"):
        sn = 5 if deck == "mixed120" else 30
        ser = [{"name": "Plan", "values": [1, 2, 3, 4, 5]}]
        out["chart_data"] = (("chart_data", {"slide": sn - 1, "name": f"Chart {sn}", "categories": CATS, "series": ser}),
                             [{"op": "set_chart_data", "target": {"slide": f"s{sn}", "shape": f"Chart {sn}"}, "categories": CATS, "series": ser}])
    if deck == "mixed120":
        out["table_row"] = (("insert_row", {"slide": 3, "name": "Table 4", "after": 2, "copy_format_from": 2}),
                            [{"op": "insert_table_row", "target": {"slide": "s4", "shape": "Table 4"}, "after": 3}])
        out["replace_image"] = (("replace_image", {"slide": 5, "name": "Picture 6", "image": str(new_png)}),
                                [{"op": "replace_image", "target": {"slide": "s6", "shape": "Picture 6"}, "path": str(new_png)}])
    return out


def texts(parts, sp):
    return "\n".join("".join(t.text or "" for t in p.iter(AQ + "t")) for p in ET.fromstring(parts[sp]).iter(AQ + "p"))


def title(parts, sp):
    for s in ET.fromstring(parts[sp]).iter(PQ + "sp"):
        ph = next(s.iter(PQ + "ph"), None)
        if ph is not None and ph.get("type") == "title":
            return "".join(t.text or "" for t in s.iter(AQ + "t"))
    return None


def named(parts, sp, name):
    for e in ET.fromstring(parts[sp]).iter():
        c = e.find(f"./{PQ}nvGraphicFramePr/{PQ}cNvPr")
        if c is None:
            c = e.find(f"./{PQ}nvPicPr/{PQ}cNvPr")
        if c is not None and c.get("name") == name:
            return e
    return None


def check(deck, op, src: Path, out: Path, new_png: Path) -> bool:
    P0, P1 = zparts(src), zparts(out)
    s0, s1 = slide_parts(P0), slide_parts(P1)
    if op == "replace_one":
        all1 = [texts(P1, s) for s in s1]
        return not any("Kestrel ledger" in t for t in all1) and sum("Osprey ledger checkpoint" in t for t in all1) == 1
    if op == "replace_all":
        before = sum(texts(P0, s).count("budget") for s in s0)
        after = [texts(P1, s) for s in s1]
        return before > 0 and not any("budget" in t for t in after) and sum(t.count("spending") for t in after) == before + sum(texts(P0, s).count("spending") for s in s0)
    if op == "set_notes":
        sp = s1[149]
        for _, (ty, tgt, _) in rels_of(P1, sp).items():
            if ty == "notesSlide":
                for s in ET.fromstring(P1[tgt]).iter(PQ + "sp"):
                    ph = next(s.iter(PQ + "ph"), None)
                    if ph is not None and ph.get("type") == "body":
                        return "\n".join("".join(t.text or "" for t in p.iter(AQ + "t")) for p in s.iter(AQ + "p")) == "Updated speaker notes."
        return False
    m = MID[deck]
    if op == "delete_slide":
        t = title(P0, s0[m - 1])
        return len(s1) == len(s0) - 1 and t not in [title(P1, s) for s in s1]
    if op == "duplicate":
        return len(s1) == len(s0) + 1 and title(P1, s1[m - 1]) == title(P1, s1[m]) == title(P0, s0[m - 1])
    if op == "chart_data":
        sn = 5 if deck == "mixed120" else 30
        fr = named(P1, s1[sn - 1], f"Chart {sn}")
        rid = next(fr.iter(CQ + "chart")).get(RQ + "id")
        cp = rels_of(P1, s1[sn - 1])[rid][1]
        root = ET.fromstring(P1[cp])
        sers = list(root.iter(CQ + "ser"))
        if len(sers) != 1:
            return False
        cats = [v.text for v in sers[0].findall(f"{CQ}cat//{CQ}pt/{CQ}v")]
        vals = [float(v.text) for v in sers[0].findall(f"{CQ}val//{CQ}pt/{CQ}v")]
        return cats == CATS and vals == [1.0, 2.0, 3.0, 4.0, 5.0]
    if op == "table_row":
        fr0, fr1 = named(P0, s0[3], "Table 4"), named(P1, s1[3], "Table 4")
        r0 = fr0.findall(f".//{AQ}tr")
        r1 = fr1.findall(f".//{AQ}tr")
        return len(r1) == len(r0) + 1 and len({len(r.findall(AQ + "tc")) for r in r1}) == 1
    if op == "replace_image":
        pic = named(P1, s1[5], "Picture 6")
        rid = next(pic.iter(AQ + "blip")).get(RQ + "embed")
        return P1.get(rels_of(P1, s1[5])[rid][1]) == new_png.read_bytes()
    raise ValueError(op)


def main() -> int:
    runs = int(sys.argv[1]) if len(sys.argv) > 1 else 5
    d = WORK / "perf"
    if d.exists():
        shutil.rmtree(d)
    (d / "out").mkdir(parents=True)
    p = run(["python3", "-I", HERE / "pptx_make.py", d])
    assert p.returncode == 0, p.stderr
    new_png = d / "new.png"
    new_png.write_bytes(png(64, 48, (10, 200, 120)))
    results = {"runs": runs, "load_avg_start": os.getloadavg(), "decks": {}}
    for deck in ("text300", "mixed120", "charts60", "media40"):
        src = d / f"{deck}.pptx"
        results["decks"][deck] = {"bytes": src.stat().st_size, "ops": {}}
        for op, ((pop, pparams), lops) in ops_for(deck, new_png).items():
            row = {}
            for side in ("paper", "lumeo", "lumeo-nv"):
                walls, rsss, last = [], [], None
                out = d / "out" / f"{deck}.{op}.{side}.pptx"
                for _ in range(runs):
                    if side == "paper":
                        last = paper_run(pop, src, out, pparams)
                    else:
                        last = lumeo_apply(src, lops, out, *(["--no-verify"] if side == "lumeo-nv" else []))
                    walls.append(last["wall"])
                    rsss.append(last["rss"])
                e = {"status": last["status"], **summarize_runs(walls, rsss), "walls": walls}
                if last["status"] != "ok":
                    e["why"] = str(last.get("why"))[:300]
                else:
                    try:
                        e["edit_check"] = check(deck, op, src, out, new_png)
                    except Exception as exc:  # noqa: BLE001
                        e["edit_check"] = False
                        e["check_error"] = f"{type(exc).__name__}: {exc}"
                    integ = integrity_fast(src, out)
                    e["parts_changed"] = integ["parts_changed"]
                    if side == "paper":
                        e["phases_last_run"] = last.get("phases")
                if side == "lumeo-nv" and out.exists():
                    out.unlink()  # validity uses the default-flag outputs
                row[side] = e
            results["decks"][deck]["ops"][op] = row
            pp, ll = row["paper"], row["lumeo"]
            print(f"{deck:9s} {op:13s} paper {pp['status']:7s} {pp.get('median_wall_s')}s {pp.get('median_peak_rss_mb')}MB {pp.get('edit_check')} | "
                  f"lumeo {ll['status']:7s} {ll.get('median_wall_s')}s {ll.get('median_peak_rss_mb')}MB {ll.get('edit_check')} | nv {row['lumeo-nv'].get('median_wall_s')}s",
                  flush=True)
    results["load_avg_end"] = os.getloadavg()
    write_json(RESULTS / "pptx-perf.json", results)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
