"""Measurement 4 (pptx): are the outputs valid under the package checks Paper's graders use?

Decided before the first run (phase-4 rule 2).

Neither PowerPoint nor LibreOffice Impress is available (Impress could not be built
offline; see PPTX-H2H.md). The instrument is Paper's own validate_pptx_package (imported
read-only from a Paper task grader): canonical member names, content types, every XML
member parses, relationship references and integrity, reachability (no orphan parts),
OOXML child order of the roots and paragraph properties, presentation slide ids,
editable chart ownership (no shared chart or workbook), chart caches agree with their
embedded workbooks. allow_shared_graphs=True only for inputs that share a chart or a
workbook by construction (pptx_traps SHARED_INPUT).

Files: every output kept by pptx_traps.py ($PPTX_WORK/traps/out), pptx_preserve.py
($PPTX_WORK/preserve/out) and pptx_perf.py ($PPTX_WORK/perf/out), both sides, and each
output's input as a control.
Per output:
  valid       every check passes
  new_fail    a failed check message that its input does not fail (a check the edit broke)
  cross_open  the OTHER library opens it: paper-pptx Presentation(path) for Lumeo outputs;
              `lumeo-office verify` exit 0 for paper outputs
Pass rule: a side's output is good when it has no new_fail and cross_open is true. The
summary counts good outputs per side and set.

Usage: PPTX_WORK=/scratch python3 -I pptx_validity.py   -> results/pptx-validity.json
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_common import PAPER_PPTX_PY, REPO, RESULTS, WORK, lumeo_bin, paper_validate, run, write_json  # noqa: E402
from pptx_traps import SHARED_INPUT, traps  # noqa: E402

OPEN = "import sys\nfrom pptx import Presentation\nfor f in sys.argv[1:]:\n    try:\n        Presentation(f); print('OK', f)\n    except Exception as e:\n        print('FAIL', f, type(e).__name__, str(e)[:200].replace(chr(10), ' '))\n"


def inputs():
    pairs = []  # (set, output, input, allow_shared)
    tdir = WORK / "traps"
    if tdir.exists():
        for trap, (deck, *_rest) in traps(tdir / "new-logo.png").items():
            for side in ("paper", "lumeo"):
                o = tdir / "out" / f"{trap}.{side}.pptx"
                if o.exists():
                    pairs.append(("traps", side, o, tdir / "src" / f"{deck}.pptx", deck in SHARED_INPUT))
    pdir = WORK / "preserve" / "out"
    corpus = {p.stem: p for p in (REPO / "tests" / "corpus").rglob("*.pptx")}
    if pdir.exists():
        for o in sorted(pdir.glob("*.pptx")):
            stem, _edit, side = o.name[:-5].rsplit(".", 2)
            pairs.append(("preserve", side, o, corpus[stem], False))
    fdir = WORK / "perf" / "out"
    if fdir.exists():
        for o in sorted(fdir.glob("*.pptx")):
            deck, _op, side = o.name[:-5].split(".", 2)
            pairs.append(("perf", side, o, WORK / "perf" / f"{deck}.pptx", False))
    return pairs


def main() -> int:
    pairs = inputs()
    script = WORK / "paper_open_many.py"
    script.write_text(OPEN)
    lumeo_outs = [str(o) for _, side, o, _, _ in pairs if side == "lumeo"]
    opened = {}
    for i in range(0, len(lumeo_outs), 40):
        p = run([PAPER_PPTX_PY, "-I", script, *lumeo_outs[i:i + 40]])
        for line in p.stdout.splitlines():
            bits = line.split(" ", 2)
            opened[bits[1]] = (bits[0] == "OK", bits[2] if len(bits) > 2 else "")
    controls = {}
    rows = []
    summary: dict = {}
    for st, side, o, src, shared in pairs:
        if str(src) not in controls:
            controls[str(src)] = paper_validate(src, allow_shared_graphs=shared)
        v = paper_validate(o, allow_shared_graphs=shared)
        new = [m for m in v["failures"] if m not in controls[str(src)]["failures"]]
        if side == "lumeo":
            co, why = opened.get(str(o), (False, "not run"))
        else:
            pr = run([lumeo_bin(), "verify", o])
            co, why = pr.returncode == 0, pr.stdout[-300:]
        good = not new and co
        rows.append({"set": st, "side": side, "output": o.name, "input": src.name, "valid": v["ok"], "failures": v["failures"][:5],
                     "new_fail": new[:5], "cross_open": co, "cross_open_detail": None if co else why, "good": good})
        s = summary.setdefault(st, {}).setdefault(side, {"outputs": 0, "valid": 0, "good": 0, "new_fail": 0, "cross_open_fail": 0})
        s["outputs"] += 1
        s["valid"] += v["ok"]
        s["good"] += good
        s["new_fail"] += bool(new)
        s["cross_open_fail"] += not co
    ctl = {k: {"ok": v["ok"], "failures": v["failures"][:3]} for k, v in controls.items()}
    write_json(RESULTS / "pptx-validity.json", {"summary": summary, "controls": ctl, "rows": rows})
    print(json.dumps(summary, indent=1))
    for r in rows:
        if not r["good"]:
            print("NOT GOOD", r["set"], r["side"], r["output"], r["new_fail"], r["cross_open_detail"])
    print("controls failing:", {k: v["failures"][:2] for k, v in ctl.items() if not v["ok"]})
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
