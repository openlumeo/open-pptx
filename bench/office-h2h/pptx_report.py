"""Print the markdown tables of PPTX-H2H.md from results/pptx-*.json (stdlib only).

Usage: python3 -I pptx_report.py
"""

from __future__ import annotations

import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import RESULTS  # noqa: E402


def load(name):
    p = RESULTS / f"pptx-{name}.json"
    return json.loads(p.read_text()) if p.exists() else None


def short(name: str, n=48) -> str:
    return name if len(name) <= n else name[: n - 3] + "..."


def readsize(r):
    print("| deck | phrase slide | Lumeo est. tokens (outline + find + read) | paper est. tokens (inspect_pptx --text + --slides N --text) | paper compact JSON | paper hand script | facts lumeo / paper | ahead |")
    print("|---|---|---|---|---|---|---|---|")
    for k, row in r["decks"].items():
        if "skipped" in row:
            print(f"| {short(k)} | skipped: {row['skipped']} | | | | | | |")
            continue
        lf = row["lumeo"]["locate_facts"] and row["lumeo"]["detail_facts"]
        pf = row["paper"]["locate_facts"] and row["paper"]["detail_facts"]
        e = row["est_tokens"]
        note = "" if row["paper"]["locate"]["exit"] == 0 else " (inspect_pptx exit %d)" % row["paper"]["locate"]["exit"]
        print(f"| {short(k)} | s{row['slide']} | {e['lumeo']:,} | {e['paper']:,}{note} | {e['paper_compact']:,} | {e['paper_script']:,} | {lf} / {pf} | {row['ahead']} |")


def traps(r):
    print("| trap | expect | paper-pptx | Lumeo |")
    print("|---|---|---|---|")
    for k, row in r.items():
        if k == "inputs":
            continue
        cells = []
        for side in ("paper", "lumeo"):
            e = row[side]
            o = e["outcome"]
            if e["status"] == "refused":
                o += f" ({e.get('kind')})"
            cells.append(o)
        print(f"| {k} | {row['expect']} | {cells[0]} | {cells[1]} |")


def preserve(r):
    print("| deck | word | edit A paper / Lumeo | edit B (delete last slide) paper / Lumeo |")
    print("|---|---|---|---|")

    def cell(e):
        if "skipped" in e:
            return "skipped"
        out = []
        for side in ("paper", "lumeo"):
            x = e[side]
            if x["status"] != "ok":
                out.append(f"{x['status']} ({x.get('kind')})")
            else:
                s = "pass" if x["pass"] else "FAIL"
                if not x["pass"]:
                    s += " " + ", ".join(x["unexpected"][:4]) + (f" orphans {x['orphans_left']}" if x.get("orphans_left") else "")
                out.append(s)
        return " / ".join(out)

    for k, row in r.items():
        print(f"| {short(k, 56)} | {row['word']} | {cell(row['one_word'])} | {cell(row['delete_last'])} |")


def hostile(r):
    print("| set | variant | lumeo check | lumeo apply | paper open+save | paper edit+patch_save | peak RSS MB lumeo apply / paper edit |")
    print("|---|---|---|---|---|---|---|")
    for st in ("corpus", "wrapped_paper", "wrapped_gen", "xml", "broken"):
        for name, row in r[st].items():
            def v(e, apply=False):
                s = e["verdict"]
                if s == "refused" and e.get("kind"):
                    s += f" ({e['kind']})"
                elif s == "refused" and e.get("why"):
                    w = e["why"]
                    s += f" ({w.split(':')[0][:40]})"
                elif s == "refused" and e.get("error"):
                    s += f" ({e['error'].split(':')[0][:40]})"
                if s.startswith("accepted") and e.get("output_passes_paper_checks") is False:
                    s = "**accepted, output fails Paper's checks**"
                if apply and e.get("warnings"):
                    s += " + warning"
                return s
            rss = lambda e: f"{(e.get('peak_rss_bytes') or 0) / 2**20:.0f}"  # noqa: E731
            print(f"| {st} | {name} | {v(row['lumeo_check'])} | {v(row['lumeo_apply'], True)} | {v(row['paper_open'])} | {v(row['paper_edit'])} | {rss(row['lumeo_apply'])} / {rss(row['paper_edit'])} |")


def perf(r):
    print("| deck | operation | paper s | lumeo s | lumeo --no-verify s | paper MB | lumeo MB | edit check paper / lumeo | wall ratio | memory ratio |")
    print("|---|---|---|---|---|---|---|---|---|---|")
    for deck, d in r["decks"].items():
        for op, row in d["ops"].items():
            p, lu, nv = row["paper"], row["lumeo"], row["lumeo-nv"]
            wr = (p["median_wall_s"] / lu["median_wall_s"]) if p.get("median_wall_s") and lu.get("median_wall_s") else None
            mr = (p["median_peak_rss_mb"] / lu["median_peak_rss_mb"]) if p.get("median_peak_rss_mb") and lu.get("median_peak_rss_mb") else None
            print(f"| {deck} | {op} | {p.get('median_wall_s')} | {lu.get('median_wall_s')} | {nv.get('median_wall_s')} | {p.get('median_peak_rss_mb')} | {lu.get('median_peak_rss_mb')} | "
                  f"{p.get('edit_check', p['status'])} / {lu.get('edit_check', lu['status'])} | {wr and f'{wr:.1f}x'} | {mr and f'{mr:.1f}x'} |")


def validity(r):
    print("| set | side | outputs | pass every check | no check newly failed and the other library opens it |")
    print("|---|---|---|---|---|")
    for st, sides in r["summary"].items():
        for side, s in sides.items():
            print(f"| {st} | {side} | {s['outputs']} | {s['valid']} | {s['good']} |")


def main() -> int:
    for title, name, fn in (("1. read size", "readsize", readsize), ("2. traps", "traps", traps), ("3. preservation", "preserve", preserve),
                            ("4. validity", "validity", validity), ("5. hostile", "hostile", hostile), ("6. speed", "perf", perf)):
        r = load(name)
        print(f"\n## {title}\n")
        if r is None:
            print("(no results)")
            continue
        fn(r)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
