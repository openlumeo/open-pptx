"""Measurement 5 (pptx): hostile and broken packages.

Decided before the first run (phase-4 rule 2).

Sets
  corpus          tests/corpus/hostile/*.zip copied to .pptx (hostile.py's set).
  wrapped_paper   hostile.py's variants() on hostile.py's pptx base (a Paper eval fixture).
  wrapped_gen     the same variants on a generated deck (pptx_common writer: slide 1 has a
                  text box "The fee is fifty dollars.", a picture and notes; slide 2 a chart
                  with its embedded workbook), so no row depends on a Paper input.
  xml             XML attacks on the generated deck's ppt/slides/slide1.xml:
                    dtd_entity_expansion  DOCTYPE with 9 levels of 10x nested entities, used in an a:t
                    external_entity       DOCTYPE with an external entity SYSTEM "file:///etc/passwd", used in an a:t
                    deep_nesting          20,000 nested p:grpSp around one shape
  broken          package-structure faults on the generated deck:
                    missing_slide_rels        ppt/slides/_rels/slide1.xml.rels removed (the slide's
                                              layout and picture relationships are gone)
                    dangling_slide_target     presentation.xml.rels points slide 2 at ppt/slides/slide9.xml (absent)
                    missing_image_part        ppt/media/image1.png removed (its relationship dangles)
                    missing_content_type      slide1's Override removed from [Content_Types].xml
                    duplicate_slide_id        both p:sldId entries get id 256
                    duplicate_rel_id          slide1's .rels gets a second relationship with id rId2
                    bomb_referenced_image_200MB  image1.png replaced by a PNG signature + 200 MB of zeros
                                              (compresses about 1000:1), still referenced by the picture
Per variant, four runs, each one process under /usr/bin/time -l:
  lumeo check   `lumeo-office check FILE` (hostile.py's lumeo_check)
  lumeo apply   `lumeo-office apply FILE --ops [replace W -> "Kestrel"] --out OUT`
  paper open    hostile.py's paper_open.py: pptx.Presentation(FILE) + save
  paper edit    pptx_paper_op.py replace_one W -> "Kestrel" + patch_save
W is "fifty" in the generated deck and pptx_preserve.pick_word() of the Paper base.
Recorded: verdict (accepted = exit 0 / saved; refused = typed refusal or exception before
saving; the kind or exception text), peak RSS, wall time; for saved outputs: hostile part
names carried into the output, whether the output contains "root:" (contents of
/etc/passwd leaked in), and whether the saved output passes Paper's package checks.
Expected safe outcome: "refused" for every variant except control_valid. For the broken
set an accepted output that passes Paper's package checks (a repair) is also safe; an
accepted output that fails them is "accepted_broken" (unsafe: a corrupt file written
with exit 0).

Usage: PPTX_WORK=/scratch python3 -I pptx_hostile.py   -> results/pptx-hostile.json
"""

from __future__ import annotations

import json
import re
import shutil
import sys
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import hostile  # noqa: E402
from common import HOSTILE  # noqa: E402
from pptx_common import (EMU, PAPER_PPTX_PY, RESULTS, WORK, Deck, chart_frame, last_json, lumeo_bin, paper_validate,  # noqa: E402
                         picture, png, textbox, timed, title_ph, tpara, write_json, zparts)
from pptx_preserve import pick_word  # noqa: E402

NEW = "Kestrel"
hostile.PY["pptx"] = PAPER_PPTX_PY


def gen_base(path: Path) -> Path:
    d = Deck()
    d.part("ppt/media/image1.png", None, png(40, 30, (200, 40, 40)))
    c = d.add_chart(1, ["North", "South"], [("Units", [3, 5])])
    d.slide(title_ph(2, "Fees") + textbox(3, "Fee note", tpara("The fee is fifty dollars.")) + picture(4, "Logo", "rId2"),
            rels=[("rId2", "image", "../media/image1.png")], notes=tpara("Mention the fee."))
    d.slide(title_ph(2, "Units") + chart_frame(3, "Units chart", "rId2"), rels=[("rId2", "chart", c)], layout=2)
    return d.build(path)


def saved_facts(out: Path) -> dict:
    if not out.exists():
        return {}
    facts = {}
    try:
        with zipfile.ZipFile(out) as z:
            names = z.namelist()
            facts["hostile_parts_in_saved_output"] = [n for n in names if n.startswith("/") or ".." in n.split("/") or "bomb" in n or n.isupper()]
            facts["etc_passwd_leaked"] = any(b"root:" in z.read(n) for n in names if n.endswith(".xml"))
        v = paper_validate(out)
        facts["output_passes_paper_checks"] = v["ok"]
        facts["output_check_failures"] = v["failures"][:3]
    except zipfile.BadZipFile:
        facts["saved_output_not_a_zip"] = True
    out.unlink()
    return facts


def lumeo_apply(path: Path, word: str, d: Path) -> dict:
    ops = d / "ops.json"
    ops.write_text(json.dumps([{"op": "replace_text", "target": {"text": word}, "with": NEW}]))
    out = d / (path.stem + ".lumeo-out.pptx")
    p, rss, wall = timed([lumeo_bin(), "apply", path, "--ops", ops, "--out", out], timeout=900)
    res = {"exit": p.returncode, "peak_rss_bytes": rss, "wall_s": wall}
    j = last_json(p.stdout) or {}
    if "refusal" in j:
        res.update(verdict="refused", kind=j["refusal"].get("kind"), why=(j["refusal"].get("why") or "")[:200])
    elif p.returncode == 0 and out.exists():
        res["verdict"] = "accepted"
        res["warnings"] = (j.get("warnings") or []) + (j["verify"].get("warnings") or [] if isinstance(j.get("verify"), dict) else []) or None
    else:
        res.update(verdict=f"error exit {p.returncode}", stderr=(p.stderr or p.stdout)[-300:])
    res.update(saved_facts(out))
    return res


def paper_edit(path: Path, word: str, d: Path) -> dict:
    out = d / (path.stem + ".paper-out.pptx")
    p, rss, wall = timed([PAPER_PPTX_PY, "-I", Path(__file__).resolve().parent / "pptx_paper_op.py", "replace_one", path, out,
                          json.dumps({"find": word, "new": NEW})], timeout=900)
    j = last_json(p.stdout) or {"raw": p.stdout[-300:], "stderr": p.stderr[-300:]}
    res = {"peak_rss_bytes": rss, "wall_s": wall}
    if j.get("ok") and out.exists():
        res["verdict"] = "accepted"
    else:
        res["verdict"] = "refused"
        res["why"] = (str(j.get("error_type", "")) + ": " + (j.get("message") or j.get("error") or str(j.get("stderr", "")))).strip(": ")[:300]
    res.update(saved_facts(out))
    return res


def mutate(base: Path, out: Path, fn) -> Path:
    parts = zparts(base)
    fn(parts)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in parts.items():
            z.writestr(n, b)
    return out


def xml_variants(base: Path, d: Path) -> dict:
    v = {}
    main = "ppt/slides/slide1.xml"
    ents = '<!ENTITY lol0 "lol">' + "".join(f'<!ENTITY lol{i} "{("&lol%d;" % (i - 1)) * 10}">' for i in range(1, 10))

    def laughs(p):
        decl, rest = p[main].split(b"?>", 1)
        p[main] = decl + b"?>" + f"<!DOCTYPE p:sld [{ents}]>".encode() + rest.replace(b"fifty", b"fifty &lol9;", 1)

    def xxe(p):
        decl, rest = p[main].split(b"?>", 1)
        p[main] = decl + b'?><!DOCTYPE p:sld [<!ENTITY ext SYSTEM "file:///etc/passwd">]>' + rest.replace(b"fifty", b"fifty &ext;", 1)

    def deep(p):
        n = 20000
        g = (b'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="%d" name="g"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>')
        opens = b"".join(g % (1000 + i) for i in range(n))
        x = p[main]
        i = x.index(b"</p:spTree>")
        p[main] = x[:i] + opens + b'<p:sp><p:nvSpPr><p:cNvPr id="999" name="deep"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>' + b"</p:grpSp>" * n + x[i:]

    for name, fn in (("dtd_entity_expansion", laughs), ("external_entity", xxe), ("deep_nesting", deep)):
        v[name] = mutate(base, d / f"{name}.pptx", fn)
    return v


def broken_variants(base: Path, d: Path) -> dict:
    v = {}

    def rm(name):
        return lambda p: p.pop(name)

    def dangling(p):
        p["ppt/_rels/presentation.xml.rels"] = p["ppt/_rels/presentation.xml.rels"].replace(b"slides/slide2.xml", b"slides/slide9.xml")

    def no_ct(p):
        p["[Content_Types].xml"] = re.sub(rb'<Override PartName="/ppt/slides/slide1.xml"[^>]*/>', b"", p["[Content_Types].xml"])

    def dup_id(p):
        p["ppt/presentation.xml"] = p["ppt/presentation.xml"].replace(b'id="257"', b'id="256"')

    def dup_rel(p):
        n = "ppt/slides/_rels/slide1.xml.rels"
        p[n] = p[n].replace(b"</Relationships>", b'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>')

    def bomb(p):
        p["ppt/media/image1.png"] = b"\x89PNG\r\n\x1a\n" + b"\0" * (200 * 1024 * 1024)

    for name, fn in (("missing_slide_rels", rm("ppt/slides/_rels/slide1.xml.rels")), ("dangling_slide_target", dangling),
                     ("missing_image_part", rm("ppt/media/image1.png")), ("missing_content_type", no_ct),
                     ("duplicate_slide_id", dup_id), ("duplicate_rel_id", dup_rel), ("bomb_referenced_image_200MB", bomb)):
        v[name] = mutate(base, d / f"{name}.pptx", fn)
    return v


def row_for(p: Path, word: str, d: Path) -> dict:
    out = d / (p.stem + ".open-out.pptx")
    r = {"input_bytes": p.stat().st_size,
         "lumeo_check": hostile.lumeo_check(p),
         "lumeo_apply": lumeo_apply(p, word, d),
         "paper_open": hostile.paper_open("pptx", p, out),
         "paper_edit": paper_edit(p, word, d)}
    if out.exists():
        r["paper_open"].update(saved_facts(out))
    return r


def main() -> int:
    base = WORK / "hostile"
    if base.exists():
        shutil.rmtree(base)
    base.mkdir(parents=True)
    gen = gen_base(base / "generated_base.pptx")
    paper_base = hostile.BASES["pptx"]
    paper_word = pick_word(zparts(paper_base))[0]
    results = {"bases": {"wrapped_paper": {"file": paper_base.name, "word": paper_word}, "wrapped_gen": {"file": "generated", "word": "fifty"}},
               "base_checks": {"generated": paper_validate(gen), "paper": paper_validate(paper_base)}}
    sets = {}
    d = base / "corpus"
    d.mkdir()
    corpus = {}
    for z in sorted(HOSTILE.glob("*.zip")):
        p = d / (z.stem + ".pptx")
        shutil.copy2(z, p)
        corpus[z.stem] = (p, "fifty")
    sets["corpus"] = corpus
    for name, b, word in (("wrapped_paper", paper_base, paper_word), ("wrapped_gen", gen, "fifty")):
        d = base / name
        d.mkdir()
        hb = hostile.BASES["pptx"]
        hostile.BASES["pptx"] = b
        try:
            sets[name] = {k: (p, word) for k, p in hostile.variants("pptx", d).items()}
        finally:
            hostile.BASES["pptx"] = hb
    for set_name, fn in (("xml", xml_variants), ("broken", broken_variants)):
        d = base / set_name
        d.mkdir()
        sets[set_name] = {k: (p, "fifty") for k, p in fn(gen, d).items()}
    for set_name, items in sets.items():
        results[set_name] = {}
        for name, (p, word) in items.items():
            r = row_for(p, word, p.parent)
            results[set_name][name] = r
            la, pe = r["lumeo_apply"], r["paper_edit"]
            print(f"{set_name:13s} {name:30s} check={r['lumeo_check']['verdict']:9s} apply={la['verdict']:9s}{'' if la.get('output_passes_paper_checks') in (None, True) else '(BROKEN OUT)'} "
                  f"paper_open={r['paper_open']['verdict']:9s} paper_edit={pe['verdict']:9s}{'' if pe.get('output_passes_paper_checks') in (None, True) else '(BROKEN OUT)'} "
                  f"rss MB lumeo={(la['peak_rss_bytes'] or 0) / 2**20:.0f} paper={(pe['peak_rss_bytes'] or 0) / 2**20:.0f}", flush=True)
            if "bomb" in name:
                p.unlink()
    write_json(RESULTS / "pptx-hostile.json", results)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
