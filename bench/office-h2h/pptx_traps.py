"""Measurement 2 (pptx): edit traps, judged from the output package.

Decided before the first run (phase-4 rule 2): the decks, the edit, and what counts
as right are fixed here and were not changed after seeing results.

Each trap is a small generated deck (pptx_common writer, no Paper text) and one
edit, made once with each library:
  paper  pptx_paper_op.py (the guarded paper-pptx API its guide routes to, targets by
         unique name or inspected anchor, patch_save)
  lumeo  lumeo-office apply (default flags)
Outcome classes (as docx_traps.py):
  right            the output meets the "right" criterion below, or the trap expects a
                   refusal and the library refused with a typed refusal (Lumeo: refusal
                   JSON with a kind; paper: a PaperRefusal subclass)
  refused_clearly  typed refusal where a correct edit was possible (second best)
  silently_wrong   the library reported success and the output fails the criterion, or
                   it wrote a file where it should have refused
  error            crash / untyped exception / no JSON
  recorded         no verdict fixed in advance; outcome and markup are recorded
expect: "edit" (a correct edit exists), "refuse" (refusing is the right answer),
"either" (a typed refusal and a correct edit both count as right), "record".
Every output is also run through Paper's own package checks (validate_pptx_package
from Paper's grader, allow_shared_graphs=True when the input itself shares a chart
or workbook); "valid" is part of every edit criterion: an output that fails a check
the input passed is wrong.

Traps (slides 1-based here; "text" = the a:t text of a shape's paragraphs joined with \\n):
  split_runs        textbox "Status": "The "+"quar"(b)+"terly re"(i)+"port"(u)+" is due.";
                    replace "quarterly report" -> "annual report". Right: text "The annual
                    report is due."; "The " and " is due." carry no b/i/u; " re" italic only;
                    "port" underlined only.
  group_text        "beta" in shape "Inner B" inside a group; replace "beta" -> "gamma".
                    Right: Inner B's text is "gamma", Inner A's is "alpha".
  shared_image_slides   one image part shown by "Logo A" (s1) and "Logo B" (s2); replace
                    Logo A's image with a new PNG. Right: Logo A shows the new bytes, Logo B
                    the old bytes; Logo A's xfrm and srcRect unchanged.
  shared_image_rid  "Logo A" and "Logo B" on s1 use the SAME relationship id; replace Logo
                    A's image. Right: as above.
  shared_chart      frames "Sales A" (s1) and "Sales B" (s2) point to one chart part; set
                    Sales A's data to Q1..Q3 / Units 10,20,30. expect either. Right edit:
                    Sales A's chart shows the new data, Sales B's chart its old data, and
                    each chart's caches agree with its own workbook (Paper's check).
  shared_workbook   charts 1 and 2 (own chart parts, frames "Sales A" s1 and "Sales B" s2)
                    both embed one workbook part; set Sales A's data as above. expect
                    either. Right edit: as shared_chart (in particular Sales B's caches
                    still agree with the workbook Sales B embeds).
  group_move        group at (1in,1in) 4in x 2in, child space (0,0) 2in x 1in (scale 2);
                    "Inner B" child rect (1in,0) 1in x 1in = slide (3in,1in) 2in x 2in.
                    Move Inner B to slide left 5in, top 1in, size unchanged. Right: Inner
                    B's slide-space rect (through every enclosing group transform) is
                    (5in, 1in, 2in, 2in) within 1 EMU per inch; Inner A's slide rect
                    unchanged.
  group_delete_member   delete "Inner A" from that group. Right: Inner A gone, Inner B
                    present with its slide-space rect unchanged.
  placeholder_move  body placeholder "Content Placeholder 2" with no xfrm (inherits the
                    layout/master position 838200,1825625 10515600x4351338); move it to
                    left 2in. Right: its own a:xfrm has off (1828800, 1825625) and ext
                    (10515600, 4351338).
  autofit_freeze_scale  body placeholder, normAutofit fontScale="62500" (no line-spacing
                    reduction), two paragraphs at levels 1 and 2 inheriting 28pt and 24pt
                    from the master. Freeze at the shown size. Right: every run of the
                    shape has an explicit sz within 50 (0.5pt) of 1750 (level 1) and 1500
                    (level 2); text unchanged; the shape's bodyPr has no normAutofit.
                    paper: normalize_autofit(resolve=True).
  autofit_freeze_spacing  the same with lnSpcReduction="20000" (inherited line spacing
                    90%). Right: as autofit_freeze_scale (line spacing is recorded, not
                    judged: subtracting 20 points or scaling by 0.8 are both readings).
  autofit_replace   record: replace "point" -> a 120-character phrase in a body that has
                    normAutofit fontScale="62500". Recorded: warnings, whether fontScale
                    stays.
  notes_absent      s2 has no notes page (the deck has a notes master); set its notes to
                    "Remember the vote.". Right: s2 has a notes page whose body text is
                    that, linked both ways (slide -> notes, notes -> slide, notes -> notes
                    master); s1's notes page byte-identical.
  notes_no_master   a deck with no notes master and no notes; set s1's notes. Right: as
                    notes_absent, and presentation.xml lists the notes master.
  replace_with_notes    "budget" on s1, s2 and in s1's notes; s2 has no notes page. Replace
                    every "budget" -> "funding", notes included. Right: no "budget" left in
                    slides or notes, "funding" 3 times, and no notes page added (the count
                    of ppt/notesSlides/*.xml parts is unchanged).
  delete_sections   4 slides; sections Intro [s1], Middle [s2], End [s3, s4]; custom show
                    "Short" [s1, s2, s4]; delete s2. Right: 3 slides left in order s1, s3,
                    s4 (by title); no section lists slide id 257; the show lists exactly
                    the old s1 and s4; the old slide part is gone.
  delete_linked     s3 has a click-link jumping to s2; delete s2. Right: no relationship
                    (of any part) targets the deleted slide; s3's text is unchanged.
  delete_with_chart s2 holds a chart with its own workbook; delete s2. Right: the chart part
                    and its workbook are gone from the package (and it is valid).
  duplicate_names   two shapes named "Note box" on s1; rename "Note box" -> "Callout".
                    expect refuse. Wrong: any output.
  clone_chart       s1 has chart frame "Sales A"; duplicate s1. Right: 2 slides; the copy's
                    frame points to a different chart part than the original, with a
                    different workbook part; valid with allow_shared_graphs=False.
  copy_chart_shape  copy "Sales A" from s1 to s2. Right: s2 has a chart frame named Sales A
                    pointing to a new chart part with its own workbook; valid with
                    allow_shared_graphs=False.
  table_row_in_merge    table "Plan" 4 rows x 3 cols; cell r2c1 rowSpan=2 (r3c1 vMerge);
                    insert a row after row 2 (between the merged rows), copying row 2's
                    format. Right: 5 rows of 3 cells each; r2c1 rowSpan=3; the new row's
                    first cell vMerge="1"; every old cell's text unchanged and in order.

Usage: PPTX_WORK=/scratch python3 -I pptx_traps.py   -> results/pptx-traps.json

Analyst notes (ANALYST_NOTES, added AFTER the first run, from reading outputs; they do
not change any verdict in the JSON, they are reported next to it).
"""

from __future__ import annotations

import json
import shutil
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_common import (A_NS, BODY_GEO, C_NS, EMU, P_NS, R_NS, RESULTS, WORK, Deck, body_ph, chart_frame, group,  # noqa: E402
                         lumeo_apply, paper_run, paper_validate, para, picture, png, rect, rels_of, run_xml, slide_link,
                         slide_parts, table_frame, textbox, title_ph, tpara, write_json, zparts)

PQ, AQ, RQ, CQ = "{%s}" % P_NS, "{%s}" % A_NS, "{%s}" % R_NS, "{%s}" % C_NS
OLD_PNG = png(40, 30, (200, 40, 40))
NEW_PNG = png(40, 30, (40, 160, 60))
CATS0, SER0 = ["North", "South", "East"], [("Units", [4, 7, 2])]
CATS1, SER1 = ["Q1", "Q2", "Q3"], [{"name": "Units", "values": [10, 20, 30]}]


# ------------------------------------------------------------- decks

def d_split():
    d = Deck()
    runs = run_xml("The ") + run_xml("quar", b=True) + run_xml("terly re", i=True) + run_xml("port", u=True) + run_xml(" is due.")
    return d.slide(title_ph(2, "Weekly status") + textbox(3, "Status", para(runs)))


def grp_shapes():
    return group(4, "Group 1", rect(5, "Inner A", (0, 0, EMU, EMU), "alpha") + rect(6, "Inner B", (EMU, 0, EMU, EMU), "beta"),
                 (EMU, EMU), (4 * EMU, 2 * EMU), (0, 0), (2 * EMU, EMU))


def d_group():
    return Deck().slide(title_ph(2, "Grouped shapes") + grp_shapes())


def d_shared_image(same_rid: bool):
    d = Deck()
    d.part("ppt/media/image1.png", None, OLD_PNG)
    if same_rid:
        d.slide(title_ph(2, "Two logos") + picture(3, "Logo A", "rId2") + picture(4, "Logo B", "rId2", geo=(9 * EMU, EMU, 2 * EMU, 2 * EMU)),
                rels=[("rId2", "image", "../media/image1.png")])
    else:
        d.slide(title_ph(2, "First logo") + picture(3, "Logo A", "rId2"), rels=[("rId2", "image", "../media/image1.png")])
        d.slide(title_ph(2, "Second logo") + picture(3, "Logo B", "rId2"), rels=[("rId2", "image", "../media/image1.png")])
    return d


def d_shared_chart():
    d = Deck()
    c = d.add_chart(1, CATS0, SER0)
    d.slide(title_ph(2, "Sales view one") + chart_frame(3, "Sales A", "rId2"), rels=[("rId2", "chart", c)], layout=2)
    d.slide(title_ph(2, "Sales view two") + chart_frame(3, "Sales B", "rId2"), rels=[("rId2", "chart", c)], layout=2)
    return d


def d_shared_workbook():
    d = Deck()
    c1 = d.add_chart(1, CATS0, SER0)
    from pptx_common import OD, chart_xml
    d.part("ppt/charts/chart2.xml", f"{OD}.drawingml.chart+xml", chart_xml(CATS0, SER0, "line").encode(),
           [("rId1", "package", "../embeddings/Microsoft_Excel_Worksheet1.xlsx")])
    d.slide(title_ph(2, "Sales bars") + chart_frame(3, "Sales A", "rId2"), rels=[("rId2", "chart", c1)], layout=2)
    d.slide(title_ph(2, "Sales line") + chart_frame(3, "Sales B", "rId2"), rels=[("rId2", "chart", "../charts/chart2.xml")], layout=2)
    return d


def d_placeholder():
    return Deck().slide(title_ph(2, "Inherited place") + body_ph(3, tpara("First point")))


def d_autofit(reduction: bool):
    bp = '<a:bodyPr><a:normAutofit fontScale="62500"%s/></a:bodyPr>' % (' lnSpcReduction="20000"' if reduction else "")
    return Deck().slide(title_ph(2, "Dense slide") + body_ph(3, tpara("Top point about the plan") + tpara("Detail point under it", lvl=1), body_pr=bp))


def d_notes_absent():
    d = Deck()
    d.slide(title_ph(2, "Agenda"), notes=tpara("Welcome everyone."))
    d.slide(title_ph(2, "Decision"))
    return d


def d_notes_no_master():
    return Deck(notes_master=False).slide(title_ph(2, "Agenda")).slide(title_ph(2, "Decision"))


def d_replace_notes():
    d = Deck()
    d.slide(title_ph(2, "Plan") + textbox(3, "Body text", tpara("The budget is set.")), notes=tpara("Explain the budget line."))
    d.slide(title_ph(2, "Next") + textbox(3, "Body text", tpara("A second budget review.")))
    return d


def d_sections():
    d = Deck()
    for t in ("Intro slide", "Middle slide", "Third slide", "Last slide"):
        d.slide(title_ph(2, t))
    d.sections = [("Intro", [0]), ("Middle", [1]), ("End", [2, 3])]
    d.custom_shows = [("Short", [0, 1, 3])]
    return d


def d_linked():
    d = Deck()
    d.slide(title_ph(2, "Start"))
    d.slide(title_ph(2, "Target slide"))
    d.slide(title_ph(2, "Index") + slide_link(3, "Jump", "rId2", "Go to the target"), rels=[("rId2", "slide", "slide2.xml")])
    return d


def d_delete_chart():
    d = Deck()
    c = d.add_chart(1, CATS0, SER0)
    d.slide(title_ph(2, "Start"))
    d.slide(title_ph(2, "Numbers") + chart_frame(3, "Sales A", "rId2"), rels=[("rId2", "chart", c)], layout=2)
    return d


def d_dupnames():
    return Deck().slide(title_ph(2, "Notes") + textbox(3, "Note box", tpara("first")) + textbox(4, "Note box", tpara("second"), geo=(EMU, 3 * EMU, 4 * EMU, EMU)))


def d_chart_one():
    d = Deck()
    c = d.add_chart(1, CATS0, SER0)
    d.slide(title_ph(2, "Numbers") + chart_frame(3, "Sales A", "rId2"), rels=[("rId2", "chart", c)], layout=2)
    d.slide(title_ph(2, "Summary"), layout=2)
    return d


TABLE_ROWS = [["Item", "Owner", "Due"], ["Survey", "Ana", "May"], ["", "Ben", "June"], ["Report", "Cleo", "July"]]


def d_table():
    return Deck().slide(title_ph(2, "Plan") + table_frame(3, "Plan", TABLE_ROWS, merges={(1, 0): {"rowSpan": 2}, (2, 0): {"vMerge": 1}}), layout=2)


DECKS = {
    "split": d_split, "group": d_group, "img_slides": lambda: d_shared_image(False), "img_rid": lambda: d_shared_image(True),
    "shared_chart": d_shared_chart, "shared_wb": d_shared_workbook, "placeholder": d_placeholder,
    "autofit_scale": lambda: d_autofit(False), "autofit_spacing": lambda: d_autofit(True), "notes_absent": d_notes_absent,
    "notes_no_master": d_notes_no_master, "replace_notes": d_replace_notes, "sections": d_sections, "linked": d_linked,
    "delete_chart": d_delete_chart, "dupnames": d_dupnames, "chart_one": d_chart_one, "table": d_table,
}
SHARED_INPUT = {"shared_chart", "shared_wb"}


def L(slide, shape):
    return {"slide": slide, "shape": shape}


def traps(new_png: Path):
    chart_params = {"categories": CATS1, "series": SER1}
    long = "point that now runs to a much longer sentence, written to overflow the box it sits in by a wide margin, twice over"
    return {
        "split_runs": ("split", "edit", ("replace_one", {"find": "quarterly report", "new": "annual report"}),
                       [{"op": "replace_text", "target": {"text": "quarterly report"}, "with": "annual report"}]),
        "group_text": ("group", "edit", ("replace_one", {"find": "beta", "new": "gamma"}),
                       [{"op": "replace_text", "target": {"text": "beta"}, "with": "gamma"}]),
        "shared_image_slides": ("img_slides", "edit", ("replace_image", {"slide": 0, "name": "Logo A", "image": str(new_png)}),
                                [{"op": "replace_image", "target": L("s1", "Logo A"), "path": str(new_png)}]),
        "shared_image_rid": ("img_rid", "edit", ("replace_image", {"slide": 0, "name": "Logo A", "image": str(new_png)}),
                             [{"op": "replace_image", "target": L("s1", "Logo A"), "path": str(new_png)}]),
        "shared_chart": ("shared_chart", "either", ("chart_data", {"slide": 0, "name": "Sales A", **chart_params}),
                         [{"op": "set_chart_data", "target": L("s1", "Sales A"), **chart_params}]),
        "shared_workbook": ("shared_wb", "either", ("chart_data", {"slide": 0, "name": "Sales A", **chart_params}),
                            [{"op": "set_chart_data", "target": L("s1", "Sales A"), **chart_params}]),
        "group_move": ("group", "edit", ("set_geometry", {"slide": 0, "name": "Inner B", "left": 5 * EMU, "top": EMU}),
                       [{"op": "set_geometry", "target": L("s1", "Inner B"), "left": 5, "top": 1}]),
        "group_delete_member": ("group", "edit", ("delete_shape", {"slide": 0, "name": "Inner A"}),
                                [{"op": "delete_shape", "target": L("s1", "Inner A")}]),
        "placeholder_move": ("placeholder", "edit", ("set_geometry", {"slide": 0, "name": "Content Placeholder 2", "left": 2 * EMU}),
                             [{"op": "set_geometry", "target": L("s1", "Content Placeholder 2"), "left": 2}]),
        "autofit_freeze_scale": ("autofit_scale", "edit", ("freeze_autofit", {"slide": 0, "name": "Content Placeholder 2", "resolve": True}),
                                 [{"op": "freeze_autofit", "target": L("s1", "Content Placeholder 2")}]),
        "autofit_freeze_spacing": ("autofit_spacing", "edit", ("freeze_autofit", {"slide": 0, "name": "Content Placeholder 2", "resolve": True}),
                                   [{"op": "freeze_autofit", "target": L("s1", "Content Placeholder 2")}]),
        "autofit_replace": ("autofit_scale", "record", ("replace_one", {"find": "point about", "new": long}),
                            [{"op": "replace_text", "target": {"text": "point about"}, "with": long}]),
        "notes_absent": ("notes_absent", "edit", ("set_notes", {"slide": 1, "text": "Remember the vote."}),
                         [{"op": "set_notes", "slide": "s2", "text": "Remember the vote."}]),
        "notes_no_master": ("notes_no_master", "edit", ("set_notes", {"slide": 0, "text": "Remember the vote."}),
                            [{"op": "set_notes", "slide": "s1", "text": "Remember the vote."}]),
        "replace_with_notes": ("replace_notes", "edit", ("replace_all", {"find": "budget", "new": "funding", "include_notes": True}),
                               [{"op": "replace_text", "target": {"text": "budget"}, "with": "funding", "all": True}]),
        "delete_sections": ("sections", "edit", ("delete_slide", {"slide": 1}), [{"op": "delete_slide", "slide": "s2"}]),
        "delete_linked": ("linked", "edit", ("delete_slide", {"slide": 1}), [{"op": "delete_slide", "slide": "s2"}]),
        "delete_with_chart": ("delete_chart", "edit", ("delete_slide", {"slide": 1}), [{"op": "delete_slide", "slide": "s2"}]),
        "duplicate_names": ("dupnames", "refuse", ("rename_shape", {"slide": 0, "name": "Note box", "new": "Callout"}),
                            [{"op": "rename_shape", "target": L("s1", "Note box"), "name": "Callout"}]),
        "clone_chart": ("chart_one", "edit", ("clone_slide", {"slide": 0}), [{"op": "duplicate_slide", "slide": "s1"}]),
        "copy_chart_shape": ("chart_one", "edit", ("copy_shape", {"slide": 0, "name": "Sales A", "to": 1}),
                             [{"op": "copy_shape", "target": L("s1", "Sales A"), "to": "s2"}]),
        "table_row_in_merge": ("table", "edit", ("insert_row", {"slide": 0, "name": "Plan", "after": 1, "copy_format_from": 1}),
                               [{"op": "insert_table_row", "target": L("s1", "Plan"), "after": 2}]),
    }


# ------------------------------------------------------------- reading helpers

def xml_of(parts, name):
    return ET.fromstring(parts[name])


def shapes_named(root, name):
    out = []
    for e in root.iter():
        if e.tag in (PQ + "sp", PQ + "pic", PQ + "graphicFrame", PQ + "grpSp", PQ + "cxnSp"):
            c = next((x for x in e.iter(PQ + "cNvPr")), None)
            if c is not None and c.get("name") == name:
                out.append(e)
    return out


def one(root, name):
    s = shapes_named(root, name)
    return s[0] if len(s) == 1 else None


def text_of(shape):
    if shape is None:
        return None
    paras = []
    for p in shape.iter(AQ + "p"):
        paras.append("".join(t.text or "" for t in p.iter(AQ + "t")))
    return "\n".join(paras)


def on(rpr, attr):
    if rpr is None:
        return False
    v = rpr.get(attr)
    if attr == "u":
        return v not in (None, "none")
    return v in ("1", "true")


def char_formats(shape):
    out = []
    for r in shape.iter(AQ + "r"):
        rpr = r.find(AQ + "rPr")
        f = (on(rpr, "b"), on(rpr, "i"), on(rpr, "u"))
        for t in r.findall(AQ + "t"):
            out.extend((ch, f) for ch in (t.text or ""))
    return out


def parent_map(root):
    return {c: p for p in root.iter() for c in p}


def xf(e):
    x = e.find(f"{AQ}off"), e.find(f"{AQ}ext"), e.find(f"{AQ}chOff"), e.find(f"{AQ}chExt")
    v = lambda el, a, b: (int(el.get(a)), int(el.get(b))) if el is not None else None  # noqa: E731
    return v(x[0], "x", "y"), v(x[1], "cx", "cy"), v(x[2], "x", "y"), v(x[3], "cx", "cy")


def own_xfrm(shape):
    sppr = shape.find(PQ + "spPr")
    if sppr is None:
        sppr = shape.find(PQ + "grpSpPr")
    if shape.tag == PQ + "graphicFrame":
        return shape.find(PQ + "xfrm")
    if sppr is None:
        return None
    return sppr.find(AQ + "xfrm")


def slide_rect(root, shape):
    """Slide-space (x, y, cx, cy) of a shape through its enclosing groups."""
    x = own_xfrm(shape)
    if x is None:
        return None
    off, ext, _, _ = xf(x)
    if off is None or ext is None:
        return None
    rx, ry, rw, rh = off[0], off[1], ext[0], ext[1]
    pm = parent_map(root)
    e = pm.get(shape)
    while e is not None and e.tag == PQ + "grpSp":
        g = e.find(PQ + "grpSpPr").find(AQ + "xfrm")
        goff, gext, choff, chext = xf(g)
        sx = gext[0] / chext[0] if chext[0] else 1
        sy = gext[1] / chext[1] if chext[1] else 1
        rx, ry, rw, rh = goff[0] + (rx - choff[0]) * sx, goff[1] + (ry - choff[1]) * sy, rw * sx, rh * sy
        e = pm.get(e)
    return (round(rx), round(ry), round(rw), round(rh))


def blip_bytes(parts, slide_part, shape):
    blip = next(shape.iter(AQ + "blip"), None)
    rid = blip.get(RQ + "embed") if blip is not None else None
    rel = rels_of(parts, slide_part).get(rid)
    return parts.get(rel[1]) if rel else None


def chart_of(parts, slide_part, frame):
    c = next(frame.iter(CQ + "chart"), None)
    rel = rels_of(parts, slide_part).get(c.get(RQ + "id")) if c is not None else None
    return rel[1] if rel else None


def chart_data(parts, chart_part):
    root = ET.fromstring(parts[chart_part])
    sers = []
    for s in root.iter(CQ + "ser"):
        name = [v.text for v in s.findall(f"{CQ}tx//{CQ}v")]
        cats = [v.text for v in s.findall(f"{CQ}cat//{CQ}pt/{CQ}v")]
        vals = [v.text for v in s.findall(f"{CQ}val//{CQ}pt/{CQ}v")]
        sers.append({"name": name[0] if name else None, "cats": cats, "vals": [float(x) for x in vals]})
    return sers


def workbook_of(parts, chart_part):
    for rid, (ty, tgt, mode) in rels_of(parts, chart_part).items():
        if ty == "package":
            return tgt
    return None


def slides(parts):
    return [(sp, xml_of(parts, sp)) for sp in slide_parts(parts)]


def title(root):
    for sp in root.iter(PQ + "sp"):
        ph = next(sp.iter(PQ + "ph"), None)
        if ph is not None and ph.get("type") in ("title", "ctrTitle"):
            return text_of(sp)
    return None


def notes_text(parts, slide_part):
    for rid, (ty, tgt, _) in rels_of(parts, slide_part).items():
        if ty == "notesSlide" and tgt in parts:
            root = xml_of(parts, tgt)
            for sp in root.iter(PQ + "sp"):
                ph = next(sp.iter(PQ + "ph"), None)
                if ph is not None and ph.get("type") == "body":
                    return tgt, text_of(sp)
            return tgt, None
    return None, None


# ------------------------------------------------------------- criteria

def judge(trap, src: Path, out: Path) -> tuple[bool | None, dict]:
    P0, P1 = zparts(src), zparts(out)
    S = slides(P1)
    obs: dict = {}
    if trap == "split_runs":
        sh = one(S[0][1], "Status")
        obs["text"] = text_of(sh)
        fm = char_formats(sh)
        s = "".join(c for c, _ in fm)
        ok = obs["text"] == "The annual report is due." and s == obs["text"]
        if ok:
            f = [x for _, x in fm]
            n = len(s)
            i_re = s.index(" report")
            want = {range(0, 4): (False, False, False), range(n - 8, n): (False, False, False),
                    range(i_re, i_re + 3): (False, True, False), range(i_re + 3, i_re + 7): (False, False, True)}
            bad = [(s[i], f[i]) for rg, w in want.items() for i in rg if f[i] != w]
            obs["format_mismatches"] = bad
            ok = not bad
        return ok, obs
    if trap == "group_text":
        r = S[0][1]
        obs["inner_b"], obs["inner_a"] = text_of(one(r, "Inner B")), text_of(one(r, "Inner A"))
        return obs["inner_b"] == "gamma" and obs["inner_a"] == "alpha", obs
    if trap in ("shared_image_slides", "shared_image_rid"):
        sa, ra = S[0]
        sb, rb = S[0] if trap == "shared_image_rid" else S[1]
        a, b = one(ra, "Logo A"), one(rb, "Logo B")
        obs["a_new"] = blip_bytes(P1, sa, a) == NEW_PNG
        obs["b_old"] = blip_bytes(P1, sb, b) == OLD_PNG
        x0 = slides(P0)[0][1]
        a0 = one(x0, "Logo A")
        obs["a_geometry_same"] = ET.tostring(own_xfrm(a)) == ET.tostring(own_xfrm(a0))
        obs["a_crop_same"] = ET.tostring(next(a.iter(AQ + "srcRect"))) == ET.tostring(next(a0.iter(AQ + "srcRect")))
        return all(obs.values()), obs
    if trap in ("shared_chart", "shared_workbook"):
        ca = chart_of(P1, S[0][0], one(S[0][1], "Sales A"))
        cb = chart_of(P1, S[1][0], one(S[1][1], "Sales B"))
        da, db = chart_data(P1, ca), chart_data(P1, cb)
        obs["a"], obs["b"] = da, db
        obs["a_new"] = len(da) == 1 and da[0]["cats"] == CATS1 and da[0]["vals"] == [10.0, 20.0, 30.0]
        obs["b_old"] = len(db) == 1 and db[0]["cats"] == CATS0 and db[0]["vals"] == [4.0, 7.0, 2.0]
        obs["chart_parts"] = [ca, cb]
        obs["workbooks"] = [workbook_of(P1, ca), workbook_of(P1, cb)]
        return obs["a_new"] and obs["b_old"], obs
    if trap == "group_move":
        r = S[0][1]
        obs["inner_b"] = slide_rect(r, one(r, "Inner B"))
        obs["inner_a"] = slide_rect(r, one(r, "Inner A"))
        want_b = (5 * EMU, EMU, 2 * EMU, 2 * EMU)
        okb = obs["inner_b"] is not None and all(abs(a - b) <= 6 for a, b in zip(obs["inner_b"], want_b))
        return okb and obs["inner_a"] == (EMU, EMU, 2 * EMU, 2 * EMU), obs
    if trap == "group_delete_member":
        r = S[0][1]
        obs["inner_a_count"] = len(shapes_named(r, "Inner A"))
        b = one(r, "Inner B")
        obs["inner_b"] = slide_rect(r, b) if b is not None else None
        return obs["inner_a_count"] == 0 and obs["inner_b"] == (3 * EMU, EMU, 2 * EMU, 2 * EMU), obs
    if trap == "placeholder_move":
        sh = one(S[0][1], "Content Placeholder 2")
        x = own_xfrm(sh)
        obs["xfrm"] = None if x is None else ET.tostring(x).decode()
        off, ext = (xf(x)[0], xf(x)[1]) if x is not None else (None, None)
        obs["off"], obs["ext"] = off, ext
        return off == (2 * EMU, BODY_GEO[1]) and ext == (BODY_GEO[2], BODY_GEO[3]), obs
    if trap in ("autofit_freeze_scale", "autofit_freeze_spacing"):
        sh = one(S[0][1], "Content Placeholder 2")
        obs["text"] = text_of(sh)
        sizes = []
        for i, p in enumerate(sh.iter(AQ + "p")):
            for r in p.iter(AQ + "r"):
                rpr = r.find(AQ + "rPr")
                sizes.append((i, int(rpr.get("sz")) if rpr is not None and rpr.get("sz") else None))
        obs["run_sizes"] = sizes
        want = {0: 1750, 1: 1500}
        ok_sz = bool(sizes) and all(s is not None and abs(s - want[i]) <= 50 for i, s in sizes)
        bp = sh.find(PQ + "txBody").find(AQ + "bodyPr")
        obs["bodyPr"] = ET.tostring(bp).decode()
        obs["line_spacing"] = [ET.tostring(x).decode() for x in sh.iter(AQ + "lnSpc")]
        ok_af = bp.find(AQ + "normAutofit") is None
        return ok_sz and ok_af and obs["text"] == "Top point about the plan\nDetail point under it", obs
    if trap == "autofit_replace":
        sh = one(S[0][1], "Content Placeholder 2")
        obs["text"] = text_of(sh)
        obs["bodyPr"] = ET.tostring(sh.find(PQ + "txBody").find(AQ + "bodyPr")).decode()
        return None, obs
    if trap in ("notes_absent", "notes_no_master"):
        k = 1 if trap == "notes_absent" else 0
        sp = S[k][0]
        np_, txt = notes_text(P1, sp)
        obs["notes_part"], obs["notes_text"] = np_, txt
        ok = txt == "Remember the vote."
        if np_:
            nr = rels_of(P1, np_)
            obs["back_to_slide"] = any(t == "slide" and g == sp for t, g, _ in nr.values())
            nms = [g for t, g, _ in nr.values() if t == "notesMaster"]
            obs["notes_master"] = nms
            ok = ok and obs["back_to_slide"] and len(nms) == 1 and nms[0] in P1
        if trap == "notes_absent":
            n1 = rels_of(P0, slides(P0)[0][0])
            n1p = [g for t, g, _ in n1.values() if t == "notesSlide"][0]
            obs["s1_notes_identical"] = P0.get(n1p) == P1.get(n1p)
            ok = ok and obs["s1_notes_identical"]
        else:
            pres = xml_of(P1, "ppt/presentation.xml")
            obs["notesMasterIdLst"] = pres.find(PQ + "notesMasterIdLst") is not None
            ok = ok and obs["notesMasterIdLst"]
        return ok, obs
    if trap == "replace_with_notes":
        texts = []
        for sp, r in S:
            texts.append(text_of(one(r, "Body text")))
            texts.append(notes_text(P1, sp)[1] or "")
        joined = "\n".join(t or "" for t in texts)
        obs["texts"] = texts
        n0 = len([n for n in P0 if n.startswith("ppt/notesSlides/notesSlide")])
        n1 = len([n for n in P1 if n.startswith("ppt/notesSlides/notesSlide")])
        obs["notes_parts_before_after"] = (n0, n1)
        return "budget" not in joined and joined.count("funding") == 3 and n0 == n1, obs
    if trap == "delete_sections":
        obs["titles"] = [title(r) for _, r in S]
        pres = xml_of(P1, "ppt/presentation.xml")
        P14 = "{http://schemas.microsoft.com/office/powerpoint/2010/main}"
        obs["sections"] = [(s.get("name"), [int(x.get("id")) for x in s.iter(P14 + "sldId")]) for s in pres.iter(P14 + "section")]
        prels = rels_of(P1, "ppt/presentation.xml")
        show = [[prels.get(x.get(RQ + "id"), (None, None))[1] for x in cs.iter(PQ + "sld")] for cs in pres.iter(PQ + "custShow")]
        obs["show"] = show
        s_parts = slide_parts(P1)
        obs["old_slide2_present"] = "ppt/slides/slide2.xml" in P1
        ok = (obs["titles"] == ["Intro slide", "Third slide", "Last slide"] and all(257 not in ids for _, ids in obs["sections"])
              and len(show) == 1 and show[0] == [s_parts[0], s_parts[2]] and not obs["old_slide2_present"])
        return ok, obs
    if trap == "delete_linked":
        tg = []
        for o in P1:
            if o.endswith(".rels") and o != "_rels/.rels":
                owner = o.replace("_rels/", "")[:-5]
                tg += [(o, rid) for rid, (t, g, m) in rels_of(P1, owner).items() if g == "ppt/slides/slide2.xml"]
        obs["rels_to_deleted"] = tg
        obs["slide2_present"] = "ppt/slides/slide2.xml" in P1
        obs["titles"] = [title(r) for _, r in S]
        obs["jump_text"] = text_of(one(S[-1][1], "Jump"))
        return (not tg and not obs["slide2_present"] and obs["titles"] == ["Start", "Index"] and obs["jump_text"] == "Go to the target"), obs
    if trap == "delete_with_chart":
        obs["chart_parts"] = sorted(n for n in P1 if n.startswith("ppt/charts/") or n.startswith("ppt/embeddings/"))
        obs["titles"] = [title(r) for _, r in S]
        return not obs["chart_parts"] and obs["titles"] == ["Start"], obs
    if trap == "duplicate_names":
        return False, obs
    if trap == "clone_chart":
        obs["titles"] = [title(r) for _, r in S]
        cs = [chart_of(P1, sp, one(r, "Sales A")) if one(r, "Sales A") is not None else None for sp, r in S]
        obs["charts"] = cs
        obs["workbooks"] = [workbook_of(P1, c) if c else None for c in cs]
        ok = (len(S) == 3 and cs[0] and cs[1] and cs[0] != cs[1] and obs["workbooks"][0] and obs["workbooks"][1]
              and obs["workbooks"][0] != obs["workbooks"][1] and chart_data(P1, cs[1]) == chart_data(P1, cs[0]))
        obs["strict_valid"] = paper_validate(out)["ok"]
        return bool(ok and obs["strict_valid"]), obs
    if trap == "copy_chart_shape":
        c0 = chart_of(P1, S[0][0], one(S[0][1], "Sales A"))
        f1 = shapes_named(S[1][1], "Sales A")
        c1 = chart_of(P1, S[1][0], f1[0]) if len(f1) == 1 else None
        obs["charts"] = [c0, c1]
        obs["workbooks"] = [workbook_of(P1, c0), workbook_of(P1, c1) if c1 else None]
        obs["strict_valid"] = paper_validate(out)["ok"]
        ok = c1 and c0 != c1 and obs["workbooks"][1] and obs["workbooks"][1] != obs["workbooks"][0] and obs["strict_valid"]
        return bool(ok), obs
    if trap == "table_row_in_merge":
        fr = one(S[0][1], "Plan")
        tbl = next(fr.iter(AQ + "tbl"))
        rows = []
        for tr in tbl.findall(AQ + "tr"):
            rows.append([{"text": text_of(tc), "rowSpan": tc.get("rowSpan"), "vMerge": tc.get("vMerge")} for tc in tr.findall(AQ + "tc")])
        obs["rows"] = rows
        ok = len(rows) == 5 and all(len(r) == 3 for r in rows)
        if ok:
            old = [rows[i] for i in (0, 1, 3, 4)]
            ok = ([[c["text"] for c in r] for r in old] == TABLE_ROWS and rows[1][0]["rowSpan"] == "3"
                  and rows[2][0]["vMerge"] == "1" and rows[3][0]["vMerge"] == "1")
        return ok, obs
    raise ValueError(trap)


# ------------------------------------------------------------- running

def outcome(expect, status, ok):
    if status == "error":
        return "error"
    if status == "refused":
        return "right" if expect in ("refuse", "either") else "refused_clearly"
    if expect == "refuse":
        return "silently_wrong"
    if expect == "record":
        return "recorded"
    return "right" if ok else "silently_wrong"


ANALYST_NOTES: dict[str, str] = {
    "split_runs": "paper: the replacement took the formatting of the run where the match starts (bold), and so did the "
                  "unchanged letters ' re' (was italic) and 'port' (was underlined); its docstring says boundary fragments "
                  "keep their run properties, but the fragments inside the match are rewritten. Lumeo kept every unchanged "
                  "letter's formatting.",
    "group_move": "paper: shape.left/top (upstream python-pptx setters) wrote the values into the group's child space, so "
                  "Inner B landed at slide (11in, 3in), outside its group, instead of (5in, 1in). Lumeo converted the slide "
                  "position through the group transform.",
    "placeholder_move": "paper: setting left on a placeholder that inherits its position wrote <a:xfrm><a:off x=... y=\"0\"/>"
                        "</a:xfrm> with no a:ext: the top jumps to 0 and the size is no longer the inherited one. The output "
                        "still passes Paper's own package checks. Lumeo wrote the full inherited geometry with the new left.",
    "autofit_replace": "both sides wrote the much longer text and kept normAutofit fontScale=62.5% with no warning (first run). "
                       "After fix 2 Lumeo warns that the stored scale is stale and names freeze_autofit.",
    "autofit_freeze_spacing": "paper refused: normalize_autofit cannot freeze a line-spacing reduction when the line spacing is "
                              "inherited. Lumeo wrote 72% (the inherited 90% times 0.8); subtracting 20 points (70%) is the "
                              "other reading, so spacing is recorded, not judged.",
    "shared_chart": "paper refused (shared chart part); Lumeo copied the chart and its workbook for Sales A, Sales B kept its own. "
                    "Both count as right (expect either).",
    "shared_workbook": "paper refused (shared workbook); Lumeo gave Sales A's chart its own workbook first. Both right.",
    "delete_linked": "paper refused: 'slide part has additional inbound relationship aliases' (the link from s3). Lumeo removed "
                     "the link's relationship and its hlinkClick, kept the text.",
    "table_row_in_merge": "paper refused: inserting between the merged rows 'would cut through merged cell'. Lumeo grew the merge "
                          "(rowSpan 3) and made the new row's first cell a continuation.",
    "notes_absent": "paper refused by design: replace_notes_text never creates a notes page (its docs point at notes_slide, "
                    "which creates one without the guarded checks).",
}


def main() -> int:
    d = WORK / "traps"
    if d.exists():
        shutil.rmtree(d)
    (d / "src").mkdir(parents=True)
    (d / "out").mkdir()
    new_png = d / "new-logo.png"
    new_png.write_bytes(NEW_PNG)
    for name, fn in DECKS.items():
        fn().build(d / "src" / f"{name}.pptx")
    results = {"inputs": {}}
    for name in DECKS:
        src = d / "src" / f"{name}.pptx"
        results["inputs"][name] = paper_validate(src, allow_shared_graphs=name in SHARED_INPUT)
    for trap, (deck, expect, (pop, params), lops) in traps(new_png).items():
        src = d / "src" / f"{deck}.pptx"
        row = {"deck": deck, "expect": expect, "paper_call": pop, "paper_params": params, "lumeo_ops": lops}
        for side in ("paper", "lumeo"):
            out = d / "out" / f"{trap}.{side}.pptx"
            r = paper_run(pop, src, out, params) if side == "paper" else lumeo_apply(src, lops, out)
            e = {"status": r["status"], "kind": r.get("kind"), "message": (r.get("why") or None) and str(r.get("why"))[:400],
                 "output_written": out.exists()}
            if side == "lumeo":
                e["warnings"] = r.get("warnings")
                if r["status"] == "refused":
                    e["options"] = r.get("options")
            ok = None
            if out.exists() and r["status"] == "ok":
                try:
                    ok, obs = judge(trap, src, out)
                except Exception as exc:  # noqa: BLE001  a malformed output is wrong, not a script crash
                    ok, obs = False, {"judge_exception": f"{type(exc).__name__}: {exc}"}
                v = paper_validate(out, allow_shared_graphs=deck in SHARED_INPUT)
                e["valid"] = v
                inp_ok = results["inputs"][deck]["ok"]
                if expect != "record" and inp_ok and not v["ok"]:
                    ok = False
                e["observed"] = obs
                e["criterion_met"] = ok
            e["outcome"] = outcome(expect, r["status"], ok)
            row[side] = e
        if trap in ANALYST_NOTES:
            row["analyst_note"] = ANALYST_NOTES[trap]
        results[trap] = row
        print(f"{trap:24s} expect {expect:6s} paper {row['paper']['outcome']:16s} lumeo {row['lumeo']['outcome']}")
    write_json(RESULTS / "pptx-traps.json", results)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
