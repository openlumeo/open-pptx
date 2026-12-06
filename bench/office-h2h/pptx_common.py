"""Shared helpers for the Lumeo vs paper-pptx head-to-head (pptx_*.py).

Standard library only. Run every script with `python3 -I`.

  - a small PresentationML writer for generated decks (no Paper fixture text,
    no python-pptx template: both libraries open the same neutral bytes). The
    parts follow PowerPoint's habits: the declaration PowerPoint writes followed
    by CRLF, no white space between elements, presProps / viewProps /
    tableStyles present, real PNG pictures and real embedded .xlsx workbooks
    behind charts (with shared strings, as Excel writes them).
  - Paper's own package checks (validate_pptx_package and the checks it calls),
    imported read-only from one of Paper's pptx task graders (the same function
    is byte-identical in 12 of the 15 graders).
  - the Lumeo and paper-pptx invocations, a timed runner (/usr/bin/time -l).

$PPTX_WORK names the scratch folder (default bench/office-h2h/work/pptx).
Generated decks and outputs go there, never into the repository.
"""

from __future__ import annotations

import importlib.util
import io
import json
import os
import random
import struct
import sys
import zipfile
import zlib
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from common import EVALS, HERE, REPO, RESULTS, lumeo_bin, run, write_json  # noqa: E402,F401
from docx_common import integrity_fast, last_json, summarize_runs, timed  # noqa: E402,F401

WORK = Path(os.environ.get("PPTX_WORK", str(HERE / "work" / "pptx")))
PAPER_PPTX_PY = Path(os.environ.get("PAPER_PPTX_PY", str(HERE / "venvs" / "paper-pptx" / "bin" / "python")))
PAPER_OP = HERE / "pptx_paper_op.py"
PAPER_TASKS = EVALS / "paper-pptx" / "02-paper-instruments" / "tasks"
PAPER_SKILL = EVALS / "paper-pptx" / "02-paper-instruments" / "skill" / "pptx"
GRADER_FOR_CHECKS = PAPER_TASKS / "chart-data-update-with-isolation" / "tests" / "grader.py"

XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS = f'xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:p="{P_NS}"'
OD = "application/vnd.openxmlformats-officedocument"
RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
EMU = 914400
EMPTY_P = '<a:p><a:endParaRPr lang="en-US"/></a:p>'
SMOOTH = '<c:smooth val="0"/>'
EXTMODE = ' TargetMode="External"'

# ---------------------------------------------------------------- text

VOCAB = (
    "account action address advice amount answer area balance basis board budget building "
    "capacity carrier channel charge check claim client code committee community condition "
    "contact content control cost council county course credit customer data decision delay "
    "demand department deposit design detail device director district duty effect energy entry "
    "equipment estimate event evidence exchange expense facility factor feature figure file "
    "finance floor form framework fund future garden grant group growth guidance habit harbour "
    "health history holder hour house income index industry input inquiry item journey judge "
    "kitchen label labour land layer lease level library licence limit line list load loan "
    "location machine manager margin market material matter meeting member method model month "
    "motion network notice number object office operator option order owner package panel "
    "parcel partner payment period permit person phase plan policy portion position power "
    "practice premium price process product profile program project property proposal provider "
    "purpose quality question range rate reader record region register request resource result "
    "review right river route rule safety sample schedule scope season sector security series "
    "session share signal site source space staff stage standard station status step stock "
    "storage store street structure subject supply support surface survey system table target "
    "task team term test theme threshold ticket timber total track trade traffic training "
    "transfer travel treaty trust unit update usage user value vehicle venue version vessel "
    "visit volume voucher warrant water week weight worker year zone"
).split()
VERBS = "covers lists records sets shows notes keeps holds moves names marks links tracks checks".split()


class Words:
    """Deterministic filler text."""

    def __init__(self, seed: int):
        self.r = random.Random(seed)

    def sentence(self, lo=6, hi=14) -> str:
        n = self.r.randint(lo, hi)
        out = [self.r.choice(VERBS) if i == 2 else self.r.choice(VOCAB) for i in range(n)]
        s = " ".join(out)
        return s[0].upper() + s[1:] + "."

    def title(self, lo=2, hi=4) -> str:
        return " ".join(w.capitalize() for w in self.r.sample(VOCAB, self.r.randint(lo, hi)))


def esc(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


# ---------------------------------------------------------------- DrawingML pieces

def run_xml(text: str, b=False, i=False, u=False, sz: int | None = None, extra="") -> str:
    attrs = ' lang="en-US"' + (f' sz="{sz}"' if sz else "") + (' b="1"' if b else "") + (' i="1"' if i else "") + (' u="sng"' if u else "")
    return f'<a:r><a:rPr{attrs} dirty="0"{"/>" if not extra else ">" + extra + "</a:rPr>"}<a:t>{esc(text)}</a:t></a:r>'


def para(inner: str, ppr: str = "", lvl: int | None = None) -> str:
    attr = f' lvl="{lvl}"' if lvl else ""
    p = f"<a:pPr{attr}>{ppr}</a:pPr>" if (ppr or attr) else ""
    return f"<a:p>{p}{inner}</a:p>"


def tpara(text: str, lvl: int | None = None, ppr: str = "", **kw) -> str:
    return para(run_xml(text, **kw), ppr=ppr, lvl=lvl)


def xfrm(x, y, cx, cy, tag="a:xfrm", extra="") -> str:
    return f'<{tag}><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/>{extra}</{tag}>'


def body(paras: str, body_pr: str = "<a:bodyPr/>") -> str:
    return f"<p:txBody>{body_pr}<a:lstStyle/>{paras}</p:txBody>"


def textbox(sid: int, name: str, paras: str, geo=(EMU, EMU, 4 * EMU, EMU), body_pr="<a:bodyPr wrap=\"square\" rtlCol=\"0\"/>") -> str:
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{esc(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{xfrm(*geo)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>{body(paras, body_pr)}</p:sp>')


def placeholder(sid: int, name: str, ty: str | None, idx: int | None, paras: str, geo=None, body_pr="<a:bodyPr/>") -> str:
    a = (f' type="{ty}"' if ty else "") + (f' idx="{idx}"' if idx is not None else "")
    sppr = f"<p:spPr>{xfrm(*geo)}</p:spPr>" if geo else "<p:spPr/>"
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{esc(name)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
            f'<p:nvPr><p:ph{a}/></p:nvPr></p:nvSpPr>{sppr}{body(paras, body_pr)}</p:sp>')


def title_ph(sid: int, text: str) -> str:
    return placeholder(sid, f"Title {sid - 1}", "title", None, tpara(text))


def body_ph(sid: int, paras: str, body_pr="<a:bodyPr/>") -> str:
    return placeholder(sid, f"Content Placeholder {sid - 1}", None, 1, paras, body_pr=body_pr)


def picture(sid: int, name: str, rid: str, geo=(6 * EMU, EMU, 2 * EMU, 2 * EMU), descr="") -> str:
    d = f' descr="{esc(descr)}"' if descr else ""
    return (f'<p:pic><p:nvPicPr><p:cNvPr id="{sid}" name="{esc(name)}"{d}/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{rid}"/><a:srcRect l="5000" r="5000"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr>{xfrm(*geo)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')


def group(sid: int, name: str, inner: str, off, ext, ch_off, ch_ext) -> str:
    return (f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="{sid}" name="{esc(name)}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            f'<p:grpSpPr><a:xfrm><a:off x="{off[0]}" y="{off[1]}"/><a:ext cx="{ext[0]}" cy="{ext[1]}"/>'
            f'<a:chOff x="{ch_off[0]}" y="{ch_off[1]}"/><a:chExt cx="{ch_ext[0]}" cy="{ch_ext[1]}"/></a:xfrm></p:grpSpPr>{inner}</p:grpSp>')


def rect(sid: int, name: str, geo, text: str | None = None) -> str:
    tb = body(tpara(text)) if text is not None else ""
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{esc(name)}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{xfrm(*geo)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></p:spPr>{tb}</p:sp>')


def table_frame(sid: int, name: str, rows: list[list], geo=(EMU, 2 * EMU, 6 * EMU, None), merges=None) -> str:
    """rows: lists of cell texts; merges: {(r, c): {"gridSpan": n} | {"rowSpan": n} | {"hMerge": 1} | {"vMerge": 1}} (0-based)."""
    merges = merges or {}
    cols = len(rows[0])
    w = geo[2] // cols
    h = 370840
    grid = "".join(f'<a:gridCol w="{w}"/>' for _ in range(cols))
    trs = []
    for r, row in enumerate(rows):
        cells = []
        for c, text in enumerate(row):
            attrs = "".join(f' {k}="{v}"' for k, v in merges.get((r, c), {}).items())
            fill = '<a:solidFill><a:srgbClr val="DDE5F0"/></a:solidFill>' if r == 0 else '<a:solidFill><a:srgbClr val="F5F7FA"/></a:solidFill>'
            cells.append(f'<a:tc{attrs}><a:txBody><a:bodyPr/><a:lstStyle/>{tpara(text, sz=1400, b=(r == 0)) if text else EMPTY_P}</a:txBody>'
                         f'<a:tcPr marL="91440" marR="91440">{fill}</a:tcPr></a:tc>')
        trs.append(f'<a:tr h="{h}">{"".join(cells)}</a:tr>')
    cy = h * len(rows)
    return (f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sid}" name="{esc(name)}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
            f'{xfrm(geo[0], geo[1], geo[2], cy, tag="p:xfrm")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid}</a:tblGrid>{"".join(trs)}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>')


def chart_frame(sid: int, name: str, rid: str, geo=(6 * EMU, EMU, 5 * EMU, 3 * EMU)) -> str:
    return (f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{sid}" name="{esc(name)}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
            f'{xfrm(*geo, tag="p:xfrm")}<a:graphic><a:graphicData uri="{C_NS}"><c:chart xmlns:c="{C_NS}" r:id="{rid}"/></a:graphicData></a:graphic></p:graphicFrame>')


def slide_link(sid: int, name: str, rid: str, text: str, geo=(EMU, 5 * EMU, 3 * EMU, EMU // 2)) -> str:
    """A text box whose click jumps to another slide (relationship rid -> that slide)."""
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{esc(name)}"><a:hlinkClick r:id="{rid}" action="ppaction://hlinksldjump"/></p:cNvPr>'
            f'<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>{xfrm(*geo)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            f'{body(tpara(text))}</p:sp>')


# ---------------------------------------------------------------- binaries

def png(width: int, height: int, rgb: tuple[int, int, int]) -> bytes:
    """A real, decodable PNG of one colour (stdlib zlib)."""
    raw = b"".join(b"\0" + bytes(rgb) * width for _ in range(height))

    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


def col_letter(n: int) -> str:
    s = ""
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def xlsx(categories: list[str], series: list[tuple[str, list[float]]]) -> bytes:
    """A minimal real workbook: Sheet1 with categories in A2.., series names in B1.., values below."""
    strings: list[str] = []

    def si(s):
        if s not in strings:
            strings.append(s)
        return strings.index(s)

    rows = []
    head = [f'<c r="A1" t="s"><v>{si(" ")}</v></c>'] + [f'<c r="{col_letter(j + 2)}1" t="s"><v>{si(n)}</v></c>' for j, (n, _) in enumerate(series)]
    rows.append(f'<row r="1">{"".join(head)}</row>')
    for i, cat in enumerate(categories):
        cells = [f'<c r="A{i + 2}" t="s"><v>{si(cat)}</v></c>']
        for j, (_, vals) in enumerate(series):
            cells.append(f'<c r="{col_letter(j + 2)}{i + 2}"><v>{vals[i]:g}</v></c>')
        rows.append(f'<row r="{i + 2}">{"".join(cells)}</row>')
    X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    sheet = f'{XML}<worksheet xmlns="{X}" xmlns:r="{R_NS}"><dimension ref="A1:{col_letter(len(series) + 1)}{len(categories) + 1}"/><sheetData>{"".join(rows)}</sheetData></worksheet>'
    sst = f'{XML}<sst xmlns="{X}" count="{len(strings)}" uniqueCount="{len(strings)}">' + "".join(f'<si><t xml:space="preserve">{esc(s)}</t></si>' for s in strings) + "</sst>"
    wb = f'{XML}<workbook xmlns="{X}" xmlns:r="{R_NS}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
    styles = f'{XML}<styleSheet xmlns="{X}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs></styleSheet>'
    SS = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    ct = (f'{XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
          f'<Override PartName="/xl/workbook.xml" ContentType="{SS}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{SS}.worksheet+xml"/>'
          f'<Override PartName="/xl/sharedStrings.xml" ContentType="{SS}.sharedStrings+xml"/><Override PartName="/xl/styles.xml" ContentType="{SS}.styles+xml"/></Types>')
    root_rels = f'{XML}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{R_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>'
    wb_rels = (f'{XML}<Relationships xmlns="{RELS_NS}"><Relationship Id="rId1" Type="{R_NS}/worksheet" Target="worksheets/sheet1.xml"/>'
               f'<Relationship Id="rId2" Type="{R_NS}/sharedStrings" Target="sharedStrings.xml"/><Relationship Id="rId3" Type="{R_NS}/styles" Target="styles.xml"/></Relationships>')
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in (("[Content_Types].xml", ct), ("_rels/.rels", root_rels), ("xl/workbook.xml", wb), ("xl/_rels/workbook.xml.rels", wb_rels),
                     ("xl/worksheets/sheet1.xml", sheet), ("xl/sharedStrings.xml", sst), ("xl/styles.xml", styles)):
            z.writestr(zipfile.ZipInfo(n, (2026, 1, 1, 0, 0, 0)), d)
    return buf.getvalue()


def chart_xml(categories: list[str], series: list[tuple[str, list[float]]], kind="bar", workbook=True) -> str:
    n = len(categories)
    last = n + 1
    sers = []
    for j, (name, vals) in enumerate(series):
        col = col_letter(j + 2)
        tx = (f'<c:tx><c:strRef><c:f>Sheet1!${col}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{esc(name)}</c:v></c:pt></c:strCache></c:strRef></c:tx>')
        cat = (f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${last}</c:f><c:strCache><c:ptCount val="{n}"/>'
               + "".join(f'<c:pt idx="{i}"><c:v>{esc(c)}</c:v></c:pt>' for i, c in enumerate(categories)) + "</c:strCache></c:strRef></c:cat>")
        val = (f'<c:val><c:numRef><c:f>Sheet1!${col}$2:${col}${last}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="{n}"/>'
               + "".join(f'<c:pt idx="{i}"><c:v>{v:g}</c:v></c:pt>' for i, v in enumerate(vals)) + "</c:numCache></c:numRef></c:val>")
        sppr = f'<c:spPr><a:solidFill><a:schemeClr val="accent{j % 6 + 1}"/></a:solidFill></c:spPr>'
        extra = '<c:invertIfNegative val="0"/>' if kind == "bar" else '<c:marker><c:symbol val="none"/></c:marker>'
        sers.append(f'<c:ser><c:idx val="{j}"/><c:order val="{j}"/>{tx}{sppr}{extra}{cat}{val}{SMOOTH if kind == "line" else ""}</c:ser>')
    if kind == "bar":
        plot = f'<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>{"".join(sers)}<c:gapWidth val="219"/><c:axId val="111"/><c:axId val="222"/></c:barChart>'
    else:
        plot = f'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>{"".join(sers)}<c:marker val="1"/><c:axId val="111"/><c:axId val="222"/></c:lineChart>'
    axes = ('<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="nextTo"/><c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>'
            '<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="nextTo"/><c:crossAx val="111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>')
    ext = '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>' if workbook else ""
    return (f'{XML}<c:chartSpace xmlns:c="{C_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}"><c:date1904 val="0"/><c:lang val="en-US"/><c:roundedCorners val="0"/>'
            f'<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>{plot}{axes}</c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>'
            f'<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>{ext}</c:chartSpace>')


# ---------------------------------------------------------------- deck builder

THEME = (f'{XML}<a:theme xmlns:a="{A_NS}" name="Bench"><a:themeElements><a:clrScheme name="Bench"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
         '<a:dk2><a:srgbClr val="1F2A44"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="2F6DB5"/></a:accent1><a:accent2><a:srgbClr val="D9822B"/></a:accent2>'
         '<a:accent3><a:srgbClr val="8C8C8C"/></a:accent3><a:accent4><a:srgbClr val="E0B000"/></a:accent4><a:accent5><a:srgbClr val="4A90C8"/></a:accent5><a:accent6><a:srgbClr val="5E9E3F"/></a:accent6>'
         '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>'
         '<a:fontScheme name="Bench"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
         '<a:fmtScheme name="Bench"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="50000"/></a:schemeClr></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:shade val="80000"/></a:schemeClr></a:solidFill></a:fillStyleLst>'
         '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
         '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
         '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/></a:schemeClr></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:shade val="90000"/></a:schemeClr></a:solidFill></a:bgFillStyleLst>'
         '</a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>')

CLRMAP = 'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"'
TREE_HEAD = ('<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/>'
             '<a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>')

TITLE_GEO = (838200, 365125, 10515600, 1325563)
BODY_GEO = (838200, 1825625, 10515600, 4351338)


def _lvl(n, sz, bullet=True):
    bu = '<a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>' if bullet else "<a:buNone/>"
    return (f'<a:lvl{n}pPr marL="{228600 + 457200 * (n - 1)}" indent="-228600" algn="l"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="1000"/></a:spcBef>{bu}'
            f'<a:defRPr sz="{sz}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl{n}pPr>')


MASTER_TXSTYLES = ('<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/>'
                   '<a:defRPr sz="4400" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr></a:lvl1pPr></p:titleStyle>'
                   f'<p:bodyStyle>{_lvl(1, 2800)}{_lvl(2, 2400)}{_lvl(3, 2000)}</p:bodyStyle>'
                   '<p:otherStyle><a:lvl1pPr marL="0" algn="l"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:otherStyle></p:txStyles>')


class Slide:
    def __init__(self, shapes: str, *, layout: int = 1, rels=(), notes: str | None = None, after_tree: str = ""):
        self.shapes = shapes
        self.layout = layout  # 1 = Title and Content, 2 = Title Only
        self.rels = list(rels)  # (rid, type, target relative to ppt/slides/, external?)
        self.notes = notes  # paragraphs XML, or None for no notes page
        self.after_tree = after_tree


class Deck:
    """A deck under construction. build(path) writes it."""

    def __init__(self, notes_master=True):
        self.slides: list[Slide] = []
        self.notes_master = notes_master
        self.parts: list[tuple[str, str | None, bytes, list]] = []  # name, content type (None: Default), bytes, rels (rid, type, target)
        self.sections: list[tuple[str, list[int]]] | None = None  # (name, 0-based slide indexes)
        self.custom_shows: list[tuple[str, list[int]]] = []

    def slide(self, shapes: str, **kw) -> "Deck":
        self.slides.append(Slide(shapes, **kw))
        return self

    def part(self, name: str, ct: str | None, data: bytes, rels=()) -> "Deck":
        self.parts.append((name, ct, data, list(rels)))
        return self

    def add_chart(self, n: int, categories, series, kind="bar", workbook=True) -> str:
        """Adds ppt/charts/chartN.xml (+ ppt/embeddings/Microsoft_Excel_Worksheet{N}.xlsx); returns the chart's target from a slide."""
        rels = []
        if workbook:
            wbn = f"ppt/embeddings/Microsoft_Excel_Worksheet{n}.xlsx"
            self.part(wbn, None, xlsx(categories, series))
            rels = [("rId1", "package", f"../embeddings/Microsoft_Excel_Worksheet{n}.xlsx")]
        self.part(f"ppt/charts/chart{n}.xml", f"{OD}.drawingml.chart+xml", chart_xml(categories, series, kind, workbook).encode(), rels)
        return f"../charts/chart{n}.xml"

    def build(self, path: Path) -> Path:
        files: list[tuple[str, bytes]] = []
        over = [("ppt/presentation.xml", f"{OD}.presentationml.presentation.main+xml"),
                ("ppt/slideMasters/slideMaster1.xml", f"{OD}.presentationml.slideMaster+xml"),
                ("ppt/slideLayouts/slideLayout1.xml", f"{OD}.presentationml.slideLayout+xml"),
                ("ppt/slideLayouts/slideLayout2.xml", f"{OD}.presentationml.slideLayout+xml"),
                ("ppt/theme/theme1.xml", f"{OD}.theme+xml"),
                ("ppt/presProps.xml", f"{OD}.presentationml.presProps+xml"),
                ("ppt/viewProps.xml", f"{OD}.presentationml.viewProps+xml"),
                ("ppt/tableStyles.xml", f"{OD}.presentationml.tableStyles+xml"),
                ("docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
                ("docProps/app.xml", f"{OD}.extended-properties+xml")]

        def rels(entries):
            s = f'{XML}<Relationships xmlns="{RELS_NS}">'
            for e in entries:
                rid, ty, tgt = e[0], e[1], e[2]
                ext = len(e) > 3 and e[3]
                full = ty if ty.startswith("http") else f"{R_NS}/{ty}"
                s += f'<Relationship Id="{rid}" Type="{full}" Target="{esc(tgt)}"{EXTMODE if ext else ""}/>'
            return (s + "</Relationships>").encode()

        files.append(("_rels/.rels", rels([("rId1", "officeDocument", "ppt/presentation.xml"),
                                           ("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"),
                                           ("rId3", "extended-properties", "docProps/app.xml")])))
        pres_rels = [("rId1", "slideMaster", "slideMasters/slideMaster1.xml")]
        sld_ids = ""
        slide_rid = {}
        for i, _ in enumerate(self.slides):
            rid = f"rId{100 + i}"
            slide_rid[i] = rid
            pres_rels.append((rid, "slide", f"slides/slide{i + 1}.xml"))
            sld_ids += f'<p:sldId id="{256 + i}" r:id="{rid}"/>'
        nm = ""
        if self.notes_master:
            pres_rels.append(("rId2", "notesMaster", "notesMasters/notesMaster1.xml"))
            over += [("ppt/notesMasters/notesMaster1.xml", f"{OD}.presentationml.notesMaster+xml"), ("ppt/theme/theme2.xml", f"{OD}.theme+xml")]
            files.append(("ppt/theme/theme2.xml", THEME.encode()))
            nm_tree = (placeholder(2, "Header Placeholder 1", "hdr", None, "<a:p><a:endParaRPr lang=\"en-US\"/></a:p>", (0, 0, 2971800, 458788))
                       + f'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Slide Image Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr></p:nvSpPr><p:spPr>{xfrm(685800, 1143000, 5486400, 3086100)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr></p:sp>'
                       + placeholder(4, "Notes Placeholder 3", "body", 3, tpara("Click to edit Master text styles"), (685800, 4400550, 5486400, 3600450))
                       + placeholder(5, "Slide Number Placeholder 4", "sldNum", 5, '<a:p><a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"/><a:t>&lt;#&gt;</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p>', (3884613, 8685213, 2971800, 458787)))
            files.append(("ppt/notesMasters/notesMaster1.xml", (f'{XML}<p:notesMaster {NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>{TREE_HEAD}{nm_tree}</p:spTree></p:cSld>'
                                                                f'<p:clrMap {CLRMAP}/><p:notesStyle><a:lvl1pPr marL="0" algn="l"><a:defRPr sz="1200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:notesStyle></p:notesMaster>').encode()))
            files.append(("ppt/notesMasters/_rels/notesMaster1.xml.rels", rels([("rId1", "theme", "../theme/theme2.xml")])))
            nm = '<p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst>'
        pres_rels += [("rId3", "presProps", "presProps.xml"), ("rId4", "viewProps", "viewProps.xml"),
                      ("rId5", "theme", "theme/theme1.xml"), ("rId6", "tableStyles", "tableStyles.xml")]
        cust = ""
        if self.custom_shows:
            cust = "<p:custShowLst>" + "".join(
                f'<p:custShow name="{esc(n)}" id="{k}"><p:sldLst>' + "".join(f'<p:sld r:id="{slide_rid[i]}"/>' for i in idx) + "</p:sldLst></p:custShow>"
                for k, (n, idx) in enumerate(self.custom_shows)) + "</p:custShowLst>"
        ext = ""
        if self.sections is not None:
            secs = "".join(f'<p14:section name="{esc(n)}" id="{{{(k + 1):08X}-0000-4000-8000-0000000000{k:02X}}}"><p14:sldIdLst>'
                           + "".join(f'<p14:sldId id="{256 + i}"/>' for i in idx) + "</p14:sldIdLst></p14:section>" for k, (n, idx) in enumerate(self.sections))
            ext = ('<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">'
                   f"{secs}</p14:sectionLst></p:ext></p:extLst>")
        dts = '<p:defaultTextStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr><a:lvl1pPr marL="0" algn="l" defTabSz="914400"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:defaultTextStyle>'
        files.append(("ppt/presentation.xml", (f'{XML}<p:presentation {NS} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>{nm}'
                                               f'<p:sldIdLst>{sld_ids}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>{cust}{dts}{ext}</p:presentation>').encode()))
        files.append(("ppt/_rels/presentation.xml.rels", rels(pres_rels)))
        files.append(("ppt/presProps.xml", f'{XML}<p:presentationPr {NS}/>'.encode()))
        files.append(("ppt/viewProps.xml", f'{XML}<p:viewPr {NS}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>'.encode()))
        files.append(("ppt/tableStyles.xml", f'{XML}<a:tblStyleLst xmlns:a="{A_NS}" def="{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}"/>'.encode()))
        files.append(("ppt/theme/theme1.xml", THEME.encode()))
        master_tree = (placeholder(2, "Title Placeholder 1", "title", None, tpara("Click to edit Master title style"), TITLE_GEO, '<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0" anchor="ctr"><a:normAutofit/></a:bodyPr>')
                       + placeholder(3, "Text Placeholder 2", "body", 1, tpara("Click to edit Master text styles"), BODY_GEO, '<a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"><a:normAutofit/></a:bodyPr>'))
        files.append(("ppt/slideMasters/slideMaster1.xml", (f'{XML}<p:sldMaster {NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>{TREE_HEAD}{master_tree}</p:spTree></p:cSld>'
                                                            f'<p:clrMap {CLRMAP}/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/></p:sldLayoutIdLst>{MASTER_TXSTYLES}</p:sldMaster>').encode()))
        files.append(("ppt/slideMasters/_rels/slideMaster1.xml.rels", rels([("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"),
                                                                             ("rId2", "slideLayout", "../slideLayouts/slideLayout2.xml"),
                                                                             ("rId3", "theme", "../theme/theme1.xml")])))
        l1 = placeholder(2, "Title 1", "title", None, tpara("Click to edit Master title style")) + placeholder(3, "Content Placeholder 2", None, 1, tpara("Click to edit Master text styles"))
        l2 = placeholder(2, "Title 1", "title", None, tpara("Click to edit Master title style"))
        for n, (ty, name, tree) in enumerate((("obj", "Title and Content", l1), ("titleOnly", "Title Only", l2)), 1):
            files.append((f"ppt/slideLayouts/slideLayout{n}.xml", (f'{XML}<p:sldLayout {NS} type="{ty}" preserve="1"><p:cSld name="{name}"><p:spTree>{TREE_HEAD}{tree}</p:spTree></p:cSld>'
                                                                    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>').encode()))
            files.append((f"ppt/slideLayouts/_rels/slideLayout{n}.xml.rels", rels([("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")])))
        for i, s in enumerate(self.slides):
            n = i + 1
            over.append((f"ppt/slides/slide{n}.xml", f"{OD}.presentationml.slide+xml"))
            files.append((f"ppt/slides/slide{n}.xml", (f'{XML}<p:sld {NS}><p:cSld><p:spTree>{TREE_HEAD}{s.shapes}</p:spTree></p:cSld>'
                                                       f'<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>{s.after_tree}</p:sld>').encode()))
            sr = [("rId1", "slideLayout", f"../slideLayouts/slideLayout{s.layout}.xml")] + s.rels
            if s.notes is not None:
                sr.append(("rId99", "notesSlide", f"../notesSlides/notesSlide{n}.xml"))
                over.append((f"ppt/notesSlides/notesSlide{n}.xml", f"{OD}.presentationml.notesSlide+xml"))
                notes_tree = (f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>'
                              + placeholder(3, "Notes Placeholder 2", "body", 1, s.notes))
                files.append((f"ppt/notesSlides/notesSlide{n}.xml", (f'{XML}<p:notes {NS}><p:cSld><p:spTree>{TREE_HEAD}{notes_tree}</p:spTree></p:cSld>'
                                                                     '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>').encode()))
                files.append((f"ppt/notesSlides/_rels/notesSlide{n}.xml.rels", rels([("rId1", "notesMaster", "../notesMasters/notesMaster1.xml"),
                                                                                     ("rId2", "slide", f"../slides/slide{n}.xml")])))
            files.append((f"ppt/slides/_rels/slide{n}.xml.rels", rels(sr)))
        defaults = {"png": "image/png", "jpeg": "image/jpeg", "xlsx": f"{OD}.spreadsheetml.sheet"}
        for name, ct, data, prels in self.parts:
            if ct is not None:
                over.append((name, ct))
            files.append((name, data))
            if prels:
                d, f = name.rsplit("/", 1)
                files.append((f"{d}/_rels/{f}.rels", rels(prels)))
        files.append(("docProps/core.xml", (f'{XML}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" '
                                            'xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Generated benchmark deck</dc:title><dc:creator>bench</dc:creator>'
                                            '<dcterms:created xsi:type="dcterms:W3CDTF">2026-01-01T00:00:00Z</dcterms:created></cp:coreProperties>').encode()))
        files.append(("docProps/app.xml", (f'{XML}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>bench generator</Application>'
                                           f'<Slides>{len(self.slides)}</Slides></Properties>').encode()))
        ct = (f'{XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
              '<Default Extension="xml" ContentType="application/xml"/>' + "".join(f'<Default Extension="{e}" ContentType="{c}"/>' for e, c in defaults.items())
              + "".join(f'<Override PartName="/{n}" ContentType="{c}"/>' for n, c in over) + "</Types>")
        path.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr(zipfile.ZipInfo("[Content_Types].xml", (2026, 1, 1, 0, 0, 0)), ct)
            for name, data in files:
                zi = zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0))
                zi.compress_type = zipfile.ZIP_DEFLATED
                z.writestr(zi, data)
        return path


# ---------------------------------------------------------------- reading

def zparts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {i.filename: z.read(i) for i in z.infolist()}


def part_xml(path: Path, name: str) -> bytes | None:
    with zipfile.ZipFile(path) as z:
        try:
            return z.read(name)
        except KeyError:
            return None


def rels_of(parts: dict[str, bytes], owner: str) -> dict[str, tuple[str, str, str | None]]:
    """{rid: (short type, resolved target, TargetMode)} of a part."""
    import posixpath
    import xml.etree.ElementTree as ET

    d, f = posixpath.split(owner)
    rn = posixpath.join(d, "_rels", f + ".rels")
    if rn not in parts:
        return {}
    out = {}
    for r in ET.fromstring(parts[rn]):
        t = r.get("Target", "")
        mode = r.get("TargetMode")
        tgt = t if mode == "External" else (t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(d, t)))
        out[r.get("Id")] = (r.get("Type", "").rsplit("/", 1)[-1], tgt, mode)
    return out


def slide_parts(parts: dict[str, bytes]) -> list[str]:
    """Slide part names in show order."""
    import xml.etree.ElementTree as ET

    pres = ET.fromstring(parts["ppt/presentation.xml"])
    rels = rels_of(parts, "ppt/presentation.xml")
    return [rels[s.get(f"{{{R_NS}}}id")][1] for s in pres.iter(f"{{{P_NS}}}sldId") if s.get(f"{{{R_NS}}}id") in rels]


# ---------------------------------------------------------------- Paper's package checks

_grader = None


def paper_checks():
    """Paper's grader module (read-only import; never edited)."""
    global _grader
    if _grader is None:
        spec = importlib.util.spec_from_file_location("paper_pptx_grader_checks", GRADER_FOR_CHECKS)
        mod = importlib.util.module_from_spec(spec)
        sys.modules[spec.name] = mod
        spec.loader.exec_module(mod)
        _grader = mod
    return _grader


def paper_validate(path: Path, allow_shared_graphs=False) -> dict:
    """Run Paper's validate_pptx_package, collecting every failed check (not only the first).

    Returns {"ok": bool, "failures": [messages]}. A parse error or unreadable package is one failure."""
    g = paper_checks()
    card = g.Scorecard()
    fails: list[str] = []
    try:
        with g.collect_checks(card, "package"):
            g.validate_pptx_package(Path(path), allow_shared_graphs=allow_shared_graphs)
    except Exception as exc:  # noqa: BLE001  (VerificationError and anything a broken package raises)
        fails.append(f"{type(exc).__name__}: {str(exc)[:300]}")
    fails = [c["message"] for c in card.checks if not c["passed"]] + fails
    return {"ok": not fails, "failures": fails[:20], "failure_count": len(fails)}


# ---------------------------------------------------------------- running

def lumeo_apply(src: Path, ops: list, out: Path, *flags, timeout=1800) -> dict:
    """lumeo-office apply; returns {status ok|refused|error, kind, why, options, warnings, json, rss, wall}."""
    opsf = out.with_suffix(out.suffix + ".ops.json")
    opsf.write_text(json.dumps(ops))
    if out.exists():
        out.unlink()
    p, rss, wall = timed([lumeo_bin(), "apply", src, "--ops", opsf, "--out", out, *flags], timeout=timeout)
    j = last_json(p.stdout) or {}
    res = {"rss": rss, "wall": wall, "exit": p.returncode}
    if "refusal" in j:
        res.update(status="refused", kind=j["refusal"].get("kind"), why=j["refusal"].get("why"), options=j["refusal"].get("options"))
    elif p.returncode == 0 and out.exists():
        res.update(status="ok", warnings=(j.get("warnings") or []) + (j["verify"].get("warnings") or [] if isinstance(j.get("verify"), dict) else []) or None)
    else:
        res.update(status="error", why=(p.stdout + p.stderr)[-400:])
    res["json"] = j
    return res


def paper_run(op: str, src: Path, out: Path, params: dict, timeout=1800) -> dict:
    """pptx_paper_op.py; returns {status ok|refused|error, kind, why, detail, rss, wall}."""
    if out.exists():
        out.unlink()
    p, rss, wall = timed([PAPER_PPTX_PY, "-I", PAPER_OP, op, src, out, json.dumps(params)], timeout=timeout)
    j = last_json(p.stdout) or {}
    res = {"rss": rss, "wall": wall}
    if j.get("refused"):
        res.update(status="refused", kind=j.get("error_type"), why=j.get("message"))
    elif j.get("ok"):
        res.update(status="ok", detail=j.get("detail"), save=j.get("save"), phases=j.get("phases_s"))
    else:
        res.update(status="error", kind=(j.get("error") or "").split(":")[0] or None, why=j.get("error") or (p.stdout + p.stderr)[-400:])
    return res
