"""Large generated decks for the pptx head-to-head (pptx_readsize.py, pptx_perf.py).

Standard library only; deterministic (seeded filler words, no Paper text).

  text300   300 slides: title + a 6-bullet body (two levels) + speaker notes; 10 sections
  mixed120  120 slides cycling table / chart (own workbook) / picture / group slides,
            with a title each; sections every 10 slides; one custom show
  charts60  60 slides, each a chart with its own embedded workbook (6 categories, 3 series)
  media40   40 slides, each a 512x512 noise PNG (about 0.8 MB each, distinct)

Each deck has one marker phrase, "Kestrel ledger checkpoint", in exactly one shape:
  text300 / charts60 / media40  a text box on slide round(0.7 * n)
  mixed120                      a shape inside the group on slide 87 (a group slide)
MARKERS maps deck -> (1-based slide, shape id) of that shape.

usage: python3 -I pptx_make.py OUTDIR [deck ...]
"""

from __future__ import annotations

import random
import struct
import sys
import zlib
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_common import (EMU, Deck, Words, body_ph, chart_frame, group, picture, png, rect, table_frame, textbox,  # noqa: E402
                         title_ph, tpara)

MARKER = "Kestrel ledger checkpoint"
MARKERS = {"text300": (210, 9), "mixed120": (87, 9), "charts60": (42, 9), "media40": (28, 9)}


def noise_png(seed: int, w=512, h=512) -> bytes:
    r = random.Random(seed)
    raw = b"".join(b"\0" + bytes(r.getrandbits(8) for _ in range(w * 3)) for _ in range(h))

    def chunk(tag, data):
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)) + chunk(b"IDAT", zlib.compress(raw, 6)) + chunk(b"IEND", b"")


def marker_box() -> str:
    return textbox(9, "Checkpoint note", tpara(MARKER + " for this review."), geo=(EMU, 6 * EMU, 6 * EMU, EMU // 2))


def text300() -> Deck:
    w = Words(300)
    d = Deck()
    n = 300
    for i in range(1, n + 1):
        bullets = "".join(tpara(w.sentence(), lvl=(1 if k % 3 == 2 else None)) for k in range(6))
        extra = marker_box() if i == MARKERS["text300"][0] else ""
        d.slide(title_ph(2, f"{w.title()} {i}") + body_ph(3, bullets) + extra, notes=tpara(w.sentence(10, 24)))
    d.sections = [(f"Part {k + 1}", list(range(k * 30, k * 30 + 30))) for k in range(10)]
    return d


def mixed120() -> Deck:
    w = Words(120)
    d = Deck()
    n_chart = 0
    for i in range(1, 121):
        t = title_ph(2, f"{w.title()} {i}")
        kind = i % 4
        if kind == 0:
            rows = [["Item", "Owner", "Amount", "Status"]] + [[w.title(1, 2), w.title(1, 1), str(100 + j * 7), w.title(1, 1)] for j in range(8)]
            d.slide(t + table_frame(3, f"Table {i}", rows), layout=2)
        elif kind == 1:
            n_chart += 1
            c = d.add_chart(n_chart, [w.title(1, 1) for _ in range(5)], [("Plan", [float(j + i) for j in range(5)]), ("Actual", [float(2 * j + 1) for j in range(5)])])
            d.slide(t + chart_frame(3, f"Chart {i}", "rId2"), rels=[("rId2", "chart", c)], layout=2)
        elif kind == 2:
            name = f"ppt/media/image{i}.png"
            d.part(name, None, png(64, 48, ((i * 37) % 256, (i * 91) % 256, (i * 53) % 256)))
            d.slide(t + picture(3, f"Picture {i}", "rId2", descr=w.sentence(4, 8)), rels=[("rId2", "image", f"../media/image{i}.png")], layout=2)
        else:
            inner = rect(5, "Box left", (0, 0, EMU, EMU), w.sentence(3, 6)) + rect(6, "Box right", (EMU, 0, EMU, EMU), w.sentence(3, 6))
            if i == MARKERS["mixed120"][0]:
                inner += rect(9, "Box marker", (0, EMU, 2 * EMU, EMU // 2), MARKER + " for this review.")
            d.slide(t + group(4, "Diagram", inner, (EMU, 2 * EMU), (6 * EMU, 3 * EMU), (0, 0), (2 * EMU, 3 * EMU // 2)), layout=2)
    d.sections = [(f"Block {k + 1}", list(range(k * 10, k * 10 + 10))) for k in range(12)]
    d.custom_shows = [("Highlights", [0, 10, 20, 30])]
    return d


def charts60() -> Deck:
    w = Words(60)
    d = Deck()
    for i in range(1, 61):
        c = d.add_chart(i, [w.title(1, 1) for _ in range(6)], [(f"Series {k + 1}", [float((i * 7 + j * 3 + k) % 50) for j in range(6)]) for k in range(3)])
        extra = marker_box() if i == MARKERS["charts60"][0] else ""
        d.slide(title_ph(2, f"{w.title()} {i}") + chart_frame(3, f"Chart {i}", "rId2") + extra, rels=[("rId2", "chart", c)], layout=2)
    return d


def media40() -> Deck:
    w = Words(40)
    d = Deck()
    for i in range(1, 41):
        d.part(f"ppt/media/image{i}.png", None, noise_png(i))
        extra = marker_box() if i == MARKERS["media40"][0] else ""
        d.slide(title_ph(2, f"{w.title()} {i}") + picture(3, f"Photo {i}", "rId2", geo=(EMU, 2 * EMU, 4 * EMU, 4 * EMU)) + extra,
                rels=[("rId2", "image", f"../media/image{i}.png")], layout=2)
    return d


DECKS = {"text300": text300, "mixed120": mixed120, "charts60": charts60, "media40": media40}


def main() -> int:
    out = Path(sys.argv[1])
    for name in sys.argv[2:] or DECKS:
        p = DECKS[name]().build(out / f"{name}.pptx")
        print(name, p.stat().st_size)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
