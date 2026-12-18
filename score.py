"""Layout helpers for a band sheet-music (악보) grid deck.

That deck is a few slides of scanned lead sheets for the band -- not the projected
lyric deck (that one is deck.py next to this file).  Each slide is a plain grid of
pictures over a fixed header; nothing else on the slide moves.

Three things here are worth not re-deriving:

* `ink_crop` finds the real bounding box of the notes.  Lead sheets off the web
  carry 5-15% white margin, and `fill` on an uncropped scan wastes exactly that
  much of the column.  Threshold 200 (not 235) -- scans are off-white, and
  watermarked sheets have faint grey art that a high threshold treats as ink.
* `contain` keeps aspect, `fill` stretches to the cell exactly.  `fill` is what
  "여백 없이 꽉 채워" means; always report `squash()` afterwards, since a tall
  score in a wide cell can lose 25%+ of its height and the user has to decide
  whether that is acceptable.
* `preview` pastes the real picture blobs at their real EMU positions, so
  geometry is verifiable without LibreOffice and without opening PowerPoint.
* `extract` saves each slide's pictures in reading order, left to right (top
  to bottom on a tie).  Shape order is z-order, not reading order: a slide
  whose pictures were swapped by hand can list them middle, right, left.

Removing a `<p:pic>` leaves its relationship and its media part behind.  That is
valid OOXML and PowerPoint opens it fine -- do not try to prune them.
"""
import io
import sys

import numpy as np
from PIL import Image, ImageDraw
from pptx import Presentation

TOP = 950_000   # default first y below the header (plan key "top")
INSET = 30_000  # default margin inside a cell (plan key "inset")
GAP = 100_000   # between stacked pages in one cell


# ---------------------------------------------------------------- images

def ink_crop(src, dst, th=200):
    """Crop to the bounding box of everything darker than `th`. Returns h/w."""
    im = Image.open(src)
    m = np.array(im.convert("L")) < th
    if not m.any():
        raise SystemExit("%s: nothing darker than %d, a blank image?" % (src, th))
    c = np.where(m.any(axis=0))[0]
    r = np.where(m.any(axis=1))[0]
    im.crop((c.min(), r.min(), c.max() + 1, r.max() + 1)).save(dst)
    return ratio(dst)


def ratio(path):
    w, h = Image.open(path).size
    return h / w


# ---------------------------------------------------------------- layout

def clear_pictures(slide):
    for sh in list(slide.shapes):
        if sh.shape_type == 13:
            sh._element.getparent().remove(sh._element)


def contain(slide, paths, bx, by, bw, bh):
    """Stack `paths` inside the box, aspect kept, centered. May leave margin."""
    tot = sum(ratio(p) for p in paths)
    gaps = GAP * (len(paths) - 1)
    w = min(bw, (bh - gaps) / tot)
    y = by + (bh - (w * tot + gaps)) / 2
    x = bx + (bw - w) / 2
    for p in paths:
        h = w * ratio(p)
        slide.shapes.add_picture(p, int(x), int(y), width=int(w), height=int(h))
        y += h + GAP


def fill(slide, paths, bx, by, bw, bh):
    """Stack `paths` filling the box exactly -- full width, no gaps, distorted."""
    tot = sum(ratio(p) for p in paths)
    y = by
    for p in paths:
        h = bh * ratio(p) / tot
        slide.shapes.add_picture(p, int(bx), int(y), width=int(bw), height=int(h))
        y += h


def squash(paths, bw, bh):
    """Vertical compression `fill` will apply, as a fraction. Report this."""
    return 1 - bh / (bw * sum(ratio(p) for p in paths))


def set_date(prs, old, new):
    """Replace the date text (e.g. YYYY.MM.DD) on every slide."""
    for s in prs.slides:
        for sh in s.shapes:
            if sh.has_text_frame and old in sh.text_frame.text:
                for para in sh.text_frame.paragraphs:
                    for r in para.runs:
                        r.text = r.text.replace(old, new)


# ---------------------------------------------------------------- inspect

def preview(pptx, cols=(3, 2), out="q", width=1400):
    """Mock-render each slide to <out>N.png with the cell guides drawn."""
    prs = Presentation(pptx)
    sw, sh = prs.slide_width, prs.slide_height
    sc = width / sw
    for i, s in enumerate(prs.slides):
        c = Image.new("RGB", (int(sw * sc), int(sh * sc)), "#eee")
        d = ImageDraw.Draw(c)
        for shape in s.shapes:
            if shape.shape_type == 13:
                im = Image.open(io.BytesIO(shape.image.blob)).convert("RGB")
                c.paste(im.resize((int(shape.width * sc), int(shape.height * sc))),
                        (int(shape.left * sc), int(shape.top * sc)))
        n = cols[i] if i < len(cols) else 1
        for k in range(1, n):
            d.line([sw * sc * k / n, 0, sw * sc * k / n, sh * sc], fill="red", width=2)
        c.save(f"{out}{i}.png")
        print(f"{out}{i}.png")


def build(plan_path):
    """Build the score deck from a plan file (JSON), paths relative to it:

    {"src": "261206_band.pptx", "out": "261220_band.pptx",
     "date": ["2026.12.06", "2026.12.20"],
     "top": 950000, "inset": 30000,             # optional, EMU
     "slides": [{"from": 0, "songs": ["a.png", "b.jpg", ["c1.png", "c2.png"]]},
                {"from": 1}]}

    Each output slide is a copy of src slide `from`.  With `songs`, its
    pictures are replaced: one cell per song (a list = pages stacked in one
    cell), cells = the slide's table columns if it has a table, else equal
    columns below `top`.  Without `songs` the slide is kept as it was.
    """
    import json, os, tempfile
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import deck
    base = os.path.dirname(os.path.abspath(plan_path))
    plan = json.load(open(plan_path, encoding="utf-8"))
    at = lambda f: os.path.join(base, f)
    src, out = at(plan["src"]), at(plan["out"])
    if os.path.abspath(src) == os.path.abspath(out):
        raise SystemExit("out must differ from src")
    tmp = tempfile.mkdtemp(prefix="score-")
    prs = Presentation(src)
    made = [deck.dup(prs, sl["from"]) for sl in plan["slides"]]
    deck.reorder(prs, [sid for _, sid in made])
    P, top = plan.get("inset", INSET), plan.get("top", TOP)
    for (s, _), sl in zip(made, plan["slides"]):
        if "songs" not in sl:
            continue
        cells = []
        tbl = next((sh for sh in s.shapes if sh.has_table), None)
        if tbl:
            x = tbl.left
            for col in tbl.table.columns:
                cells.append((x, tbl.top, col.width, tbl.table.rows[0].height)); x += col.width
        n = max(len(cells), len(sl["songs"]))
        if len(cells) != len(sl["songs"]):
            cw = prs.slide_width // n
            cells = [(k * cw, top, cw, prs.slide_height - top) for k in range(n)]
        clear_pictures(s)
        for (x, y, w, h), song in zip(cells, sl["songs"]):
            pages = [song] if isinstance(song, str) else song
            crops = []
            for f in pages:
                c = os.path.join(tmp, "%d_%s.png" % (len(os.listdir(tmp)), os.path.basename(f)))
                ink_crop(at(f), c); crops.append(c)
            (fill if sl.get("fill") else contain)(s, crops, x + P, y + P, w - 2 * P, h - 2 * P)
    if plan.get("date"):
        set_date(prs, *plan["date"])
    prs.save(out)
    problems = deck.verify(out)
    preview(out, cols=[len(sl.get("songs", [])) or 1 for sl in plan["slides"]],
            out=os.path.join(tmp, "q"))
    if problems:
        raise SystemExit("verify failed")
    return out


def _pictures(shapes):
    from pptx.shapes.picture import Picture
    for sh in shapes:
        if sh.shape_type == 6:                       # group
            yield from _pictures(sh.shapes)
        elif isinstance(sh, Picture):
            yield sh


def extract(pptx, outdir):
    """Save every slide's pictures to `outdir` as s<slide>_<n>.<ext>, in
    reading order: left to right, top to bottom on a tie.  <slide> is 0-based
    as `dump` prints it, <n> counts from 1.  Tables, text and other shapes are
    ignored.  Prints one line per picture: path, left, top, width, height
    (EMU), and the crop PowerPoint applies if any (the saved file is the
    whole original image).  Returns the paths per slide."""
    import os
    os.makedirs(outdir, exist_ok=True)
    prs = Presentation(pptx)
    res = []
    for i, s in enumerate(prs.slides):
        pics = sorted(_pictures(s.shapes), key=lambda sh: (sh.left, sh.top))
        paths = []
        for n, sh in enumerate(pics, 1):
            path = os.path.join(outdir, "s%d_%d.%s" % (i, n, sh.image.ext))
            with open(path, "wb") as f:
                f.write(sh.image.blob)
            crop = [round(v, 3) for v in (sh.crop_left, sh.crop_top, sh.crop_right, sh.crop_bottom)]
            note = "  crop l,t,r,b %s" % crop if any(crop) else ""
            print(f"{path}  {sh.left},{sh.top} {sh.width}x{sh.height}{note}")
            paths.append(path)
        res.append(paths)
    return res


def dump(pptx):
    prs = Presentation(pptx)
    print("slide size", prs.slide_width, prs.slide_height)
    for i, s in enumerate(prs.slides):
        print("---", i)
        for sh in s.shapes:
            txt = repr(sh.text_frame.text[:60]) if sh.has_text_frame else ""
            print(f"   {sh.shape_type} {sh.name} {sh.left},{sh.top} {sh.width}x{sh.height} {txt}")


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("usage: score.py build <plan.json> | dump|preview <deck.pptx>"
              " | extract <deck.pptx> <outdir>")
        sys.exit(2)
    cmd, arg = sys.argv[1], sys.argv[2]
    if cmd == "build":
        build(arg)
    elif cmd == "dump":
        dump(arg)
    elif cmd == "preview":
        preview(arg)
    elif cmd == "extract":
        if len(sys.argv) < 4:
            raise SystemExit("usage: score.py extract <deck.pptx> <outdir>")
        extract(arg, sys.argv[3])
    else:
        raise SystemExit("unknown command %r" % cmd)
