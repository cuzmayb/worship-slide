# -*- coding: utf-8 -*-
"""Shared python-pptx helpers for the worship-slide skill (lyric and service decks).

Import it, don't re-derive it:

    import sys; sys.path.insert(0, '<this skill dir>')
    import deck

CLI:
    python deck.py plan   <last.pptx> <new.pptx>  # starting plan from last week's text
    python deck.py build  <plan.json>    # build a week's deck from a plan file
    python deck.py map    <file.pptx>    # slide-by-slide anatomy dump
    python deck.py text   <file.pptx>    # slide-by-slide text map
    python deck.py verify <file.pptx>    # the corruption checks
    python deck.py fit    <file.pptx>    # boxes that render over 2 lines
    python deck.py preview <file.pptx> [first last]  # contact-sheet PNGs to look at
    python deck.py find   <folder> <title>  # past decks that already have a song
    python deck.py prune  <folder> [--dry]  # trash weekly decks older than 2 weeks
    python deck.py doctor                # dependencies and fonts on this machine

--------------------------------------------------------------------------
WHY THIS FILE EXISTS - three silent corruption modes, all found the hard way
--------------------------------------------------------------------------
A naive deepcopy-based slide duplicate looks fine (right slide count, right
text) and still ships a broken deck. The strategy encoded here - NEVER delete
a slide; duplicate freely, then rewrite the whole sldIdLst once at the end -
structurally avoids all three:

  1. Dangling image relationships. A copied <p:pic> keeps r:embed="rIdN",
     which only means anything inside the SOURCE slide's .rels. In the new
     slide part it resolves to nothing and the background silently vanishes.
     -> copy_rels() rewrites every r: attribute the shape XML actually
        carries. Handled.

  2. Duplicate slide part names -> silent data loss. add_slide() names the
     part slideN.xml from the current slide COUNT, so after a delete-then-add
     cycle it can hand out a name still occupied by a not-yet-collected part.
     python-pptx warns "Duplicate name" and writes the file anyway; which
     slide wins on read is not stable.
     -> nothing is removed until reorder(), after the last add_slide(), and
        reorder() renames every kept part 1..K. Do not add a delete_slide()
        to this module.

  3. Shared notesSlide -> "PowerPoint needs to repair". A slide's notesSlide
     relationship is strictly 1:1. Copying every non-external rel from the
     source (a tempting way to fix #1) makes N duplicates all claim one notes
     part. Both other checks in verify() pass; PowerPoint still refuses.
     -> copy_rels() walks SHAPE ATTRIBUTES, not source.part.rels, so a
        notesSlide rel is never referenced and never copied. Handled.

Slides left out of the final order are dropped by reorder(): it cuts the
presentation's relationship to them, so neither they nor the pictures only
they use are saved (otherwise every week's sermon images pile up in the file).
Never drop one earlier than that: add_slide() after a drop is mode #2.

Build the whole deck in ONE script pass from the original source. Reopening
and resaving the same output path is what triggers zip duplicate-partname
corruption in the first place.
"""
import copy
import io
import os
import re
import sys

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.opc.packuri import PackURI

A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PICTURE = 13


# --------------------------------------------------------------- duplication

def copy_rels(new_slide, source_slide, el):
    """Remap every r: attribute in `el` onto new_slide's own relationships.

    Walks the shape XML, not source.part.rels - that is what keeps notesSlide
    out of the copy (corruption mode #3).
    """
    for node in el.iter():
        for attr in list(node.attrib):
            if not attr.startswith('{%s}' % R_NS):
                continue
            old = node.attrib[attr]
            if not old:
                continue
            try:
                rel = source_slide.part.rels[old]
            except KeyError:
                continue
            if rel.is_external:
                new = new_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
            else:
                new = new_slide.part.relate_to(rel.target_part, rel.reltype)
            node.attrib[attr] = new


def dup(prs, index):
    """Duplicate slide `index`, appended at the end.

    Returns (slide, sldId_element). Keep the sldId - reorder() needs it.
    """
    src = prs.slides[index]
    ns = prs.slides.add_slide(src.slide_layout)
    for sh in list(ns.shapes):
        sh._element.getparent().remove(sh._element)
    for sh in src.shapes:
        el = copy.deepcopy(sh._element)
        copy_rels(ns, src, el)
        ns.shapes._spTree.append(el)
    bg = src._element.cSld.bg           # Format Background fill: not a shape
    if bg is not None:
        bg = copy.deepcopy(bg)
        copy_rels(ns, src, bg)
        ns._element.cSld.insert(0, bg)
    return ns, prs.slides._sldIdLst[-1]


def image_slide(prs, layout, image_path, white_bg=True):
    """Fresh full-bleed image slide. Returns (slide, sldId_element).

    The white rectangle matters: without it any letterboxing lets the deck's
    dark background show through and the slide reads as broken.
    """
    sw, sh_ = prs.slide_width, prs.slide_height
    ns = prs.slides.add_slide(layout)
    for shape in list(ns.shapes):
        shape._element.getparent().remove(shape._element)
    if white_bg:
        rect = ns.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, sw, sh_)
        rect.fill.solid()
        rect.fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        rect.line.fill.background()
        rect.shadow.inherit = False
    ns.shapes.add_picture(image_path, 0, 0, sw, sh_)
    return ns, prs.slides._sldIdLst[-1]


def reorder(prs, final):
    """Rewrite the whole slide order at once. `final` = list of sldId elements.

    Capture `orig = list(prs.slides._sldIdLst)` BEFORE any dup() call, then
    build `final` by mixing kept originals with the new elements. One rewrite,
    no per-slide moves. Call it after the last dup(): slides not in `final`
    are dropped here - see corruption mode #2.
    """
    lst = prs.slides._sldIdLst
    for el in list(lst):
        lst.remove(el)
    for el in final:
        lst.append(el)
    # Slides not in `final` (and orphans a deck built by an older version of
    # this file still carries) lose their relationship, so they are not saved,
    # unless presentation.xml still names them (a custom show does).
    rels = prs.part.rels
    used = {v for el in prs.part._element.iter() for k, v in el.attrib.items()
            if k.startswith('{%s}' % R_NS)}
    for rid in [rid for rid, r in rels.items()
                if r.reltype.endswith('/slide') and rid not in used]:
        prs.part.drop_rel(rid)
    # Every slide part still in the package gets a unique name: visible ones
    # 1..K (add_slide() names a part from the slide count), then the ones only
    # a custom show or another slide's hyperlink still reaches.
    visible = [rels[el.rId].target_part for el in lst]
    rest = [p for p in prs.part.package.iter_parts()
            if p.partname.startswith('/ppt/slides/slide') and p not in visible]
    for i, part in enumerate(visible + rest, 1):
        part.partname = PackURI(f'/ppt/slides/slide{i}.xml')


# ---------------------------------------------------------------------- text

def set_paras(shape, items):
    """Replace a text frame's paragraphs, preserving run formatting.

    items = [(text, template_paragraph_index), ...]

    Clones the template <a:p> whole, so pPr (alignment, line spacing, bullet
    suppression) survives - then swaps the first run's text and drops the
    rest. Dropping the extra runs is what stops a two-run line ("mul wi reul "
    + "geot neun ja") from leaving the old tail glued onto the new text.

    Strips inherited numbering (buAutoNum et al) but NEVER buNone - buNone is
    what suppresses the layout's bullet on placeholder-based slides, e.g. the
    scripture-verse body.
    """
    from lxml import etree
    body = shape.text_frame._txBody
    paras = body.findall(A + 'p')
    templates = [copy.deepcopy(p) for p in paras]
    for p in paras:
        body.remove(p)
    for text, ti in items:
        np = copy.deepcopy(templates[min(ti, len(templates) - 1)])
        pPr = np.find(A + 'pPr')
        if pPr is not None:
            for tag in ('buAutoNum', 'buChar', 'buClrTx', 'buSzTx', 'buFontTx'):
                for e in pPr.findall(A + tag):
                    pPr.remove(e)
        runs = np.findall(A + 'r')
        if not runs and not text:       # empty stays empty, formatting untouched
            body.append(np)
            continue
        if not runs:                    # empty template paragraph: give it a run
            r = etree.Element(A + 'r')
            etree.SubElement(r, A + 't')
            end = np.find(A + 'endParaRPr')
            if end is not None:
                rpr = copy.deepcopy(end)
                rpr.tag = A + 'rPr'
                r.insert(0, rpr)
                end.addprevious(r)
            else:
                np.append(r)
            runs = [r]
        for r in runs[1:] + np.findall(A + 'br'):
            np.remove(r)
        first, parts = runs[0], text.replace('\n', '\v').split('\v')
        first.find(A + 't').text = parts[0]
        prev = first
        for part in parts[1:]:          # soft line break (Shift+Enter) -> <a:br/>
            br = etree.SubElement(np, A + 'br')
            rpr = first.find(A + 'rPr')
            if rpr is not None:
                br.append(copy.deepcopy(rpr))
            r = copy.deepcopy(first)
            r.find(A + 't').text = part
            prev.addnext(br)
            br.addnext(r)
            prev = r
        body.append(np)


def add_credit(prs, slide, text, pt=10, rgb='FFFFFF', margin=91440):
    """Small credit line at the bottom-left, e.g.
    'Amazing Grace | John Newton | Public Domain | CCLI License # 1234567'.
    Many lyric licences (CCLI and others) require one per song; the profile
    says the wording, colour and which slide carries it."""
    from pptx.util import Pt
    h = int(pt * 1.6 * 12700) + margin
    box = slide.shapes.add_textbox(margin, prs.slide_height - h - margin // 2,
                                   prs.slide_width - 2 * margin, h)
    tf = box.text_frame
    tf.word_wrap = True
    run = tf.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(pt)
    run.font.color.rgb = RGBColor.from_string(rgb)
    return box


def set_font_all(shape, typeface):
    """Force one typeface across every rPr/endParaRPr/defRPr in a shape.

    Needed when an autoshape's <p:style><a:fontRef> beats the run-level
    override in some renderers, so two shapes with identical <a:latin> still
    look like different fonts on screen.
    """
    from lxml import etree
    body = shape.text_frame._txBody
    for tagname in ('rPr', 'endParaRPr', 'defRPr'):
        for rpr in body.iter(A + tagname):
            for sub in ('latin', 'ea', 'cs'):
                el = rpr.find(A + sub)
                if el is None:
                    el = etree.SubElement(rpr, A + sub)
                el.set('typeface', typeface)


def blacken_text(slide):
    """Strip lumMod/lumOff off tx1 fills so 'black-ish' text becomes true black."""
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        for fill in sh.text_frame._txBody.iter(A + 'solidFill'):
            for clr in list(fill):
                if clr.tag == A + 'schemeClr' and clr.get('val') == 'tx1':
                    for child in list(clr):
                        clr.remove(child)


def text_shapes(slide, nonempty=True):
    out = [sh for sh in slide.shapes if sh.has_text_frame]
    return [sh for sh in out if sh.text_frame.text.strip()] if nonempty else out


def text_frames(slide):
    """Everything on the slide that holds text: boxes, group members and
    table cells (text_shapes() sees top-level boxes only)."""
    def walk(shapes):
        for sh in shapes:
            if hasattr(sh, 'shapes'):               # group
                yield from walk(sh.shapes)
            elif sh.has_text_frame:
                yield sh
            elif getattr(sh, 'has_table', False):
                for row in sh.table.rows:
                    yield from row.cells
    return [x for x in walk(slide.shapes) if x.text_frame.text.strip()]


# --------------------------------------------------------------- inspection

def anatomy(path):
    """Print layout name, picture hashes and all text per slide.

    The background-image md5 is how you read structure: each song occupies a
    contiguous run of slides sharing one background, and those runs are the
    slots you replace.
    """
    import hashlib
    prs = Presentation(path)
    print('SIZE', prs.slide_width, prs.slide_height,
          round(prs.slide_width / prs.slide_height, 4))
    for i, s in enumerate(prs.slides):
        info = []
        for sh in s.shapes:
            if sh.shape_type == PICTURE:
                info.append('PIC[%s] %dx%d@%d,%d' % (
                    hashlib.md5(sh.image.blob).hexdigest()[:8],
                    sh.width, sh.height, sh.left, sh.top))
            elif sh.has_text_frame:
                info.append('TXT(%s|%dx%d@%d,%d) %r' % (
                    sh.name, sh.width, sh.height, sh.left, sh.top,
                    sh.text_frame.text[:40]))
        print(i, s.slide_layout.name, '||', ' ; '.join(info)[:220])


def text_map(path):
    """Print each slide's text - confirm ordering and that no stale text survived."""
    prs = Presentation(path)
    for i, s in enumerate(prs.slides):
        t = ' | '.join(sh.text_frame.text.replace('\n', ' / ') for sh in text_frames(s))
        print('%3d %s' % (i, t[:105] if t else '(image/blank)'))


# ------------------------------------------------------------- line fitting
#
# Measure each script with the face that actually renders it, so mixed
# Korean/English rows come out right without LibreOffice.

# Font files used for measuring. Set these (or the WORSHIP_LATIN_FONT /
# WORSHIP_CJK_FONT env vars) to the profile's fonts; otherwise the first
# candidate found in this OS's font folders is used.
LATIN_FONT = os.environ.get('WORSHIP_LATIN_FONT')
HANGUL_FONT = os.environ.get('WORSHIP_CJK_FONT')

LATIN_CANDIDATES = ('Arial Rounded Bold.ttf', 'Arial Bold.ttf', 'arialbd.ttf',
                    'DejaVuSans-Bold.ttf', 'LiberationSans-Bold.ttf')
CJK_CANDIDATES = ('NanumGothicBold.ttf', 'malgunbd.ttf', 'NotoSansKR-Bold.ttf',
                  'NotoSansCJK-Bold.ttc', 'NotoSansCJKkr-Bold.otf',
                  'AppleSDGothicNeo.ttc', 'msyhbd.ttc', 'YuGothB.ttc')


def font_dirs():
    home = os.path.expanduser('~')
    if sys.platform == 'darwin':
        return ['/System/Library/Fonts', '/Library/Fonts', home + '/Library/Fonts']
    if os.name == 'nt':
        win = os.environ.get('WINDIR', r'C:\Windows')
        local = os.environ.get('LOCALAPPDATA', '')
        return [os.path.join(win, 'Fonts'),
                os.path.join(local, 'Microsoft', 'Windows', 'Fonts')]
    return ['/usr/share/fonts', '/usr/local/share/fonts',
            home + '/.local/share/fonts', home + '/.fonts']


def find_font(candidates):
    """First candidate file name found under font_dirs(), or None."""
    found = {}
    for d in font_dirs():
        for root, _, files in os.walk(d):
            for f in files:
                found.setdefault(f.lower(), os.path.join(root, f))
    return next((found[c.lower()] for c in candidates if c.lower() in found), None)


def _font(wide):
    global LATIN_FONT, HANGUL_FONT
    if wide:
        HANGUL_FONT = HANGUL_FONT or find_font(CJK_CANDIDATES)
        path = HANGUL_FONT
    else:
        LATIN_FONT = LATIN_FONT or find_font(LATIN_CANDIDATES)
        path = LATIN_FONT
    if not path:
        raise RuntimeError('no %s font found; set deck.%s or the %s env var to a '
                           '.ttf/.otf path' % ('CJK' if wide else 'Latin',
                                               'HANGUL_FONT' if wide else 'LATIN_FONT',
                                               'WORSHIP_CJK_FONT' if wide else 'WORSHIP_LATIN_FONT'))
    return path

# a word ending in one of these particles binds to the word after it, so a
# line must not end there: "빛을 / 보고" reads broken, "빛을 보고 /" does not.
BIND = ('을', '를', '이', '가', '의', '에', '은', '는', '와', '과', '로', '도')

_FACES = {}
_REF_PX = 400


def _face(font):
    """font = a path, or (path, index in a .ttc)"""
    if font not in _FACES:
        from PIL import ImageFont
        path, index = font if isinstance(font, tuple) else (font, 0)
        _FACES[font] = ImageFont.truetype(path, _REF_PX, index=index)
    return _FACES[font]


_FAMILIES = None
MISSING = set()         # typefaces a measured paragraph names that are not installed here


def _key(name):
    return re.sub(r'[\W_]+', '', (name or '').lower())


def font_file(typeface, bold=False):
    """(path, index) of the installed font a deck's typeface name refers to,
    or None. Matched on the family name the font file reports, so a font that
    is not installed here, or that the deck stores under a localised name, is
    not found and the candidates above are used instead."""
    global _FAMILIES
    if _FAMILIES is None:
        from PIL import ImageFont
        _FAMILIES = {}
        for d in font_dirs():
            for root, _, files in os.walk(d):
                for f in files:
                    if not f.lower().endswith(('.ttf', '.otf', '.ttc')):
                        continue
                    path, i = os.path.join(root, f), 0
                    while True:
                        try:
                            fam, style = ImageFont.truetype(path, 10, index=i).getname()
                        except Exception:
                            break
                        _FAMILIES.setdefault(_key(fam), {}).setdefault(_key(style), (path, i))
                        i += 1
                        if not f.lower().endswith('.ttc'):
                            break
    styles = _FAMILIES.get(_key(typeface))
    if not styles:
        return None
    return (styles.get('bold' if bold else 'regular') or styles.get('regular')
            or next(iter(styles.values())))


def _para_style(p):
    """(size in pt, (latin font, cjk font)) to measure a paragraph with: its
    first sized run's size and, where installed, the typefaces it names."""
    r = next((r for r in p.runs if r.font.size), None)
    if r is None:
        end = p._p.find(A + 'endParaRPr')
        return (int(end.get('sz')) / 100 if end is not None and end.get('sz') else 18), None
    fonts = []
    for tag in ('latin', 'ea'):
        el = r._r.find(A + 'rPr/' + A + tag)
        name = el.get('typeface') if el is not None else ''
        f = font_file(name, bool(r.font.bold)) if name and name[0] != '+' else None
        if name and name[0] != '+' and not f:
            MISSING.add(name)
        fonts.append(f)
    return r.font.size.pt, tuple(fonts)


def _script_runs(text):
    """[(is_wide, chunk), ...]: Hangul/kana/Han vs the rest; spaces stay with
    the run they follow"""
    out, cur, flag = [], '', None
    for ch in text:
        h = ('가' <= ch <= '힣' or 'ㄱ' <= ch <= 'ㆎ' or '぀' <= ch <= 'ヿ'
             or '一' <= ch <= '鿿')
        if ch == ' ' and flag is not None:
            h = flag
        if h != flag and cur:
            out.append((flag, cur))
            cur = ''
        flag, cur = h, cur + ch
    if cur:
        out.append((flag, cur))
    return out


def line_width(text, pt, fonts=None):
    """Rendered width in points, CJK and latin each on their real face.
    fonts = (latin, cjk) from _para_style; a missing one falls back to _font()."""
    return sum(_face((fonts and fonts[h]) or _font(h)).getlength(c) * pt / _REF_PX
               for h, c in _script_runs(text))


def usable_pt(shape):
    """Shape width minus its text insets, in points."""
    tf = shape.text_frame
    li = 91440 if tf.margin_left is None else tf.margin_left
    ri = 91440 if tf.margin_right is None else tf.margin_right
    return (shape.width - li - ri) / 12700.0


def wrap_lines(text, pt, usable, fonts=None):
    """The lines PowerPoint will actually render, greedy word wrap."""
    lines, cur = [], ''
    for w in text.split(' '):
        trial = (cur + ' ' + w) if cur else w
        if not cur or line_width(trial, pt, fonts) <= usable:
            cur = trial
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


def balance_break(text, pt):
    """Split one over-long line into two at a clause boundary.

    Even halves, but never strand a 1-char word (속, 그) on a line edge and
    never break straight after a binding particle - both read as a typo on
    the screen even though the widths are balanced.
    """
    w = text.split(' ')
    full = line_width(text, pt)
    best, score = None, None
    for i in range(1, len(w)):
        a, b = ' '.join(w[:i]), ' '.join(w[i:])
        s = max(line_width(a, pt), line_width(b, pt))
        if len(w[i]) <= 1 or len(w[i - 1]) <= 1:
            s += full            # hard veto
        elif w[i - 1].endswith(BIND):
            s += full / 2        # soft: particle wants its verb
        if score is None or s < score:
            best, score = (a, b), s
    return best


def overflow(path, max_lines=2, quiet=False, only=None):
    """Every text box that renders on more than max_lines lines.

    On a lyric slide that is always a bug. Boxes meant to wrap (creed,
    announcements, scripture) show up too and are expected; judge by which
    slide it is. Slide numbers match `deck.py map`.
    """
    prs = Presentation(path)
    bad = []
    for i, s in enumerate(prs.slides):
        if only is not None and i not in only:
            continue
        for sh in s.shapes:
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            u, n = usable_pt(sh), 0
            for p in sh.text_frame.paragraphs:
                if not p.text.strip():
                    continue
                pt, fonts = _para_style(p)
                n += len(wrap_lines(p.text, pt, u, fonts))
            if n > max_lines:
                bad.append((i, n, sh.text_frame.text.replace('\n', ' | ')))
    if not quiet:
        print('%d box(es) over %d lines' % (len(bad), max_lines))
        for slide, n, txt in bad:
            print('  slide %-4d %d lines  %r' % (slide, n, txt[:60]))
    return bad


# ------------------------------------------------------------- old decks

def stale_decks(names, today, keep_days=14):
    """Top-level weekly decks (YYMMDD_<kind>.pptx) older than keep_days.
    The newest deck of each kind is always kept: it is next week's copy source."""
    import datetime, re
    newest, dated = {}, []
    for n in names:
        m = re.fullmatch(r'(\d{6})_(.+)\.pptx', n)
        if not m:
            continue
        try:
            d = datetime.datetime.strptime(m[1], '%y%m%d').date()
        except ValueError:
            continue
        kind = m[2].replace(' ', '_')
        dated.append((d, kind, n))
        newest[kind] = max(newest.get(kind, d), d)
    cutoff = today - datetime.timedelta(days=keep_days)
    return sorted(n for d, kind, n in dated
                  if d < cutoff and d != newest[kind]
                  and '~$' + n not in names)   # ~$ = open in PowerPoint


def to_trash(path):
    """OS trash if a tool for it exists, else move into <folder>/_old/.
    Returns where it went."""
    import shutil, subprocess
    try:
        from send2trash import send2trash
        send2trash(path)
        return 'trash'
    except ImportError:
        pass
    for cmd in (['trash'], ['gio', 'trash']):          # macOS 14+, Linux desktops
        if shutil.which(cmd[0]):
            subprocess.run(cmd + [path], check=True)
            return 'trash'
    old = os.path.join(os.path.dirname(path), '_old')
    os.makedirs(old, exist_ok=True)
    shutil.move(path, old)
    return old


def prune(folder, dry=False):
    import datetime
    old = stale_decks(os.listdir(folder), datetime.date.today())
    for n in old:
        where = 'trash' if dry else to_trash(os.path.join(folder, n))
        print(('would move %s to %s' if dry else 'moved %s to %s') % (n, where))
    if not old:
        print('nothing to prune')


def doctor():
    """Report what this machine has. Returns True if the required parts are there."""
    import importlib, shutil
    ok = True
    for mod, need in (('pptx', 1), ('lxml', 1), ('PIL', 1), ('numpy', 0), ('send2trash', 0)):
        try:
            importlib.import_module(mod)
            print('ok      python %s' % mod)
        except ImportError:
            ok = ok and not need
            print('%s python %s  (pip install %s)' % (
                'MISSING' if need else 'absent ', mod,
                {'pptx': 'python-pptx', 'PIL': 'pillow'}.get(mod, mod)))
    for tool, use in (('pdftoppm', 'reading PDF chord charts (poppler)'),
                      ('soffice', 'rendering native-shape slides (LibreOffice)')):
        print('%s %s: %s' % ('ok     ' if shutil.which(tool) else 'absent ', tool, use))
    for wide in (False, True):
        try:
            print('ok      %s font %s' % ('CJK' if wide else 'Latin', _font(wide)))
        except RuntimeError as e:
            print('absent  ' + str(e))
    return ok


def _selfcheck():
    """The break rules, no deck needed. Each case is one that got it wrong."""
    assert balance_break('마을 사람들이 높은 등불을 보고 사방에서 모여드네', 48) == (
        '마을 사람들이 높은 등불을 보고', '사방에서 모여드네')   # not '등불을' / '보고'
    assert balance_break('동네 사람들이 자유함을 얻어 기뻐하는구나', 48) == (
        '동네 사람들이 자유함을 얻어', '기뻐하는구나')
    assert balance_break('나 아직 여전히 깊은 숲 속 헤매고 있을 때도', 48) == (
        '나 아직 여전히', '깊은 숲 속 헤매고 있을 때도')       # never strands '숲', '속'
    assert balance_break('The nations see your light and come from every land',
                         32) == ('The nations see your light',
                                 'and come from every land')
    assert len(wrap_lines('하늘 가장 높은 그 자리', 48, 705)) == 1
    assert len(wrap_lines('오 모두 목소리 높여 노래해', 48, 705)) == 1
    import datetime
    names = ['261108_service.pptx', '261122_service.pptx',
             '261129_service.pptx', '261206_band score.pptx',
             '261101_band_score.pptx', '261018_youth.pptx',
             '261025_service.pptx', '~$261025_service.pptx', 'notes.pptx']
    assert stale_decks(names, datetime.date(2026, 12, 6)) == [
        '261101_band_score.pptx', '261108_service.pptx']
    # 261122 within 14 days; 261018 is its kind's newest; 261025 is open
    print('selfcheck OK')


# -------------------------------------------------------------- verification

def verify(path, quiet=False):
    """The corruption checks. Returns list of problems (empty == clean).

    Run this on the saved file, always. A deck can save without error, pass a
    visual skim, and still make PowerPoint demand a repair on open.
    """
    import re
    import zipfile
    from lxml import etree

    problems = []
    z = zipfile.ZipFile(path)
    names = z.namelist()

    # 1. duplicate part names - the zip listing is ground truth. python-pptx's
    #    own iter_parts() reports false positives after a save in-process.
    dupes = {n for n in names if names.count(n) > 1}
    if dupes:
        problems.append('duplicate parts: %s' % sorted(dupes))

    # 2. every picture's relationship resolves
    prs = Presentation(path)
    npic = 0
    for i, s in enumerate(prs.slides):
        for sh in s.shapes:
            if sh.shape_type == PICTURE:
                npic += 1
                try:
                    sh.image.blob
                except Exception as e:
                    problems.append('slide %d %s: broken image (%s)' % (i, sh.name, e))

    # 3. no notesSlide shared by two slides
    ns = {'r': 'http://schemas.openxmlformats.org/package/2006/relationships'}
    usage = {}
    for n in names:
        if re.match(r'^ppt/slides/_rels/slide\d+\.xml\.rels$', n):
            for r in etree.fromstring(z.read(n)).findall('.//r:Relationship', ns):
                if 'notesSlide' in r.get('Type'):
                    usage.setdefault(r.get('Target'), []).append(n)
    for target, owners in usage.items():
        if len(owners) > 1:
            problems.append('notesSlide %s shared by %s' % (target, owners))

    # 4. every r: reference is defined in its own part's rels
    for n in names:
        if not n.endswith('.xml') or '/_rels/' in n or '/' not in n:
            continue
        rn = '%s/_rels/%s.rels' % tuple(n.rsplit('/', 1))
        ids = ({r.get('Id') for r in etree.fromstring(z.read(rn))} if rn in names else set())
        for el in etree.fromstring(z.read(n)).iter():
            for k, v in el.attrib.items():
                if k.startswith('{%s}' % R_NS) and v and v not in ids:
                    problems.append('%s: %s undefined' % (n, v))

    if not quiet:
        print('slides %d | pictures %d | %s' % (
            len(prs.slides._sldIdLst), npic,
            'OK' if not problems else 'PROBLEMS: %d' % len(problems)))
        for p in problems:
            print('  !', p)
    return problems


# --------------------------------------------------------------------- build

def _boxes(spec):
    """Normalise a page/title spec to [[line, ...], ...] (one list per box).
    'a\nb' -> [['a','b']];  ['a','b'] -> [['a','b']];  [['a'],['b']] stays."""
    if isinstance(spec, str):
        return [spec.split('\n')]
    if all(isinstance(x, str) for x in spec):
        return [list(spec)]
    return [b.split('\n') if isinstance(b, str) else list(b) for b in spec]


def _slide_boxes(slide):
    """A slide's text as a page spec: the paragraphs of each text box, top to bottom."""
    return [[p.text for p in sh.text_frame.paragraphs] for sh in
            sorted(text_shapes(slide, nonempty=False), key=lambda sh: (sh.top, sh.left))]


def _fill(slide, spec):
    """Write boxes into the slide's text shapes, top to bottom. Shapes past
    the last given box are left as they are (headers, static labels); their
    text is returned so build can say what the template carried over."""
    shapes = sorted(text_shapes(slide, nonempty=False), key=lambda sh: (sh.top, sh.left))
    spec = _boxes(spec)
    if len(spec) > len(shapes):
        raise SystemExit('page has %d boxes but its template slide has %d text boxes: %r'
                         % (len(spec), len(shapes), spec))
    for sh, lines in zip(shapes, spec):
        anchor = _anchor(sh)
        before = _text_height(sh) if anchor else None
        n = len(sh.text_frame.paragraphs)
        set_paras(sh, [(t, min(i, n - 1)) for i, t in enumerate(lines)])
        if anchor:
            # spAutoFit heights are baked in at save time: resize by the change
            # in rendered height, from the anchored edge as PowerPoint does
            old = sh.height
            sh.height = max(int(old + _text_height(sh) - before), 12700)
            sh.top += {'ctr': (old - sh.height) // 2, 'b': old - sh.height}.get(anchor, 0)
    return [sh.text_frame.text for sh in shapes[len(spec):] if sh.text_frame.text.strip()]


def _anchor(sh):
    """'t', 'ctr' or 'b' for a text box that resizes to fit its text (the edge
    PowerPoint keeps still when it does), None for a fixed-size box."""
    bp = sh.text_frame._txBody.find(A + 'bodyPr')
    if bp is None or bp.find(A + 'spAutoFit') is None:
        return None
    # ponytail: an anchor inherited from a layout placeholder reads as top
    return bp.get('anchor') if bp.get('anchor') in ('ctr', 'b') else 't'


def _text_height(sh):
    """Rendered text height in EMU: wrapped lines x size x line spacing."""
    u, total = usable_pt(sh), 0
    for p in sh.text_frame.paragraphs:
        pt, fonts = _para_style(p)
        ls = p.line_spacing if isinstance(p.line_spacing, float) else 1.0
        # ponytail: a line is taken as 1.2 x its size, the usual single spacing;
        # read ascent+descent from the font if a deck's font is far from that
        total += max(len(wrap_lines(p.text, pt, u, fonts)) if p.text.strip() else 1, 1) * pt * 1.2 * ls
    return total * 12700


def _blobs(pptx_path, tmp):
    """Largest picture of every slide of another deck, in order, as files."""
    out = []
    for i, s in enumerate(Presentation(pptx_path).slides):
        pics = [sh for sh in s.shapes if sh.shape_type == PICTURE]
        if pics:
            sh = max(pics, key=lambda p: p.width * p.height)
            f = os.path.join(tmp, 'p%03d.%s' % (i, sh.image.ext))
            open(f, 'wb').write(sh.image.blob)
            out.append(f)
    return out


def _image(prs, layout, path):
    """Full-bleed when the aspect ratio matches (within 1%), else centred
    and fitted, never stretched. White backing either way."""
    from PIL import Image
    s, sid = image_slide(prs, layout, path)
    pic = s.shapes[-1]
    w, h = Image.open(path).size
    sw, sh_ = prs.slide_width, prs.slide_height
    if abs((w / h) / (sw / sh_) - 1) > 0.01:
        k = min(sw / w, sh_ / h)
        pic.width, pic.height = int(w * k), int(h * k)
        pic.left, pic.top = (sw - pic.width) // 2, (sh_ - pic.height) // 2
    return sid


def build(plan_path):
    """Build a deck from a plan file (JSON). Paths are relative to the plan.

    {
      "src": "261129_service.pptx",           # last week's deck, never modified
      "out": "261206_service.pptx",
      "replace": {"old text": "new text"},    # whole-box or within-one-run text
      "sections": [                           # slide numbers as `deck.py map` prints them
        {"slides": [31, 43], "title": 31, "title_text": ["제목", "English"],
         "body": 32, "pages": [["줄1", "줄2"], [["한글1", "한글2"], ["en1", "en2"]]],
         "credit": {"text": "...", "on": "last"}},
        {"slides": [52, 60], "images_from": "sermon.pptx"},
        {"at": 72, "images": ["a.png"]},      # insert before slide 72, remove nothing
        {"slides": [61, 61]}                  # drop these slides
      ],
      "post": "fixes.py",                     # optional: def fix(prs), slide numbers of the output
      "check": ["OOO 학생", "로마서 10:17"]    # last week's weekly text; warns if still there
    }

    A section replaces its slide range (inclusive) in place with: the title
    slide (a copy of `title`), then one copy of `body` per page. A page is one
    box ('a\\nb' or ['a','b']) or several boxes ([[...], [...]]), filled into
    the template's text boxes top to bottom. Template slides may sit inside
    or outside the range. Everything outside the sections keeps its place.

    Saves once, then runs verify (raises on problems) and the 2-line fit
    check. Rebuilding over an existing out prints the text diff first, so a
    hand fix that the plan doesn't carry shows up before it is lost.
    """
    import difflib, json, shutil, tempfile
    base = os.path.dirname(os.path.abspath(plan_path))
    plan = json.load(open(plan_path, encoding='utf-8'))
    at = lambda p: os.path.join(base, os.path.expanduser(p))
    src, out = at(plan['src']), at(plan['out'])
    if os.path.abspath(src) == os.path.abspath(out):
        raise SystemExit('out must differ from src: never overwrite last week')

    prs = Presentation(src)
    orig = list(prs.slides._sldIdLst)
    tmp = tempfile.mkdtemp(prefix='worship-build-')
    spans = []                                   # (start, end_exclusive, new ids)
    made = set()                                 # sldIds of slides this build created
    MISSING.clear()
    for sec in plan.get('sections', []):
        if 'at' in sec:
            a = b = sec['at']
        else:
            a, b = sec['slides'][0], sec['slides'][1] + 1
        layout = prs.slides[min(a, len(orig) - 1)].slide_layout
        new, kept = [], set()
        # A page that says what one of this section's own slides already says
        # IS that slide, untouched: only pages whose text changed are rebuilt,
        # so what nobody edited stays exactly as last week made it.
        same = {}
        if ('at' not in sec and not sec.get('credit')
                and all(a <= sec[k] < b for k in ('title', 'body') if k in sec)):
            for i in range(a, min(b, len(orig))):
                same.setdefault(json.dumps(_slide_boxes(prs.slides[i])), []).append(orig[i])
        take = lambda spec: (same.get(json.dumps(_boxes(spec))) or [None]).pop(0)
        if 'title' in sec:
            sid = take(sec.get('title_text', _slide_boxes(prs.slides[sec['title']])))
            s = None
            if sid is None:
                s, sid = dup(prs, sec['title'])
                made.add(sid)
                if 'title_text' in sec:
                    kept.update(_fill(s, sec['title_text']))
            new.append((s, sid))
        for page in sec.get('pages', []):
            sid, s = take(page), None
            if sid is None:
                s, sid = dup(prs, sec['body'])
                made.add(sid)
                kept.update(_fill(s, page))
            new.append((s, sid))
        for t in sorted(kept):                   # e.g. last week's English under a new song
            print('! section %s: template text left as is: %r'
                  % (sec.get('slides', sec.get('at')), t.replace('\n', ' / ')[:60]))
        imgs = list(sec.get('images', []))
        if 'images_from' in sec:
            imgs += _blobs(at(sec['images_from']), tmp)
        for f in imgs:
            sid = _image(prs, layout, at(f))
            made.add(sid)
            new.append((prs.slides[len(prs.slides) - 1], sid))
        cr = sec.get('credit')
        if cr and new:
            s = new[0][0] if cr.get('on') == 'title' else new[-1][0]
            add_credit(prs, s, cr['text'], cr.get('pt', 10), cr.get('rgb', 'FFFFFF'))
        spans.append((a, b, [sid for _, sid in new]))

    spans.sort(key=lambda x: x[0])
    for (a1, b1, _), (a2, _b, _n) in zip(spans, spans[1:]):
        if a2 < b1:
            raise SystemExit('sections overlap at slide %d' % a2)

    rep = {k: v for k, v in plan.get('replace', {}).items() if k}
    if rep:
        # one pass over all keys at once, so A->B plus B->C (names that rotate
        # between roles) never turns A into C
        pat = re.compile('|'.join(re.escape(k) for k in sorted(rep, key=len, reverse=True)))
        for s in prs.slides:
            for sh in text_frames(s):
                t = sh.text_frame.text.strip()
                if t in rep:
                    n = len(sh.text_frame.paragraphs)
                    set_paras(sh, [(x, min(i, n - 1)) for i, x in enumerate(rep[t].split('\n'))])
                    continue
                for para in sh.text_frame.paragraphs:
                    for r in para.runs:
                        if pat.search(r.text):
                            r.text = pat.sub(lambda m: rep[m.group(0)], r.text)

    final, cur = [], 0
    for a, b, ids in spans:
        final += orig[cur:a] + ids
        cur = b
    final += orig[cur:]
    reorder(prs, final)
    if plan.get('post'):
        # small per-deck fixes (black text, font unification): fix(prs) runs on
        # the final order, before the one save; never re-save the output later
        import runpy
        runpy.run_path(at(plan['post']))['fix'](prs)

    stage = os.path.join(tmp, os.path.basename(out))
    prs.save(stage)
    if os.path.exists(out):
        old_t = [l.split(None, 1)[-1] for l in _texts(out)]
        new_t = [l.split(None, 1)[-1] for l in _texts(stage)]
        d = [l for l in difflib.unified_diff(old_t, new_t, 'before', 'after', lineterm='', n=0)
             if not l.startswith('@@')]
        print('text diff vs existing %s:' % os.path.basename(out))
        print('\n'.join(d) if d else '  (no text change)')
    if os.path.exists(os.path.join(os.path.dirname(out), '~$' + os.path.basename(out))):
        print('! %s is open in PowerPoint: saving there will overwrite this build'
              % os.path.basename(out))
    shutil.move(stage, out)
    problems = verify(out)
    new = {i for i, sid in enumerate(final) if sid in made}
    overflow(out, only=new)                      # only slides this plan rebuilt
    for name in sorted(MISSING):
        print('! font %r is not installed here: its lines were measured with '
              'another font, check the wrapped boxes by eye' % name)
    left = [t for t in plan.get('check', []) if any(t in l for l in _texts(out))]
    for t in left:                               # weekly text still last week's
        print('! still in the deck: %r' % t)
    if problems:
        raise SystemExit('verify failed')
    return out


def find(folder, title):
    """Past decks under folder whose slides contain title (spaces ignored)."""
    import glob
    key = re.sub(r'\s', '', title)
    for f in sorted(glob.glob(os.path.join(os.path.expanduser(folder), '**', '*.pptx'), recursive=True)):
        try:
            hits = [l for l in _texts(f) if key in re.sub(r'\s', '', l)]
        except Exception:
            continue
        for l in hits[:3]:
            print('%s  %s' % (os.path.relpath(f, os.path.expanduser(folder)), l.replace('\n', ' / ')[:90]))


def preview(path, first=0, last=None, out=None, cols=4, w=480):
    """Contact sheet of slides first..last: pictures plus text, roughly as
    projected (white text, black edge). For eyeballing breaks and fit, not
    pixel truth. Writes <deck>_preview.png in the temp folder; returns the path."""
    from PIL import Image, ImageDraw, ImageFont
    prs = Presentation(path)
    sc = w / prs.slide_width
    h = int(prs.slide_height * sc)
    idx = list(range(first, min(last + 1 if last is not None else len(prs.slides), len(prs.slides))))
    try:
        face = _font(True)
    except RuntimeError:                # no CJK font here: fine for a Latin-only deck
        face = _font(False)
    sheet = Image.new('RGB', (cols * w, -(-len(idx) // cols) * (h + 18)), 'white')
    d = ImageDraw.Draw(sheet)
    for k, i in enumerate(idx):
        x0, y0 = (k % cols) * w, (k // cols) * (h + 18)
        tile = Image.new('RGB', (w, h), 'black')
        td = ImageDraw.Draw(tile)
        for sh in prs.slides[i].shapes:
            if sh.shape_type == 13:
                im = Image.open(io.BytesIO(sh.image.blob)).convert('RGB')
                tile.paste(im.resize((max(1, int(sh.width * sc)), max(1, int(sh.height * sc)))),
                           (int(sh.left * sc), int(sh.top * sc)))
        for sh in text_shapes(prs.slides[i]):
            y = sh.top * sc
            for p in sh.text_frame.paragraphs:
                pt, fonts = _para_style(p)
                dpath, di = (fonts and (fonts[1] or fonts[0])) or (face, 0)
                f = ImageFont.truetype(dpath, max(6, int(pt * 12700 * sc)), index=di)
                for line in wrap_lines(p.text, pt, usable_pt(sh), fonts) if p.text.strip() else ['']:
                    tw = td.textlength(line, font=f)
                    td.text((sh.left * sc + (sh.width * sc - tw) / 2, y), line, font=f,
                            fill='white', stroke_width=1, stroke_fill='black')
                    y += pt * 12700 * sc * 1.2
        sheet.paste(tile, (x0, y0 + 18))
        d.text((x0 + 4, y0 + 2), str(i), fill='black')
    import tempfile
    out = out or os.path.join(tempfile.gettempdir(), os.path.basename(path)[:-5] + '_preview.png')
    sheet.save(out)
    print(out)
    return out


def skeleton(src, out, plan_path=None):
    """Write a starting plan: last week's text, grouped into sections.

    A section is a run of text slides sharing a background picture (or, with
    no picture, a layout). Its first slide is the `title` when its text box
    sits differently from the next slide's. Edit the pages, then build.
    """
    import hashlib, json
    prs = Presentation(src)

    def key(s):
        pics = [sh for sh in s.shapes if sh.shape_type == PICTURE]
        if pics:
            big = max(pics, key=lambda p: p.width * p.height)
            return hashlib.md5(big.image.blob).hexdigest()[:8]
        return 'layout:' + s.slide_layout.name

    def boxes(s):
        sh = sorted(text_shapes(s, nonempty=False), key=lambda x: (x.top, x.left))
        return sh, [[p.text for p in x.text_frame.paragraphs] for x in sh]

    runs, cur = [], []
    for i, s in enumerate(prs.slides):
        has_text = any(sh.text_frame.text.strip() for sh in text_shapes(s))
        if has_text and cur and key(prs.slides[cur[-1]]) == key(s):
            cur.append(i)
            continue
        if cur:
            runs.append(cur)
        cur = [i] if has_text else []
    if cur:
        runs.append(cur)

    def sig(i):        # same boxes, positions and run formats = same template
        sh = boxes(prs.slides[i])[0]
        fmt = tuple(tuple(sorted({(r.font.size or 0, r.font.name or '', bool(r.font.bold))
                                  for p in x.text_frame.paragraphs for r in p.runs}))
                    for x in sh)
        # an auto-fit box changes height with its text but keeps its anchored
        # edge, so that edge is what tells a title box from the lyric box
        pin = lambda x: {None: (x.top, x.height), 't': (x.top // 100000,),
                         'ctr': ((x.top + x.height // 2) // 100000,),
                         'b': ((x.top + x.height) // 100000,)}[_anchor(x)]
        return (len(sh), fmt, tuple((x.left, x.width) for x in sh)) + tuple(pin(x) for x in sh)

    sections = []
    for r in runs:
        sec = {'slides': [r[0], r[-1]]}
        if len(r) > 1 and sig(r[0]) != sig(r[1]):
            sec['title'] = r[0]
            sec['title_text'] = boxes(prs.slides[r[0]])[1]
            r = r[1:]
        # split where the template changes, so every page matches its body
        groups = [[r[0]]]
        for i in r[1:]:
            (groups[-1].append(i) if sig(i) == sig(groups[-1][0]) else groups.append([i]))
        sec['body'] = groups[0][0]
        sec['pages'] = [boxes(prs.slides[i])[1] for i in groups[0]]
        sec['slides'][1] = groups[0][-1]
        sections.append(sec)
        for g in groups[1:]:
            sections.append({'slides': [g[0], g[-1]], 'body': g[0],
                             'pages': [boxes(prs.slides[i])[1] for i in g]})
    plan = {'src': os.path.basename(src), 'out': os.path.basename(out),
            'replace': {}, 'sections': sections}
    plan_path = plan_path or os.path.splitext(out)[0] + '.plan.json'
    with open(plan_path, 'w', encoding='utf-8') as f:
        json.dump(plan, f, ensure_ascii=False, indent=1)
    print('%s: %d sections' % (plan_path, len(sections)))
    for sec in sections:
        first = (sec.get('title_text') or sec['pages'][0])[0][0]
        print('  slides %3d-%-3d %s %r' % (sec['slides'][0], sec['slides'][1],
              'title+%d' % len(sec.get('pages', [])) if 'title' in sec else '%d pages' % len(sec['pages']),
              first[:30]))
    return plan_path



def _texts(path):
    prs = Presentation(path)
    return ['%d %s' % (i, ' | '.join(sh.text_frame.text for sh in text_frames(s)) or '-')
            for i, s in enumerate(prs.slides)]



if __name__ == '__main__':
    cmd = sys.argv[1] if len(sys.argv) > 1 else ''
    target = sys.argv[2] if len(sys.argv) > 2 else ''
    if cmd not in ('selfcheck', 'doctor') and not target or cmd == 'plan' and len(sys.argv) < 4:
        cmd = ''
    if cmd == 'map':
        anatomy(target)
    elif cmd == 'text':
        text_map(target)
    elif cmd == 'verify':
        sys.exit(1 if verify(target) else 0)
    elif cmd == 'fit':
        overflow(target)
    elif cmd == 'build':
        build(target)
    elif cmd == 'plan':
        skeleton(target, sys.argv[3])
    elif cmd == 'preview':
        a = [int(x) for x in sys.argv[3:5]]
        preview(target, *a)
    elif cmd == 'find':
        find(target, ' '.join(sys.argv[3:]))
    elif cmd == 'prune':
        prune(target, dry='--dry' in sys.argv)
    elif cmd == 'selfcheck':
        _selfcheck()
    elif cmd == 'doctor':
        sys.exit(0 if doctor() else 1)
    else:
        print(__doc__.split('---')[0])
        sys.exit(2)
