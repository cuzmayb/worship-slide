"""End-to-end check: build a tiny sample deck, then run a plan file through
deck.build (song swap, image insert, rename, rebuild, overlap error), the
cases build once got wrong, and a score deck through score.build and
score.extract.
Public-domain text only. The sample has Korean lines, so it needs a CJK font
(`deck.py doctor` says whether one was found).

    python examples/e2e.py            # prints 'e2e OK' or fails an assert
"""
import contextlib
import io
import json
import os
import sys
import tempfile
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))
import deck  # noqa: E402
from PIL import Image  # noqa: E402
from pptx import Presentation  # noqa: E402
from pptx.dml.color import RGBColor  # noqa: E402
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE  # noqa: E402
from pptx.oxml import parse_xml  # noqa: E402
from pptx.util import Emu, Pt  # noqa: E402


def bg(tmp, name, rgb):
    p = os.path.join(tmp, name + '.png')
    Image.new('RGB', (160, 90), rgb).save(p)
    return p


def text_slide(prs, img, lines, top, pt):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_picture(img, 0, 0, prs.slide_width, prs.slide_height)
    for i, (l1, l2) in enumerate(lines):
        tf = s.shapes.add_textbox(0, top + i * Emu(2094696), prs.slide_width, Emu(1569660)).text_frame
        for j, t in enumerate(t for t in (l1, l2) if t):
            p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
            r = p.add_run()
            r.text, r.font.size, r.font.bold = t, Pt(pt[i]), True
    return s


def make_sample(tmp):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(9144000), Emu(5143500)
    a, b, c = bg(tmp, 'a', (40, 60, 90)), bg(tmp, 'b', (90, 40, 60)), bg(tmp, 'c', (0, 0, 0))
    text_slide(prs, c, [('Welcome', '')], 0, [48])                              # 0
    text_slide(prs, a, [('Amazing Grace', '')], 0, [48])                        # 1 song A title
    text_slide(prs, a, [('Amazing grace how sweet the sound', 'That saved a wretch like me'),
                        ('놀라운 은혜 첫째 줄', '샘플 둘째 줄')], 0, [32, 32])   # 2
    text_slide(prs, b, [('Holy, Holy, Holy', '')], 0, [48])                     # 3 song B title
    text_slide(prs, b, [('Holy, holy, holy', 'Lord God Almighty'),
                        ('거룩 거룩 거룩', '샘플 가사')], 0, [32, 32])           # 4
    text_slide(prs, c, [('Announcements', '')], 0, [48])                        # 5
    out = os.path.join(tmp, '261129_sample.pptx')
    prs.save(out)
    return out


def main():
    tmp = tempfile.mkdtemp(prefix='worship-e2e-')
    src = make_sample(tmp)
    assert deck.verify(src, quiet=True) == []

    # swap song B (slides 3-4) for a two-slide bilingual song in its slot,
    # insert a 4:3 image before the announcements, rename the welcome
    Image.new('RGB', (400, 300), (200, 200, 200)).save(os.path.join(tmp, 'sermon.png'))
    plan = {
        'src': '261129_sample.pptx', 'out': '261206_sample.pptx',
        'replace': {'Welcome': 'Welcome, friends'},
        'sections': [
            {'slides': [3, 4], 'title': 3, 'title_text': 'Be Thou My Vision', 'body': 4,
             'pages': [[['Be Thou my vision', 'O Lord of my heart'], ['샘플 한국어 1', '샘플 한국어 2']],
                       [['Naught be all else to me', 'Save that Thou art'], ['샘플 한국어 3', '샘플 한국어 4']]],
             'credit': {'text': '"Be Thou My Vision" | Public Domain'}},
            {'at': 5, 'images': ['sermon.png']},
        ]}
    pj = os.path.join(tmp, 'plan.json')
    json.dump(plan, open(pj, 'w', encoding='utf-8'), ensure_ascii=False)
    out = deck.build(pj)

    p = Presentation(out)
    texts = [' | '.join(sh.text_frame.text for sh in deck.text_shapes(s)) for s in p.slides]
    assert len(texts) == 8, texts
    assert texts[0] == 'Welcome, friends', texts[0]
    assert texts[3] == 'Be Thou My Vision', texts[3]
    assert 'Naught be all else to me' in texts[5] and 'Public Domain' in texts[5]
    pic = [sh for sh in p.slides[6].shapes if sh.shape_type == 13][0]
    assert pic.width < p.slide_width and pic.height == p.slide_height    # 4:3 fitted, not stretched
    assert texts[-1] == 'Announcements'
    assert not any('Holy' in t for t in texts)
    assert deck.overflow(out, quiet=True) == []

    deck.build(pj)                                   # rebuild prints '(no text change)'
    plan['sections'].append({'slides': [4, 4]})       # overlaps the first section
    json.dump(plan, open(pj, 'w', encoding='utf-8'), ensure_ascii=False)
    try:
        deck.build(pj)
        raise AssertionError('overlap not caught')
    except SystemExit as e:
        assert 'overlap' in str(e)
    # a skeleton plan of last week rebuilds last week exactly
    nxt = os.path.join(tmp, '261213_sample.pptx')
    deck.build(deck.skeleton(src, nxt))
    assert deck._texts(nxt) == deck._texts(src)
    assert os.path.exists(deck.preview(out))
    regressions(tmp)
    score_check(tmp)
    print('e2e OK', out)


def regressions(tmp):
    """One deck, five things build once got wrong."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(9144000), Emu(5143500)

    def slide(*boxes):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.background.fill.solid()                      # Format Background, not a picture shape
        s.background.fill.fore_color.rgb = RGBColor(0x10, 0x20, 0x60)
        for i, t in enumerate(boxes):
            r = s.shapes.add_textbox(0, i * Emu(1500000), prs.slide_width,
                                     Emu(900000)).text_frame.paragraphs[0].add_run()
            r.text, r.font.size = t, Pt(32)
        return s

    s = slide('Prayer: Kim', 'Sermon: Lee')                                      # 0
    s.shapes.add_group_shape().shapes.add_textbox(
        0, Emu(4000000), Emu(4000000), Emu(400000)).text_frame.text = 'Host: Kim'
    s.shapes.add_table(1, 1, Emu(5000000), Emu(4000000), Emu(4000000),
                       Emu(400000)).table.cell(0, 0).text = 'Reader: Lee'
    slide('Old Song')                                                            # 1
    slide('old line', 'old second-language line')                                # 2
    prs.save(os.path.join(tmp, '261129_reg.pptx'))
    plan = {'src': '261129_reg.pptx', 'out': '261206_reg.pptx',
            'replace': {'Kim': 'Lee', 'Lee': 'Park'},                # names rotate between roles
            'sections': [{'slides': [1, 2], 'title': 1, 'title_text': 'New Song', 'body': 2,
                          'pages': [['new line']]}]}                 # one box into a two-box template
    pj = os.path.join(tmp, 'reg.plan.json')
    json.dump(plan, open(pj, 'w', encoding='utf-8'))
    log = io.StringIO()
    with contextlib.redirect_stdout(log):
        out = deck.build(pj)
    p = Presentation(out)
    # 1 no chained replace, 2 text in groups and tables is replaced too
    assert deck._texts(out)[0] == '0 Prayer: Lee | Sermon: Park | Host: Lee | Reader: Park', deck._texts(out)
    # 3 the box the page did not fill is reported
    assert "template text left as is: 'old second-language line'" in log.getvalue(), log.getvalue()
    # 4 the slide background survives duplication
    assert all(s._element.cSld.bg is not None for s in p.slides)
    # 5 replaced slides are not left in the file
    parts = [n for n in zipfile.ZipFile(out).namelist() if n.startswith('ppt/slides/slide')]
    assert len(parts) == len(p.slides) == 3, parts
    # 6 a replaced slide that a custom show or a hyperlink still points at stays,
    #   uniquely named: build raises on a dangling reference or a duplicate part
    prs = Presentation(os.path.join(tmp, '261129_reg.pptx'))
    btn = prs.slides[0].shapes.add_textbox(0, Emu(3000000), Emu(900000), Emu(400000))
    btn.text_frame.text = 'go'
    btn.click_action.target_slide = prs.slides[2]
    prs.part._element.append(parse_xml(
        '<p:custShowLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:r="%s"><p:custShow name="x" id="0"><p:sldLst><p:sld r:id="%s"/></p:sldLst>'
        '</p:custShow></p:custShowLst>' % (deck.R_NS, prs.slides._sldIdLst[1].rId)))
    prs.save(os.path.join(tmp, '261129_ref.pptx'))
    plan.update(src='261129_ref.pptx', out='261206_ref.pptx')
    json.dump(plan, open(pj, 'w', encoding='utf-8'))
    with contextlib.redirect_stdout(io.StringIO()):
        assert len(Presentation(deck.build(pj)).slides) == 3
    autofit(tmp)


def autofit(tmp):
    """Boxes that resize to fit their text: a title box is told from the lyric
    box under it, an untouched plan changes no slide, and a changed box grows
    from its anchored edge the way PowerPoint grows it."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(9144000), Emu(5143500)

    def slide(top, lines, anchor=None):
        tf = prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_textbox(
            0, top, prs.slide_width, Emu(900000)).text_frame
        tf.word_wrap, tf.auto_size, tf.vertical_anchor = True, MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT, anchor
        for i, t in enumerate(lines):
            r = (tf.paragraphs[0] if i == 0 else tf.add_paragraph()).add_run()
            r.text, r.font.size = t, Pt(32)

    slide(Emu(2000000), ['Song'])                                   # 0 title
    slide(0, ['line one', 'line two'])                              # 1
    slide(0, ['line three', 'line four'])                           # 2
    slide(Emu(1500000), ['Notice', 'body'], MSO_ANCHOR.MIDDLE)      # 3
    src, out = os.path.join(tmp, '261129_auto.pptx'), os.path.join(tmp, '261206_auto.pptx')
    prs.save(src)
    xml = lambda f: [s._element.xml for s in Presentation(f).slides]
    box = lambda f, i: Presentation(f).slides[i].shapes[0]
    with contextlib.redirect_stdout(io.StringIO()):
        pj = deck.skeleton(src, out)
        plan = json.load(open(pj, encoding='utf-8'))
        assert [(s['slides'], s.get('title')) for s in plan['sections']] == [([0, 2], 0), ([3, 3], None)], plan
        deck.build(pj)
        assert xml(out) == xml(src)
        plan['sections'][0]['pages'][0] = [['one line only']]
        plan['sections'][1]['pages'][0] = [['Notice', 'body', 'more', 'and more']]
        json.dump(plan, open(pj, 'w', encoding='utf-8'))
        deck.build(pj)
    a, b = box(src, 1), box(out, 1)
    assert b.top == a.top and b.height < a.height, (b.top, b.height)             # top anchor: top stays
    a, b = box(src, 3), box(out, 3)
    assert b.height > a.height and abs(b.top + b.height // 2 - a.top - a.height // 2) <= 1, (b.top, b.height)
    assert xml(out)[2] == xml(src)[2]                                            # untouched page


def score_check(tmp):
    import score

    def sheet(name):
        im = Image.new('RGB', (400, 550), 'white')
        im.paste((0, 0, 0), (40, 45, 360, 490))
        im.save(os.path.join(tmp, name))
        return name

    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(9144000), Emu(5143500)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_textbox(0, 0, prs.slide_width, Emu(400000)).text_frame.text = '2026.11.29'
    s.shapes.add_picture(os.path.join(tmp, sheet('old.png')), 0, Emu(950000), height=Emu(3000000))
    prs.save(os.path.join(tmp, '261129_score.pptx'))
    plan = {'src': '261129_score.pptx', 'out': '261206_score.pptx',
            'date': ['2026.11.29', '2026.12.06'],
            'slides': [{'from': 0, 'songs': [sheet('a.png'), [sheet('b.png'), sheet('c.png')]]},
                       {'from': 0}]}
    pj = os.path.join(tmp, 'score.plan.json')
    json.dump(plan, open(pj, 'w', encoding='utf-8'))
    with contextlib.redirect_stdout(io.StringIO()):
        p = Presentation(score.build(pj))
    pics = [[sh for sh in s.shapes if sh.shape_type == 13] for s in p.slides]
    assert [len(x) for x in pics] == [3, 1], pics          # two cells, one with two pages; kept slide
    assert all(sh.left >= 0 and sh.top >= score.TOP and sh.left + sh.width <= p.slide_width
               and sh.top + sh.height <= p.slide_height for sh in pics[0])
    assert all(s.shapes[0].text_frame.text == '2026.12.06' for s in p.slides)

    # extract reads pictures left to right, not in shape (z) order: a deck the
    # user edited by hand can list them middle, right, left
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(9144000), Emu(5143500)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_table(1, 3, 0, Emu(950000), prs.slide_width, Emu(4000000))
    cw = prs.slide_width // 3
    for col, shade in ((1, 100), (2, 200), (0, 0)):
        f = os.path.join(tmp, 'x%d.png' % col)
        Image.new('RGB', (40, 60), (shade, shade, shade)).save(f)
        s.shapes.add_picture(f, col * cw, Emu(950000), width=cw)
    hand = os.path.join(tmp, '261129_hand.pptx')
    prs.save(hand)
    with contextlib.redirect_stdout(io.StringIO()):
        got = score.extract(hand, os.path.join(tmp, 'extracted'))
    assert [os.path.basename(f) for f in got[0]] == ['s0_1.png', 's0_2.png', 's0_3.png'], got
    assert [Image.open(f).getpixel((0, 0))[0] for f in got[0]] == [0, 100, 200], got


if __name__ == '__main__':
    main()
