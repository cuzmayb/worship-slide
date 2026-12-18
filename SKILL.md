---
name: "worship-slide"
description: "Builds and fixes a church's weekly worship .pptx decks by editing last week's deck: song lyric slides from a chord chart / set list (one language or two, e.g. Korean + English), announcements, scripture reading, an inserted sermon deck, weekly names, credit/licence lines, and a band sheet-music grid deck. Each church's layout lives in a worship-profile.md next to its decks; the skill builds one from a sample deck the first time. Use for 'make this week's worship slides', 'swap the songs in the service deck', 'add the announcements slides', 'scripture reading slides', 'put the lead sheets in the band deck', '이번 주 예배 슬라이드 만들어줘', '공지사항 슬라이드 추가해줘', '성경봉독 슬라이드 만들어줘', '09일자로 ppt 새로 만들어줘', '이번주 찬양은 이 4곡이야', '찬양 악보 PPT 만들어줘', a pasted announcements block or song list plus a .pptx, or later fixes to these decks (font colour, line breaks, fit to cells, trim margins / 폰트 검정, 줄바꿈, 칸 맞춰줘, 여백 잘라줘)."
---

Edits a church's weekly worship decks (.pptx). Each week is one **plan
file** (JSON) next to the deck; `deck.py build` turns last week's deck plus
the plan into this week's deck, verifies it, and checks line fit. You write
the plan; you don't write slide code. The church's layout lives in its
**profile**. Band score decks are different: see `score.md`.

`SKILL_DIR` below is the folder holding this file. Slide numbers are
0-based, as `deck.py map` prints them.

| term | meaning |
|---|---|
| 콘티 | the team's chord chart / set list, in sung order |
| 간지 | section divider slide |
| 공지사항 / 성경봉독 / 설교 | announcements / scripture reading / sermon |
| 대표기도, 설교자 | prayer leader, preacher (names change weekly) |
| 헌금송 / 악보 | offering song / sheet music |

**Running it as an agent.** Finish in one turn: plan, `build`, `preview`,
then the `text` read-back against the 콘티. Don't end a turn by announcing
the next step; do it. If something blocks you, say exactly what (a missing
input, a failing command and its output) and stop there. Use only `deck.py`
and `score.py`: no general pptx skill, no python-pptx code of your own.

## 1. Profile and environment

Find `worship-profile.md` in the deck's folder or its parents (no deck
named: search the user's home for it). It overrides every default here.
First run on a machine: `python SKILL_DIR/deck.py doctor` (packages, tools,
fonts used for line measuring; font paths from the profile go in the
`WORSHIP_LATIN_FONT` / `WORSHIP_CJK_FONT` environment variables).

No profile yet: ask for a recent deck of each kind, run `deck.py map` and
`deck.py text` on it, fill `profile-template.md` from the dumps, ask in one
round only what the dumps can't show, save it next to the decks, show it.

## 2. Inputs

Ask everything the profile lists as weekly input in **one** question round,
then work without interrupting. Weekly names must always be asked; carrying
last week's over silently is the classic failure. Inputs often sit in
`~/Downloads`: copy them next to the plan file, so a later rebuild still
finds them.
Work that doesn't depend on a pending answer goes ahead meanwhile.

## 3. The plan file

Start from last week:

```bash
python SKILL_DIR/deck.py plan "<last week>.pptx" "<this week>.pptx"
```

It writes `<this week>.plan.json` beside the deck: every text section of
last week's deck (a run of slides sharing one background and box layout),
its template slides, and last week's text as the pages. Building it
unchanged reproduces last week exactly. Then edit only what changes this
week: swap a song's pages and title, the 공지 items, the verses; add
`replace` entries for names and references; delete sections you don't
touch if you like (a page whose text is unchanged stays last week's slide
either way). Image-only
slides (찬양팀 lyric images, dividers) are not in the skeleton: add an
`images_from` section for them when they change. Check the ranges against
`deck.py map` if anything looks off. The shape of a plan:

```json
{
  "src": "261129_service.pptx",
  "out": "261206_service.pptx",
  "replace": {"김OO 집사": "이OO 집사", "요한복음 2:13-17": "요한복음 3:1-8"},
  "sections": [
    {"slides": [31, 43], "title": 31, "title_text": ["나 같은 죄인 살리신", "Amazing Grace"], "body": 32,
     "pages": [["Amazing grace! How sweet the sound", "That saved a wretch like me"], ["..."]]},
    {"slides": [46, 50], "body": 46, "pages": [[["요한복음 3:1"], ["1 바리새인 중에 ..."]]]},
    {"slides": [52, 60], "images_from": "sermon.pptx"},
    {"slides": [74, 78], "body": 74, "pages": [["1. 수요 예배", "저녁 7시 30분에 ..."]]},
    {"at": 79, "images": ["안내.png"]},
    {"slides": [61, 61]}
  ]
}
```

- A section replaces its range in place: a copy of `title` (if given), then
  one copy of `body` per page. Everything outside sections stays put.
- A page is one box (`["line", "line"]`) or several (`[[...], [...]]`),
  filled into the template's text boxes top to bottom; line *i* takes the
  template's paragraph *i* formatting (so header 32pt + body 24pt survive).
  Bilingual lyric slide: `[["한글1", "한글2"], ["en1", "en2"]]`.
- **A new song takes the slot (and so the background) of the song it
  replaces**: use that slot's own slides as `title`/`body`. More songs than
  last week: add `{"at": <slide>, "title": t, "title_text": ..., "body": b,
  "pages": [...]}` sections, reusing other slots' slides as templates so
  neighbouring songs don't share a background. The skeleton then helps
  little: write the song sections fresh.
- A title line the template's title box doesn't have (an English line under
  a Korean-only title) copies the last line's format, size included. Pick
  as `title` a slide whose box already has both lines, or a wider box when
  the line is long; shorten the English title before shrinking it.
- `images_from` pulls each slide's picture out of another deck (찬양팀 or
  sermon PPT made of full-slide images). Same aspect ratio → full bleed;
  otherwise fitted and centred, never stretched. A sermon deck of native
  shapes must be rendered to images first (LibreOffice); say so if it isn't
  installed. `{"slides": [a, b]}` alone drops slides; `"at"` inserts.
- `"credit": {"text": "...", "on": "last"|"title"}` adds a small credit
  line (licence, Bible translation) when the profile asks for one.
- `replace`: a box whose whole text equals the key is rewritten, else the
  key is replaced inside runs (group members and table cells included). All
  keys apply in one pass, so two people swapping roles is two plain entries.
  Sweep every name, title, reference and date the profile lists; a
  reference appears in several places.
- `"check": [...]`: last week's weekly text (names, the verse reference).
  `build` warns for each one still in the deck: either the user hasn't
  sent it yet (say so) or a `replace` is missing.

```bash
python SKILL_DIR/deck.py build "<YYMMDD_kind>.plan.json"
```

It never touches `src`, saves once, runs `verify` (fails loudly), and lists
boxes rendering over 2 lines among the slides the plan rebuilt: on a lyric
slide that is a bug (announcement and verse boxes are expected there).
`! section ...: template text left as is` means a page filled fewer boxes
than its template slide has, so that text (usually last week's
second-language lines) is still on the new slides: give every box, or use
another template. Rebuilding over an existing output prints the text diff
first: anything in it you didn't intend is a hand fix the plan doesn't
carry; put it in the plan.

Only pages whose text changed are rebuilt from the template slide; the rest
stay last week's slides as they are (a section with a `credit`, or with a
template outside its own range, is rebuilt whole). A rebuilt slide keeps its
shapes and background, not its transition, animations or speaker notes. A
box set to resize to its text is resized from its anchored edge, as
PowerPoint does. `! font '<name>' is not installed here` means that
typeface's lines were measured with a substitute, so line counts and
resized boxes on the rebuilt slides using it can be off: look at them in
`preview` or PowerPoint, and say so in the report.

**All later fixes go into the plan and a rebuild**, never into the .pptx.
`~$<deck>.pptx` beside the deck means it is open in PowerPoint: say so,
saving there overwrites the build.

## 4. Lyrics

Order of sources, stop at the first that works: a past deck with the song
(`deck.py find <decks folder> "<title>"`; copy its lines verbatim), text the user pasted or exported from a licensed
service (e.g. CCLI SongSelect; never ask for their login), then the web via
this session's search/fetch tools and `sources.md`. Never write lyrics from
memory. If the profile records no lyric licence, mention once that
projecting copyrighted lyrics generally needs one.

- **The 콘티 decides the order and wording.** Repeat brackets, `1./2.`
  endings, `D.S. al Coda`, handwritten section letters (`A1 A2 B C`) are the
  sung order; a lyrics site's paragraphs are not. PDF of scans:
  `pdftoppm -png -r 150`, crop and enlarge 2x before reading; a pptx of
  photos: pull the pictures. A blank 2절 row means it repeats 1절.
- Sheet music as the only 콘티 (scores the user put in the band deck):
  `score.py extract`, read each picture in order as the 콘티 (`score.md`).
- No repeat marks: one pass, say so, offer repeats. No 콘티 page: use the
  published structure and flag it. Never invent repetitions.
- Second language: find an existing version first (an English original
  re-lined to the Korean split counts); else translate for singing, one line
  per line, and flag every translated line in the report.
- Line length follows the deck (the profile's rows per slide and phrase
  length), not the source. Split long lines with
  `deck.balance_break(line, pt)` (clause-aware); one long source line
  usually becomes its own slide. A short leftover may stand alone. Over-long
  after that: own slide first; shrinking the font is last and uniform across
  the song, and asked first.
- Web text: cross-check two sources; where they disagree the 콘티 or the
  prior deck wins, else show both readings. Ambiguous title: show the
  candidates and stop.

## 5. Other sections

- **공지사항**: one item per page, the user's numbering, order, wording,
  spacing and emoji exactly. Drop an item they didn't send and say so.
  Auto-fit boxes are resized by `build`.
- **성경봉독**: the deck's translation (check it); one verse per page; text
  from an official source (`sources.md`), footnote markers removed.
- **설교 / 안내 decks**: `images_from`, placed where the profile says. Built
  without the sermon? Say what now follows what.

## 6. Before reporting

`deck.py preview "<out>" <first> <last>` writes a contact sheet of those
slides (pictures plus text, roughly as projected): open it and look at the
new songs. Then `deck.py text "<out>"` and read every lyric row from the slides themselves,
syllable by syllable, against the 콘티 or source: particles (은/는, 이/가),
endings (원해 / 원하네), spacing that changes meaning (내 가는 / 내가 아는),
doubled or dropped syllables at a split. Fix in the plan, rebuild.

Right before reporting, check again for `~$<deck>.pptx` beside each output
(not just before the build): if it is there, the deck is open in PowerPoint;
say so.

Report content, not formatting: song order and anything corrected against
the 콘티, rows you were unsure of, each 공지 item, verse text, where the
sermon went, what was dropped from last week, translated lines, and the
profile's after-build steps (prune, upload) with their result.

## Small fixes

- "폰트 검정색으로": `tx1` with `lumMod`/`lumOff` is grey, not black;
  `deck.blacken_text(slide)`.
- "폰트 통일해줘": an autoshape's `<p:style><a:fontRef>` can beat the run
  font; `deck.set_font_all(shape, '<font>')`.
- "줄바꿈 다르게": re-split in the plan, rebuild.

Put these in a `fixes.py` beside the plan with `def fix(prs):` (slide
numbers of the output) and add `"post": "fixes.py"` to the plan. `build`
runs it before its one save, so the fix survives every rebuild. Never
re-open and save the output in a separate script: that is what corrupts it.
