# Sheet-music (악보) grid deck

Swaps this week's lead sheets into the band's score deck: slides that are a
fixed header plus a grid of pictures. The grid (how many cells, which song
goes where, insets) comes from the profile.

```python
import sys; sys.path.insert(0, SKILL_DIR)
import score
```

`score.py`'s docstring explains the crop threshold and why a removed picture
leaves its media part behind (that is fine, leave it).

## Step 1: deck shape and song list

```bash
python SKILL_DIR/score.py dump "<deck>.pptx"
```

Read the header, the date textbox, and any empty table: a table on the slide
is the church's own design grid, and its cells are the cells.

Song list: if the profile says a lyric deck for the same service exists,
read the songs from it instead of asking (`deck.py text`, title slides in
order). A song unchanged from last week keeps its existing picture blob.

The user may instead have put this week's scores into last week's score
deck by hand. Then that deck is the song list, for the score deck and for
the lyric deck too:

```bash
python SKILL_DIR/score.py extract "<hand-edited deck>.pptx" in/
```

It saves each slide's pictures as `in/s<slide>_<n>.<ext>`, left to right,
and prints their positions. Read the order from the file names, never from
shape order (z-order: a hand-edited slide can list middle, right, left).
Open each picture: it is also the 콘티 for the lyric deck (song order,
repeats, endings; see SKILL.md §4). Then put the pictures back through
`songs` in the plan, so each is cropped and centred in its cell. A plan of
only `{"from": n}` slides changes the date and keeps the hand-placed
pictures at their uneven sizes and heights. A picture `extract` reports as
cropped is saved whole: crop it the same way before `songs`, or check that
`ink_crop` gives the same result.

## Step 2: find each score

Stop at the first clean hit:

1. A past deck has the song: pull its picture blob from that deck.
2. The user supplied the score, or exported it from their licensed service
   (e.g. SongSelect lead sheets).
3. The sources for the song's language in `sources.md`, with the session's
   search/fetch tools. A church may keep its own search helper; its profile
   says so if it does.

**Open every image and read it before using it.** Many hits are blurred
previews, thumbnails, a different song with the same title, or a different
arrangement from the one the lyric deck uses. Prefer a single-line lead
sheet; a keyboard score is a usable fallback; drum/bass parts are not. When
only a paid or watermarked sheet exists, say so: buying it is the user's
call.

## Step 3: the plan

One plan file beside the deck, `<YYMMDD_kind>.plan.json`, inputs copied
next to it:

```json
{"src": "261206_band.pptx", "out": "261220_band.pptx",
 "date": ["2026.12.06", "2026.12.20"],
 "slides": [{"from": 0, "songs": ["in/a.png", "in/b.jpg", "in/c.jpg"]},
            {"from": 1, "songs": ["in/d.png", "in/e.png"]},
            {"from": 1}]}
```

Each output slide copies src slide `from`. With `songs` its pictures are
replaced, one cell per song: the slide's table columns when the counts
match, else equal columns. A song given as a list stacks its pages in one
cell; never split a song across cells, the band reads a column at a time.
Without `songs` the slide is kept as is (입례송 reused). More songs than
cells: add a slide. Optional top-level keys, in EMU, from the profile:
`"top"` (where the equal columns start, below the header; default 950000)
and `"inset"` (margin inside each cell; default 30000).

```bash
python SKILL_DIR/score.py build "<plan>.json"
```

It `ink_crop`s every score, centres it in its cell with aspect kept
(`contain`), sets the date, saves once, verifies and writes previews.
"여백 없이 꽉 채워": add `"fill": true` to that slide (stretched to the
cell); report `score.squash(paths, w, h)` and offer `contain` back above
about 25%.

## Step 4: verify

`build` prints the preview paths (`q0.png`, `q1.png`, ...): the real images
at their real positions and the cells drawn in red; it works without LibreOffice. **Open
them.** Every score right-side-up, inside the slide, not overlapping, in the
cell the service order puts it in.

**Report:** each song, its cell, and its source (link) or the prior deck it
came from, plus any squash percentage and any song where only a
non-lead-sheet arrangement was available.
