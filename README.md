# worship-slide

An agent skill (Claude Code, Codex, claude.ai) that builds a church's weekly
worship slides in PowerPoint (.pptx) by editing last week's deck:

- song lyric slides, in one language or two (e.g. Korean on top, English
  underneath), with the singing order taken from the team's chord chart
- announcements, scripture reading, an inserted sermon deck, weekly names
- licence credit lines (CCLI or similar)
- a sheet-music grid deck for the band

Every church lays its slides out differently, so the skill reads a
`worship-profile.md` kept next to your decks. The first time, it builds that
profile from one of your existing decks and a few questions.

## Install

Copy this folder into your agent's skills folder.

Claude Code reads `~/.claude/skills/`:

```bash
git clone https://github.com/cuzmayb/worship-slide ~/.claude/skills/worship-slide
pip install python-pptx pillow numpy lxml
python ~/.claude/skills/worship-slide/deck.py doctor
```

Codex reads `~/.agents/skills/`:

```bash
git clone https://github.com/cuzmayb/worship-slide ~/.agents/skills/worship-slide
pip install python-pptx pillow numpy lxml
python ~/.agents/skills/worship-slide/deck.py doctor
```

Ask the agent to finish a deck in one go (plan, build, preview, read-back),
not to stop after announcing the next step; `SKILL.md` says the same.

`doctor` lists anything missing. Optional: `send2trash` (pruning old decks
to the OS trash), poppler's `pdftoppm` (reading PDF chord charts),
LibreOffice (only for sermon decks made of native shapes rather than
images).

Then ask: "make this week's worship slides from last week's deck".

## Files

| file | what |
|---|---|
| `SKILL.md` | the method: profile, weekly plan file, lyrics, proofreading |
| `score.md` | band sheet-music grid deck |
| `sources.md` | where to find lyrics, scores, Bible text per language |
| `profile-template.md` | a church profile to fill in |
| `deck.py` | `build` (plan file to deck), inspection, verification, line fitting |
| `score.py` | `build` (plan file to score deck), `extract` (pictures of a score deck, left to right) |
| `examples/e2e.py` | end-to-end test on generated sample decks |

Each week is one plan file next to the deck, e.g.
`261206_service.plan.json`: which slide ranges of last week's deck get which
new text or images. `python deck.py build <plan>` builds and verifies the
deck; fixes go into the plan and a rebuild. `deck.py preview` draws the new slides into one
image to look at; `deck.py find` finds a song in past decks. The score deck
has its own small plan (`score.py build`).

A plan's optional `post` entry names a Python file that `build` runs. Build
only plans you wrote or have read.

## Lyrics and copyright

Projecting copyrighted song lyrics in a service usually needs a licence
(CCLI in many countries, or a local equivalent). The skill prefers lyrics
from your past decks, from text you paste, or from your licensed service's
export, and adds the credit line your profile specifies. It only searches
the web when none of those exist, and says so. You are responsible for
holding the licences your use needs. The same applies to modern Bible
translations (follow their permission notice) and to sheet music: most
scores are under copyright, including scans found on blogs. Whether you may
copy one for your band is for you to check.

## Supported

- PowerPoint .pptx (Google Slides and Keynote can import/export it).
- Text measuring for line fitting: Latin scripts and Korean, Japanese,
  Chinese. Scripts without spaces between words (e.g. Thai) and
  right-to-left scripts (Arabic, Hebrew) are not measured correctly; check
  those decks by eye. Korean, Japanese and Chinese text needs a CJK font
  installed (`doctor` reports it; on Linux e.g. Noto Sans CJK). Lines are
  measured with the deck's own typefaces when they are installed; `build`
  names the ones that are not.
- Text in boxes, groups and tables. Text inside SmartArt and charts is not
  seen. Slides whose text does not change are kept as they are. A rebuilt
  slide keeps its shapes and background, not its transition, animations or
  speaker notes.
- macOS, Windows, Linux. Fonts are looked up in the OS font folders; set
  `WORSHIP_LATIN_FONT` / `WORSHIP_CJK_FONT` to override.

## Check

```bash
python deck.py selfcheck      # unit checks
python examples/e2e.py        # builds sample decks and runs plans through build
```

## Why the helpers exist

Duplicating slides with python-pptx can produce a deck that looks right and
still makes PowerPoint ask to repair it. `deck.py`'s docstring describes the
three ways this happens and how the helpers avoid them.
