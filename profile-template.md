# worship-profile: <church / team name>

Save as `worship-profile.md` in the folder holding the weekly decks. Keep it
to facts the plan file needs; delete what doesn't apply. Slide numbers are
0-based, as `deck.py map` prints them, and drift week to week: re-read
them with `map` rather than trusting this file.

## Files

- Decks: `<folder>`, named `<YYMMDD>_<kind>.pptx` (date = `<Sunday>`)
- Plan files and inputs: beside the deck (`<YYMMDD>_<kind>.plan.json`)
- After a build: `<nothing / prune / upload: how>`
- Measuring fonts, if `deck.py doctor` doesn't find them: `<.ttf paths>`

## Language and licensing

- On screen: `<Korean / English / Korean + English>`
- Lyric licence: `<CCLI License # ... / none>`; lyrics come from `<SongSelect export / pasted / web>`
- Credit line: `<none / "title" author | © | CCLI Song # | CCLI License #, on last lyric slide, 10pt, FFFFFF>`
- Bible: `<translation>`, credit `<none / wording, where>`

## <deck kind, e.g. main service>

- Order: `<표지 · 찬양 1-3 (title + N lyric) · 기도 · 본문 · 성경봉독 · 설교 · 공지 · 마침>`
- Ask every week: `<names and their format, 콘티, 공지, 본문, 설교 PPT>`
- Lyric slides: `<rows per slide>` rows, `<font, size>`; one or two language boxes
- 공지: `<one item per slide>`
- 성경봉독: `<one verse per slide>`; the reference also appears on `<...>`
- Sermon: `<image deck, after slide ...>`
- Text to sweep: `<names, titles, references, dates>`

## <band score deck>

- Grid: `<slide 1: thirds, slide 2: halves / design table name>`
- Inset `<30000>`, `<contain / fill>`; songs from `<the lyric deck / the user>`
