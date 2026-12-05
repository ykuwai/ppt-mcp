# Structural pages

The cover, the agenda, section dividers, the closing page and the company
pages. They use the same colours and fonts as the content pages; the cover,
dividers and photo pages may leave out the title rule.

Coordinates are `left, top, width, height` in points on 960 × 540. A
"white" panel or tag means the deck's card colour: white on the grey tone,
#F2F2F2 on the white tone (skill, "Start from the deck you are in"). In an
existing deck, its own cover, agenda and divider pages win; copy one
(`ppt_duplicate_slide`) rather than building these.

## Cover

Use the `title` layout and move its placeholders. The cover carries five
things at most: the title, who it is for, who it is from, the date, and
"Confidential" if the user asks for it.

| Element | Box | Style |
|---|---|---|
| Recipient | 36, 32, 600, 28 | text box, margins 0, 16 bold `dark1` (「株式会社〇〇 御中」) |
| Title | title placeholder at 36, 196, 560, 104 | 36 bold `dark1`, left, `vertical_anchor` "bottom", margins 0, two lines at most, broken by hand |
| Subtitle | subtitle placeholder at 36, 312, 560, 32 | 18 `dark2`, left |
| Sender and date | 36, 476, 560, 28 | text box, margins 0, 14 `dark2` (「株式会社△△ ｜ 2026年12月」) |
| Picture or colour | 624, 0, 336, 540 | a photo cropped to the box (`ppt_crop_picture` `crop_fit` "shape"), or a rectangle in `accent1`; it runs off the top, right and bottom edges |

- The title says what the document is: 「物流拠点集約のご提案」, 「2026年度
  営業体制の見直し」. Not a slogan.
- The page in the deck's tone (#F7F7F7 or white). No rule, no slide number.
- With no photo and no brand colour block, leave the right side empty rather
  than filling it with shapes.

## Agenda

For a deck of more than ten pages. Up to six items.

| Element | Box (row i from 0, pitch 64) | Style |
|---|---|---|
| Number | 180, 136 + i·64, 44, 44 | rectangle, `accent1`, no line; 20 bold white, centred (「1」) |
| Item | 244, 136 + i·64, 536, 44 | text box, margins 0, 20 bold `dark1`, middle |
| Hairline | 180 → 780 at 136 + i·64 + 54 | `ppt_add_line`, 0.75 pt #D9D9D9 |

- The title is 「目次」 or 「本日の内容」; there is no lead sentence.
- The block is 600 wide and centred.
- Items are the section names as noun phrases, the same words as the section
  dividers use.

## Section divider

Two ways; use one for the whole deck.

**The agenda again.** Duplicate the agenda (`ppt_duplicate_slide`) and grey
out every item but the current one: their numbers #D9D9D9, their text
#8C8C8C. The current item keeps the accent and `dark1`. The title stays
「目次」.

**A coloured page.** Use the `section_header` layout. Page `accent1`
(`ppt_set_slide_background`). The section number in white, 64 bold, at
96, 176, 200, 80; the section name in the title placeholder at 96, 264, 768,
56, 32 bold white; one line on what the section shows at 96, 332, 768, 32,
18 white. No rule.

## Closing page

The page asks for what the audience should do. Never only
「ご清聴ありがとうございました」.

| Element | Box | Style |
|---|---|---|
| Title | the frame's title | 「今後の進め方」 or 「ご検討のお願い」 |
| Lead | the frame's lead | the ask in a sentence with a date: 「12月20日までに、B案で進めるかご判断をお願いします。」 |
| Header of the rows | 168, height 20, at 14 bold `dark2` | 「内容」「担当」「期限」 at x 36, 580 and 764 |
| Rows | up to four, pitch 56, from 196, height 40, `vertical_anchor` "middle" | per row: what (36, w 520, 18 bold `dark1`), who (580, w 160, 16 `dark1`), by when (764, w 160, 16 `dark1`); hairline 0.75 pt #D9D9D9 at the row's top + 48, 36 → 924 |

Contact details, if the user wants them, go in a panel in the card colour at
36, 436, 888, 56 with 16 `dark1` text.

## Company profile

| Element | Box (row i from 0, pitch 48, up to seven) | Style |
|---|---|---|
| Label | 156, 120 + i·48, 160, 40 | text box, margins 0, 16 bold `dark1`, middle |
| Value | 336, 120 + i·48, 468, 40 | text box, margins 0, 16 `dark1`, middle |
| Hairline | 156 → 804 at the row's bottom + 4 | 0.75 pt #D9D9D9 |

- No lead sentence; the block of 648 is centred.
- Labels are nouns (「会社名」「設立」「所在地」「事業内容」); values are facts.
- No colon between label and value: the column does the separating.

## Schedule

For a plan over weeks or months.

| Element | Box | Style |
|---|---|---|
| Task column | 36, top, 216 wide | text boxes, margins 0, 16 bold `dark1` |
| Period header | from x 268 to 924, split into equal columns, at 168, height 32 | rectangles, #8C8C8C, no line; 16 bold white, centred (「1月」) |
| Row | pitch 48 from 216, at most six | hairline 0.75 pt #D9D9D9 under each, 36 → 924 |
| Bar | from its start column to its end column, height 20, centred in the row | rectangle, no line; `accent1` for the work this deck is about, #D9D9D9 for the rest |
| Milestone | a "diamond" 16 × 16 on the row, `accent2` | one or two at most, with a 14 pt label under it |

The lead sentence says when it ends and what decides the date.

## Photo page

For a chapter's opening statement or a mission.

- `ppt_add_picture`, then `ppt_crop_picture` to 0, 0, 960, 540 with
  `crop_fit` "shape", `zorder` "back".
- A black rectangle over the whole page with `fill_transparency` 0.5, no line,
  `zorder` "behind_text".
- The statement: text box 72, 168, 816, 120, 32 bold white, left, two lines.
- A supporting paragraph: 72, 300, 816, 120, 18 white, left, line spacing 1.5.
- Text never sits on the photo without the dark layer.

## Member introduction

- Photos are rectangles with square corners, the same size and crop for
  everyone (`ppt_crop_picture` `crop_fit` "shape"). Never circles.
- One person: photo 36, 168, 300, 332; name 24 bold at 368, 176; role 16
  `dark2` under it; career as two or three short paragraphs at 16.
- Two to four people: one column each from the grid; photo at the top of the
  column (height equal to its width × 0.75), name 20 bold, role 14 `dark2`,
  two lines of career at 14.
