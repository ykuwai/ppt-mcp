# Content patterns

Every pattern sits in the page frame of the skill: title at 36, 12, 760, 52,
full-width rule at y 68, lead sentence at 36, 84, 888, 64, object area from
y 168 to 500 and x 36 to 924. Coordinates are `left, top, width, height` in
points. Without a lead sentence, move every shape up by 72. In an existing
deck, move the pattern into the area its pages use instead.

"White" for a card, tile, panel, row, tag, callout or pointer means the
deck's card colour: white on the grey tone, #F2F2F2 (`light2`) on the white
tone. White text stays white.

Text that is written into a shape (`ppt_add_shape` `text`) is placed with
`ppt_set_textframe`: `vertical_anchor` "top", "middle" or "bottom", and the
margins named in the pattern. A text box that must line up with a card edge
gets `margin_left` and `margin_right` 0.

Labels in these patterns are examples of length and tone. Write your own,
following the skill's rules on words: short noun labels in shapes, finished
sentences elsewhere, 「・」 between parallel words, no colons or dashes.

---

## Choosing a pattern

Choose by the content, not by looks.

| The content is | Pattern |
|---|---|
| 2 or 3 parallel points with little text | Row of three (circles or cards) |
| 2 to 4 parallel points with more text | Stacked rows |
| 4 to 8 parallel items | Tile grid |
| Sizes to compare (market, share) | Size circles |
| Steps in order | Flow |
| Steps with more text, or phases | Phase columns |
| Steps with dates, what happens next | Schedule: flow or table (pages.md) |
| Old vs new, problem vs solution | Before and after |
| Items on two axes | Matrix |
| Options against criteria | Comparison table |
| Conditions, terms, specifications | Label and value table |
| Trend, comparison of quantities | Chart (data reference) |
| Notes, cautions, Q&A | Text page |
| One statement to remember | Message page |
| The usual way against the better way, shown as two exhibits | Right beside wrong |
| How to work a screen, a form or an app | Screenshot with steps |
| What the audience worries about or says | Voices round a figure |
| Two procedures, one with steps the other leaves out | Two flows compared |
| Two things that together give a result | Sum |
| Levels that build on each other, or a funnel | Layers |
| Steps that come round again (a PDCA, a yearly round) | Cycle |
| Six steps in order | Folded flow |
| Levels that build up to a goal: grades of a skill, maturity (never days or dates) | Parallelogram steps |
| A command, a setting or code to type | Command page |
| A person's words that carry the point | Quote page (pages.md) |
| A person, a place or a case with a picture | Half-bleed picture page (pages.md) |
| A task the audience does in the session | Exercise page (pages.md) |
| A break | Break page (pages.md) |

The same pattern can be drawn in more than one way; pick the one the amount
of text fits.

## Vary the pages

A deck that repeats a few forms looks made by a machine even when every
page is right. The frame stays put on every content page; what changes from
page to page is the object area. Before building, fill the outline's pattern
column for every page and read it down:

- No pattern three pages in a row, and not twice in a row unless the repeat
  is the point (the same chart with the focus moved). Four chart pages in a
  row take four forms: chart and side panel, the chart full width with a
  callout on it, two small charts side by side, a big number (pages.md,
  "Big number page").
- Two exhibits side by side (Before and after, Right beside wrong) at most
  twice in a deck; a third comparison takes another form (a table, two flows,
  one exhibit with the fault marked on it).
- About one page in five leaves the boxed object area: a big number, a
  message page, a quote, a picture page, voices round a figure. The cover,
  the question page and the closing count.
- Leave out the lead where the object says the point itself (a big number,
  cards with sentence headings, a quote): the page gains 72 pt and the
  rhythm changes.
- The same relation can be drawn in more than one form (a flow as chevrons,
  as a band, as two flows compared; parts as a pie, a stacked bar, a sum).
  Choose by the amount of text and by what to put in focus, and do not reuse
  last page's form when another fits as well.
- Rows set off by hairlines are for looking things up: each row holds two
  or more values the reader compares (a name, a price, a date). Parallel
  items with a sentence each are not a table: draw them as circles, tiles
  or cards with icons, a band flow, a picture with items beside it. Two
  hairline-row pages in a deck are plenty.
- Cards are one form among many. A deck where most pages are white boxes on
  grey reads as a template; draw some pages on the page itself (lines,
  circles, a picture, big type) with no box at all.

---

## 1. Row of three: circles

For three parallel points with little text: features, uses, target users.

| Element | Box (c = 176, 480, 784) | Style |
|---|---|---|
| Circle | c−116, 176, 232, 232 | "oval", `accent1`, no line |
| Icon | c−44, 204, 88, 88 | white, filled |
| Text in the circle | the circle's own text | 16 bold white, centred, `vertical_anchor` "bottom", `margin_bottom` 12, two lines of at most 10 characters (an oval's text frame is the square inside it, so the margin counts from 34 above the circle's edge) |
| Pointer | c−10, 420, 20, 12 | "triangle", white, no line |
| Tag | c−116, 432, 232, 56 | rectangle, white, no line; 22 bold `dark1`, centred, middle |

The tag names who or what the point is for (「個人」「法人」「自治体」); the text
in the circle says what it does there. Circles may be `dark2` instead of the
accent when the deck's accent is reserved for something else on the page.

## 2. Row of three: cards

The same use with a little more text, or when each point needs a name.

| Element | Box (x = 36, 340, 644) | Style |
|---|---|---|
| Card | x, 176, 280, 316 | rectangle, white, no line |
| Icon | x+92, 204, 96, 96 | `accent1`, filled |
| Text | x+24, 320, 232, 80 | text box, 18 bold `dark1`, centred, two lines of at most 12 characters |
| Pill | x+40, 428, 200, 32 | "rounded_rectangle", `corner_radius` 1, `accent1`, no line; 16 bold white |

The text states the point as a short sentence or phrase (「リード数が足りない」);
the pill names the answer or the category (「インサイドセールス」). With no good
icon, drop it and start the text at 216 with a 20 pt heading above it.

## 3. Stacked rows

For two to four parallel points that each need a sentence or two.

Row height for n rows: h = (332 − 16·(n−1)) / n, top of row i (from 0):
168 + i·(h + 16). For three rows h = 100: tops 168, 284, 400.

| Element | Box | Style |
|---|---|---|
| Row | 36, top, 888, h | rectangle, white, no line |
| Icon | 76, top + (h−56)/2, 56, 56 | `accent1`, filled |
| Heading | 168, top + (h − 28)/2, 240, 28 | text box, margins 0, 20 bold `accent1`, left, one line (12 characters at most) |
| Text | 432, top + (h − 48)/2, 452, 48 | text box, margins 0, `auto_size` "none", `vertical_anchor` "middle", 16 `dark1`, left, at most two lines (28 characters each) |

The heading and its sentence sit side by side, so no line runs across the
row (SKILL.md section 1, item 20). The headings are parallel noun phrases;
the text beside each is a full sentence. Without icons, the heading is at
68, 288 wide, and the text at 380, 504 wide (31 characters a line). A numbered circle may stand in for the icon: an
oval 40 at 84, top + (h − 40)/2 (SKILL.md, numbered circles).

## 4. Tile grid

For four to eight parallel items, each named in a word or two: services,
document types, industries.

Two rows of four, tiles 204 × 154 at x = 36, 264, 492, 720 and top 168 and
346.

| Element | Box | Style |
|---|---|---|
| Tile | x, top, 204, 154 | rectangle, white, no line |
| Icon | x+70, top+28, 64, 64 | `accent1`, filled |
| Label | the tile's own text | 16 bold `dark1`, centred, `vertical_anchor` "bottom", `margin_bottom` 20 |

Six items: two rows of three with the 3-column split (tiles 280 × 154). Fewer
than four: use a row of three.

Six or eight equal tiles read as a list someone did not sort. Use the plain
grid only when the items really weigh the same; otherwise give it an order:

- **One leads.** The main item in a large tile 36, 168, 432, 332 (icon 64 at
  its top left + 32, heading 24 bold, two lines of 16), the others in a 2 × 2
  grid of 204 × 154 tiles at x 492 and 720, top 168 and 346. Five items; for
  six or seven, put the rest in a line of text under the grid or drop them.
- **Beside the product.** A screen of the service (a picture the user gave,
  or a generated mock without real brand names) on the left, 36, 168, 300,
  332, `crop_fit` "shape" (a cut-out keeps its own proportions instead, no
  crop, and its visible edge goes on 36: a transparent margin in the image
  moves its box left of that); the items to its right in two columns of three,
  372 / 264 and 660 / 264, each a 20 bold heading and one line of 16, tops
  176, 288, 400, all left-aligned. Never items on both sides of a centred
  picture: the left ones would have to be right-aligned.
- **In groups.** Two or three groups with a heading each (「作る」「知らせる」
  「守る」), the tiles of a group side by side under it.

Six items set as text alone (a heading and a line each, no tile or icon) tire
the eye: give each a small icon (40, one style, `accent1`) left of its
heading, or split them into two headed groups.

## 5. Size circles

For sizes whose difference is the point: market size (TAM, SAM, SOM), share.

- Diameter in proportion to the square root of the value, the largest 252:
  d = 252·√(value / largest). A circle under 140 gets its label and number
  below it instead of inside, in `dark1`, in a text box under the circle.
- Circles stand on one line: bottom at y 420, so top = 420 − d, which leaves
  420 → 488 for the text under a small circle.
- Gaps of 48; the whole row is centred on x 480, or on the 2/3 column's
  middle when a side panel takes the last third (data.md).
- The circle in focus is `accent1`; the others `accent1` too when all matter
  equally, or #D9D9D9 when one is the subject. Text on a #D9D9D9 circle is
  `dark1`, never white.

| Element | Style |
|---|---|
| Label (inside, above the number) | 18 bold white |
| Number | 40 bold white for the largest, scaled down with the circle but never under 24; unit at half size, at least 16, with `ppt_format_text_range` |

Write label and number as two paragraphs of the circle's own text, centred.

## 6. Flow

For three to five steps in order: how to start, how the service runs.

Four steps: tiles 186 × 150 at x = 36, 270, 504, 738, top 184 (gaps 48).
Three steps: width 264 at x = 36, 348, 660. Five steps: width 139.2 at
x = 36, 223.2, 410.4, 597.6, 784.8 and no icons.

| Element | Box | Style |
|---|---|---|
| Tile | x, 184, w, 150 | rectangle, white, no line |
| Icon | x + w/2 − 28, 212, 56, 56 | `accent1`, filled |
| Label | the tile's own text | 18 bold `dark1`, centred, `vertical_anchor` "bottom", `margin_bottom` 28 |
| Arrow in each gap | "triangle" gap centre − 12, 251, 24, 16, `rotation` 90; or a "chevron" gap centre − 10, 245, 20, 28 | #D9D9D9, no line |
| Step in focus | its tile | fill #E8F4FD (the accent at 10 %), label `accent1` |
| Callout | under the step in focus: width 432, centred on that tile and kept inside 36 to 924, top 358, height 88 | rectangle, white, no line; 16 bold `dark1`, centred, two lines |
| Callout pointer | tile centre − 10, 346, 20, 12 | "triangle", white, no line |

The labels are what happens at each step (「お申し込み」「ヒアリング」「初期設定」
「稼働」), not "STEP 1". The callout explains the one step the lead sentence is
about. Without a step in focus, leave out the callout and centre the row in
the object area.

### Other forms of a flow

A deck often has three or four flows (the agenda, how the service runs, the
schedule, a history). Give each its own form, so no two read as the same
page. The forms:

| Form | For | Where |
|---|---|---|
| Tiles with arrows | 3 to 5 steps named in a word or two | above |
| Band flow | 3 to 5 phases, each with a few lines under it: a course, a project, the agenda | below |
| Chevron steps | 3 to 6 steps where one is in focus | below |
| Dots on a line, vertical | dated steps, a schedule | pages.md, Schedule |
| Years on a line, vertical | a history: years right-aligned against the line | pages.md, Schedule, with the dates as years |
| Phase columns | phases that each need several lines | section 7 |
| Folded flow | six steps, each with a line | section 22 |
| Parallelogram steps | 3 to 5 levels rising to a goal, never a sequence in time | section 23 |
| Cycle | steps that start over | section 21 |

**Band flow.** A pale band runs the full width with the steps on it, like a
road. For n steps (3 to 5), column width w = 888 / n, centre
cx = 36 + w·(i + 0.5), band centre c = 300.

| Element | Box | Style |
|---|---|---|
| Band | "chevron" 36, c − 18, 888, 36 | the accent at 10 % (#E8F4FD), no line: notched at the left, pointed at the right |
| Circle | "oval" cx − 32, c − 32, 64, 64 | `accent1`, line 8 pt in the page colour (white or #F7F7F7), so it sits in a ring cut out of the band; the digit 28 bold white (SKILL.md, numbered circles), or a white icon 36 instead |
| Phase name | text box cx − w/2, c − 88, w, 40 | 24 bold `accent1`, centred, margins 0 |
| Under it | text box cx − w/2 + 16, c + 56, w − 32, up to 140 | 16 to 18 `dark1`, left-aligned: one sentence, or two to four bulleted words (`ppt_set_bullet`) |

Keep what is under the circles the same kind across the row: all sentences,
or all bulleted words.

**Chevron steps.** The steps themselves are arrows. For n steps, chevrons
of width (888 + 16·(n − 1)) / n overlapping 16, height 64, the row and the
texts under it centred together in 168 → 500 (at top 184 a short row leaves
the bottom of the page empty): every step a "chevron", the first too,
so the row starts notched like the rest. The step in focus
`accent1` with white 18 bold text, the others #E8F4FD with `accent1` text.
Under each, its explanation at 16 `dark1`, left-aligned, 24 below the row.

A span over some of the steps (「およそ2か月」): a pill 32 tall, #D9D9D9, 16
bold `dark1`, 16 above the row, its ends on the top edges of the steps it
covers: from the first covered step's left corners to the last one's
shoulder, where its point begins (left + width − height × arrow depth,
32 in for the default 0.5 at height 64). Run to the point's tip and the
pill looks pushed to the right.

## 7. Phase columns

For phases or steps that each need several lines: a project plan, an
onboarding programme.

Three columns at x = 36, 340, 644, width 280.

| Element | Box | Style |
|---|---|---|
| Phase band | x, 176, 280, 44 | "home_plate" (points right), `accent1` for the current phase and #8C8C8C for the others, no line; 18 bold white, centred; the last phase a rectangle |
| Period | x, 228, 280, 24 | text box, margins 0, 14 `dark2`, centred (「1〜2週目」) |
| Panel | x, 260, 280, 232 | rectangle, white, no line |
| Content | panel text, `margin_left` 20, `margin_right` 20, `margin_top` 20, top | headings 16 bold `dark1`, each followed by a 14 pt line in `dark1`; three items at most |

## 8. Before and after

For the old way against the new, a problem against its solution.

| Element | Box | Style |
|---|---|---|
| Left panel | 36, 168, 400, 332 | rectangle, white, no line |
| Left band | 36, 168, 400, 44 | rectangle, #8C8C8C, no line; 18 bold white (「これまで」) |
| Right panel | 524, 168, 400, 332 | rectangle, white, no line |
| Right band | 524, 168, 400, 44 | rectangle, `accent1`, no line; 18 bold white (「導入後」) |
| Arrow | 470, 314, 20, 40 | "chevron", #D9D9D9, no line |
| Item i (from 0, up to three) | one text box per side: 60, 228 + i·88, 352, 80 and 548, 228 + i·88, 352, 80 | margins 0, `auto_size` "none", top. First paragraph the heading, 20 bold `dark1`; second paragraph one line, 16 `dark1`, `space_before` 4 |
| The number in each line | its span, with `ppt_format_text_range`, and the box's `line_spacing_pt` 24 so the line does not drop | 24 bold, the unit at 16: on the left `accent2` when it is the problem (the 20 minutes, the 5 days), #8C8C8C when it is only the old value; on the right `accent1` |

Both sides name the same items in the same rows, so each row reads across
and the eye goes from one number to the other. One box per item keeps the
rows level however the numbers are sized. Write the line so the number is
in it (「1件に20分かかります。」 against 「1件5分で済みます。」); an item with
no number gets none, rather than a number made up for symmetry.

## 9. Matrix

For items placed on two axes: urgency and importance, cost and effect.

| Element | Box | Style |
|---|---|---|
| Column bands | 172, 168, 364, 36 · 560, 168, 364, 36 | rectangles; the high side `accent1`, the low side #8C8C8C; 16 bold white |
| Row bands | 36, 216, 124, 130 · 36, 370, 124, 130 | same colours; 16 bold white, centred, two lines |
| Cells | 172, 216, 364, 130 · 560, 216 · 172, 370 · 560, 370 | rectangles, white, no line |
| Cell content | cell text, margins 20, top | a 18 bold heading in `accent1`, then up to three 14 pt lines in `dark1` |

The cell the lead sentence is about gets the #E8F4FD fill.

## 10. Comparison table

For options against the same criteria: plans, us against competitors. Build
it as in the data reference ("Tables"); here only the layout.

- Table at 36, 176, width 888. First column 216 for the criteria, the rest
  equal.
- Header row 48 tall: competitors' headers #8C8C8C, our column's header
  `accent1`, white bold 16.
- Criteria column with 16 bold `dark1`; fills of the criteria and value cells
  as in the data reference ("Style"), by the deck's tone.
- Our column's cells 16 bold `accent1`. Marks: ◎ ○ △ ×, centred, 20 pt,
  with a short word under them where needed.
- Borders of 3 pt in the page colour between all cells, so the table reads as tiles
  without grid lines.
- At most six criteria and four options.

## 11. Label and value table

For terms, conditions, specifications, company facts.

- Table at 132, 176, width 696 (centred), rows 52 to 56 tall, at most six.
- Label column 200: `accent1` fill, 16 bold white, centred.
- Value column: the value fill of the data reference ("Style"), 16 `dark1`,
  left, `margin_left` 20.
- Borders of 3 pt in the page colour between rows.
- Values are short phrases; an aside goes in （ ）.

## 12. Text page

For cautions, terms and notes, where the content is a few short points. The
points sit in tiles, so no line of text runs from one side of the page to
the other (SKILL.md, section 1).

| Points | Tiles (width; lefts; tops) |
|---|---|
| 2 or 4 | 432; 36 and 492; 168, and 332 for a second row |
| 3 | 280; 36, 340, 644; 168, height 312 |
| 5 or 6 | 280; 36, 340, 644; 168 and 332 (five: the second row's two at 188 and 492) |

| Element | Box | Style |
|---|---|---|
| Tile | as above, height 148 (312 for three) | rectangle, white on the grey page (#F2F2F2 on a white one), no line |
| Text | text box tile left + 24, top + 20, width − 48, height − 40 | margins 0, `auto_size` "none", `vertical_anchor` "middle"; heading as the first paragraph 18 bold `dark1`, then the text 16 `dark2`, `space_before` 4 |
| Icon (optional, every tile or none) | 48 at tile left + 24, centred on the tile's height | `accent1`; the text then starts at tile left + 96, width − 120 |

No lead sentence, no bullets. The heading names the point as a noun phrase
(「審査について」); the text below is one or two full sentences, at most three
lines in its tile.

## 13. Q&A

Up to four pairs in two columns (x0 = 36 and 492), rows at 168 and 336; with
two pairs, one row at 248, so the rest is shared above and below.
`ppt_check_layout` reports the marks of a column as unevenly spaced: the gap
between two pairs is meant to be wider than the one inside a pair.

| Element | Box | Style |
|---|---|---|
| Q mark | x0, top + 4, 40, 40 | rectangle, `accent1`, no line; 20 bold white 「Q」 |
| Question | x0 + 56, top, 376, 48 | text box, margins 0, 18 bold `dark1`, middle, one or two lines |
| A mark | x0, top + 64, 40, 40 | rectangle, #8C8C8C; 20 bold white 「A」 |
| Answer | x0 + 56, top + 64, 376, 72 | text box, margins 0, 16 `dark1`, top, up to three lines |

Write 「Q」 and 「A」 in their squares; never 「Q：」 or 「Q.」 before the text.

## 14. Message page

For the one statement the audience must remember: a mission, the decision
asked for.

- No title rule and no lead. Page `accent1` (`ppt_set_slide_background`) or a
  photo with a black overlay at 0.5 transparency.
- The statement: text box 96, 180, 768, 120, 32 bold white, centred, two
  lines broken by hand at a phrase boundary.
- An optional second line: 96, 316, 768, 40, 18 white, centred.
- No slide number on an accent page: white at its size fails the contrast
  check. Delete the number's placeholder on that slide.
- The title placeholder keeps its topic so the outline stays readable; give
  it white text at the usual place, so it reads as a small heading on the
  coloured page.

## 15. Right beside wrong

Two exhibits side by side: the usual way and the better way, a chart drawn
wrongly and the same chart drawn right. Not the Before and after pattern,
whose rows read across: here each side is one picture to look at.

| Element | Box | Style |
|---|---|---|
| Left pill | 36, 168, 432, 36 | "rounded_rectangle", #8C8C8C, no line; 18 bold white, centred. Name the difference, not the verdict (「軸を80から」, not 「悪い例」) |
| Right pill | 492, 168, 432, 36 | the same in `accent1` (「軸を0から」) |
| Left exhibit | card 36, 216, 432, 212; the chart or page inside at 52, 232, 400, 180 | the card colour, no line |
| Right exhibit | card 492, 216, 432, 212; inside at 508, 232, 400, 180 | the same |
| Verdict | 36, 440, 432, 56 and 492, 440, 432, 56 | text boxes, margins 0, 18 bold, centred: `dark1` on the left, `accent1` on the right; one sentence each, what the reader sees (「前年の2倍に見えます。」「差は約7%だと読めます。」) |

The wrong exhibit shows the same data as the right one with only the one
fault changed, in greys; the right one carries the accent. Invented figures
get 「※数値は説明用の例です」 at 36, 508. No arrow between the two: the pills
already say which is which.

## 16. Screenshot with steps

How to work a screen: the screen on the left, the steps on the right.

| Element | Box | Style |
|---|---|---|
| Screen | 36, 168, 584, 332, or 531 × 332 for a whole 16:10 laptop screen | `ppt_add_picture`, `ppt_crop_picture` `crop_fit` "shape" to the part that matters; a 0.75 pt #D9D9D9 line round it when the screen is white |
| Mark on the screen | round the control, 4 pt larger than it on each side | rectangle, no fill, 3 pt `accent1` line; on a dark screen, white |
| Number on the mark | "oval" 28, centred on the mark's top-left corner | `accent1`, white digit 16 bold |
| Step i (from 0, up to four) | circle 644, 176 + i·72, 28, 28; text 684, 176 + i·72, 240, 64 | the circle as above; text margins 0, 16 `dark1`, top: one short sentence with the control's name in bold (「**保存**を押します。」) |

Measure each control on the preview (`pixels_per_point`) before drawing its
mark. The check reports each number as overlapping its mark: intended. More than four steps: split them over two pages, each with its own
crop of the screen.

## 17. Voices round a figure

What the audience worries about or says, round one figure. A page with no
grid on purpose, for a change of pace; no lead when the conclusion is the
next page's.

| Element | Box | Style |
|---|---|---|
| Figure | icon 144, at 408, 316 | `ppt_add_svg_icon` (a person, a group), `dark2` |
| Voice 1, 2 | 196, 184, 248, 64 and 516, 184, 248, 64 | "rounded_rectangle" (`corner_radius_pt` 12) or "rectangle" in the card colour, no line; 16 bold `dark1`, two lines, centred |
| Tail 1, 2 | "triangle" 370, 247, 20, 12 and 570, 247, 20, 12, `rotation` 180 | the bubble's colour, no line: under the bubble, 64 in from the end nearer the figure, pointing down |
| Voice 3, 4 | 36, 316, 248, 64 and 676, 316, 248, 64 | as voice 1 |
| Tail 3, 4 | "triangle" 279, 342, 20, 12 `rotation` 90 and 661, 342, 20, 12 `rotation` 270 | on the side facing the figure, pointing at it |

Every tail is the same 20 × 12, overlapping its bubble by 1 pt, so no seam
shows and none looks blunter or sharper than the others. On the grey page
tone the bubbles are white; on white, the card colour.

These boxes are for a page with a lead. Without one, move every shape up
24, which centres the group in 96 → 500.

Each voice is a finished sentence in the speaker's words (「資料を作るたびに
グラフで迷う。」), never a keyword. Three voices drop the fourth box; five or
more is a list, not this page.

## 18. Two flows compared

The procedure as it is and as it should be, where the better one leaves
steps out or adds one.

| Element | Box | Style |
|---|---|---|
| Left band | 36, 168, 400, 40 | #8C8C8C, 18 bold white, centred (「いまの手順」) |
| Right band | 524, 168, 400, 40 | `accent1` (「これからの手順」) |
| Step i (from 0, up to five) | 36, 220 + i·60, 400, 40 and 524, 220 + i·60, 400, 40 | rectangles in the card colour, no line, 16 bold `dark1`, centred; a step only the better flow has in `accent1` with white text |
| Arrow between steps | "down_arrow" 12 × 12 centred under each step | #BFBFBF |
| A skipped stretch | one #D9D9D9 line where the steps the other side does not have would be, with a 16 `dark2` note beside it (「確認は2回から1回に」) | |

Line up the steps that both flows share at the same height, so the gap shows
what was taken out.

## 19. Sum

Two things that together give the result: the method and the tool, the data
and the question.

| Element | Box | Style |
|---|---|---|
| Panel 1 | 36, 168, 396, 200 | the card colour; heading 20 bold `dark1` at 60, 192, 348, 32; text 16 `dark1` at 60, 236, 348, 108 |
| Plus | text box 432, 236, 96, 64 | 「＋」 48 bold #8C8C8C (paler fails the contrast check), centred |
| Panel 2 | 528, 168, 396, 200 | as panel 1 |
| Down chevron | "chevron" rotated 90, centred at x 480, 376 → 404 | #D9D9D9 |
| Result | text box 36, 420, 888, 56 | 28 bold `accent1`, centred: one sentence |

## 20. Layers

Levels that build on each other (a pyramid) or narrow (a funnel), each level
explained to its right.

| Element | Box | Style |
|---|---|---|
| Shape | "triangle" or a funnel built of "trapezoid"s at 36, 168, 400, 332, cut into three to five levels by white lines 4 pt | the levels in the accent from dark (the base, or the top of a funnel) to pale (mix with white 25 % per level) |
| Hairline per level | from the level's middle at the shape's edge to x 924 | `ppt_add_line`, 0.75 pt #BFBFBF |
| Heading per level | 468, level's middle − 30, 456, 28 | 18 bold `dark1` |
| Line per level | 468, level's middle + 2, 456, 28 | 16 `dark1` |

Labels go beside, never inside the narrow levels.

## 21. Cycle

Steps that come round again: plan, do, check, act. Four steps on a ring,
the arcs between them pale arrows, a label in the middle.

The circles sit on the diagonals, so every step label lies outside the ring's
square (340 to 620 across, 194 to 474 down). `ppt_check_layout` measures an
arc by that square, and a label next to a circle at the top or bottom of the
ring runs into the arrowhead there as well. For four steps round the centre
480, 334 (radius 126 to the middle of the band), clockwise from the top left:

| Element | Box | Style |
|---|---|---|
| Arc i | "block_arc" 340, 194, 280, 280; `ppt_update_shape` `adjustments` {"1": a + 22, "2": a + 60, "3": 0.1} with a = −135, −45, 45, 135 | #D9D9D9 or the accent at 25 %, no line |
| Arrowhead i | "triangle" 32 × 24 at 502.9, 202.2 (`rotation` 108); 583.8, 360.9 (198); 425.1, 441.8 (288); 344.2, 283.1 (18) | the arc's colour, no line; it covers the arc's end |
| Step circle | "oval" 64 at 359, 213; 537, 213; 537, 391; 359, 391 | `accent1`, a white icon 36 or the digit (SKILL.md, numbered circles) |
| Step label | 270 × 56, `vertical_anchor` "middle": right of the right-hand circles at 617, 217 and 617, 395; left of the left-hand ones at 73, 217 and 73, 395, right-aligned | heading 18 bold `dark1`, one line 16 `dark1` under it |
| Centre | text box 400, 310, 160, 48 | 24 bold `accent1`, centred: what goes round (「改善の輪」) |

The angles are in degrees, clockwise from three o'clock, and come back
between −180 and 180. For n steps, a = −90 − 180 / n + 360·i / n, the arc
from a + 22 to a + 360/n − 30, the arrowhead's centre at angle
a + 360/n − 27 on the band (x = 480 + 126 cos θ − 16, y = 334 + 126 sin θ −
12), `rotation` θ + 180, and the circle's centre at angle a on the band.
With three or five steps one circle falls at the top or bottom: put its
label outside the square too, or take four steps. A step in focus gets its
circle in `accent1` and the others in `dark2`.

## 22. Folded flow

Six steps in two rows of three, the second running back, so each step keeps
room for a line of text.

| Element | Box | Style |
|---|---|---|
| Steps 1 to 3 | 36, 176 / 348, 176 / 660, 176, each 264 × 120 | white tile, no line |
| Steps 4 to 6 | 660, 352 / 348, 352 / 36, 352 | the same, running right to left |
| Number | "oval" 40 at the tile's left + 20, top + 40 | SKILL.md, numbered circles |
| Text | text box left + 76, top + 20, 172, 80, middle | step name 18 bold `dark1`, a line 16 `dark1` under it |
| Arrows, row 1 | "triangle" 24 × 16 at 312, 228 and 624, 228, `rotation` 90 | #D9D9D9, no line |
| Turn | "triangle" 24 × 16 at 780, 316, `rotation` 180 | the same |
| Arrows, row 2 | 312, 404 and 624, 404, `rotation` 270 | the same |

The turn under step 3 and the arrows pointing left are what make the order
read; never number the second row left to right.

## 23. Parallelogram steps

Three to five levels rising to a goal: the grades of a skill, the stages of
maturity or adoption, where each step is more than the one before. Never a
sequence in time: days, weeks or the steps of a procedure climb nothing, and
a staircase makes them harder to read than a list from top to bottom (pages.md,
"Schedule"). The steps are slanted bands set as a staircase.

For n steps, width w = (888 + 8·(n − 1)) / n, step i (from 0) at
left 36 + i·(w − 8), top 432 − i·(192 / (n − 1)), height 56: each step higher and
to the right of the one before.

| Element | Box | Style |
|---|---|---|
| Step | "parallelogram" as above | rising in colour: the accent at 10 %, 25 % and 45 % with `dark1` text, the last (the goal) `accent1` with white text; with three steps, 10 % and 30 %; 18 bold, centred |
| Text above | text box left + 16, step top − 72, w − 32, 64, `vertical_anchor` "bottom" | 16 `dark1`, one or two lines |

The steps are short names (「知る」「試す」「使いこなす」「広める」); what each
means goes in the text above it.

The staircase leaves the top left and the bottom right empty. Fill both, or
choose another form. With four steps:

| Element | Box | Style |
|---|---|---|
| Top left | text box 36, 168, 424, 112, margins 0 | what moves a person up a level, or what the top level allows: a heading 20 bold `dark1`, two lines 16 `dark1` |
| Bottom right | text box 492, 384, 432, 96, margins 0, `auto_size` "none", `vertical_anchor` "bottom" | a note: how long a level takes, who decides it; 16 `dark2`, one or two lines |

With three or five steps, keep both clear of the steps and the texts above
them; `ppt_check_layout` reports the ones that touch.

## 24. Command page

What to type: a command, a setting, a few lines of code. The text must be
copied exactly, so it is set as it is, never retyped as a sentence.

| Element | Box | Style |
|---|---|---|
| Panel | 36, 168, 888, up to 280 | rectangle #262626, no line |
| Code | text box 60, 188, 840, panel height − 40, `auto_size` "none" | 18 to 20 white, margins 0, line spacing 1.2; Menlo (macOS) or Consolas (Windows) for the Latin and the Japanese font of the deck for comments; `ppt_format_text_range` puts what the reader replaces in the accent mixed with white 50 % (light enough for the dark panel) |
| Note under it | text box 36, panel bottom + 16, 888, 48 | 16 `dark1`: what it does or what to see after it |

At most eight lines on a page, none wrapped: a line too long to fit is cut
at a natural break with a continuation (`\` in a shell). The prompt sign
(`$`) is left out unless the page explains the prompt. Set `ppt_check_typography`
aside for the code: its line-break rules are for prose.

