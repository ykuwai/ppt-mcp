---
name: slide-design
description: "How to make business slides that look made by a professional designer and not by an AI: a fixed page frame (short title, a lead sentence that carries the message, an object area that proves it), one accent colour, flat cards without borders or shadows on a pale grey or a white page, an existing deck's own look kept when adding to it, diagrams with short labels and the explanation outside, numbers and icons placed the way designers place them, Japanese wording and punctuation, and the habits that make slides look AI-made. Use whenever you create, redesign or review PowerPoint slides with the ppt-mcp tools. Patterns with coordinates are in the references; deck-storytelling covers the storyline."
---

# Slide design

These rules come from studying several hundred slides made by a Japanese
professional slide-design studio, and from a user who points out what makes
AI-made slides look AI-made. Follow them literally. When a rule here and your
own sense of "modern design" disagree, the rule wins: your own sense is what
produces the AI look.

Before the first shape, read [patterns](references/patterns.md) for the
content pages, [pages](references/pages.md) for the cover, agenda, section
and closing pages, and [data](references/data.md) for charts and tables. For Japanese text,
also read [japanese](references/japanese.md).

## Start from the deck you are in

**Adding to or reworking an existing deck, or building on a template the
user gave.** Its look wins. Read it before the first shape:
`ppt_get_presentation_info` (fonts, accents), `ppt_get_theme_colors`,
`ppt_list_placeholders` on a content page, and `ppt_get_slide_preview` of two
or three of its pages. Then keep its background, its title position, size and
decoration, its fonts and its colours (except 游ゴシック, section 3): do
not set the theme colours or the background, do not move the title
placeholder, do not add the rule of
section 2 if its pages have no such line. Place new objects inside the area
its pages already use, starting at its title's left edge. Take from this skill
what does not fight the deck: section 1, sections 5 to 7 (surfaces, arrows,
objects, words), and the patterns with their coordinates moved into the
deck's area. Cards take a colour that differs from its page: #F2F2F2 on a
white page, white on a grey or coloured one. A lead sentence goes in only
where the deck's pages already carry one or have room for it, in the deck's
body font.

**A new deck from nothing.** Use the frame of section 2 and choose the page
tone once for the whole deck. Pick it yourself from how the deck will be
used, unless the user has said which they want:

| Tone | Page | Cards, tiles, panels, callouts | Suits |
|---|---|---|---|
| Grey page | #F7F7F7 (`ppt_set_slide_background`) | white #FFFFFF | decks shown on screen with many cards and diagrams; looks soft and calm |
| White page | white (leave the background as it is) | #F2F2F2 (`light2`) | decks that are printed, sent as PDF, or merged with other material; looks plain and familiar |

Never mix the two in one deck. In this skill and its references, "white"
for a card, tile, panel, row or callout means the card colour of this table,
and "the page" means the page colour. White text stays white.

Choose the cover the same way, without asking. A deck for people outside
(a proposal, a service introduction, a seminar, hiring) gets a cover with
a gradient or with pills and dots run in from the corners, and its section
dividers follow it; an internal report gets the plain cover or the
gradient one. When there are pictures (the user's, or generated when the
session can generate images), the photo cover and photo dividers are richer
still; use them. That treatment, and photos with a dark layer, stay on the
cover, dividers, statement pages and closing page. Content pages stay as
this skill sets them. The covers are in
[pages](references/pages.md), "Cover" and "Decoration".

## 1. Never do these

Each of these marks a slide as AI-made. None of them appears in professional
work, so none of them may appear in yours, whatever the content.

1. **A short accent line or bar.** No short vertical bar left of a heading, no
   short horizontal line above or under a title, no coloured stripe on the left
   edge of a card. A line runs the full width of the page or not at all.
2. **An English eyebrow label.** No small bold coloured "SUMMARY", "OUTLINE",
   "POINT", "STEP" above a title or heading.
3. **A KPI row.** No row of big numbers with small captions under them. Put a
   number in a sentence, a chart, a table, or after its label (section 6).
4. **A small icon in the top-left corner of a card.** An icon is large and
   centred, or left of a row and centred on it, or absent (section 6).
5. **Colons, dashes and pipes.** No 「結論：」「課題：」「これまで：」, no
   "Label: text", no "—" or "–" joining words or starting a line, no dash
   bullets, no 「｜」 joining two parts (「02 ｜ 対策」). A label and its content are told apart by layout (section 7).
   Times (10:00) and unit notes (単位：万円) are the only colons.
6. **Chips.** No pale tinted fill with a darker rounded border of the same hue
   and text in that hue. A label in a shape is white text on a solid accent
   fill, or dark grey text on a grey fill, with no border.
7. **Decoration on cards.** No border, no shadow, no gradient, no rounded
   corners on cards and tiles. A card is a flat rectangle one step lighter or
   darker than the page. Only pills (fully rounded) and callouts are not
   rectangles.
8. **Unfinished sentences.** No slogan-like fragments that stop before the
   verb (「まずはこの質問から」「3つのポイント」「次の一手へ」). Every sentence
   ends: 「〜します」「〜が足りていません」「〜で決まります」.
9. **Words listed with 「、」.** Parallel words are joined with 「・」:
   「営業・マーケティング・CS」, not 「営業、マーケティング、CS」. 「、」 is
   for clauses inside a sentence.
10. **A long assertion as the title, in a large font.** The title is a short
    topic; the message goes in the lead sentence (section 2).
11. **Small things floating in a big empty page.** The object area is used to
    its edges; what is left over is shared evenly above and below.
12. **Many colours.** One accent colour and greys. A second colour only for a
    real opposition, in one place (section 4).
13. **Sentences inside diagram shapes.** A shape holds a label of 2 to 10
    characters; the explanation sits outside it.
14. **Thin dark arrows.** Arrows are thicker and pale grey (section 5).
15. **Emoji, clip art, medals, podiums, 3D, glow, pure black text.**
16. **Abstract words in threes** (「効率化・最適化・高度化」). Write the concrete
    scene and the number.
17. **A question without 「？」.** A question to the audience ends with 「？」,
    not with 「。」 or a bare noun (references/japanese.md).
18. **A picture that stands for nothing.** A stock person on the agenda, the
    same mood photo on page after page, a picture dropped at its own size
    into a box. Pictures follow pages.md, "Pictures".
19. **Questions and pointing words in place of the point.** No title, lead,
    heading or label that asks (「何が原因か」「なぜ、いまこれを学ぶのか？」
    「どう設計するか。」「どこに入力すると、うまくいくか」) or points at what
    follows instead of saying it (「これが原因」「解決策は、これだけ」
    「この3つ」). Say the thing: 「入力漏れの原因」 as the title, 「入力漏れの
    7割は、備考欄に書いた依頼です。」 as the lead. Questions belong only on the
    question page and the Q&A page (references/japanese.md).
20. **Body text across the whole page.** Past about 30 characters a line is
    hard to follow: put body text in columns or tiles (patterns.md, Text
    page). Only the lead, code, a table and a footnote run the full width.

## 2. The page frame

Every content page has the same four bands, in the same place on every page.

| Band | Box (pt, on 960 × 540) | Content |
|---|---|---|
| Title | 36, 12, 760, 52 | A topic of 2 to 15 characters: 「導入の流れ」「料金プラン」「営業組織の課題」. 28 pt bold, `accent1`, sitting on the rule. `dark1` suits a sober internal deck; the accent catches the eye and ties the title to the rule |
| Rule | line 36,68 → 924,68 | 2.25 pt, the accent at 40 % (#A3D2F6 for the default blue), full width |
| Lead sentence | 36, 84, 888, 64 | The page's one message, 1 or 2 lines. 20 pt bold, `dark1`. A claim or a fact to take away, never a description of the page (「〜についてご説明します」「〜の順にお話しします」): that is said aloud. A page with nothing to claim (the agenda, a profile table) has no lead |
| Object area | 36, 168 → 924, 500 | The evidence: diagram, cards, chart, table, photo |

**A new deck puts the frame on the slide master first.** Before the first
content page, `ppt_add_layout` makes the deck's content layouts, and every
content page is added on one of them (`ppt_add_slide` `layout_name`). The
title's place and look, the rule, the slide number and the page colour then
live on the layout, not on each slide: PowerPoint's New Slide gives a person
the same frame, one call (`replace` true) changes every page, and titles
cannot drift apart. Three layouts cover a deck:

```json
{"tool": "ppt_add_layout", "params": {"name": "タイトルと罫線",
  "title": {"left": 36, "top": 12, "width": 760, "height": 52, "font_size": 28,
            "bold": true, "color": "accent1", "font_name": "Segoe UI",
            "font_name_fareast": "BIZ UDPゴシック", "char_spacing": 2,
            "vertical_anchor": "bottom", "margin_left": 0, "margin_right": 0,
            "margin_top": 0, "margin_bottom": 2},
  "slide_number": {"left": 852, "top": 508, "width": 72, "height": 20,
                   "font_size": 12, "color": "dark2", "alignment": "right",
                   "margin_left": 0, "margin_right": 0, "margin_top": 0,
                   "margin_bottom": 0},
  "lines": [{"begin_x": 36, "begin_y": 68, "end_x": 924, "end_y": 68,
             "color": "#A3D2F6", "weight": 2.25}],
  "background_color": "#F7F7F7"}}
{"tool": "ppt_add_layout", "params": {"name": "タイトルとリード",
  "based_on": "タイトルと罫線",
  "lead": {"left": 36, "top": 84, "width": 888, "height": 64, "font_size": 20,
           "bold": true, "color": "dark1", "font_name": "Segoe UI",
           "font_name_fareast": "BIZ UDPゴシック", "margin_left": 0, "margin_right": 0,
           "margin_top": 0, "margin_bottom": 0, "line_spacing_pt": 30}}}
{"tool": "ppt_add_layout", "params": {"name": "タイトルとリード・強調",
  "based_on": "タイトルとリード",
  "rectangles": [{"left": 4, "top": 4, "width": 952, "height": 532,
                  "line_color": "accent1", "line_weight": 8}]}}
```

Use the deck's fonts (section 3: Hiragino Sans on a Mac) and its
rule colour; leave `background_color` out on the white tone. A page with a
lead goes on 「タイトルとリード」 and gets its lead with
`ppt_set_placeholder_text` `placeholder_type` "body"; a page without one goes
on 「タイトルと罫線」, because an empty lead placeholder is reported. The key
pages take the 「強調」 layout (the page border below; or the quieter left
band). A layout made with `based_on` is a copy: changing the frame later means
rebuilding each layout with `replace` true, and the result names the copies.
A deck with half-bleed picture pages (pages.md) adds a fourth layout,
「写真と見出し」: the first call above with the title at 352, 12, 572, 52 and
the line 352 → 924, not `based_on` (a copy keeps the 36 → 924 rule, and a
second line would be added beside it).
To change a layout later, or to draw more on it (a logo, a band), the shape
tools take `layout_name` in place of `slide_index` (`ppt_add_shape`,
`ppt_update_shape`, `ppt_set_fill`, `ppt_delete_shape`, ...); every slide on
the layout follows. Turn the numbers on once with `ppt_set_headers_footers`. The cover,
section dividers and photo pages keep their own layouts. On a Mac the tool
needs the VBA add-in; when it refuses, and in an existing deck or template,
whose own layouts stay, build the frame on the first content page as below
and duplicate that page.

- Without a layout, the title placeholder is moved and restyled on every
  slide (it starts at
  66, 29, 828, 104): `ppt_update_shape` to the box above, `ppt_set_textframe`
  with `margin_left` 0, `margin_right` 0, `margin_top` 0, `margin_bottom` 2
  and `vertical_anchor` "bottom", so the title's baseline sits just above the
  rule, and `ppt_format_text` with size 28, bold, the title colour above, and both `font_name`
  and `font_name_fareast`. Without the font names the title keeps the
  template's Japanese font (游ゴシック Light) even after
  `ppt_set_default_fonts`. A Japanese title also takes `char_spacing` 2 in
  the same call: spread a little, a short title reads as a heading rather
  than as a sentence. Body text and leads keep the font's own spacing.
- The rule is pale and not thin: `ppt_add_line`, then
  `ppt_set_line` with `color` "#A3D2F6" and `weight` 2.25. With another accent,
  mix it 40 % into white.
- The lead sentence is a text box with `margin_left` and `margin_right` 0, so
  its words line up with the title's. Left-align it. Centre it only when
  everything below it is centred too and symmetric (a single circle, one
  statement); a centred lead over a left-aligned grid looks unstable. Break a
  two-line lead by hand with `\u000b` at a phrase boundary. At 20 pt a line
  holds about 44 Japanese characters. Give it `ppt_set_paragraph_format`
  `line_spacing_pt` 30, so it sits in the same place on every page whether or
  not a number in it is enlarged.
- A page whose object says everything on its own has no lead: the object area
  then starts at 96.
- Titles must differ from page to page (the deck check reports
  `duplicate_titles`): 「導入の流れ」 and 「運用の流れ」, not two 「流れ」.
- Slide numbers: `ppt_set_headers_footers` with `slide_number_visible`
  (it is deck-wide: delete the number on the cover with `ppt_delete_shape`).
  Templates draw the number in a pale grey that fails the contrast check;
  give it `dark2` at 12 pt and put it at 852, 508, 72, 20, right-aligned, so
  it ends at 924. Do this on the first finished page; pages duplicated from
  it keep it. A
  logo, if the user has one, goes top right: right edge 924, height at most
  28, centred on y 38. Leave it off pages where a photo or colour fills the
  page.
- Background: on the grey tone, `ppt_set_slide_background` with
  `fill_type` "solid" and `color` "#F7F7F7" on every slide (`slide_indices`); on the white tone, nothing
  (section "Start from the deck you are in").

The rule is the plain frame. A deck may take one of these instead, or with
the rule where the table says so; choose one for the whole deck and never
mix them. An outward-facing deck reads livelier with one of them.

| Frame | Shapes, on every content page | Title |
|---|---|---|
| Title band | rectangle 0, 0, 960, 64, `accent1`, no line, `zorder` "back"; no rule | white, 28 pt, at 36, 10, 760, 52, `vertical_anchor` "middle": 4 pt below the band's middle, because a title centred in it looks high |
| Left band | rectangle 0, 0, 12, 540, `accent1`, no line; keeps the rule | as in the main frame: 36, 12, 760, 52, on the rule |

Put the chosen frame's band on the layouts as a rectangle (`rectangles`) and
the title's look in `title`, as above; without a layout, build it on the
first content page and duplicate that page, so every page has it in the
same place.

**The page border marks a point, not the deck.** A rectangle 4, 4, 952, 532,
no fill, line `accent1` 8 pt, `zorder` "back", on the two or three pages that
carry the deck's main points (the summary, the one number the deck is
about, the ask), over whatever frame the deck has. On every page it marks
nothing. The cover and photo pages leave it out. A quieter mark for the same
pages: a band down the left edge of the page, rectangle 0, 0, 16, 540,
`accent1`, no line (not in a deck whose frame is already the left band).
Use one of the two marks in a deck, not both.

### Grid inside the object area

Width 888 from x 36. Gaps are 24, so every split lines up:

| Split | Left edges, width |
|---|---|
| 2 | 36, 492 · width 432 |
| 3 | 36, 340, 644 · width 280 |
| 4 | 36, 264, 492, 720 · width 204 |
| 4 with arrows (gap 48) | 36, 270, 504, 738 · width 186 |
| 5 | 36, 218.4, 400.8, 583.2, 765.6 · width 158.4 |
| 2/3 + 1/3 | 36 width 584 · 644 width 280 |

Gaps between cards are the same on the whole page. A group of cards is as
tall as its content needs and is centred vertically in the object area.

## 3. Type

| Role | Size | Weight, colour |
|---|---|---|
| Title | 28 | bold, `accent1` (`dark1` in a sober internal deck; white on a title band) |
| Lead sentence | 20 | bold, `dark1` |
| Heading in a card or row | 18 to 20 | bold, `dark1`, or `accent1` for parallel headings |
| Label in a shape | 16 to 18 | bold |
| Body text | 16 | regular, `dark1` |
| Note in a callout or beside a diagram | 14 | bold or regular, `dark1` |
| Note beside a value: its unit, a condition (「（単位：時間）」「税抜」) | 12 to 14 | regular, `dark2` |
| Source, footnote | 12 | regular, `dark2` |
| Featured number | 40 to 72 | bold; its unit at half the size |

- Fonts: macOS, Hiragino Sans for Japanese and Latin; Windows, BIZ UDPゴシック
  with Segoe UI. Set them with `ppt_set_default_fonts` (charts follow it)
  and again on every title. Never a Light weight.
- 游ゴシック is too thin for slides. Japanese PowerPoint makes 游ゴシック Light
  the heading font of a new deck; never keep it. Where 游ゴシック has to stay
  (an existing deck or template set in it, or the user asks for it), set all
  of its text bold, titles and body alike, and replace 游ゴシック Light with
  游ゴシック in bold.
- Text is `dark1` (#404040), never black. Secondary text is `dark2` (#666666).
- At most three sizes on a page besides a featured number.
- Body text is left-aligned in a column; short labels in a shape are centred.
  Never right-align a sentence or a heading, in Japanese or English: the
  ragged left edge is hard to read. To set text beside a picture or a
  diagram, put the picture on the left or on top and the text on its right,
  left-aligned. A column of facts with pictures beside it (a company
  profile) may keep the pictures on the right: the facts are what is read,
  and they stay left-aligned. Short items that end at a fixed edge are not sentences and
  may be right-aligned: dates or years standing against a vertical line (a
  history, a vertical schedule), the slide number, the sender's name in a
  top corner, numbers in a table column.
- Text in rows set off by hairlines sits inside its cell. The hairlines,
  like the title and the rule, start at the page's left edge (36); the first
  column's words start 16 in from them (52), so the eye reads them as inside
  the row. Words flush with a hairline's end look as if they had slipped out
  of the table. The same goes for a PowerPoint table: keep its cell margins.
  Only lines that are not a table (the title rule, a divider between two
  blocks) leave the text on the edge.
- A line ends on a phrase boundary. No last line of one to three characters
  (`ppt_check_typography`).
- A one-line text box in the patterns is as tall as its line (28 for 18 pt,
  20 for 12 pt). Give it margins 0 on all four sides (`ppt_set_textframe`),
  or its default 3.6 pt top and bottom margins make it overflow.

## 4. Colour

Set the theme first with `ppt_set_theme_colors`: `dark1` "#404040",
`light1` "#FFFFFF", `dark2` "#666666", `light2` "#F2F2F2", `accent1` the
brand colour (default "#1A8FE8", a clear blue: white text on it and it on
the grey page both keep 3:1; never Office's own accents, which look dull),
`accent2` "#C00000".

| Use | Colour |
|---|---|
| Page | #F7F7F7 (grey tone) or white (white tone); an existing deck keeps its own |
| Card, tile, panel, callout | white on the grey tone, #F2F2F2 on the white tone |
| Text | `dark1` #404040 |
| Secondary text, the side you are not recommending | `dark2` #666666 |
| What is compared against: other companies, last year, the old way | #D9D9D9 fill, `dark2` text |
| A grey band, header or mark with white text (the side not in focus) | #8C8C8C; white text on it only bold and 16 pt or larger |
| The one thing to look at | `accent1` |
| Highlight surface (the step in focus) | the accent at 10 %: #E8F4FD for the default blue |
| A real opposition (increase vs decrease, our column) | `accent2`, once |

- One accent. Use it boldly where it means something: a filled circle behind
  a white icon, the header row of a table, the one bar that matters, the step
  in focus. Everything else is grey.
- Accent text must reach 3:1 on its background, so it is bold (16 pt bold is
  large text) or at least 24 pt; a unit beside an accent number is bold like
  it. `ppt_check_layout` reports `low_contrast`. The default blue passes on
  white, on #F7F7F7, on #F2F2F2 and on its own 10 % tint.
- Red for the problem, the accent for the answer. `accent2` may colour the
  numbers of the side that hurts (the old cost, the delay) and `accent1` the
  improvement; business readers in Japan and the West read it that way. It
  is not universal (red means a rise in East Asian share prices), so the
  page must also say which side is which, in a band or a label, and red
  against green never carries the meaning alone.
- Shades of the accent show order (a pyramid, a funnel), darkest where the
  focus is. They are not a way to give each item its own colour.

## 5. Surfaces and lines

- Cards: `ppt_add_shape` "rectangle", `fill_color` the card colour
  ("#FFFFFF" on the grey tone, "light2" on the white tone), `line_visible`
  false. No `corner_radius`, no shadow.
- Pills: "rounded_rectangle" with `corner_radius` 1, `accent1` fill, white
  bold text, no line. Height 28 to 36.
- Callouts and speech bubbles: a rectangle (a bubble may be a
  "rounded_rectangle", `corner_radius_pt` 12) and a "triangle" 20 × 12 in its
  colour, overlapping its edge by 1 pt and pointing at what it explains or
  who speaks, no lines; never a "…_callout" shape, whose tails come out
  blunt or needle-sharp. One tail size per page. A callout explains one shape.
- Arrows are thick and pale, never thin and dark. Between two shapes, a
  filled arrow in the gap, on the shapes' middle, "#D9D9D9", no line: a
  "triangle" 24 × 16 (`rotation` 90 points right, 180 down, about its centre:
  box at centre x − 12, centre y − 8), or a "chevron" 20 × 28 in a 48 gap.
  Pale and small, the triangle reads as an arrow; dark or large, as a play
  button. A line or connector ends in
  `end_arrow` "stealth" (`ppt_format_connector`, with `end_arrow_length`
  "long" and `end_arrow_width` "wide" on a thick line), never "triangle":
  `ppt_add_connector` "straight", `color` "#D9D9D9", `weight` 4 to 6. The
  accent colour is for the shapes, not for the arrows between them.
- Lines are full width or join two things, and pale: the frame rule 2.25 pt at
  40 % accent, hairlines between rows 0.75 pt #D9D9D9.

## 6. Objects

### Shapes hold labels; explanations go outside

A box, circle or step holds a label of 2 to 10 characters, perhaps an icon.
The sentence that explains it goes in a callout pointing at it, or in a
column beside it lined up with it, or under it as a short block. Write the
label into the shape's own text with `vertical_anchor` set so it sits where
the pattern says.

### One place of emphasis

The step, card or bar the lead sentence is about gets the emphasis: the 10 %
accent surface with the label in `accent1`, or the solid accent fill with
white text. The others stay white or grey. Never emphasise with a thicker
border, a shadow, a bigger box or an extra colour.

### Icons

- Parallel items (features, uses, steps, what to prepare) get an icon each
  when one fits every item: the eye reads the icon first and tells the items
  apart before the words. A deck of text and lines alone reads flat; most
  decks have icons on several pages. Leave them out when an item has no
  fitting icon (「信頼」「品質」) rather than force one, and on a page that
  already holds a chart or a big number. A picture beside the items (the
  product, a screen) is no reason to leave them out.
- One style for the deck (`style` "rounded", `filled` true), one colour
  (`accent1`, or white on an accent circle).
- Centred in its card or circle and large: 30 to 40 % of the container's
  width (72 to 104 pt in a 280-wide card), or left of a row, centred on the
  row's height, at about half that height (48 to 64 pt).
- Never small in a corner. Never a different colour per icon.
- `alt_text` on `ppt_add_svg_icon` says what the icon stands for; a picture
  gets its own with `ppt_update_shape` `alt_text`.

### Numbered circles

- A step or item number is a filled "oval" in `accent1`, no line, with the
  digit as the circle's own text: bold, white, centred, `vertical_anchor`
  "middle", about half the circle's height (16 bold in a 32 circle, 20 in a
  40), never under 14 bold: white on the accent needs the large-text size.
  The smallest circle is 28 (a 24 circle with a 14 digit looks crowded). As
  a rule, not the characters ①②③.
- `ppt_set_textframe` margins 0 on all four sides, so two digits fit.
- PowerPoint sets a digit on its baseline, so it misses the middle, and the
  font decides which way. Hiragino Sans sits it 1 to 2 pt high: give
  `margin_top` 2 (4 in a circle of 72 or more), `margin_bottom` 0. Fonts
  that sit it low get `margin_bottom` 2 to 4 instead. Check the preview zoomed in: the digit at the centre or up to
  half a point low, never high. The same margins on every circle of a row.

### Numbers

- A number is said where it lives: in the lead sentence, on the bar of a
  chart, in a table cell, inside a circle whose size shows it.
- In a sentence, the number and its unit together take `accent1`
  (「週6時間」「年1.3万時間」: `ppt_format_text_range` with `search_text`
  「週6時間」); the digits alone are enlarged, the unit keeps the text's size.
  Never colour the digits and leave the unit grey. Only the numbers the page
  is about take the accent: the lead's, the one the chart or panel proves.
  Dates, counts in passing and numbers in bullets or careers stay `dark1`.
- A digit searched for alone often matches an earlier date first (the 2 of
  「12月」): search the number with its unit, or give `occurrence`.
- `ppt_format_text_range` stands an enlarged span on the text's baseline by
  itself. An enlarged span still makes the line taller, which pushes the
  whole sentence down: give every paragraph that has one an exact line
  height, `ppt_set_paragraph_format` `line_spacing_pt` at 1.5 times the
  text's size (30 for 20 pt, 24 for 16 pt). Enlarge digits to at most 1.6
  times the text, or they reach into the line above.
- When a number stands alone in a card, its label comes first, above or to
  the left, smaller: 「導入社数」 then 「211社」. The digits are 2 to 4 times the
  label's size and the unit about half the digits (`ppt_format_text_range`).
- An increase or decrease is shown with an arrow beside the number, not with
  a "+" in a different colour.

## 7. Words

- Titles are noun phrases without 「。」: 「料金プラン」. The lead sentence is a
  full sentence ending in 「。」 that says what the page proves.
- Write concrete scenes and numbers: 「月末の請求処理に3日かかっています。」,
  not 「業務効率に課題があります。」.
- Finish every sentence: no fragments, no teasers ending on a noun (体言止め).
  Japanese follows the [japanese](references/japanese.md) reference: て
  before 「、」, subject and predicate that match, 「・」 for parallel words.
- Parallel words: 「・」. Ranges: 「〜」. Asides: （ ）. Notes: 「※」. No 「｜」
  between two parts (「02 ｜ 対策」, 「〇〇 御中 ｜ 2026年12月」): each part
  gets its own text box set apart from the other, or its own line.
- Label and content are separated by layout, never by a colon:
  two columns (label left, text right), a line break with a change of size or
  weight, a band or pill holding the label, or a table's header column.
- Bullets are rare. A list is better as short bold headings each followed by
  a smaller line of text. When you do need bullets, PowerPoint's own bullet:
  `ppt_set_bullet` `bullet_type` "unnumbered" and `color` the accent's hex
  from `ppt_get_theme_colors` (it takes a hex, not a theme name), nothing
  else: the tool draws the dot in Arial at 1.2 and hangs the text the text's
  size after it. `text_gap` narrows that (12 for 16 pt text in a narrow
  column). Never "-", "–" or 「・」 as the bullet, and never
  type a bullet character into the text.

## 8. Choosing a pattern

Choose by the content, not by looks: the table atop the patterns reference
names a pattern for each kind of content, with coordinates there and in
pages. Read the outline's pattern column down before building ("Vary the
pages"): no pattern three pages in a row, two exhibits side by side at most
twice, about one page in five out of the boxed object area (a big number, a
message, a quote, a picture). The frame stays put; the object area changes.

## 9. Working method

1. Write the title and the lead sentence of the page first. If the lead does
   not say something the audience did not know, the page is not needed.
2. Pick the pattern. Write every label and text before placing shapes, and
   check them against section 7.
3. Build the page in one `ppt_run_steps` call, then act on `layout_issues`.
4. Run `ppt_check_layout` on the page and look at `ppt_get_slide_preview`.
   Compare the preview with section 1 item by item; a single hit means the
   page is not done. Then zoom into every place where two shapes meet (an
   arrowhead and what it points at, the last dot of a line, a digit in its
   circle, a label on its bar): each stands clear by 4 pt or more, or sits
   exactly where it is meant to.
5. Pages are added on the deck's layouts (section 2), so the frame stays
   put. When a pattern repeats, duplicate the finished page and change its
   text, then check "Vary the pages" (patterns reference) before a third copy.
6. At the end: `ppt_check_layout` with no `slide_index`,
   `ppt_check_typography`, and a preview of every page. List every picture
   with the pages it is on, and ask of each whether it shows that page's
   content.
