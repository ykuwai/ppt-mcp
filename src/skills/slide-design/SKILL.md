---
name: slide-design
description: "Design rules for slides that look professionally made: one message per slide with an assertion headline, a fixed grid on the 960x540 pt 16:9 canvas, a type scale for projection (Japanese and Latin fonts), a restrained theme-based colour system, whitespace and alignment, charts, tables, icons, photos and diagrams, deck structure, and a pre-delivery checklist. Use whenever you create, redesign or review PowerPoint slides, especially with the ppt-mcp tools; includes ready-made layout patterns with coordinates. Load the ppt-mcp-workflow skill for how to call the tools and deck-storytelling for the storyline."
---

# Slide design

A slide is read in about three seconds while someone talks. Design for that:
one message, a clear first place for the eye, nothing that competes with it.

Start every slide by writing its headline, then pick a pattern from
[layout-patterns](references/layout-patterns.md), then place shapes on the grid
below. Never place a shape at a coordinate that is not on the grid.

## 1. One message, assertion headline

- The title is a full sentence stating the conclusion, not a topic label.
  - Topic: 「売上推移」 / "Revenue trend"
  - Assertion: 「東日本だけが計画を3四半期連続で下回った」 / "Only the East
    region missed plan, three quarters running"
- Fit it in **two lines at 40 pt**: about 40 Japanese characters or 80 Latin
  characters across the 828 pt content width. Longer means two messages.
- Everything on the slide proves the headline. Delete what does not.
- Read the titles alone, in order: they must tell the whole story
  (deck-storytelling skill).

## 2. The grid (960 × 540 pt, 16:9)

Check the size with `ppt_get_presentation_info` first; 4:3 decks are 720×540.

| Element | Value |
|---|---|
| Side margins | 66 pt (matches the default Office title placeholder) |
| Content width | 828 pt (66 → 894) |
| Columns | 12 × 47 pt, gutter 24 pt; column k starts at 66 + (k−1)·71 |
| Title zone | top 28, height ~104 (title placeholder) |
| Content zone | top 144 → bottom 486 (342 pt tall) |
| Footer zone | 500 → 529 (slide number, source) |
| Spacing unit | 8 pt; gaps of 8 / 16 / 24 / 32 / 48 |

Common splits (left edge / width):

| Split | Boxes |
|---|---|
| 2 columns | 66 / 402, 492 / 402 |
| 3 columns | 66 / 260, 350 / 260, 634 / 260 |
| 4 columns | 66 / 189, 279 / 189, 492 / 189, 705 / 189 |
| 2/3 + 1/3 | 66 / 544, 634 / 260 |
| 1/3 + 2/3 | 66 / 260, 350 / 544 |

A template with a different title position: read it with
`ppt_list_placeholders` and recompute: column width = (content width − 11 ×
gutter) / 12. Keep the same title position on every content slide; the deck
check reports `inconsistent_titles`.

Text boxes go on the column lines like every other shape: their words start
7.2 pt inside, as the title placeholder's do, so body text lines up with the
title. Only to line text up with a non-text edge at x (an icon, a card's inner
padding) put the box at x − 7.2, or set its insets to 0 with
`ppt_set_textframe`.

Filled shapes (cards, bands, header strips) sit on the column lines too, so
their own text starts 7.2 pt in, level with the title's words.
`ppt_check_layout` reports such a shape as `title_edge`; keep the grid.

## 3. Type

Sizes for projection, in this order of importance:

| Role | Size | Weight |
|---|---|---|
| Slide title (headline) | 40 pt (40–48) | bold / W6 |
| Subheading, card heading | 24–28 pt | bold / W6 |
| Body | 20–24 pt (up to 28) | regular / W3–W4 |
| Caption, source, label | 16–18 pt | regular |
| Big number | 96–140 pt | bold |

- **Never below 16 pt.** If it does not fit, cut words; do not shrink.
- At most 3 sizes on one slide besides a big number.
- Line spacing: body 1.1–1.2 (`ppt_set_paragraph_format` `line_spacing`),
  headings 0.9–1.0; `space_after` 6–12 pt between paragraphs.
- Fonts: BIZ UDPゴシック + Segoe UI on Windows; Hiragino Sans (W6 for headings)
  + Helvetica Neue or Arial on macOS. Not 游ゴシック (thin when projected), no
  Light/Thin weights, no Mincho for body on screens.
- Left-align body text. Centre only titles of title/section slides, big
  numbers and short labels. Never justify short Japanese lines.
- Japanese: break headlines at phrase (文節) boundaries with `\v`; no 1–3
  character last lines (`ppt_check_typography`). Detail in
  [typography](references/typography.md).

## 4. Colour

- **60-30-10**: 60% background (white or near-white), 30% neutrals (dark text,
  light grey surfaces), 10% one accent. A second accent only for meaning
  (negative, warning, "our option").
- Put the palette in the theme (`ppt_set_theme_colors`), then refer to it by
  name (`"accent1"`, `"dark1"`, `"light2"`) wherever a tool accepts names, so a
  later theme change recolours everything.
- Contrast: body text ≥ 4.5:1 against its background, large text (≥ 18 pt, or
  ≥ 14 pt bold) ≥ 3:1. `ppt_check_layout` measures it (`low_contrast`).
- Accent is for the one thing to look at: the key number, the highlighted
  bar, the recommended option. Not for decoration.
- Ready palettes with verified contrast: [color](references/color.md).

## 5. Whitespace, alignment, hierarchy

- Leave at least 20% of the content zone empty. Crowding is the most common
  amateur signal.
- Every edge lines up with something: a column line, the title's left edge, or
  another shape. `ppt_align_shapes` and `ppt_distribute_shapes` fix slips.
- Same element, same place on every slide: titles, page numbers, source lines,
  logos. Copy a finished slide (`ppt_duplicate_slide`) or its look
  (`ppt_add_slide` with `like_slide_index`) rather than re-placing by hand.
- Hierarchy by size and weight first, colour second, boxes last. A card
  (filled rounded rectangle, `corner_radius_pt` 8–12, no border, no shadow or
  a very soft one) only when items are parallel and need grouping.
- Inside a card keep ≥ 24 pt padding; text pressed to the edge is reported as
  `cramped_text`.
- Proximity: a label is closer to its object (8 pt) than to the next object
  (≥ 24 pt).

## 6. Content types

- **Bullets:** at most 5, each one line, no sub-bullets beyond one level. If
  items are parallel, make cards or columns; if sequential, a process; if
  numeric, a chart or a big number. Never a wall of text.
- **Charts:** choose by the question (comparison → bar, trend → line,
  part-to-whole of ≤ 4 parts → stacked bar or one pie). Grey everything,
  accent the one series that proves the headline, label directly, drop the
  legend, start bars at 0. See [data-viz](references/data-viz.md).
- **Tables:** for exact lookup values only. Horizontal hairlines, no vertical
  lines, header in bold or a light fill, numbers right-aligned, highlight the
  row or column that matters. ≤ 6 rows × 5 columns on one slide.
- **Icons:** Material Symbols via `ppt_search_icons` + `ppt_add_svg_icon`, one
  style (`rounded` or `outlined`) for the whole deck, one colour (`accent1` or
  `dark2`), the same size within a row (40–56 pt). Never emoji.
- **Photos:** full-bleed (0, 0, 960, 540) or exactly a grid area; crop to the
  box with `ppt_crop_picture` (`crop_fit`), never stretch. Text on a photo
  needs a dark overlay (black, 40–60% opaque) or a solid band. Real photos
  over clip art; one photo style per deck.
- **Diagrams:** boxes and arrows on the grid, one shape type, one line weight
  (1.5–2 pt), connectors (`ppt_add_connector`) instead of loose lines so they
  stay attached. Five to seven nodes at most per slide.

## 7. Deck structure

| Slide | Pattern | Notes |
|---|---|---|
| Title | Title layout | Assertion-style title, subtitle with audience and date |
| Executive summary | 3 points or 1 big claim | The answer first |
| Agenda | 3–5 numbered items | Optional for < 10 slides |
| Section divider | Section header layout | Number + short name, accent background allowed |
| Content | Patterns in layout-patterns | One message each |
| Closing | Decision / next steps | What you ask of the audience, owner, date; not "Thank you" alone |

Repeating structure is a feature: build one content slide of each pattern,
check it, then duplicate and retext.

## 8. Before you call it done

Run the full list in [review-checklist](references/review-checklist.md).
The short version:

1. Titles read alone tell the story; each is an assertion within two lines.
2. Every shape on the grid; titles in the same place on every slide.
3. No text below 16 pt; at most 3 sizes per slide.
4. One accent colour, used only for emphasis; contrast passes.
5. No bullet walls, no emoji, no stretched pictures, no leftover placeholders.
6. `ppt_check_layout` (whole deck) clean or only intended findings;
   `ppt_check_typography` clean; preview of every slide looked at.
