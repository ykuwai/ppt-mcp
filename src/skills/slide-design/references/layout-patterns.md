# Layout patterns (960 × 540 pt)

Sixteen reusable patterns. All coordinates are points as
`left, top, width, height` on the standard grid: side margins 66, content
width 828, 12 columns of 47 with 24 gutters, title placeholder at the top,
content zone 144–486, footer zone 500–529. Columns:

| Split | left / width |
|---|---|
| 2 | 66/402 · 492/402 |
| 3 | 66/260 · 350/260 · 634/260 |
| 4 | 66/189 · 279/189 · 492/189 · 705/189 |
| 2/3 + 1/3 | 66/544 · 634/260 |
| 5 equal cells | 66/146.4 · 236.4 · 406.8 · 577.2 · 747.6 (gutter 24) |

For a blank deck that wants more room, use margins 48: 12 columns of 50 with 24
gutters; 2 columns 48/420 · 492/420; 3 columns 48/272 · 344/272 · 640/272.
Use one grid per deck.

Text boxes sit on column lines (their words start 7.2 pt in, like the title's).
Text that must line up with an icon or a card's inner padding at x goes at
x − 7.2. Sizes follow the slide-design type scale; nothing below 16 pt.

Tools named per pattern; call sequences are in the ppt-mcp-workflow skill's
cookbook. Every content pattern keeps its headline in the title placeholder
(`title_only` layout).

---

## 1. Title slide

Use the template's `title` layout. If it is the plain default, a stronger
left-aligned version:

| Element | Box | Type |
|---|---|---|
| Accent bar | 66, 176, 64, 6 | `accent1` fill, no line |
| Title | 66, 192, 828, 120 | 44 pt bold, `dark1`, left, anchor bottom |
| Subtitle | 66, 324, 828, 72 | 24 pt `dark2` (audience · date) |
| Logo (optional) | right edge at 894, top 470, height ≤ 40 | — |

Tools: `ppt_add_slide` (`layout_name: "title"`), `ppt_set_placeholder_text`
(`placeholder_type` `"title"` and `"subtitle"`), `ppt_update_shape` to move the placeholders,
`ppt_add_shape` for the bar.

## 2. Agenda

| Element | Box | Type |
|---|---|---|
| Row i (0-based), n items | top = 160 + i·p, p = min(76, 320/n), height p − 12 | — |
| Number | 66, row, 80, h | 32 pt bold `accent1` ("01") |
| Item | 162, row, 732, h | 24 pt `dark1`, anchor middle |
| Hairline between rows | x 66 → 894 at row bottom + 6 | 0.75 pt, `light2` |

Highlight the current section on repeated agenda slides: current item `dark1`
bold, the rest `dark2`. Tools: `ppt_add_textbox` with `vertical_anchor`,
`ppt_add_line`, `ppt_duplicate_slide` for each repeat.

## 3. Section divider

| Element | Box | Type |
|---|---|---|
| Background | whole slide | `ppt_set_slide_background` solid, accent hex |
| Number | 66, 150, 400, 110 | 96 pt bold `light2` ("02") |
| Section title | 66, 270, 828, 72 | 40 pt bold white |
| One-line purpose | 66, 350, 828, 40 | 20 pt white |

Use the `section_header` layout so the title is a real title. Check contrast
(white on accent ≥ 4.5:1; see color reference).

## 4. Executive summary (three findings)

| Element | Box | Type |
|---|---|---|
| Row i (0..2) | top 160 + i·104, height 88 | — |
| Label | 66, row, 189, 88 | 24 pt bold `accent1`, anchor top |
| Finding | 279, row, 615, 88 | 20 pt `dark1`, 2 lines max |
| Divider | x 66 → 894 at row + 96 | 0.75 pt `light2` (not after last) |

Each finding is a sentence with its number: 「在庫回転：1.4倍(拠点集約による)」.

## 5. Big number

| Element | Box | Type |
|---|---|---|
| Number | 66, 176, 828, 150 | 120 pt bold `accent1`, centred, anchor middle |
| Meaning | 186, 340, 588, 64 | 24 pt `dark2`, centred |
| Source | 66, 500, 828, 28 | 16 pt `dark2`, left |

One number per slide. Units small and attached: 「−41%」, "¥7,300".

## 6. Two columns / comparison

| Element | Box | Type |
|---|---|---|
| Column header | 66, 152, 402, 56 · 492, 152, 402, 56 | 24 pt bold; filled band `light2`, or `accent1` with white text on the recommended side |
| Body | 66, 224, 402, 262 · 492, 224, 402, 262 | 20 pt, ≤ 4 short lines or bullets |

Same rows on both sides, in the same order, so the eye compares across.
Tools: `ppt_add_shape` (band with text, `align`), `ppt_add_textbox`;
`ppt_set_slide_layout` to `comparison` if the template has a good one.

## 7. Three cards

| Element | Box (card at x ∈ 66, 350, 634) | Type |
|---|---|---|
| Card | x, 168, 260, 248 | `light2` fill, no line, `corner_radius_pt` 10; height 288 for a 4-line body |
| Icon | x+24, 192, 48, 48 | `accent1`, one icon style |
| Heading | x+16.8, 256, 226.4, 44 | 24 pt bold `dark1` |
| Body | x+16.8, 308, 226.4, 124 | 18 pt `dark2`, ≤ 3 lines |

Tools: `ppt_set_default_shape_style` then three `ppt_add_shape`,
`ppt_search_icons` + `ppt_add_svg_icon`, `ppt_add_textbox`,
`ppt_batch_apply_formatting` for restyling all cards. For four cards use the
4-column split and drop body text to 2 lines.

## 8. KPI row (four numbers)

| Element | Box (x ∈ 66, 279, 492, 705) | Type |
|---|---|---|
| Number | x, 224, 189, 88 | 64 pt bold, `accent1` for the one that matters, `dark1` for the rest |
| Label | x, 320, 189, 32 | 18 pt `dark2`, ≤ 9 characters |
| Delta / note | x, 356, 189, 56 | 16 pt `dark2`, ≤ 10 characters a line |

Left-align all four; equal widths so `uneven_sizes` stays quiet. The label sits
8 pt under its number and the note right under the label, so each column
reads as one unit; the block is centred in the content zone.

## 9. Image + text (in grid)

| Element | Box | Type |
|---|---|---|
| Text | 66, 160, 402, 300 | 20–24 pt, 3–4 short paragraphs |
| Picture | 492, 144, 402, 342 | `ppt_crop_picture` `crop_fit: "shape"`, optional `crop_shape: "rounded_rectangle"` + `corner_radius_pt` 10 |

Swap sides for variety, but keep the title where it is. The template's
`picture_with_caption` layout is the alternative.

## 10. Full-bleed photo

| Element | Box | Type |
|---|---|---|
| Picture | 0, 0, 960, 540 | `zorder: "back"`, `crop_fit: "shape"` |
| Overlay | 0, 0, 960, 540 | black, `fill_transparency` 0.4–0.6, `zorder: "behind_text"` |
| Headline | title placeholder | 40 pt bold white |
| Caption (optional) | 66, 440, 828, 40 | 18 pt white |

Alternative to a full overlay: a solid band 0, 360, 960, 180 at 0.2
transparency under bottom-placed text. Write the title text before adding the
overlay (`behind_text` needs text to sit under).

## 11. Process steps (four)

| Element | Box (x ∈ 66, 279, 492, 705) | Type |
|---|---|---|
| Step circle | x+7.2, 216, 48, 48 | `oval`, `accent1` fill, number 20 pt bold white, centred |
| Connector | from x+63.2 to next x−0.8, y 240 | `ppt_add_line`, 1.5 pt `dark2` (or `ppt_add_connector` between circles) |
| Step name | x, 280, 189, 40 | 24 pt bold, ≤ 7 characters |
| Description | x, 328, 189, 120 | 18 pt `dark2`, ≤ 3 lines of 9 characters |

The circles sit 7.2 pt in so their left edge lines up with the words below.

Three steps: 3-column split; five: 5-cell split with circles 40 pt. A chevron
row (`chevron` shapes, one per column, 189 × 64) also works for ≤ 5 steps with
2–4 word labels.

## 12. Timeline (five milestones)

| Element | Box | Type |
|---|---|---|
| Axis | `ppt_add_line` 66,260 → 894,260 | 2 pt `dark2` |
| Dot i | centre cᵢ = 139.2 + i·170.4 (139.2, 309.6, 480, 650.4, 820.8); box cᵢ−8, 252, 16, 16 | `oval`; `accent1` for "now", `dark2` others |
| Date | cell left, 204, 146.4, 36 | 20 pt bold, centred |
| Description | cell left, 284, 146.4, 120 | 18 pt `dark2`, centred, ≤ 3 lines |

Cell lefts: 66, 236.4, 406.8, 577.2, 747.6. Past in `dark2`, the future in a
lighter tone, today in accent.

## 13. Chart + takeaway

| Element | Box | Type |
|---|---|---|
| Chart | 66, 144, 544, 342 | greys plus one accent series, direct labels, no legend |
| Key number | 634, 168, 260, 64 | 40–48 pt bold `accent1` |
| Explanation | 634, 240, 260, 200 | 20 pt `dark1`, why + so what |
| Source | 66, 500, 828, 28 | 16 pt `dark2` |

Headline states what the chart proves. See data-viz reference.

## 14. Table

| Element | Box | Type |
|---|---|---|
| Table | 66, 168, 828, rows × 52 (header 48) | `ppt_add_table` with `col_widths`, `row_heights` |
| Header row | — | 18–20 pt bold, `light2` fill or bottom rule 1.5 pt |
| Body cells | — | 18–20 pt; numbers right-aligned; text left |
| Highlight | recommended column or row | light accent tint fill, bold |
| Note | 66, 500, 828, 28 | 16 pt `dark2` |

≤ 6 rows × 5 columns. Horizontal hairlines only (`ppt_set_table_borders`
`sides: ["bottom"]`, 0.75 pt).

## 15. Quote / voice of customer

| Element | Box | Type |
|---|---|---|
| Quote mark | 66, 150, 64, 96 | "“" 96 pt `accent1` |
| Quote | 138, 168, 692, 200 | 28 pt `dark1`, line spacing 1.2 |
| Attribution | 138, 384, 692, 40 | 18 pt `dark2`: 「— 物流部長 A氏(2026年10月 インタビュー)」 |

The title states what the quote proves; the quote is evidence, not the message.

## 16. Closing: decision and next steps

| Element | Box | Type |
|---|---|---|
| Ask (title) | title placeholder | 「12月20日までにB案の承認をお願いします」 |
| Column heads | 66/402 「アクション」 · 492/189 「担当」 · 705/189 「期限」 at top 160, h 36 | 18 pt bold `dark2` |
| Rows (≤ 4) | top 204 + i·64, height 52 | 20 pt `dark1` |
| Rules | x 66 → 894 under each row | 0.75 pt `light2` |

End on the ask, not on "ご清聴ありがとうございました". If a thank-you slide is
required, put the ask and contact on it.
