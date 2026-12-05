# Charts and tables

## Charts

A chart is the evidence for the lead sentence. The lead says what it shows
(「2025年度は前年より減ったが、がんによる死亡は増えている。」); the chart makes
that visible at a glance and nothing else.

### Choose by the question

| The question | Chart |
|---|---|
| How do a few quantities compare? | "column" (up to 6 categories) or "bar" (long names, up to 8) |
| How did it change over time? | "line" (many points) or "column" (up to 6 periods) |
| What share is one part of the whole? | "doughnut" with at most 4 parts, or a single "bar_stacked" |
| Several series over the same categories | "column" with the series side by side |

No 3D, no radar, no pie with more than four slices.

### Place it

| Element | Box | Style |
|---|---|---|
| Chart | 36, 168, 584, 332 | `ppt_add_chart`, then `ppt_set_chart_data` |
| Chart heading (optional) | 36, 168, 584, 28 | text box, margins 0, 16 bold `dark1`, centred over the chart; the chart then starts at 200 |
| Side panel | 644, 168, 280, 332 | rectangle, the card colour, no line |
| Side label | 668, 200, 232, 28 | text box, margins 0, 16 bold `dark2` (「2025年度の死亡者数」) |
| Side number | 668, 232, 232, 72 | text box, margins 0, 48 bold `accent1`, unit at 24 with `ppt_format_text_range` |
| Side text | 668, 316, 232, 160 | text box, margins 0, 16 `dark1`, two to four lines |
| Source | 36, 508, 780, 20 | text box, margins 0, 12 `dark2`, left-aligned, clear of the slide number at the right (「※出典 厚生労働省 人口動態統計」) |

Without a side panel the chart takes 36, 168, 888, 332.

### Make it quiet

1. `ppt_format_chart` with `has_legend` false and no `title`. Name the series
   in the chart heading, the side text or the lead instead.
2. Colour every series #D9D9D9 with `ppt_set_chart_series` `color`, then the
   one series the lead is about in the accent (a hex value: read it from
   `ppt_get_theme_colors`).
3. `show_data_labels` true on the series in focus only, with
   `data_label_font_size` 16 in the same call (the default 10 pt is too small).
4. `ppt_format_chart_axis`: `tick_label_font_size` 12 on both axes,
   `major_tick_mark` "none". Set `min_scale` 0 for bars and columns.
5. Gridlines cannot be removed with the tools; leave the template's light
   ones.

To make one bar of a single series stand out, split it into two series over
the same categories, the focus value in one and the others in the other,
each with `null` where it has no value (`ppt_set_chart_data` `values`; a
zero would print a "0" label on every other bar), and use
"column_stacked": the focus series in the accent, the other in #D9D9D9.
A stacked chart draws its labels inside the bars, in dark text that cannot
be read on the accent, and no tool moves or recolours them yet: leave the
labels off there and write the number above the bar in a text box (18 bold
`accent1`, centred on the bar, 8 pt above its top) or in a callout.

### Draw the point onto it

One or two marks at most, in the accent or #A6A6A6:

- an arrow shape ("right_arrow", rotated) from the old value to the new one,
  pale (#D9D9D9) when the change is the context, accent when it is the point;
- a callout (white rectangle and a small white triangle) with the number and
  four or five words, pointing at the bar or point;
- a pale band (#E8F4FD rectangle, `zorder` "back") behind the period the lead
  talks about.
- for growth that is the point, a bold rising arrow over the bars: a thick
  line (`ppt_add_line` from above the first bar's top to above the last
  one's, weight 8 to 12, `accent1` at `transparency` 0.2 to 0.4) ending in
  `end_arrow` "stealth" (`ppt_format_connector`, `end_arrow_length` "long",
  `end_arrow_width` "wide"), with the growth (「2.3倍」) beside its head,
  24 bold `accent1`. It replaces the bar label, not adds to it.

## Tables

Tables are for values someone will look up: plans, terms, specifications,
comparisons on fixed criteria. At most six rows and five columns on a page.

### Build

1. `ppt_add_table` with `rows`, `cols`, `left` 36, `top` 176, `width` 888,
   `col_widths` and `row_heights` (header 48, rows 48 to 56; with six rows, 44
   so the table ends above 500).
2. `ppt_set_table_data` with every cell's text.
3. `ppt_set_table_cell` per cell for fills and type: header cells and label
   cells first, then the column or row in focus.
4. `ppt_set_table_borders` over the whole table: `sides` ["top", "bottom",
   "left", "right"], `color` the page colour ("#F7F7F7" on the grey tone,
   "#FFFFFF" on the white tone, the deck's own background otherwise) and
   `weight` 3. The cells then read as tiles with gaps between them, and there
   are no grid lines.

### Style

| Cell | Fill (grey tone) | Fill (white tone) | Text |
|---|---|---|---|
| Header row | #8C8C8C; the column in focus `accent1` | the same | 16 bold white, centred |
| Label column | #F2F2F2 | #E6E6E6 | 16 bold `dark1`, left |
| Values | white | #F2F2F2 | 16 `dark1`; numbers right-aligned, short text centred, sentences left |
| The column or row in focus | white | #F2F2F2 | bold, `accent1` |

The value cells always differ from the page, so the gaps between them show.

- Merge cells that hold the same value (`ppt_merge_table_cells`); leave a
  cell empty rather than writing 「なし」 in every row.
- Marks ◎ ○ △ × are centred at 20 pt; put a short word under a mark only when
  the mark alone would mislead.
- Numbers: digits large, unit small, as everywhere; prices 「3,000円」 with the
  unit at 60 %.
- A table with only two columns of label and value is the "Label and value
  table" in the patterns: the label column in `accent1` with white text.
