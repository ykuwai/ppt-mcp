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
| What share is one part of the whole? | "pie" with 2 to 6 parts ("Pies" below), or a single "bar_stacked" |
| Several series over the same categories | "column" with the series side by side |
| Do two quantities move together? | "scatter" ("Scatter" below) |

No 3D, no radar, no pie with more than six slices: fold the smallest into 「その他」.
Bars start at zero: a bar's length is its value, and a value axis cut at 80
makes 90 look twice 85. A line chart may start above zero when the change is
the point; then the axis labels show where it starts.

### Place it

| Element | Box | Style |
|---|---|---|
| Chart | 36, 168, 584, 332 | `ppt_add_chart`, then `ppt_set_chart_data` |
| Chart heading (optional) | 36, 168, 584, 28 | text box, margins 0, 16 bold `dark1`, centred over the chart; the chart then starts at 200 |
| Side panel | 644, 168, 280, 332 | rectangle, the card colour, no line |
| Side label | 668, 200, 232, 32 | text box, margins 0, 20 bold `dark1`: the panel's heading, a size above its text (「2025年度の死亡者数」) |
| Side number | 668, 240, 232, 72 | text box, margins 0, 48 bold `accent1`, unit at 24 with `ppt_format_text_range` |
| Side text | 668, 324, 232, 152 | text box, margins 0, 16 `dark1`, two to four lines, broken at phrases with `\u000b` |
| Source | 36, 508, 780, 20 | text box, margins 0, 12 `dark2`, left-aligned, clear of the slide number at the right (「※出典 厚生労働省 人口動態統計」) |

Without a side panel the chart takes 36, 168, 888, 332.

Chart pages in a row do not all take the side panel (patterns.md, "Vary the
pages"). The other forms: the chart full width with a callout on the bar or
point in focus ("Draw the point onto it"); two small charts side by side,
36, 168, 432, 300 and 492, 168, 432, 300, each with its heading, for two
questions on one subject; or the one number as a big number page with the
chart left out (pages.md, "Big number page").

### Make it quiet

1. `ppt_format_chart` with `has_legend` false and `has_title` false: a chart
   of one series otherwise shows its series name above it. Name the series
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
6. Two series compared (before and after, plan and actual): the one before
   #BFBFBF, the one the lead is about in the accent, data labels on both.
   Keep the legend here, `legend_position` "top", `legend_font_size` 16:
   two colours need their names, and the top is where the eye starts.
7. A chart draws Japanese in the theme's font for Japanese, not in the font
   set on the text. `ppt_set_default_fonts` with `east_asian` sets it; do
   that before the first chart. `ppt_check_layout` reports `chart_font`
   when a chart is still in another font (often 游ゴシック).

To make one bar of a single series stand out, colour the bars one by one:
`ppt_set_chart_series` `point_colors`, #D9D9D9 for each bar and the accent
for the one in focus. Labels are set for the whole series, so either label
every bar (`data_label_position` "outside_end", `data_label_color`
"#666666") or none and say the focus value in the lead.

To label only the focus bar, split it into two series over the same
categories, the focus value in one and the others in the other, each with
`null` where it has no value (`ppt_set_chart_data` `values`; a zero would
print a "0" label on every other bar), and use "column_stacked": the focus
series in the accent with its label inside the bar (`data_label_position`
"inside_end", `data_label_color` "#FFFFFF", `data_label_bold` true,
`data_label_font_size` 18), the other series in #D9D9D9 with none. A
stacked chart cannot put a label above its bar; for that, a text box (18
bold `accent1`, centred on the bar, 8 pt above its top), measured on the
preview.

### Scatter

A scatter answers whether two quantities move together. `ppt_add_chart`
"scatter"; in `ppt_set_chart_data` the categories are the x values and each
series the y values.

1. The points in focus in a second series over the same x values, `null`
   where a point is not in it: that series in the accent, the rest #BFBFBF
   (`ppt_set_chart_series` `color`).
2. Name both axes with `ppt_format_chart_axis` `title`, the unit in it
   (「訪問回数（回）」「受注金額（万円）」). The axes may start above zero:
   there are no bar lengths to read.
3. Labels on a scatter can only sit at the point: name the points in focus
   with text boxes measured on the preview, 16 bold `accent1`, 8 pt from the
   point.
4. A trend line only when the lead claims the trend; the side text says that
   a relation is not a cause when the audience might read it as one.

### Pies

A pie answers one question: how big is this part of the whole. Write on it;
never make the reader match colours to a legend.

1. `ppt_format_chart` `has_legend` false, `has_title` false.
2. One call to `ppt_set_chart_series`: `point_colors` with the part in focus
   in the accent and every other part #BFBFBF (one grey: the parts that are
   not the point do not need telling apart), `point_line_color` "#FFFFFF"
   for a white line between slices.
3. Order the data so the slice in focus starts at 12 o'clock or ends there:
   PowerPoint draws the first part from 12 o'clock, clockwise.

Then label by how many parts there are:

- **Two or three parts**: the name and the share inside each slice, large.
  PowerPoint wraps a label at about a fifth of the chart's width, so a name
  inside must be four characters or fewer (「手作業」「アプリ」); longer names go
  outside as for four to six parts.
  `show_data_labels` true, `data_label_contents` ["category_name",
  "percentage"], `data_label_position` "center", `data_label_color`
  "#FFFFFF", `data_label_bold` true, `data_label_font_size` 24. On the grey
  slices the white is soft on purpose: the accent slice is the one to read.
- **Four to six parts**: the share inside (`data_label_contents`
  ["percentage"], "center", white, bold, 20), the names outside with
  leader lines drawn as shapes, because PowerPoint draws its own leader
  lines only now and then. Measure the pie's centre (cx, cy) and radius R
  once on the preview (`pixels_per_point`). For a slice whose middle is at
  angle θ, clockwise from 12 o'clock: a dot ("oval" 6) at
  (cx + 0.8R·sin θ, cy − 0.8R·cos θ), #8C8C8C. A leader is straight or
  clearly bent, never nearly straight: when the slice's middle lies within
  30° of 3 or 9 o'clock, one level line from the dot outward, past the
  pie's edge; otherwise a line from the dot out to
  (cx + 1.15R·sin θ, cy − 1.15R·cos θ), which then bends by 30° or more,
  then 40 pt level, outward, 1 pt
  #8C8C8C, paler than the names so the lines lead without being read, yet
  dark enough to show on a #BFBFBF slice (#A6A6A6 nearly vanished there); the
  dot clear of the share printed in the slice (move it along the slice's
  middle if the two touch); the name standing on the level part of the line, 4 above it,
  left-aligned from its left end (the outer end on the left side, the elbow
  on the right). The name of the part in focus 24 bold `accent1`, the others
  16 `dark1`; widen the level part to fit the name, and keep the name 4 pt
  clear of the elbow.
- A slice under 15 % cannot hold a 20 pt share: fold it into 「その他」, or
  write its share after its name outside. Order the parts so no slice's
  middle falls near 12 or 6 o'clock, where a leader would run off the top
  or bottom of the object area.
- Beside the pie, a callout or the side panel says what the slice means
  (「営業担当が買い手に与える影響はほとんどない」), not the number again.

### Draw the point onto it

One or two marks at most, in the accent or #A6A6A6, and often none: a
highlighted bar with its number is already the point. Add a mark only when
the lead says something the bars cannot show alone.

- an arrow shape ("right_arrow", rotated) from the old value to the new one,
  pale (#D9D9D9) when the change is the context, accent when it is the point;
- a callout (white rectangle and a small white triangle) with the number and
  four or five words, pointing at the bar or point;
- a pale band (#E8F4FD rectangle, `zorder` "back") behind the period the lead
  talks about.
- rarely, for growth that is the whole point of the deck and that the bars
  alone do not show, a bold rising arrow over the bars. Most growth charts
  need none: the highlighted last bar and the number above it say it. Draw
  it on at most one chart in a deck, never by habit. The arrow is a thick
  line (`ppt_add_line` from above the first bar's top to above the last
  one's, weight 8 to 12, `accent1` at `transparency` 0.2 to 0.4) ending in
  `end_arrow` "stealth" (`ppt_format_connector`, `end_arrow_length` "long",
  `end_arrow_width` "wide"), with the growth (「2.3倍」) right above the
  last bar, 24 bold `accent1`. It replaces the bar label, not adds to it.
  When growth speeds up, a curved arrow that steepens toward the end says so
  better than a straight one (an "arc" or freeform, the same weight and head).

Text placed on a chart goes on the mark it belongs to, measured, not guessed:
read the bar's (or point's) left, right and top on the preview
(`pixels_per_point`), centre the text box on the bar with the text centred,
its bottom 4 to 8 above the bar's top. An arrow pointing at it stops 12 or
more short of it; `ppt_check_layout` reports a head drawn on the text.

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
