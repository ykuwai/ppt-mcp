# Data on slides

A chart on a slide proves one sentence: the headline. Design it so that the
proof is visible in two seconds, from the back of the room.

## Choose by the question

| Question | Chart | `chart_type` |
|---|---|---|
| Which is bigger? (categories) | Horizontal bar, sorted | `bar` |
| How did it change over time? | Line (≥ 5 points) or column (≤ 6 periods) | `line`, `line_markers`, `column` |
| What is it made of? (≤ 4 parts) | 100% stacked bar, or one pie/doughnut | `bar_stacked`, `pie`, `doughnut` |
| How do parts change over time? | Stacked column | `column_stacked`, `column_stacked_100` |
| Do two measures relate? | Scatter | `scatter` |
| One number matters | No chart: big number pattern | — |
| Exact values to look up | Table | — |

Avoid 3-D (`3d_*`), radar and bubble on slides; they distort or need
explanation. More than 7 categories: group the tail into 「その他」.

## Build sequence

1. `ppt_add_chart` on the grid (2/3 column: 66, 144, 544, 342; full width:
   66, 144, 828, 342).
2. `ppt_set_chart_data`: `categories` and `series` (`[{"name": ..., "values":
   [...]}]`). Sort categories by value unless they have a natural order
   (time, process steps).
3. `ppt_format_chart`: `has_legend: false` when there is one series or you
   label directly; no `title` (the slide headline is the title).
4. `ppt_format_chart_axis` on `axis: "value"`: `min_scale: 0` for bars and
   columns; `major_unit` coarse enough for 3–5 gridlines; `number_format`
   such as `"#,##0"`, `"0%"`, `"0.0\"億円\""`.
5. `ppt_set_chart_series` per series: `color` (hex), `show_data_labels`,
   `line_weight` 2.5–3 pt for lines.
6. Add the takeaway and source as text boxes (16 pt and up).
7. `ppt_check_layout` (on Windows it also reports `chart_overlap`: labels on
   each other, legend or title on the plot) and a preview.

On macOS without the VBA add-in every chart edit recreates the chart through the
clipboard, and `ppt_set_chart_data` does so also when Excel is not installed
(same name and place, animations dropped, said in `warnings`): do
steps 2–5 before adding any animation.

## Highlight the one thing

- **Grey everything, colour one.** Context series `#9CA3AF` (or `dark2` hex),
  the series that proves the headline in the accent hex. One accent per chart.
- **One bar in a single-series chart.** Series colour is per series, so split
  the data into two series on a stacked chart (`bar_stacked` or
  `column_stacked`): series A holds every value except the highlighted one
  (0 there), series B holds only the highlighted value. Colour A grey, B
  accent; turn on data labels for B only and read the others from the axis.
- **Label directly.** Data labels on the highlighted series
  (`show_data_labels: true`) instead of a legend. For lines, a 16–18 pt text box
  in the series colour at the right end of each line (place it, then check the
  preview with `pixels_per_point`).
- **Annotate the why.** A short callout (text box + `ppt_add_line`) at the
  point that matters: 「大口2社の発注延期」.

## Remove chartjunk

- No 3-D, shadows, gradients, or background fills on the chart.
- No legend for one series; no chart title duplicating the headline.
- Fewer gridlines: a larger `major_unit`; never minor gridlines.
- Data labels or a value axis carry the numbers; avoid showing both at full
  weight.
- Round: 「1,234,567円」 becomes 「123万円」; one decimal at most.

## Readability

- Chart text should be 16 pt or more. Set `ppt_format_chart_axis`
  `tick_label_font_size: 16` and `ppt_format_chart` `legend_font_size: 16`
  (on macOS too). Make the chart large (≥ 544 pt wide) and put the numbers
  that matter in text boxes.
- Category labels short (≤ 6 Japanese characters or 12 Latin). Long labels →
  horizontal bar chart, which gives them room.
- Units once, in the axis `number_format` or in the subtitle line, not on every
  label.

## Pies and doughnuts

- ≤ 4 slices; biggest first, clockwise from 12 o'clock; the slice that matters
  in accent, the rest in greys.
- A doughnut with the key share as a big number text box in the centre (e.g.
  48 pt bold) reads faster than a legend.

## Tables

- Use for lookup and exact comparison, ≤ 6 rows × 5 columns per slide.
- `ppt_add_table` with `col_widths` summing to the box width; the first
  column wider for labels.
- Header: bold 18–20 pt, `light2` fill (`ppt_set_table_cell` `fill_color`) or a
  1.5 pt bottom rule.
- Body: 18–20 pt; numbers right-aligned (`alignment: "right"`), text left;
  identical decimals per column.
- Borders: horizontal hairlines only (`ppt_set_table_borders`
  `sides: ["bottom"]`, `weight: 0.75`, light grey hex); remove vertical lines
  (`sides: ["left", "right"]`, `visible: false`).
- Highlight the row or column that carries the message with an accent tint
  fill (e.g. #DBEAFE) and bold, not with a coloured border.
- `ppt_set_table_style` refuses on macOS without the VBA add-in; cell-level
  formatting works everywhere.

## KPI tiles

- Number 40–48 pt bold, label 16–18 pt beneath, optional delta 16 pt.
- Same width and top for all tiles in a row; left-aligned text.
- Colour only the KPI the headline is about.

## Diagrams

- Prefer simple shapes on the grid over SmartArt: they align to the grid and
  restyle with `ppt_batch_apply_formatting`. Use `ppt_add_smartart` (layouts
  from `ppt_list_smartart_layouts`) only for a standard org chart or cycle,
  then restyle it to the palette.
- Connect boxes with `ppt_add_connector` (`begin_shape`, `end_shape`,
  `connector_type: "elbow"` or `"straight"`) so lines stay attached when boxes
  move; one line weight (1.5–2 pt) and one arrow style.
