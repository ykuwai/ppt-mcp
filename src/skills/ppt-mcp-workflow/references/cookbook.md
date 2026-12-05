# ppt-mcp cookbook: task → calls

Every recipe is written for catalog mode (`ppt_run_steps`). In full mode, call
each step's tool directly with the same `params`. Pass `presentation` on every
call (shown once as `"presentation": "Q3.pptx"`, omitted afterwards for
brevity). Run `ppt_describe(names=[...])` once for any tool you have not used
yet in this session.

Coordinates assume a 960×540 pt slide and the standard grid of the
slide-design skill: side margins 66, content width 828, gutter 24, content
area top 144 to bottom 486. Check the size with `ppt_get_presentation_info`
first and rescale if it differs.

Text boxes sit on the column lines like every other shape; their words start
7.2 pt inside (the default inset), exactly as the title placeholder's do. Only
when text must line up with a non-text edge at x, such as an icon or the inner
padding of a card, put the box at x − 7.2.

## Contents

1. Start a new deck
2. Open and understand an existing deck
3. Title slide
4. Section divider
5. Bulleted slide in the body placeholder
6. Row of three cards with icons
7. Big number (KPI) slide
8. Chart with a takeaway
9. Table
10. Full-bleed photo with headline
11. Convert a bullet slide into another layout, in place
12. Restyle a whole deck
13. Repeat a slide pattern
14. Speaker notes
15. Final check and export
16. Edit in place

## 1. Start a new deck

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_create_presentation", "params": {"preset": "16:9"}},
  {"tool": "ppt_save_presentation_as", "params": {"file_path": "/Users/me/Documents/提案書.pptx"}},
  {"tool": "ppt_get_presentation_info", "params": {}}
]})
```

Then activate by name and keep `full_name` for `presentation`:

```json
ppt_run({"tool": "ppt_activate_presentation", "params": {"presentation_name": "提案書.pptx"}})
```

Set the look once, before any content (values: slide-design skill):

```json
ppt_run_steps({"presentation": "提案書.pptx", "steps": [
  {"tool": "ppt_set_default_fonts", "params": {"latin": "Segoe UI", "east_asian": "BIZ UDPゴシック"}},
  {"tool": "ppt_set_theme_colors", "params": {"dark1": "#1F2937", "light1": "#FFFFFF", "dark2": "#4B5563", "light2": "#F3F4F6", "accent1": "#1D4ED8", "accent2": "#B45309"}},
  {"tool": "ppt_list_layouts", "params": {}}
]})
```

On macOS use `"latin": "Helvetica Neue", "east_asian": "Hiragino Sans"`.
Once the slides are added, run `ppt_set_default_fonts` again and check a title
with `ppt_get_text`: titles of a template can keep their own font (on macOS,
游ゴシック Light). Format every title once, in the skeleton call:

```json
{"tool": "ppt_format_text", "params": {"slide_index": 2, "shape_name_or_index": "Title 1", "font_size": 40, "bold": true, "color": "dark1"}}
```
From a corporate template instead: `ppt_list_templates`, then
`ppt_create_presentation` with `template_path`, and keep its colours and fonts.

## 2. Open and understand an existing deck

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_open_presentation", "params": {"file_path": "/Users/me/Documents/Q3.pptx"}},
  {"tool": "ppt_get_presentation_info", "params": {}},
  {"tool": "ppt_get_all_text", "params": {}},
  {"tool": "ppt_list_layouts", "params": {}},
  {"tool": "ppt_check_layout", "params": {}}
]})
```

For one slide in detail: `ppt_get_slide_info`, `ppt_list_shapes`,
`ppt_list_placeholders`, `ppt_get_slide_preview`. Do not edit before you know
which layouts and placeholders the template offers.

## 3. Title slide

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_add_slide", "params": {"layout_name": "title", "position": 1}},
  {"tool": "ppt_set_placeholder_text", "params": {"slide_index": "$prev.slide_index", "placeholder_type": "title", "text": "物流コストを3年で20%削減する"}},
  {"tool": "ppt_set_placeholder_text", "params": {"slide_index": "$1.slide_index", "placeholder_type": "subtitle", "text": "2026年度 経営会議\u000b経営企画部 2026年12月"}}
]})
```

`title` falls back to the centre title and `subtitle` to the body placeholder,
so this works on most templates. `\u000b` is the soft line break (`\v`)
written in JSON.

## 4. Section divider

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_add_slide", "params": {"layout_name": "section_header", "position": 5}},
  {"tool": "ppt_set_placeholder_text", "params": {"slide_index": "$prev.slide_index", "placeholder_type": "title", "text": "02  現状の課題"}},
  {"tool": "ppt_list_placeholders", "params": {"slide_index": "$1.slide_index"}}
]})
```

Fill or delete (`ppt_delete_shape`) any remaining placeholder the list shows.

## 5. Bulleted slide in the body placeholder

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_add_slide", "params": {"layout_name": "text"}},
  {"tool": "ppt_list_placeholders", "params": {"slide_index": "$prev.slide_index"}}
]})
```

Read the body's index (an Object placeholder on "Title and Content"), then:

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_set_placeholder_text", "params": {"slide_index": 6, "placeholder_type": "title", "text": "3つの施策で納期遅延を半減できる"}},
  {"tool": "ppt_set_placeholder_text", "params": {"slide_index": 6, "placeholder_index": 2, "text": "倉庫を2拠点に集約する\n配送ルートを毎日再計算する\n欠品予測を週次から日次へ"}},
  {"tool": "ppt_set_paragraph_format", "params": {"slide_index": 6, "shape_name_or_index": "$2.placeholder_name", "line_spacing": 1.1, "space_after": 12}}
]})
```

Three to five bullets of one line each. More than that is a different pattern
(slide-design skill).

## 6. Row of three cards with icons

Columns: left 66 / 350 / 634, width 260. Cards top 168, height 248 (288 when
the body runs to four lines).

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_add_slide", "params": {"layout_name": "title_only", "position": 4}},
  {"tool": "ppt_set_placeholder_text", "params": {"slide_index": "$prev.slide_index", "placeholder_type": "title", "text": "導入効果は3つの領域に現れる"}},
  {"tool": "ppt_set_default_shape_style", "params": {"fill_color": "light2", "fill_type": "solid", "line_visible": false}},
  {"tool": "ppt_add_shape", "params": {"slide_index": 4, "shape_type": "rounded_rectangle", "left": 66,  "top": 168, "width": 260, "height": 248, "corner_radius_pt": 10}},
  {"tool": "ppt_add_shape", "params": {"slide_index": 4, "shape_type": "rounded_rectangle", "left": 350, "top": 168, "width": 260, "height": 248, "corner_radius_pt": 10}},
  {"tool": "ppt_add_shape", "params": {"slide_index": 4, "shape_type": "rounded_rectangle", "left": 634, "top": 168, "width": 260, "height": 248, "corner_radius_pt": 10}},
  {"tool": "ppt_search_icons", "params": {"query": "speed", "max_results": 5}}
]})
```

Pick icon names from the search, then per card (x = card left):

```json
{"tool": "ppt_add_svg_icon", "params": {"slide_index": 4, "icon_name": "speed", "left": 90, "top": 192, "width": 48, "height": 48, "color": "accent1", "style": "rounded"}},
{"tool": "ppt_add_textbox", "params": {"slide_index": 4, "left": 82.8, "top": 256, "width": 226.4, "height": 44, "text": "リードタイム −35%", "font_size": 24, "bold": true, "font_color": "dark1"}},
{"tool": "ppt_update_shape", "params": {"slide_index": 4, "shape_name": "$prev.shape_name", "name": "card1_head"}},
{"tool": "ppt_add_textbox", "params": {"slide_index": 4, "left": 82.8, "top": 308, "width": 226.4, "height": 124, "text": "出荷判断を自動化し、受注から出荷までを2.3日から1.5日に短縮", "font_size": 18, "font_color": "dark2"}}
```

Repeat with x = 350 and 634 (icon left x+24, text left x+16.8), naming the
headings `card2_head` and `card3_head`. Then
`ppt_check_layout` for the slide. `uneven_sizes` or `uneven_spacing` findings
mean a coordinate slipped; apply the `fix` it gives.

## 7. Big number (KPI) slide

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_add_slide", "params": {"layout_name": "title_only"}},
  {"tool": "ppt_set_placeholder_text", "params": {"slide_index": "$prev.slide_index", "placeholder_type": "title", "text": "新規顧客の獲得単価は前年から4割下がった"}},
  {"tool": "ppt_add_textbox", "params": {"slide_index": "$1.slide_index", "left": 66, "top": 176, "width": 828, "height": 150, "text": "−41%", "font_size": 120, "bold": true, "font_color": "accent1", "align": "center", "vertical_anchor": "middle"}},
  {"tool": "ppt_add_textbox", "params": {"slide_index": "$1.slide_index", "left": 186, "top": 340, "width": 588, "height": 64, "text": "CAC 12,400円 → 7,300円(2025年度上期比)", "font_size": 24, "font_color": "dark2", "align": "center"}}
]})
```

## 8. Chart with a takeaway

Chart in the 2/3 column (left 66, width 544); takeaway text box in the 1/3 column (left 634, width 260).

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_add_slide", "params": {"layout_name": "title_only"}},
  {"tool": "ppt_set_placeholder_text", "params": {"slide_index": "$prev.slide_index", "placeholder_type": "title", "text": "東日本だけが計画を下回っている"}},
  {"tool": "ppt_add_chart", "params": {"slide_index": "$1.slide_index", "chart_type": "bar", "left": 66, "top": 144, "width": 544, "height": 342}},
  {"tool": "ppt_set_chart_data", "params": {"slide_index": "$1.slide_index", "shape_name_or_index": "$prev.shape_name", "categories": ["北海道", "東日本", "中部", "西日本", "九州"], "series": [{"name": "計画比(%)", "values": [104, 87, 101, 108, 103]}]}},
  {"tool": "ppt_format_chart", "params": {"slide_index": "$1.slide_index", "shape_name_or_index": "$3.shape_name", "has_legend": false}},
  {"tool": "ppt_format_chart_axis", "params": {"slide_index": "$1.slide_index", "shape_name_or_index": "$3.shape_name", "axis": "value", "min_scale": 0, "number_format": "0\"%\""}},
  {"tool": "ppt_set_chart_series", "params": {"slide_index": "$1.slide_index", "shape_name_or_index": "$3.shape_name", "series_index": 1, "color": "#9CA3AF", "show_data_labels": true}},
  {"tool": "ppt_add_textbox", "params": {"slide_index": "$1.slide_index", "left": 634, "top": 168, "width": 260, "height": 200, "text": "東日本 87%\n大口2社の発注延期が主因。1月に回復見込み", "font_size": 20, "font_color": "dark1"}}
]})
```

`$3.shape_name` is used after `ppt_set_chart_data` because on Windows that call
swaps in a copy under the same name. To colour one bar differently, see the
slide-design skill's data-viz reference (two-series trick). On macOS, set data
and format before any animation; without the VBA add-in `ppt_format_chart`
refuses `chart_style` there.

## 9. Table

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_add_slide", "params": {"layout_name": "title_only"}},
  {"tool": "ppt_set_placeholder_text", "params": {"slide_index": "$prev.slide_index", "placeholder_type": "title", "text": "B案はコストと導入期間の両方で優れる"}},
  {"tool": "ppt_add_table", "params": {"slide_index": "$1.slide_index", "rows": 4, "cols": 4, "left": 66, "top": 168, "width": 828, "col_widths": [228, 200, 200, 200], "row_heights": [48, 52, 52, 52]}},
  {"tool": "ppt_set_table_data", "params": {"slide_index": "$1.slide_index", "shape_name_or_index": "$prev.shape_name", "data": [["", "A案", "B案", "C案"], ["初期費用", "4,200万円", "2,800万円", "3,500万円"], ["導入期間", "9か月", "5か月", "7か月"], ["年間運用費", "600万円", "550万円", "700万円"]], "bold_first_row": true}}
]})
```

Then style: header row fill and text with `ppt_set_table_cell` (`fill_color`,
`color`, `alignment`), numbers right-aligned, the recommended column
highlighted with a light accent fill, thin horizontal rules only via
`ppt_set_table_borders` (`sides: ["bottom"]`, `weight: 0.75`, `color` hex).
`ppt_set_table_style` refuses on macOS without the VBA add-in; style cells
instead.

## 10. Full-bleed photo with headline

Order matters: `zorder: "behind_text"` places a shape just below the lowest
shape that already has text, so write the title first.

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_add_slide", "params": {"layout_name": "title_only"}},
  {"tool": "ppt_set_placeholder_text", "params": {"slide_index": "$prev.slide_index", "placeholder_type": "title", "text": "現場の待ち時間が最大のムダだった"}},
  {"tool": "ppt_add_picture", "params": {"slide_index": "$1.slide_index", "file_path": "/Users/me/Pictures/warehouse.jpg", "left": 0, "top": 0, "width": 960, "height": 540, "zorder": "back"}},
  {"tool": "ppt_crop_picture", "params": {"slide_index": "$1.slide_index", "shape_name_or_index": "$prev.shape_name", "crop_fit": "shape"}},
  {"tool": "ppt_add_shape", "params": {"slide_index": "$1.slide_index", "shape_type": "rectangle", "left": 0, "top": 0, "width": 960, "height": 540, "fill_color": "#000000", "fill_transparency": 0.45, "line_visible": false, "zorder": "behind_text"}},
  {"tool": "ppt_format_text", "params": {"slide_index": "$1.slide_index", "shape_name_or_index": "$2.placeholder_name", "color": "#FFFFFF"}}
]})
```

Stack, bottom to top: picture, overlay, title (verify with `ppt_list_shapes`).
`ppt_check_layout` measures contrast against the photo itself; lower
`fill_transparency` toward 0.3 (a darker overlay) if it reports `low_contrast`. `crop_fit: "shape"`
crops the image to the box it is drawn in, so it fills it undistorted; a
stretched picture is reported. A gradient overlay
(`fill_type: "gradient"`) under a bottom-aligned headline keeps more of the
photo visible.

## 11. Convert a bullet slide into another layout, in place

1. `ppt_get_all_text` (`slide_indices: [7]`) to read the bullets.
2. `ppt_set_slide_layout` (`slide_index: 7`, `layout_name: "title_only"`). The
   answer names the filled body that has no place on the new layout, under
   `placeholders_left_over`.
3. Build the new pattern (e.g. recipe 6) from that text, then delete the
   leftover body shape if it is still on the slide (`ppt_delete_shape`).
4. `ppt_check_layout` (`slide_index: 7`).

To give several slides the look of a reference slide:
`ppt_set_slide_layout` (`slide_indices: [8, 9, 10]`, `like_slide_index: 7`).

## 12. Restyle a whole deck

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_set_theme_colors", "params": {"preset": "consulting"}},
  {"tool": "ppt_set_default_fonts", "params": {"latin": "Segoe UI", "east_asian": "BIZ UDPゴシック", "apply_to_existing": true}},
  {"tool": "ppt_list_fonts", "params": {}}
]})
```

Leftover hard-coded fonts: `ppt_replace_font` (`original_font: "游ゴシック"`,
`replacement_font: "BIZ UDPゴシック"`). Backgrounds for many slides at once:
`ppt_set_slide_background` (`slide_indices`, `fill_type: "solid"`, `color`).
Each of these reports what it broke across the deck in `layout_issues`; then run
`ppt_check_layout` with no `slide_index`.

## 13. Repeat a slide pattern

Build one slide fully, check it, then copy and retext:

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_duplicate_slide", "params": {"slide_index": 4, "insert_at": 5, "count": 2}},
  {"tool": "ppt_set_text", "params": {"slide_index": 5, "shape_name_or_index": "card1_head", "search_text": "リードタイム", "text": "在庫回転"}},
  {"tool": "ppt_set_placeholder_text", "params": {"slide_index": 5, "placeholder_type": "title", "text": "在庫は2拠点集約で1.4倍回る"}}
]})
```

`card1_head` is the name given in recipe 6; for shapes you did not name,
read names with `ppt_list_shapes`. `search_text` keeps the formatting. Duplicate titles are reported by the
deck-wide check until you retext them.

## 14. Speaker notes

```json
{"tool": "ppt_set_slide_notes", "params": {"slide_index": 3, "notes_text": "結論：東日本だけ未達。\n理由：大口2社の延期。\n次の一言：回復策は次のスライドで。"}}
```

Read back with `ppt_get_slide_notes`. Notes formatting affects print and PDF
only. Writing style: deck-storytelling skill.

## 15. Final check and export

```json
ppt_run_steps({"steps": [
  {"tool": "ppt_check_layout", "params": {}},
  {"tool": "ppt_check_typography", "params": {}},
  {"tool": "ppt_save_presentation", "params": {}},
  {"tool": "ppt_export_pdf", "params": {"file_path": "/Users/me/Documents/提案書.pdf"}}
]})
```

Use `local_dir` from `ppt_get_presentation_info` as the default folder. Images
of chosen slides: `ppt_export_images` (`output_dir`, `slide_indices`).

## 16. Edit in place

Deleting and rebuilding costs many calls and reproduces the same problems.

| Want | Call |
|---|---|
| Reword, keep formatting | `ppt_set_text` with `search_text` + `text` |
| Same wording everywhere | `ppt_find_replace_text` (`dry_run: true` first) |
| Move/resize | `ppt_update_shape` with `dleft`/`dtop`/`dwidth`/`dheight`; several with `shape_names`; whole slide with `all: true` + `exclude` |
| Restyle part of a text | `ppt_format_text_range` (`search_text`, or `ranges` + `base`) |
| Mixed sizes in one box | `ppt_set_text` with `runs` |
| Reorder / remove slides | `ppt_move_slide`, `ppt_delete_slide` (indices are current numbering) |
| Undo a bad step | `ppt_undo` (`times`) |

Name shapes you will touch again (`ppt_update_shape` `name`, e.g.
`"kpi_card_1"`). Indices shift when shapes are added; names do not.
