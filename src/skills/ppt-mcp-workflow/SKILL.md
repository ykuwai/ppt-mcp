---
name: ppt-mcp-workflow
description: "Drive a live PowerPoint through the ppt-mcp MCP server (ppt_* tools, normally reached through ppt_describe, ppt_run and ppt_run_steps) on Windows or macOS. Use whenever you create, read, edit, check, save or export a deck with ppt-mcp: activating the right presentation and passing `presentation`, calling tools in catalog mode with $prev references, filling layouts and placeholders, switching a slide's layout in place, batch formatting, acting on layout_issues and ppt_check_layout, previews, and reading macOS refusals. For how the slides should look, also load the slide-design skill."
---

# Driving ppt-mcp

ppt-mcp edits a PowerPoint that is open on the user's machine. Every change is
live and undoable only through PowerPoint's own undo, so work like a careful
human: read first, build one slide at a time, check, save.

## 1. Calling tools: catalog mode

By default the server lists three tools. Everything else is reached through them.

| Call | Use |
|---|---|
| `ppt_describe()` | One line per tool. Call once at the start of a task. |
| `ppt_describe(names=[...])` | Full description and argument schema. Call once for each tool before its first use; do not guess arguments. |
| `ppt_run(tool, params, presentation)` | Run one tool. |
| `ppt_run_steps(steps, presentation, stop_on_error=true)` | Run several tools in order in one call. Each step is `{"tool": ..., "params": {...}}`. |

```json
ppt_run_steps({
  "presentation": "/Users/me/Documents/Q3.pptx",
  "steps": [
    {"tool": "ppt_add_slide", "params": {"layout_name": "title_only", "position": 3}},
    {"tool": "ppt_set_placeholder_text", "params": {"slide_index": "$prev.slide_index", "placeholder_type": "title", "text": "解約率は3四半期連続で低下した"}},
    {"tool": "ppt_add_textbox", "params": {"slide_index": "$1.slide_index", "left": 66, "top": 150, "width": 402, "height": 300, "text": "…", "font_size": 20}}
  ]
})
```

Rules for steps:

- `presentation` sits next to `steps` (or next to `tool` in `ppt_run`), never
  inside `params`. A single step may carry its own `presentation`.
- A reference must be the whole string value: `"$prev.slide_index"` works,
  `"Slide $prev.slide_index"` does not. `"$2.shape_name"` is step 2's field;
  paths go deeper, e.g. `"$1.slides.0.slide_index"` (ppt_add_slide with
  `count > 1` answers a `slides` list instead of `slide_index`).
- A failing step (raised, or answered `{"error": ...}`) stops the run. Steps
  before it **have already landed**. Re-run only the failed step and the ones
  after it, or you will duplicate shapes.
- Text: `\n` is a paragraph break (new bullet). The soft line break `\v` has
  no JSON escape; write it `\u000b`.
- Unknown argument names are refused with the valid names listed. Read the
  message and correct the call; do not drop the argument silently.
- Build a slide's body in one `ppt_run_steps` call of 3–12 steps, then read
  every step's `layout_issues` before the next slide. Do not build several
  slides' bodies in one call. The exception is the skeleton: adding all slides
  and their titles in one call is fine (deck-storytelling skill).

If the server runs with `PPT_TOOL_MODE=full`, the same tools are listed by name:
call `ppt_add_slide` directly with `{"params": {...}, "presentation": "..."}`.

## 2. Start of a session

1. Find or make the deck: `ppt_list_presentations`, `ppt_open_presentation`
   (`file_path`), or `ppt_create_presentation` (`preset: "16:9"`, or
   `template_path` from `ppt_list_templates`).
2. `ppt_activate_presentation` (`presentation_name`). Keep the `full_name` it
   answers and pass it as `presentation` on **every** later call: the server is
   shared between conversations, and the activated deck can change under you.
   A new unsaved deck goes by the `name` that `ppt_create_presentation` answers.
3. New deck: `ppt_save_presentation_as` (`file_path`) right away, then use
   the `full_name` it answers as `presentation`. Save with
   `ppt_save_presentation` at every natural break.
4. `ppt_get_presentation_info`: slide size (do not assume 960×540; 4:3 is
   720×540), template, default fonts, accent colours, `local_dir` (default
   folder for anything you export).
5. Existing content: `ppt_get_all_text` (whole deck as pseudo-Markdown) and
   `ppt_list_layouts` (layout names and their placeholders).
6. Set the deck-wide look before the first shape: `ppt_set_default_fonts`
   (`latin`, `east_asian`) and, if the user has no brand theme,
   `ppt_set_theme_colors` (`preset`, `primary`, or individual slots). See the
   slide-design skill for values. Run `ppt_set_default_fonts` once more after
   the slides exist (`apply_to_existing` is on by default): a template's title
   placeholders can carry a font of their own, and on macOS slides added after
   the first call kept 游ゴシック Light in their titles. Check one title with
   `ppt_get_text` (`font_name_fareast`).

## 3. The build loop (one slide at a time)

1. Decide the slide's one message and its pattern (slide-design skill,
   layout-patterns reference). Fix the grid coordinates before the first shape.
2. Add the slide with the right layout: `ppt_add_slide` (`layout_name`, or
   `like_slide_index` to copy the look of an existing slide, `count` for
   several). `ppt_duplicate_slide` copies content too.
3. Put the headline in the title placeholder: `ppt_set_placeholder_text`
   (`placeholder_type: "title"`), then size it the same on every content
   slide: `ppt_format_text` (`font_size` 40, `bold: true`, `color: "dark1"`).
   Template titles are not bold; bold Hiragino Sans is drawn as W6.
4. Add body content on the grid: placeholders for plain text, or text boxes,
   shapes, tables, charts, icons for designed layouts.
5. Read each result's `layout_issues`. Each issue has a `fix` naming the call
   and values. Apply it before moving on.
6. `ppt_check_layout` (`slide_index`) when the slide is finished. Done means no
   issues, or only ones you intend. If the same finding survives two fixes,
   treat it as intended (white text on a photo, a designed overlap, a template
   graphic) and move on.
7. `ppt_get_slide_preview` (`slide_index`) if you can see images. The result
   gives `pixels_per_point`: multiply a point coordinate by it to find the spot
   in the image.
8. Save at the end of each slide or section.

Before calling the deck done: `ppt_check_layout` with no `slide_index` (also
compares titles across slides), `ppt_check_typography` for line breaks, a save.

## 4. Placeholders, text boxes and layouts

- **Titles always go in the title placeholder.** Use the `title_only` layout for
  designed content slides rather than `blank` plus a text-box title. Reasons:
  `ppt_get_all_text` reads only title placeholders as `#` headings; the deck
  checks `missing_title`, `duplicate_titles` and `inconsistent_titles` key off
  titles; the outline view and screen readers use them.
- Plain bulleted text: fill the body placeholder. On "Title and Content"
  layouts it is an Object placeholder, so `placeholder_type: "body"` will not
  find it: use `"object"`, or the `placeholder_index` that
  `ppt_list_placeholders` reports. Designed layouts (cards,
  columns, numbers): text boxes and shapes on a `title_only` slide.
- A placeholder you leave empty is reported as `empty_placeholder`. Fill it,
  delete it (`ppt_delete_shape`), or pick a layout without it.
- Layout names differ per template and language ('Title Only' / 'タイトルのみ').
  Friendly names (`title`, `text`, `title_only`, `blank`, `section_header`,
  `comparison`, `content_with_caption`, `picture_with_caption`,
  `two_column_text`) work everywhere; custom names come from `ppt_list_layouts`.

### Change the layout of an existing slide

`ppt_set_slide_layout` switches existing slides to another layout and keeps
their content, as PowerPoint's Layout button does. Give `slide_index` or
`slide_indices`, and exactly one of `layout_name` (plus optional
`design_index`), `layout` or `like_slide_index`. With `design_index`, the
name is that design's own (from `ppt_list_layouts`), never a friendly one:

```json
ppt_run({"tool": "ppt_set_slide_layout", "presentation": "Q3.pptx",
         "params": {"slide_indices": [4, 5, 6], "like_slide_index": 3}})
```

Each slide comes back under `slides` with `layout_before` and `layout_name`.
A filled placeholder the new layout has no place for stays where it was: it
is named under `placeholders_left_over` and in `warnings`, and
`layout_issues` reports what now overlaps. Move its text into the layout's
placeholder (`ppt_set_placeholder_text`) and delete it (`ppt_delete_shape`),
or pick another layout.

On macOS a template's own layout (a name that is not one of the friendly
ones, or `like_slide_index`) needs the VBA add-in; without it the call is
refused by argument and the friendly names still work. Only then, if no
friendly layout will do, add a slide on that layout (`ppt_add_slide` with
`layout_name`) and move the content across.

## 5. Edit in place

Deleting and rebuilding costs many calls and reproduces the same problems.
Reword with `ppt_set_text` `search_text` (keeps formatting), move with
`ppt_update_shape` `dleft`/`dtop` (several via `shape_names`), restyle spans
with `ppt_format_text_range`, and undo with `ppt_undo`. Name shapes you will
touch again (`ppt_update_shape` `name`): indices shift, names do not. Full
table in the cookbook ("Edit in place").

## 6. Consistent formatting in few calls

- `ppt_set_default_shape_style` before adding a series of cards: new shapes
  take that fill, line and font.
- `ppt_batch_apply_formatting`: `shapes` × `operations`. Each operation is
  `{"tool": ..., "params": {...}}`, the tool named without the `ppt_` prefix
  (`set_fill`, `set_line`, `set_shadow`, `set_glow`, `set_reflection`,
  `set_soft_edge`, `format_text`) and its params without `slide_index` or a
  shape: `{"slide_index": 4, "shapes": ["KPI 1", "KPI 2"], "operations":
  [{"tool": "format_text", "params": {"font_size": 64}}]}`.
- `ppt_copy_formatting` (`source_shape`, `target_shapes`) to match a shape.
- `ppt_set_slide_background` and `ppt_set_slide_transition` take `slide_indices`.
- `ppt_align_shapes` (≥2 shapes) and `ppt_distribute_shapes` (≥3) fix the
  few-point slips that `misaligned` and `uneven_spacing` report.

**Colours:** pass a theme name (`"accent1"`, `"dark1"`) where the tool accepts
it, so shapes follow the theme: `ppt_add_shape`, `ppt_add_textbox`,
`ppt_format_text`, `ppt_set_fill`, `ppt_set_line`, `ppt_set_table_cell`,
`ppt_add_svg_icon`. These take `#RRGGBB` only: `ppt_set_slide_background`,
`ppt_set_chart_series`, `ppt_set_table_borders`, `ppt_set_bullet`; read the hex
from `ppt_get_theme_colors`.

## 7. Fonts per platform

| Platform | Japanese | Latin | Headings |
|---|---|---|---|
| Windows | BIZ UDPゴシック | Segoe UI | bold |
| macOS | Hiragino Sans (ヒラギノ角ゴシック) | Helvetica Neue or Arial | Hiragino Sans W6 |

Avoid the Japanese-locale default 游ゴシック: thin and hard to read projected.
Segoe UI and BIZ UDPゴシック do not exist on macOS (BIZ UDGothic, without the P,
does). Check with `ppt_list_fonts` (`installed: true`). Set the pair once with
`ppt_set_default_fonts`; override per shape with `ppt_format_text`.

On macOS, `font_name` set to a Latin-only font leaves Japanese text in its old
font and returns a warning. Pass `font_name_fareast` (accepted by
`ppt_format_text`, `ppt_format_text_range`, `ppt_set_table_cell`,
`ppt_set_slide_notes`), or give `ppt_add_textbox`/`ppt_add_shape` a font that has
Japanese glyphs.

## 8. macOS specifics

- **One call at a time.** Never send several ppt calls in parallel in one turn:
  they queue and can run out of order. `ppt_run_steps` is safe; its steps run
  in sequence.
- **Save early.** An unsaved deck has been seen to vanish mid-session.
- A refusal answers `error`, `reason`, `platform`, often `alternatives`. Read
  `reason`; one retry along the suggested route usually works. If `error` names
  an **argument**, drop only that argument and call again.
- `warnings` beside `success` lists parts that did not land. Read them.
- `ppt_check_typography` sees only the line breaks you typed: PowerPoint for
  Mac answers a wrapped paragraph as one line, so a word wrapped alone onto
  the last line is not reported. Look for it in `ppt_get_slide_preview` and
  break with `\u000b` at a phrase boundary.
- New charts go through the clipboard. Without the VBA add-in so do freeforms,
  groups and chart edits (and `ppt_set_chart_data` also when Excel is not
  installed): editing a chart then recreates it (same name, place, z-order)
  and drops its animations, and `warnings` says so. Set chart data and format
  first, animate last.
- Ten tools always refuse without the VBA add-in (tags, selection, table
  style, removing/copying one animation, merge shapes, and others), and some
  arguments are refused without it (`chart_style`, `shrink_to_fit`, …;
  `alt_text` even with it). The list is in the troubleshooting reference.
- Paths: use ordinary paths. Exports and inserted pictures are staged through
  PowerPoint's sandbox container by the server. `ppt_save_presentation_as`
  keeps the working file inside the container and writes a copy to your path
  (its `full_name` is then the container path; pass that as `presentation`);
  `ppt_save_presentation` refreshes the copy and says so in
  `also_copied_to`.

## References

- [cookbook](references/cookbook.md): task → exact call sequences (new deck,
  title slide, cards row, chart, table, icons, photo slide, restyle a deck,
  convert bullets to a layout, notes, export).
- [troubleshooting](references/troubleshooting.md): symptoms, causes and fixes,
  including each `layout_issues` type.
