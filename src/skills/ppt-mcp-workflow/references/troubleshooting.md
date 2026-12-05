# ppt-mcp troubleshooting and pitfalls

## Calls and arguments

| Symptom | Cause | Do |
|---|---|---|
| `No tool called '<name>'. Did you mean ...` | Name typed from memory | Use the suggestion; `ppt_describe()` lists all names |
| A refusal naming an unknown argument and listing valid ones | Argument guessed, or taken from another tool | Re-read `ppt_describe(names=[tool])`; use the listed name |
| `'$prev.x': the step's result has no 'x'` | The previous step answers under another key (`placeholder_name`, not `shape_name`; `slides` when `count > 1`) | Look at that step's result, use the right key or `$N.` of an earlier step |
| `'$3.x' refers to a step that has no result` | Step 3 failed | Fix step 3 first |
| Shapes doubled after a retry | `ppt_run_steps` stopped mid-way; earlier steps had already landed and were run again | `ppt_list_shapes`, delete the duplicates, then re-run only from the failed step |
| Edits landed in another deck | `presentation` not passed; another conversation activated a different deck | Pass `full_name` as `presentation` on every call; `ppt_undo` in the wrong deck |
| `presentation ... is not open` | Name typo or deck closed | `ppt_list_presentations`; a new unsaved deck goes by the `name` `ppt_create_presentation` answered |
| `layout ... not found`, with a list | Template uses other names or another language | Use a friendly name (`title_only`) or a name from the list; `design_index` to pick a master |
| `layout_ambiguous: true` | Name exists in several designs | Pass `design_index`, or `like_slide_index` |
| A shape index no longer points at the same shape | Indices shift when shapes are added or deleted | Address shapes by name; name the ones you will reuse |

## Layout issues: what each type means and the usual fix

Always apply the `fix` the issue carries first; it names the call and values.

| Type | Usual cause | Usual fix |
|---|---|---|
| `off_slide` | Coordinates past 960/540, or text spilling past an edge | Move back inside the margins (`ppt_update_shape`) |
| `overflow` | Too much text for the box | Cut words first; then widen/heighten; last, smaller font within the type scale |
| `overlap` | Text running into another shape, a table, a template logo or footer | Move or resize; respect the template's reserved areas |
| `low_contrast` | Text colour too close to its background (or the photo part under it) | Darker text, lighter fill, or an overlay; see slide-design colour reference |
| `cramped_text` | Text pressed against a card edge | Inset the text box ≥ 16 pt inside the card |
| `title_edge` | A body edge a few points off the title's words. A filled band or card on the grid line (66) whose own text starts 7.2 pt in is reported too | Apply the fix for text boxes and lines. For a filled shape whose text lines up with the title's words, keep it: the grid wins |
| `narrow_margin` | Shape closer to the slide edge than the rest of the slide | Back onto the grid margin |
| `misaligned` | Edges a few points apart | `ppt_align_shapes`, or set identical `left`/`top` |
| `uneven_spacing` | Unequal gaps in a row/column | `ppt_distribute_shapes`, or recompute from the grid |
| `uneven_sizes` | Cards in a row with different heights/widths | `ppt_update_shape` with `shape_names` and one size |
| `empty_placeholder` | Layout placeholder left unused | Fill it, `ppt_delete_shape` it, or `ppt_set_slide_layout` to a layout without it |
| `sample_text` | "Lorem ipsum", "XX%", "[Company name]" left behind | Replace with real content or delete |
| `typo` | Doubled word, two spaces, space before punctuation | `ppt_set_text` with `search_text` |
| `small_text` | Under 10 pt as drawn (often shrink-to-fit) | Shorten text; keep ≥ 16 pt per slide-design |
| `blurry_picture` | Image drawn larger than its pixels | Higher-resolution image, or draw it smaller |
| `missing_alt_text` | Picture/chart without alt text | `ppt_update_shape` `alt_text` (Windows); by hand on macOS |
| `font_missing` | Font not installed here | Pick from `ppt_list_fonts` (`installed: true`); `ppt_replace_font` |
| `missing_title`, `duplicate_titles`, `inconsistent_titles` | Deck-wide title problems | Title placeholder on every slide; unique wording; same size and position |

Two attempts, same finding: treat it as intended and move on (white text on a
photo, a deliberate overlap, a graphic the template draws).

`layout_check_failed` means the check itself could not run; run
`ppt_check_layout` on that slide. `layout_check_skipped` on a deck of more than
300 shapes means deck-wide changes were not checked; run `ppt_check_layout`.

## Text and fonts

- **Japanese stays in the old font (macOS).** A Latin-only `font_name` cannot
  become the East Asian font; the call warns. Use `font_name_fareast` on
  `ppt_format_text`, or `ppt_set_default_fonts` with `east_asian`.
- **Thin, washed-out Japanese.** 游ゴシック / Yu Gothic default. Replace with
  BIZ UDPゴシック (Windows) or Hiragino Sans (macOS): `ppt_set_default_fonts`
  with `apply_to_existing: true`, then `ppt_replace_font` for leftovers.
- **Formatting lost after rewording.** `ppt_set_text` with plain `text`
  replaces the frame as one run. Use `search_text`, or `runs`.
- **Unwanted paragraph vs line break.** `\n` starts a new paragraph (new bullet);
  `\v` is a soft line break inside the paragraph. JSON has no `\v` escape:
  write it `\u000b`. A typed backslash and "v" lands on the slide as text.
- **One or two characters alone on the last line.** `ppt_check_typography`
  reports widows; `fix: true` widens boxes slightly. For headlines, rewrite or
  insert `\v` at a natural phrase boundary. On macOS it cannot see where
  PowerPoint wrapped a line, only the breaks you typed: check the preview.
- **Titles drawn in 游ゴシック Light after setting fonts.** The template's title
  placeholders carry their own font. Run `ppt_set_default_fonts` again after
  the slides exist; confirm with `ppt_get_text` (`font_name_fareast`).
- **Text silently shrunk.** Shrink-to-fit is on. `ppt_check_typography` reports
  `auto_shrink`; set `auto_size: "none"` with `ppt_set_textframe` and fit the
  text by editing. (`shrink_to_fit` cannot be set on macOS without the VBA
  add-in anyway.)
- **Notes formatting has no effect on screen.** Notes fonts apply to print/PDF
  only; the Notes pane and Presenter View ignore them.

## Charts and tables

- **Chart shape id changed after `ppt_set_chart_data`.** Expected on Windows (a
  copy is swapped in) and on macOS when the edit went through the clipboard
  (`warnings` says so). The name is kept; address it by name.
- **Animations vanished from a chart (macOS).** Without the VBA add-in every
  chart edit there recreates the shape and drops its animations, and
  `warnings` says so. Finish data and formatting first, animate last.
- **`ppt_format_chart` refuses `chart_style` (macOS without VBA add-in).**
  Drop the argument and call again.
- **A label came back different.** `warning` on `ppt_set_chart_data`: Excel read a
  category as a date or number. Use unambiguous labels ("2025年度", "Q1 2026").
- **Table style refused (macOS without VBA add-in).** Style cells with
  `ppt_set_table_cell` and rules with `ppt_set_table_borders`.
- **`ppt_add_table_row` refuses `position` (macOS without VBA add-in).**
  Append and move the content instead.

## macOS behaviour

- **Tools that always refuse without the VBA add-in:** `ppt_set_tag`,
  `ppt_get_tags`, `ppt_select_shapes`, `ppt_set_table_style`,
  `ppt_remove_animation`, `ppt_copy_animation`, `ppt_set_node_editing_type`,
  `ppt_execute_mso`, `ppt_start_undo_entry`, `ppt_merge_shapes`. With the
  add-in (on by default) most of them work.
- **Arguments refused by name without the VBA add-in** (drop the argument and
  call again): `chart_style`, explicit legend/title coordinates and the
  8-direction legend positions on `ppt_format_chart`;
  `auto_size: "shrink_to_fit"` on `ppt_set_textframe`; `position` on
  `ppt_add_table_row` and `ppt_add_table_column`; `screen_tip` on
  `ppt_add_hyperlink`; `trigger_shape` on `ppt_add_animation`. `alt_text` on
  `ppt_update_shape` is refused even with the add-in.
- **The saved file at your path is a copy.** PowerPoint for Mac holds the
  deck inside its container; `ppt_save_presentation` refreshes your copy
  (`also_copied_to`). If the user saves with File > Save in PowerPoint, only
  the container file changes until the next `ppt_save_presentation`.

- **Calls answered out of order / timed out in a queue.** Several ppt calls were
  sent in parallel. Send one at a time; use `ppt_run_steps` for sequences.
- **Deck vanished.** Never-saved decks have been lost mid-session. Save as right
  after creating; save at each break.
- **Clipboard.** Chart, freeform and group operations use the clipboard and put
  the user's clipboard back afterwards. Do not ask the user to copy things
  while such a call runs.
- **Reading a refusal.** `error` (what), `reason` (why, and the route that works),
  `platform`, `alternatives` (tools to try, best first). If `error` names an
  argument, only that argument is refused. A `hint` may say the VBA add-in was
  not loaded (`PPT_MAC_VBA=off` or load failure); with it, most refusals go away.
- **Alt text cannot be set by a tool.** Tell the user which shapes need it.

## Previews

- `ppt_get_slide_preview` answers an image plus `pixels_per_point`; convert
  image pixels to points by dividing, points to pixels by multiplying.
- A preview that fails answers `error` with the reason; the measuring checks
  (`ppt_check_layout`) work without images.
- Previews move the editor window to that slide. That is expected.

## Undo and recovery

- `ppt_undo` (`times`) undoes in the target presentation. The user's own
  Ctrl+Z is shared with the model's edits.
- On Windows each changing tool call is its own undo step, so `times: 1` takes
  back one call. macOS has no way to start an undo step, so how much one undo
  takes back there is PowerPoint's choice: check with a preview or
  `ppt_list_shapes`, and prefer fixing in place to undo chains.
