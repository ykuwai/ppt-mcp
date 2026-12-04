# Pre-delivery review checklist

Run it per slide as you finish it, and once more over the whole deck. Items
marked [auto] are measured by a tool; the rest need reading or a preview.

## Story

- [ ] The titles, read alone in order, tell the whole argument
      (`ppt_get_all_text`, `#` lines).
- [ ] Every content title is an assertion (a sentence with a verb and, where
      possible, a number), within two lines at 40 pt.
- [ ] The executive summary states the answer before the evidence.
- [ ] Every slide supports its own title; nothing is there "for completeness".
- [ ] The closing slide says what decision or action is asked, by whom, by when.
- [ ] Speaker notes exist where the slide alone is not enough
      (`ppt_get_slide_notes`).

## Layout

- [ ] [auto] `ppt_check_layout` with no `slide_index`: no findings, or only ones you
      decided to keep after two attempts.
- [ ] Every shape on the grid: margins 66 (or the template's), column lines,
      content zone 144–486.
- [ ] Titles in the same place, size, weight and colour on every content
      slide ([auto] `inconsistent_titles`).
- [ ] ≥ 20% of the content zone is empty.
- [ ] Parallel items have identical sizes and gaps ([auto] `uneven_sizes`,
      `uneven_spacing`).
- [ ] Page numbers, sources and logos sit in the same spot on every slide.

## Text

- [ ] [auto] No text under 16 pt (the tool flags under 10; check 10–15 by reading).
- [ ] At most 3 type sizes per slide besides a big number.
- [ ] ≤ 5 bullets, one line each; no paragraph longer than 3 lines.
- [ ] [auto] `ppt_check_typography`: no widows (1–3 characters alone on a line),
      no auto-shrunk or overflowing text.
- [ ] Japanese headlines break at phrase boundaries (`\v`), not mid-word.
- [ ] Fonts: BIZ UDPゴシック + Segoe UI (Windows) or Hiragino Sans + Helvetica
      Neue/Arial (macOS); no 游ゴシック, no Light weights; [auto] no `font_missing`.
- [ ] Consistent punctuation, digit width and tone (である調 or 体言止め).
- [ ] [auto] No sample text, no doubled words or double spaces (`sample_text`,
      `typo`).

## Colour

- [ ] One accent, used only where the eye should go.
- [ ] Colours come from the theme (`ppt_get_theme_colors`), not ad-hoc hex.
- [ ] [auto] No `low_contrast` findings, including text on photos.
- [ ] Meaning never depends on colour alone.

## Data

- [ ] Each chart proves its headline; the proving series is the only coloured
      one.
- [ ] Bars start at zero; units stated once; numbers rounded.
- [ ] No legend where direct labels work; no 3-D; no chart title repeating
      the headline.
- [ ] Source line on every slide with external data (16 pt, footer zone).
- [ ] [auto] (Windows) no `chart_overlap`.
- [ ] Tables: numbers right-aligned, horizontal hairlines only, the key row or
      column highlighted.

## Images and icons

- [ ] [auto] No stretched or blurry pictures (`blurry_picture`; stretched pictures
      are reported with a `crop_fit` fix).
- [ ] Icons from one set and style, one colour, one size per row; no emoji.
- [ ] Text on photos sits on an overlay or band.
- [ ] [auto] Alt text on pictures and charts (`missing_alt_text`): set with
      `ppt_update_shape` `alt_text` on Windows; on macOS, list the shapes for
      the user to fill in by hand.

## Structure and hygiene

- [ ] [auto] No `empty_placeholder` left; no `missing_title` or `duplicate_titles`.
- [ ] Sections named (`ppt_add_section`, `ppt_list_sections`) for decks over
      ~15 slides.
- [ ] Footer and slide numbers set consistently (`ppt_set_headers_footers`),
      title slide excluded if the template does so.
- [ ] Hidden slides intended (`ppt_list_slides`).
- [ ] Animations only where they serve the explanation; transitions uniform
      or none.
- [ ] Saved (`ppt_save_presentation`); PDF exported if asked
      (`ppt_export_pdf`).

## Visual pass

- [ ] `ppt_get_slide_preview` of every slide, looked at in order: same
      rhythm, nothing jumps between slides, nothing looks unfinished.
- [ ] Squint test: the first thing you see on each slide is the thing the
      headline talks about.
