# Typography for slides

## Scale

| Role | Size | Line spacing | Notes |
|---|---|---|---|
| Title (headline) | 40 pt (40–48) | 0.9–1.0 | ≤ 2 lines; same size on every content slide |
| Title slide title | 44–54 pt | 0.9 | |
| Big number | 96–140 pt | 0.9 | Units smaller (≈ 50%) via `ppt_format_text_range` |
| Subheading / card heading | 24–28 pt | 1.0 | bold |
| Body | 20–24 pt (to 28) | 1.1–1.2 | `space_after` 6–12 pt |
| Caption, label, source | 16–18 pt | 1.1 | never smaller than 16 |

Use one body size per deck. Text measured under 10 pt is reported as
`small_text`, but the floor for projection is 16.

Line capacity: (box width − 14.4) ÷ font size, rounded down (default insets,
regular weight; Latin ≈ 2 × the Japanese count):

| Box width | 16 pt | 18 pt | 20 pt | 24 pt | 40 pt |
|---|---|---|---|---|---|
| 828 (full) | 50 字 | 45 字 | 40 字 | 33 字 | 20 字 |
| 402 (½) | 24 字 | 21 字 | 19 字 | 16 字 | — |
| 260 (⅓) | 15 字 | 13 字 | 12 字 | 10 字 | — |
| 226 (card text) | 13 字 | 11 字 | 10 字 | 8 字 | — |
| 189 (¼) | 10 字 | 9 字 | 8 字 | 7 字 | — |

Count before you type: a label of 11 characters in a ¼ column at 16 pt leaves
one character alone on a second line.

If a sentence needs more than three lines in its box, it is too long for a
slide: cut it or move it to the speaker notes.

## Fonts

| Platform | Japanese | Latin / numerals | Headings |
|---|---|---|---|
| Windows | BIZ UDPゴシック | Segoe UI | bold |
| macOS | Hiragino Sans (ヒラギノ角ゴシック) | Helvetica Neue, or Arial | Hiragino Sans W6 |

- Set the pair deck-wide once: `ppt_set_default_fonts` (`latin`,
  `east_asian`, `apply_to_existing: true`). Per shape: `ppt_format_text`
  (`font_name`, `font_name_fareast`).
- On macOS a Latin-only `font_name` does not change Japanese text; pass
  `font_name_fareast`.
- Digits and Latin letters inside Japanese text are drawn in the Latin font,
  so choose a Latin font with clear figures.
- Check a font exists before using it: `ppt_list_fonts` (`installed: true`).
  A missing font is reported as `font_missing` and silently substituted.
- A deck that must look the same on Windows and macOS: check what both machines
  have; BIZ UDゴシック (BIZ UDGothic on macOS) is a candidate, and Meiryo /
  Segoe UI are not on macOS.
- Avoid: 游ゴシック / Yu Gothic Light or Regular (thin when projected), any Light
  or Thin weight, Mincho/明朝 for body text on screen, more than two families.
- Weights: two only. Regular (W3–W4) for body, Bold (W6) for headings and
  emphasis.

## Japanese typesetting (和文組版)

- **Line breaks.** Break headlines at phrase (文節) boundaries with a soft
  return `\v`, never with spaces:
  `"物流コストを\u000b3年で20%削減する"` (`\u000b` is `\v` in JSON). A line of 1–3 characters (「る」「です」)
  alone is a widow: `ppt_check_typography` finds them, `fix: true` widens the box
  a little; otherwise reword. On macOS it sees only the breaks you typed, not
  where PowerPoint wrapped: look at the preview.
- **禁則.** PowerPoint keeps closing punctuation (、。」)) off the start of a
  line by itself. Do not add spaces or manual breaks to fight it.
- **Punctuation.** Use 、。 consistently. No 。 at the end of titles, labels
  and single-line bullets; keep it for multi-sentence text. In Japanese text
  the colon is full-width 「:」 (「結論:」, 「これまで:」); a half-width `:`
  looks cramped between kanji. Do not end a headline line on 「・」: break
  before the list or rephrase.
- **Width.** Half-width (半角) digits, Latin letters and %: 「20%」「Q3」;
  full-width (全角) Japanese brackets 「」 and 『』. Pick one style for
  parentheses and keep it across the deck.
- **Style.** Titles in plain form (である調) or noun-ending (体言止め), never
  mixed with です・ます in the same deck. Notes may use です・ます.
- **No manual spaces** between Japanese and Latin text or digits
  (「Q3売上」, not 「Q3 売上」); typed spaces show up as uneven gaps and as
  `typo` findings when doubled.
- **Alignment.** Left for body. Do not justify short Japanese lines; never use
  `distribute` for body text.
- **Vertical text** (`orientation: "vertical"`) only for a deliberate design
  element, never for body.

## Latin typesetting

- Sentence case for titles ("Only the East region missed plan"), not Title
  Case or ALL CAPS; capital-letter titles among normal ones are reported as
  inconsistent.
- Underline only for links; italic sparingly, for terms or quotes.
- Numbers: thousands separators, the same number of decimals across a
  comparison, units close to the number (12.4M, ¥7,300, 41%).
- Use real symbols: − (minus) for negatives in big numbers, × for
  multiplication, – for ranges (2024–2026).

## Emphasis

- One emphasis per paragraph, at most two per slide: bold, or `accent1`, not
  both plus underline.
- Emphasise a span without retyping: `ppt_format_text_range` with
  `search_text` (or several spans with `ranges` and a `base`).
- Build mixed-size text in one call with `ppt_set_text` `runs`, e.g. a big
  number with a small unit:
  `"runs": [{"text": "41", "font_size": 120, "bold": true}, {"text": "%", "font_size": 60, "bold": true}]`.

## Paragraphs and bullets

- `ppt_set_paragraph_format`: `line_spacing` 1.1–1.2, `space_after` 6–12 pt
  (more space between paragraphs than between lines).
- Bullets: `ppt_set_bullet` with one bullet character (`●` or `–`) at
  `size` 0.8–1.0, coloured `dark2` or the accent hex; one indent level:
  `{"bullet_type": "unnumbered", "bullet_char": "●", "size": 0.8, "color": "#4B5563"}`.
  Numbered steps: `bullet_type: "numbered"`.
- `\n` ends a paragraph (new bullet); `\v` breaks a line inside it.

## Text frames

- Leave auto-fit off and fit text by editing. Shrink-to-fit hides overflow and
  makes sizes inconsistent (`auto_shrink` in `ppt_check_typography`); on
  macOS it cannot be set from a tool without the VBA add-in anyway.
- `ppt_set_textframe` `vertical_anchor`: `middle` for labels in shapes and big
  numbers, `top` for body text, `bottom` for titles that must sit on a line.
- Insets: default 7.2 pt left/right, 3.6 pt top/bottom. Set them to 0 only for
  text that has to align with a non-text edge.
