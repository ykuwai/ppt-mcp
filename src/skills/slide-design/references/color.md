# Colour

## Rules

- **60-30-10.** About 60% background, 30% neutrals (text, light surfaces,
  rules), 10% one accent. The accent marks the one thing to look at.
- **One accent.** A second colour only with a fixed meaning across the deck:
  "our option", "warning", or "negative". Positive/negative pairs only where
  the sign matters.
- **Light backgrounds by default** (white or near-white). Dark slides only for
  title, section dividers or a deliberately dark deck.
- **Contrast** (WCAG 2): body text ≥ 4.5:1; large text (≥ 18 pt, or ≥ 14 pt
  bold) and meaningful graphics ≥ 3:1. Every pair in the palettes below was
  computed; ratios are listed.
- **Never** colour as the only carrier of meaning: add a label, a position or
  a shape. About 1 in 20 men has a red–green deficiency.
- No gradients on text, no rainbow categories, no pure #000000 text on pure
  #FFFFFF for long text (use a near-black such as #1F2937).

## Apply it through the theme

Put the palette into the theme once, then refer to slots by name:

```json
{"tool": "ppt_set_theme_colors", "params": {
  "dark1": "#1F2937", "light1": "#FFFFFF", "dark2": "#4B5563", "light2": "#F3F4F6",
  "accent1": "#1D4ED8", "accent2": "#B45309"}}
```

| Slot | Role |
|---|---|
| `dark1` | Main text |
| `light1` | Background |
| `dark2` | Secondary text, icons, rules, de-emphasised data |
| `light2` | Card and band surfaces, table header fill |
| `accent1` | The accent |
| `accent2` | The one meaningful second colour |
| `accent3`–`accent6` | Chart categories only when a chart truly needs them |

- Names (`"accent1"`, `"dark2"`, …) are accepted by `ppt_add_shape`,
  `ppt_add_textbox`, `ppt_format_text`, `ppt_format_text_range`, `ppt_set_fill`,
  `ppt_set_line`, `ppt_set_table_cell`, `ppt_add_svg_icon`,
  `ppt_set_default_shape_style`. Shapes coloured by name follow a later theme
  change.
- Hex only: `ppt_set_slide_background`, `ppt_set_chart_series`,
  `ppt_set_table_borders`, `ppt_set_bullet`. Read the current hex values from
  `ppt_get_theme_colors`.
- No brand colour given? `ppt_set_theme_colors` with `primary: "#RRGGBB"`
  builds a harmonious palette (accents ≥ 3:1 on white), or `preset` (e.g.
  `corporate_blue`, `consulting`, `executive`, `swiss`, `ocean`). Then set
  `dark1`/`dark2` to the neutrals below if the generated text colours are too
  light for small text.
- With a corporate template: keep its theme. Do not overwrite brand colours;
  choose the accent among its accents.

## Palettes (contrast verified)

### 1. Ink & Cobalt (default business)

| Slot | Hex | Check |
|---|---|---|
| dark1 text | #1F2937 | 14.7:1 on white, 13.3:1 on light2 |
| dark2 secondary | #4B5563 | 7.6:1 on white, 6.9:1 on light2 |
| light1 background | #FFFFFF | |
| light2 surface | #F3F4F6 | |
| accent1 | #1D4ED8 | 6.7:1 on white; white on it 6.7:1 |
| accent2 | #B45309 (amber) | 5.0:1 on white; white on it 5.0:1 |
| highlight tint | #DBEAFE | dark1 on it 12.0:1 |

### 2. Sumi & Shu (墨と朱, Japanese tone)

| Slot | Hex | Check |
|---|---|---|
| dark1 | #222222 | 15.2:1 on background |
| dark2 | #5C5C5C | 6.4:1 on background, 5.8:1 on light2 |
| light1 background | #FAFAF7 | |
| light2 surface | #F1EFE8 | dark1 13.8:1 |
| accent1 (朱) | #B7282E | 6.0:1 on background, 5.4:1 on light2; white on it 6.3:1 |

### 3. Deep Teal

| Slot | Hex | Check |
|---|---|---|
| dark1 | #12263A | 15.4:1 on white |
| dark2 | #52606D | 6.5:1 on white, 6.2:1 on light2 |
| light2 surface | #F0FDFA | dark1 14.8:1 |
| accent1 | #0F766E | 5.5:1 on white, 5.3:1 on light2; white on it 5.5:1 |
| accent2 | #C2410C | 5.2:1 on white; white on it 5.2:1 |

### 4. Forest

| Slot | Hex | Check |
|---|---|---|
| dark1 | #1C2B1F | 14.8:1 on white, 13.5:1 on light2 |
| dark2 | #4B5563 | 7.6:1 on white, 6.9:1 on light2 |
| light2 surface | #F1F5F0 | |
| accent1 | #2F6B3A | 6.4:1 on white, 5.8:1 on light2; white on it 6.4:1 |
| accent2 | #8A5A00 | 5.9:1 on white, 5.4:1 on light2 |

### 5. Graphite & Signal Red

| Slot | Hex | Check |
|---|---|---|
| dark1 | #111827 | 17.7:1 on white, 16.1:1 on light2 |
| dark2 | #4B5563 | 7.6:1 on white, 6.9:1 on light2 |
| light2 surface | #F3F4F6 | |
| accent1 | #B91C1C | 6.5:1 on white, 5.9:1 on light2; white on it 6.5:1 |

### 6. Midnight (dark slides)

| Role | Hex | Check |
|---|---|---|
| Background | #0F172A | via `ppt_set_slide_background` |
| Text | #F1F5F9 | 16.3:1 on background |
| Secondary text | #94A3B8 | 7.0:1 on background, 5.7:1 on surface |
| Surface (cards) | #1E293B | text 13.4:1 |
| Accent | #38BDF8 | 8.3:1 on background, 6.8:1 on surface |
| Second accent | #FBBF24 | 10.7:1 on background |

On a dark slide, colour text with hex (`#F1F5F9`) or `light1`; check the
result with `ppt_check_layout` (`low_contrast`).

### Semantic colours (on white)

| Meaning | Hex | Contrast |
|---|---|---|
| Positive | #15803D | 5.0:1 |
| Negative | #B91C1C | 6.5:1 |
| De-emphasised data (non-text) | #9CA3AF | 2.5:1: fine for context bars that carry direct labels in dark2 |

## Photos and colour

- Text on photos: black overlay at 40–60% opacity (`fill_transparency` 0.4–0.6)
  or a solid band; white text. `ppt_check_layout` measures contrast against
  the part of the photo under the text.
- Prefer photos whose dominant colours sit near the palette; desaturate a
  clashing one with `ppt_set_picture_format` (`color_type: "grayscale"`) and
  let the accent carry colour.

## Section dividers

Accent background (`ppt_set_slide_background`, accent hex) with white or
`light2` text: Ink & Cobalt 6.7:1 (white) / 6.1:1 (#F3F4F6), Deep Teal 5.5:1,
Signal Red 6.5:1, Sumi & Shu 6.3:1.
