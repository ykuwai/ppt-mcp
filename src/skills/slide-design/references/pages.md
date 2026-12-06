# Structural pages

The cover, the agenda, section dividers, statement pages, the closing page
and the company pages. They use the same colours and fonts as the content
pages; the cover, dividers and photo pages may leave out the title rule.

Coordinates are `left, top, width, height` in points on 960 × 540. A
"white" panel or tag means the deck's card colour: white on the grey tone,
#F2F2F2 on the white tone (skill, "Start from the deck you are in"). In an
existing deck, its own cover, agenda and divider pages win; copy one
(`ppt_duplicate_slide`) rather than building these.

## Cover

Pick the cover by how the deck will be used; do not ask.

| Deck | Cover |
|---|---|
| Proposal, service or product introduction, seminar, event, hiring | the photo cover when there is a picture ("Pictures" below); otherwise the gradient cover or the shape cover |
| Company introduction, recruiting, a talk about the company itself | the abstract cover (below), or the photo cover with a picture of the company's own people or place |
| Internal report, decision meeting, minutes | the plain cover, or the gradient cover |

Use the cover's treatment again on the section dividers and the closing
page's background if it is a coloured one, so the deck has one look. The
rules for the shapes on these pages are under "Decoration" below.

### Plain cover

Use the `title` layout and move its placeholders. The cover carries five
things at most: the title, who it is for, who it is from, the date, and
"Confidential" if the user asks for it.

| Element | Box | Style |
|---|---|---|
| Recipient | 36, 32, 600, 28 | text box, margins 0, 16 bold `dark1` (「株式会社〇〇 御中」) |
| Title | title placeholder at 36, 196, 560, 104 | 36 bold `dark1`, left, `vertical_anchor` "bottom", margins 0, two lines at most, broken by hand |
| Subtitle | subtitle placeholder at 36, 312, 560, 32 | 18 `dark2`, left |
| Sender | 36, 452, 560, 24 | text box, margins 0, 14 `dark2` (「株式会社△△」) |
| Date | 36, 480, 560, 24 | text box, margins 0, 14 `dark2` (「2026年12月」) |
| Picture or colour | 624, 0, 336, 540 | a photo cropped to the box (`ppt_crop_picture` `crop_fit` "shape"), or a rectangle in `accent1`; it runs off the top, right and bottom edges |

- The title says what the document is: 「物流拠点集約のご提案」, 「2026年度
  営業体制の見直し」. Not a slogan.
- The page in the deck's tone (#F7F7F7 or white). No rule, no slide number.
- With no photo and no brand colour block, leave the right side empty rather
  than filling it with shapes.

### Gradient cover

The whole page in a two-colour gradient, white text centred.

| Element | Box | Style |
|---|---|---|
| Page | the slide background | `ppt_set_slide_background` `fill_type` "gradient", `gradient_color1` the accent's hex, `gradient_color2` its pair (table below), `gradient_style` "diagonal_up" |
| Circles | two or three "oval"s, 240 to 480 across, each run off a different edge or corner, at least 24 pt clear of the text | white, `fill_transparency` 0.85 to 0.92, no line |
| Label | text box 120, 184, 720, 28 | 18 bold white, centred, `char_spacing` 4 (「コスト削減プロジェクト」, the series or the department) |
| Title | title placeholder at 120, 224, 720, 80 | 48 bold white, centred, `char_spacing` 3, one line |
| Recipient | subtitle placeholder at 120, 320, 720, 32 | 16 bold white, centred, `char_spacing` 3 (「株式会社〇〇 御中」) |
| Date | text box 120, 356, 720, 24 | 14 bold white, centred, `char_spacing` 3 (「2026年12月」) |
| Sender | text box 696, 24, 240, 24 | 14 bold white, right |

For an event or a talk, the same page with the text on the left: label,
title, subtitle and date at left 66, width 600, left-aligned, and the time
and place in a white pill under them, set apart by a space (a
"rounded_rectangle" with `corner_radius` 1, 320 × 36, 16 bold in the
accent, centred), the speaker's
role 14 bold and name 20 bold, white, at 66, 440. The right half then keeps
the circles, or a picture the user gave.

`gradient_style` sets where the colours go, the same on a shape
(`fill_gradient_style`) and on the background:

| Style | `color1` | `color2` |
|---|---|---|
| "vertical" | left | right |
| "horizontal" | top | bottom |
| "diagonal_up" | top left | bottom right |
| "diagonal_down" | top right | bottom left |

The pair is a neighbouring hue as dark as the accent, so that white bold
text keeps 3:1 at both ends. `ppt_check_layout` measures text on a
gradient; if it reports `low_contrast`, darken the lighter end.

| Accent | Pair |
|---|---|
| blue #1A8FE8 | teal #0E9AA7 |
| navy #1F3A6B | blue #1A8FE8 |
| green #2E7D32 | teal #00897B |
| teal #00897B | blue #1565C0 |
| purple #5B3FD0 | blue #1A8FE8 |
| red #C8102E | orange #D9480F |
| orange #D9480F | brick #B83A1B |

A warm accent turns a layer over a photo pale and pink (orange at 0.3 over a
brightened photo read as salmon): over a photo, use the darker of the pair
and a transparency near 0.2, and check white on it.

### Shape cover

The page in the deck's tone, with pills and dots run in from two opposite
corners, and the text on the left.

| Element | Box | Style |
|---|---|---|
| Pills, top left | "rounded_rectangle", `corner_radius` 1, `rotation` 35: -90, -12, 300, 64; 40, -60, 240, 48; -130, 70, 220, 48 | the first `fill_type` "gradient" from the accent to its pair, `fill_gradient_style` "vertical" (it runs along the pill); the second the accent at `fill_transparency` 0.6; the third the pair to the accent; no line |
| Pills, bottom right | the same at 740, 470, 320, 64 and 860, 390, 220, 48 | the gradient, and the pair at 0.6 |
| Dots | "oval"s 28 × 28 at 200, 96 and 716, 440; 16 × 16 at 250, 44 | the accent or the pair, solid |
| Tag | "rounded_rectangle", `corner_radius` 1, at 66, 196, 320, 40 | the card colour (white), no line; 16 bold `dark1`, centred, `char_spacing` 2 |
| Title | title placeholder at 66, 256, 560, 68 | 40 bold `dark1`, left, `char_spacing` 2 |
| Recipient | subtitle placeholder at 66, 332, 560, 32 | 20 bold `dark2`, left, `char_spacing` 2 (「株式会社〇〇 御中」) |
| Date | text box 66, 372, 560, 24 | 16 `dark2`, left, `char_spacing` 2 |
| Sender | text box 696, 24, 240, 24 | 14 bold `dark2`, right |

The pills keep their angle and their order; move the whole cluster rather
than single pills, and keep it 24 pt clear of the tag and the title.

### Abstract cover

A generated abstract picture ("Pictures" below) with its empty part on the
left, full page, `zorder` "back". No layer over it: the picture is light.
The text of the shape cover (label, title, recipient, date, sender) at the
shape cover's positions, in `dark1`, the label in `accent1`. Prompt for the
empty part where the text goes; if the shapes run under the text, generate
again rather than adding a panel.

### Photo cover

With a picture from "Pictures" below.

- `ppt_add_picture` at 0, 0, 960, 540, `zorder` "back", then
  `ppt_crop_picture` `crop_fit` "shape".
- Brighten the photo first: `ppt_set_picture_format` `brightness` 0.7 to
  0.75, `contrast` 0.4 to 0.5. A dark photo under a coloured layer turns the
  accent murky; a bright one keeps it clear. Only under a coloured layer: a
  black layer (the statement pages) over a brightened photo turns it grey.
- Over it a rectangle 0, 0, 960, 540, `fill_type` "gradient" from the accent
  to its pair, "diagonal_up", `fill_transparency` 0.3 to 0.4, no line. The
  photo shows through as texture; the page reads as the gradient. Look at
  the preview: the white title must still stand out; if it does not, lower
  the transparency a step rather than darkening the photo.
- The text of the gradient cover on top, in white. Where its boxes fall on
  the photo's subject (a face, the product, a truck), move the whole block
  up or down onto the quiet part (sky, wall, floor), its gaps kept.

## Pictures

A picture makes the cover, the dividers and the statement pages much richer
than shapes alone, so use one whenever there is one to use:

1. Pictures the user gave, or in the folder of material they pointed to.
2. Otherwise, when this session can generate images (Codex's image
   generation, or another image tool the session has), generate them. One
   prompt style for the whole deck: a photograph-like scene of the deck's
   subject (a warehouse, an office, a city at dusk, people at work), no
   text, no logos, calm colours with room for text, 16:9 at 1920 × 1080 or
   larger (1:1 or 4:5 for a half page). People may show their faces; avoid
   anyone who looks like a real, known person. Save them beside the deck
   and tell the user they were generated.
3. Never download pictures from the web unasked.

Abstract pictures suit the cover and the dividers when the subject has no
natural photo, or as a second style beside photos: translucent geometric
shapes (circles, rounded bars, soft overlapping planes) in the accent and its pair on
white or a pale tint, soft light, much empty space, no text. Prompt in that
spirit, e.g. "abstract composition of translucent overlapping circles and
rounded shapes in bright blue (#1A8FE8) and teal (#0E9AA7) on a white
background, soft gradients, clean, plenty of empty space on the left, no
text, 16:9". Put the text in the empty part.

**Where the text goes.** Text sits on the picture's quiet part: sky, wall,
floor, the empty side. Choose or prompt the picture for it ("people in the
lower third", "empty space on the left"); never run text across faces.
A product shot is prompted in the shape of its box (a portrait tablet for a
near-square box) on a background the colour of the page, or plain white.

**Cut-out objects.** A picture with its background removed (a device, a
product, a stack of documents, screenshots laid out at an angle) sits on
the page itself and looks far more designed than a photo in a rectangle.
Make one:

- Screenshots of the service, when the user has them, are the best picture
  of a service: several of them overlapping in a cascade, each with a soft
  shadow, running off the right or bottom edge; or one in a device frame.
- Generated: ask for the object alone on a transparent background ("PNG
  with a fully transparent background, the object only, no floor, no
  shadow"); Codex's image generation returns a real transparent PNG for
  that (`sips -g hasAlpha` says yes). If an image comes back on white instead, ask for "pure white #FFFFFF
  background" and make that colour transparent with `ppt_set_picture_format`
  `transparent_color` "#FFFFFF". Check the preview on the page colour: a
  pale halo round the edge means the background was not pure white; place
  it on a white page or generate again.
- Never cut a person out this way.

**Framed pictures.** A photo cut to a circle and framed reads as designed
where a rectangle reads as dropped in. Cut it with `ppt_crop_picture`
`crop_fit` "square" and `crop_shape` "oval" (the box stays where it was,
made square). Then one of:

- a dotted ring: an "oval" 12 larger on each side, concentric, no fill
  (`ppt_set_fill` `fill_type` "none"), line 2 pt `accent1`, `dash_style`
  "round_dot";
- a pale disc: an "oval" about 0.8 times the photo, in the accent at 10 %,
  behind it (`zorder` "back") and set off down and to the right by a third
  of its size, so it shows like a shadow of colour;
- a double circle: a thin ring (1.5 pt `accent1`, no fill) round a pale disc
  12 smaller, as a frame for a photo, an icon or a big number;
- a band: a rectangle of the accent at 10 % across the page behind the lower
  half of the photo (a rectangular one too), so the photo stands on it.

`ppt_check_layout` reports the ring and the photo as a row of shapes that
are not one size: intended.

**Text on a photo.** Over a full or half page photo, a band carries the
words: a rectangle of `dark1` or black at 30 to 40 % transparency
(`fill_transparency` 0.3 to 0.4) across the photo's lower third or one
side, the text on it white; a small label in `accent1`, opaque, on the
band's top edge names what it is (「導入事例」). Never put text straight on
a busy photo.

**Several pictures.** Two or three pictures side by side say more than one
big one when the page lists places, products or scenes: the same size,
gaps of 8 to 16, as one block (a column of three landscape pictures on the
right of a company profile, a row under a lead).

**Content pages rarely need one.** A picture on a content page must prove
something (the product, the place, the people the page is about) and takes
a third of the page at most. A mood picture beside a list only crowds it;
leave it out.

**What a picture may show.** A picture belongs on the page whose content it
shows. A person at work belongs on the problem, background or customer-voice
pages; never on the structure pages (agenda, summary, schedule, closing),
where it stands for nothing. When pictures run through the sections, each
section gets its own. Before calling the deck done, list every picture and
its pages: a picture of someone unrelated to the service, shown again and
again, is wrong.

**How big.** A mood picture is placed boldly: the full page, or a half page
running off the top, right and bottom edges, or a large block cut by the page
edge. Never a picture dropped at its own size into the middle of a box. Only
member photos and product shots are cut out to a neat rectangle inside the
page.

With none of these, use the gradient or shape cover and leave the photo
pages out.

## Decoration

The shapes that make the cover, dividers and statement pages look designed.
Never on content pages.

- Colours: the accent, its pair, white, and transparency. Nothing else.
- Shapes: circles and pills only, run off the page edge, in one or two
  corners. Never in the middle, never behind the title.
- At least 24 pt between a decoration and any text.
- A decoration run off the edge is reported as `off_slide`. That finding is
  intended: leave the shape where it is. Every other finding is acted on.
- Shapes that frame a picture or a quote (a ring round a circle photo, a
  pale disc behind it, a double circle, a colour band under half a photo)
  belong to the picture, not to these rules: they go wherever the picture
  does, content pages included. See Pictures, "Framed pictures".
- Fill the title before adding a layer with `zorder` "behind_text": it goes
  behind the shapes that have text at that moment, and an empty title
  placeholder has none. If a layer ends up over the title, bring the title
  forward (`ppt_set_shape_zorder` `command` "bring_to_front").

## Agenda

For a deck of ten pages or more. An agenda of three bare words looks empty:
list the sections with the pages under them, so the agenda shows what the
deck covers. The title is 「目次」 or 「本日の内容」. As a rule the agenda
has no lead: 「今日は4つの順にお話しします。」 repeats the list and is said
aloud. Write one only when it claims something the list does not (what the
audience will be able to do by the end, the one section to watch for); the
block is then centred in 168 → 500, and without a lead in 96 → 500.
Choose by the content:

| Content | Agenda |
|---|---|
| 3 or 4 sections, six pages in all at most | Grouped |
| 3 sections, eight pages in all at most | Timeline |
| 3 to 5 sections, read as one movement (a course, a project, a talk) | Band flow (patterns.md), the section names over the circles, their pages under them (with five sections, page names of nine characters at most, or the section names alone); the block centred in 96 → 500 (168 → 500 under a lead, see above). The circles may grow to 72 when the band has room |
| More pages than that | Numbered rows of the sections alone |
| 4 to 6 sections, no pages under them | Numbered rows |
| A talk or webinar with 3 or 4 sections | Circles |
| A session with times, a break or an exercise | Times |
| Fewer than 3 sections | No agenda |

Read the table from the top and take the first row that fits. Count the
pages the agenda would list, not the deck's: fifteen pages in five sections
is a band flow of the section names alone, or numbered rows.

**Grouped.** Rows of pitch 60 (48 tall, 12 apart), at most six, the block
180 → 780; top = 96 + (404 − (60·rows − 12)) / 2.

| Element | Box | Style |
|---|---|---|
| Section | rectangle 180, top of its first row, 160, down to the bottom of its last row | `accent1`, no line; its name 18 bold white, centred |
| Page | rectangle 352, row top, 428, 48 | the card colour, no line; its name 18 bold `dark1`, left, `margin_left` 24, middle, `char_spacing` 2 |

**Timeline.** The sections and their pages on the left half; on the right,
level with each section name, what that section shows: one sentence, 18
`dark1`, in its own text box at 540, the name's top, 384, two lines at most.
No panel, no heading over it, and never a stock picture (the agenda shows
structure, and a person in it stands for nothing). The service's logo or
one screen of it may take the right half instead, when the user gave them.

| Element | Box | Style |
|---|---|---|
| Section name | text box 120, y, 400, 36 | 24 bold `dark1`, `char_spacing` 2; y steps 40 after a name |
| Page | text box 156, y, 360, 28 | 16 bold `dark1`, middle; y steps 36 after a page |
| Dot | "oval" 132, page's centre − 5, 10, 10 | `accent1`, no line |
| Spine | `ppt_add_line` x 137 from the first dot of a section to its last | 2 pt #D9D9D9, behind the dots |

**Numbered rows.** Pitch 64, at most six, the block 180 → 780.

| Element | Box (row i from 0) | Style |
|---|---|---|
| Number | "oval" 180, top + i·64, 44, 44 | `accent1`, no line; 20 bold white digit (skill, "Numbered circles") |
| Item | 244, top + i·64, 536, 44 | text box, margins 0, 20 bold `dark1`, middle |
| Hairline | 180 → 780 at top + i·64 + 54 | `ppt_add_line`, 0.75 pt #D9D9D9 |

**Circles.** Three circles 220 across at x 102, 370, 638, or four 200 across
at x 36, 265, 494, 723, centred on y 300; `accent1`, no line; the section
name as the circle's own text, 20 bold white, centred, two lines of at most
eight characters.

**Times.** For a study session or a workshop: when each part starts and how
long it takes. Rows of pitch 56, at most seven, centred in 96 → 500: row i's
centre c = 96 + (404 − 56·n) / 2 + 28 + 56·i.

| Element | Box | Style |
|---|---|---|
| Time | text box 180, c − 14, 120, 28 | 18 bold `accent1`, right, margins 0 (「15:00」) |
| Dot | "oval" 323, c − 5, 10, 10 | `accent1`, no line |
| Spine | `ppt_add_line` x 328 from the first dot to the last | 2 pt #D9D9D9, behind the dots |
| Kind | "rounded_rectangle" 348, c − 14, 72, 28 | only on a break or an exercise: 「休憩」 #8C8C8C, 「演習」 `accent1`; 16 bold white, centred, margins 0 |
| Item | text box 436, c − 16, 456, 32 | 18 bold `dark1`, middle, margins 0; its length as an aside 「（10分）」 at 14 `dark2` |

Items are the section and page names as noun phrases, the same words the
section dividers and the page titles use.

## Section divider

Use one way for the whole deck, and keep it light. Three photo dividers in an
eleven-page deck read as the same page three times. Any deck may use the
agenda again, or no dividers; a coloured page or a photo divider is only for
a deck of more than fifteen pages.

**The agenda again.** Before each section but the first (which follows the
agenda directly), duplicate the agenda (`ppt_duplicate_slide`) and grey out
every section but the current one: their fills #D9D9D9, their text #6E6E6E
(the palest grey that still reads at 16 pt on white and on #F7F7F7), the digit in a greyed circle
#595959. In the Timeline, grey the dots, the names and the panel's rows the
same way. The current
section keeps the accent and `dark1`. The title stays the agenda's, so
`ppt_check_layout` reports `duplicate_titles` on the copies: intended.
Shown again at most twice in a deck: with four or more sections, show it
after the break and before the exercise, and let the other sections start
on their own first page. Four copies of one agenda in twenty pages is a
quarter of the deck saying the same thing.

**A coloured page.** Use the `section_header` layout. Page `accent1`
(`ppt_set_slide_background`), or the cover's gradient and circles when the
cover is the gradient one. The section number in white, 64 bold, at
96, 176, 200, 80; the section name in the title placeholder at 96, 264, 768,
56, 32 bold white; one line on what the section shows at 96, 332, 768, 32,
18 white. No rule.

**A photo with the sections.** For a long deck, when there are pictures, a
different picture for each section. `title_only` layout:

| Element | Box | Style |
|---|---|---|
| Photo | 0, 0, 960, 540 | `ppt_crop_picture` `crop_fit` "shape", `zorder` "back" |
| Dark layer | 0, 0, 960, 540 | black, `fill_transparency` 0.5, no line, `zorder` "behind_text" |
| Section number | text box 66, 160, 120, 56 | 48 bold white (「02」) |
| Section name | title placeholder at 66, 224, 828, 64 | 36 bold white, left, `char_spacing` 3 |
| Line on the section | text box 66, 300, 828, 32 | 18 white |
| Sections | rectangles at y 468, height 32, across 36 → 924 | white line 1.5 pt, no fill, 14 bold white, centred; the current one filled white with its text in `accent1` |
| Joins | `ppt_add_line` between the rectangles at y 484 | white, 1.5 pt (`ppt_set_line`) |

The sections: three rectangles 240 wide at x 36, 360, 684; four 180 wide at
x 36, 272, 508, 744; five 152 wide at a pitch of 184.

Never put a coloured band or block on a photo page to fill space.

## Closing page

The page asks for what the audience should do. Never only
「ご清聴ありがとうございました」.

- Title 「今後の進め方」 or 「ご検討のお願い」; the lead is the ask in a
  sentence with a date: 「12月20日までに、B案で進めるかご判断をお願いします。」
- The steps that follow the yes go in a schedule (below): the flow for up to
  six steps, the table when each step needs who, when and what.
- Contact details, if the user wants them, go on the cover's sender line or a
  page of their own, not squeezed under the schedule.
- A talk, a launch or a study session has nothing to approve: the ask is
  what to do next. Title 「次の一歩」 or 「さっそく使ってみてください」; the
  lead says what to do and from when (「12月1日から、すべてのお客様が使え
  ます。」); under it two or three ways in, as a row of cards with an icon
  each: where to try it (the URL in 20 bold `accent1`), where the guide is,
  whom to ask.

## Company profile

| Element | Box (row i from 0, pitch 48, up to seven) | Style |
|---|---|---|
| Label | 156, 120 + i·48, 160, 40 | text box, margins 0, 16 bold `dark1`, middle |
| Value | 336, 120 + i·48, 468, 40 | text box, margins 0, 16 `dark1`, middle |
| Hairline | 156 → 804 at the row's bottom + 4 | 0.75 pt #D9D9D9 |

- No lead sentence; the block of 648 is centred.
- With pictures of the company (its office, its people at work, its
  product): the rows on the left, pitch 52 from top 124, the hairline
  36 → 552 at each row's top + 48, the label inset in its row at 52 / 88
  (the hairlines keep the page's left edge, the words sit in from it like
  a table's cells), the value right after it at 156 / 396; on the right
  either three landscape pictures stacked, 576, 348 wide, 112 tall, at tops
  124, 248 and 372 (the same crop for all: `ppt_crop_picture` `crop_fit`
  "shape" after sizing), or one picture 640, 0, 320, 540 running off the top, right
  and bottom edges (640, 64, 320, 476 below a title band). With the page
  border or the left band, bring the frame to the front over the picture
  (`ppt_set_shape_zorder` "bring_to_front"), stop the title at 616, and move
  the slide number to the left of the picture (544, 508). A rule drawn on the
  slide stops at 616 too; one drawn on the layout cannot, so the picture
  covers it, and the check's finding on the picture and the rule is
  intended. Any half-page picture on a framed page does the same.
- Labels are nouns (「会社名」「設立」「所在地」「事業内容」); values are facts.
- The value sits close to its label: the label column is the longest label
  plus 24 to 40, never a wide fixed column that leaves a 2-character label
  far from its value. When the rows are few or short, the block uses the
  room it has (larger pictures, a wider pitch) rather than staying small.
- No colon between label and value: the column does the separating.

## Schedule

Two forms; choose by the content.

### Flow

For up to six steps in order, each with a date or a period: the start of a
service, what happens after the contract. Rows centred on c = 192 + i·56
(i from 0).

| Element | Box | Style |
|---|---|---|
| Date | 36, c − 14, 168, 28 | text box, margins 0, 18 bold `accent1`, right-aligned, middle (「12月18日」「1〜2週目」) |
| Line | `ppt_add_line` 228, first c → 228, last c + 24 | `ppt_set_line` `accent1`, weight 2.25; `ppt_format_connector` `end_arrow` "stealth", `end_arrow_length` "long", `end_arrow_width` "wide" |
| Dot | 222, c − 6, 12, 12 | "oval", `accent1`, no line |
| Who (optional) | 252, c − 14, 104, 28 | "rounded_rectangle", `corner_radius` 1, no line, 16 bold white, margins 0: `accent1` for the audience's steps (「御社」), #8C8C8C for yours (「当社」) |
| Step | 252, c − 16, 520, 32, or 372, c − 16, 552, 32 after a "who" | text box, margins 0, `auto_size` "none", middle, 18 bold `dark1`; an aside in （ ） after it at 14 `dark2` with `ppt_format_text_range` |

A period that covers several steps (「2〜3週間」) can replace their dates: a
"rounded_rectangle" with `corner_radius` 1 in `accent1` at x 172, width 32,
from the first step's c − 16 to the last one's c + 16, its text white 16
bold with `ppt_set_textframe` `orientation` "vertical".

### Table

For more steps, or when each needs a phase, a date, who and what. Build it as
in the data reference ("Tables"), at 36, 168, width 888, rows 40 to 44:

- Columns: phase 176 (`accent1`, 16 bold white, centred; merge it over the
  rows of one phase with `ppt_merge_table_cells`), date 136, who 104 (both
  16 bold `dark1`, centred), what the rest (16 `dark1`, left).
- Date, who and what take the value fill; borders in the page colour.
- At most eight rows. More than that is two pages, or a flow of the phases
  with the detail in the notes.

### Gantt chart

For a plan over weeks or months, where the overlap of the work matters.

| Element | Box | Style |
|---|---|---|
| Task column | 36, top, 216 wide | text boxes, margins 0, 16 bold `dark1` |
| Period header | from x 268 to 924, split into equal columns, at 168, height 32 | rectangles, #8C8C8C, no line; 16 bold white, centred (「1月」) |
| Row | pitch 48 from 216, at most six | hairline 0.75 pt #D9D9D9 under each, 36 → 924 |
| Bar | from its start column to its end column, height 20, centred in the row | rectangle, no line; `accent1` for the work this deck is about, #D9D9D9 for the rest |
| Milestone | a "diamond" 16 × 16 on the row, `accent2` | one or two at most, with a 14 pt label under it |

The lead sentence says when it ends and what decides the date.

## Break page

A break in a session: when it ends, and what comes next.

- The Message page (patterns.md) by default, the page `accent1`; or a photo
  page when the deck still has a full-page picture to spend (at most three,
  "Statement pages" below): a calm picture (a cup, a window), never people looking at the
  camera.
- The title placeholder keeps 「休憩」 in white at the usual place.
- The statement: text box 96, 180, 768, 120, 40 bold white, centred: the
  time to come back, enlarged 1.6× (「15:35に再開します。」), `line_spacing_pt`
  fixed so the line does not drop.
- The second line: 96, 316, 768, 40, 18 white, centred: what comes after the
  break (「後半は、誤解されない描き方です。」).

## Big number page

One number that carries the point, with the frame of a content page and no
lead. The title says what the number means; nothing else on the page
competes with it.

| Element | Box | Style |
|---|---|---|
| Number | 36, 234, 424, 200 | text box, margins 0, `auto_size` "none", `vertical_anchor` "middle", centred, 120 bold `accent1`, its unit at 60 with `ppt_format_text_range` (the one place a number goes past 72) |
| Rule | 476, 254, 0, 160 | line, 1 pt, #D9D9D9 |
| Heading | 508, 254, 416, 32 | text box, margins 0, 24 bold `dark1`: what is counted (「時間外が上限に近いドライバー」) |
| Text | 508, 302, 416, 112 | text box, margins 0, 16 `dark1`, up to four lines, broken at phrases |
| Source | 36, 508, 780, 20 | text box, margins 0, 12 `dark2` |

The block is centred in the object area (168 to 500). A comparison of two
numbers takes two of these halves, 36 and 492 wide 424, with the number at
96. Never three or more numbers in a row (SKILL.md
section 1, item 3).

## Statement pages

A page that says one thing, between sections or before the conclusion. Only
with a picture ("Pictures" above); without one, use a section divider.

Full-page pictures are strong because they are rare. Across the whole deck,
cover included, use at most three, each laid out differently (the photo
cover, one statement page, the question page), and never two in a row.

### Photo page

For a chapter's opening statement or a mission.

- `ppt_add_picture`, then `ppt_crop_picture` to 0, 0, 960, 540 with
  `crop_fit` "shape", `zorder` "back".
- A black rectangle over the whole page with `fill_transparency` 0.5, no line,
  `zorder` "behind_text".
- The statement: text box 72, 168, 816, 120, 32 bold white, left, two lines.
- A supporting paragraph: 72, 300, 816, 120, 18 white, left, line spacing 1.5.
- Text never sits on the photo without the dark layer.

For a mission or a promise, the text centred instead: the statement at
66, 140, 828, 64, 36 bold white, centred, `char_spacing` 4; the paragraph at
66, 232, 828, 240, 18 white, centred, `line_spacing_pt` 40; the section name
18 bold white at 36, 28.

### Framed photo

The picture inside a dark frame, the statement on it.

- The page `ppt_set_slide_background` "solid" #262626.
- The photo at 24, 24, 912, 492, `crop_fit` "shape", `zorder` "back".
- A black rectangle over the photo's box, `fill_transparency` 0.45, no line,
  `zorder` "behind_text".
- The statement centred on the photo: text box 72, 200, 816, 140, 36 bold
  white, centred, `char_spacing` 4, `line_spacing_pt` 56, two lines.

### Question page

A question the audience answers for themselves, from their own experience
(「シフト作成に、毎週何時間かけていますか？」「今年の冬、コンビニのおでんを
食べましたか？」). Not a riddle the next pages solve (「このだしは、誰が
作っていますか？」), and no pointing word (この・これ) standing in for the
subject (japanese.md, State the point).

- The photo on the left half: `ppt_add_picture` at 0, 0, 480, 540, then
  `ppt_crop_picture` `crop_fit` "shape". Keep the picture in colour
  when what it shows is good (food, a product, people at work): grey takes
  the appetite out of it. Make it grey (`ppt_set_picture_format`
  `color_type` "grayscale") only when the question is about a problem, a
  worry or a cost the audience feels. A wide picture cropped to a half page keeps its
  middle; when the subject is off centre, move the crop with `crop_anchor`
  (for a wide picture 0 keeps the left edge, 1 the right edge).
- The panel beside it is the one block allowed on a photo page: it does not
  lie on the photo, it shares the page with it.
- A rectangle 480, 0, 480, 540 in `dark1` (#404040), no line.
- The question: text box 528, 150, 384, 240, `auto_size` "none", 32 bold
  white, `char_spacing` 3, `line_spacing_pt` 52, `space_after` 24; one or two
  questions of two lines each, broken by hand.
- No title at the top: at 36, 12 it would sit on the bare photo. Put the
  question itself in the title placeholder, moved to the question's box and
  styled as the question, so the outline keeps it; `inconsistent_titles` for
  this page is intended.

## Half-bleed picture page

A person, a place or a case, the picture running off three edges on the
left and the page's content on the right. On the 「写真と見出し」 layout
(skill, section 2): title at 352, 12, 572, 52, rule 352 → 924.

- The picture: `ppt_add_picture` at 0, 0, 320, 540, `ppt_crop_picture`
  `crop_fit` "shape", in colour.
- The content in 352 → 924, from 84 (with a lead) or 96: a profile, a
  quote, three facts in stacked rows. Columns: 352 / 272 and 652 / 272, or
  one of 572.
- It counts as a picture page, not a full-page one: at most two in a deck,
  never two in a row.

## Quote page

The words of a real person that carry the point: a customer, an expert, a
participant. Only words someone said or wrote, with the source; never a
quote made up (unless the user allows it, below), and never one put in the
mouth of a real person.

- No lead: the quote is the point.
- The person: a photo 36, 120, 280, 260, cropped to the face and shoulders,
  in colour; name 16 bold `dark1` at 36, 392, 280, 24, centred; role and
  source 12 `dark2` at 36, 420, 280, 40, centred. Without a photo, a
  double circle 160 at 96, 176 (Pictures, "Framed pictures") with an icon
  80 (`accent1`) centred in it, the name at 36, 352 and the role at 36, 380.
- The quote: text box 352, 112, 572, 360, `auto_size` "none", middle, 24 bold
  `dark1`, `line_spacing_pt` 38, the key phrase in `accent1`
  (`ppt_format_text_range`). No quotation marks and no 「」 round the
  whole: the layout says it is a quote.
- The page is sparse on purpose, but a plain photo beside plain text looks
  bare. Frame the person: the photo cut to a circle 240 at 56, 120 with a
  dotted ring or a pale disc (Pictures, "Framed pictures"), or, without a
  photo, the icon inside a double circle. Or tint the quote's side: a
  rectangle of the accent at 10 % from x 336 to the page's right edge, full
  height. One of these, not several.
- When the user allows invented people (a sample deck, a training case),
  a quote may be written, marked under the source at 12 `dark2`:
  「※お客様の声はイメージです」, or for a colleague 「※人物と発言は架空の
  例です」. Still never put words in the mouth of a
  real, named person.

## Exercise page

A task the audience does in the session, then its answer page.

- Title 「演習」 or 「演習1 売上表を読む」. The lead is the task, the one lead
  that asks for an action (「表から、前年より売上が減った店舗を3つ選んで
  ください。」).
- The material on the left: 36, 168, 584, 332 (a table, a chart, a picture
  of the sheet).
- The panel: 644, 168, 280, 332 in the card colour, no line. 「時間」 16 bold
  `dark1` at 668, 192, 232, 24; 「8分」 48 bold `accent1`, the unit at 24, at
  668, 220, 232, 64; a hairline 668 → 900 at 300, 0.75 pt #D9D9D9; then up
  to three steps, a numbered circle 28 at 668, 316 + i·56 and 16 `dark1` text
  at 708, 316 + i·56, 192, 48 (「1人で考える」「隣の人と比べる」).
- Work done on paper or in pairs: say so in a 12 `dark2` note at 36, 508.
- The answer page duplicates it: title 「演習の答え」, the lead states the
  answer, the answer is marked on the same material in `accent1`, and the
  panel gives the reason in place of the time and steps.

## Member introduction

- Photos are rectangles with square corners, the same size and crop for
  everyone (`ppt_crop_picture` `crop_fit` "shape"). Never circles.
- One person: photo 36, 168, 300, 332; name 24 bold at 368, 176; role 16
  `dark2` under it; then the career as a résumé, one line per step with its
  year, 16, the year in a column of its own (「2001年　東京大学経済学部 卒業」
  「2008年　〇〇コンサルティングを経て独立」「2019年　株式会社〇〇を設立」).
  No line ends on a particle (「〜へ」「〜に」): end on the noun or the verb
  stem (「商品開発課に配属」).
  Write it the way a profile is written: noun-ending lines and 「〜を経て」
  「〜在学中に〜」, not a story in です/ます (「創業のきっかけは〜です」). A greeting
  (代表あいさつ) is a separate short message of two or three sentences in
  the person's own voice; the two styles may sit on one page: the greeting
  under the career after a hairline, 368 → 924, 16 `dark1`, no heading.
- Two to four people: one column each from the grid; photo at the top of the
  column (height equal to its width × 0.75), name 20 bold, role 14 `dark2`,
  two lines of career at 14.
