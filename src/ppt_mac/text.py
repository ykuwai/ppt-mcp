"""Text content, formatting and manipulation tools, on Apple Events.

Mirrors ``ppt_com/text.py``. Same function names, same signatures, same
returned shapes; what differs is the walk through PowerPoint's object model.
The pseudo Markdown exporter and the typography checker are mostly arithmetic
over text, so their algorithms are untouched and only the accessors moved.

Four things about text on this side shape the whole module.

**Font formatting only exists under ``font of text range``.** Reaching a font
any other way answers -10006, so every font write here goes through
``text_range.font``.

**There is no ``run``.** ``text range`` has characters, words, sentences, lines
and paragraphs, and nothing between a character and a paragraph. Runs are
rebuilt by reading each character's formatting (``character_fonts``) and
grouping the neighbours that match. When PowerPoint answers for no character
the range is reported as uniformly formatted rather than having runs invented
for it.

**There is no Find or Replace.** Both are done in Python over the text that
comes back, and a replacement is written into just its own character range so
the formatting on either side of it survives.

**``paragraph format`` lost the indents.** ``first line indent``, ``left
indent``, ``right indent`` and tab stops are all gone. ``indent level``
survives, on ``text range`` rather than on ``paragraph format``, which is also
where the COM code reads it, so bullet nesting still works. Anything asking for
a real indent is refused rather than quietly dropped.
"""

import logging
import re

from appscript import k
from appscript.reference import CommandError

from backend.mac_ae import (
    count,
    count_of,
    elements,
    is_missing,
    ppt,
    shape_by_name_or_index as _get_shape,
    shapes_of,
    windows_constant as _windows_constant,
)
from ppt_mac.layouts import layout_target_refusal
from backend.mac_enums import (
    set_mac_color,
    MsoShapeType,
    MsoTextOrientation,
    MsoThemeColorIndex,
    MsoVerticalAnchor,
    PpAutoSize,
    PpBulletType,
    PpNumberedBulletStyle,
    PpParagraphAlignment,
    PpPlaceholderType,
    to_keyword,
)
from backend.unsupported import refusal as _refusal
from utils.color import (
    get_theme_color_index,
    hex_to_rgb_list,
    rgb_list_to_hex,
)
from utils.navigation import goto_slide
from ppt_com.constants import (
    msoGroup, msoPlaceholder,
    ppAutoSizeNone, ppAutoSizeTextToFitShape,
    ppBulletNone, ppBulletNumbered,
)

logger = logging.getLogger(__name__)

# scripts/gen_mac_enums.py did not pair ppAutoSizeTextToFitShape, so the
# generated table stops at "shape to fit text". macOS does have the value. The
# sdef carries it twice under two spellings, `ppAutoSizeTextToFitShape` and
# `text to fit shape`, and both share the code 0x00e50002, so this is a gap in
# the generator rather than a gap in PowerPoint. Patched here so shrink to fit
# can be read and turned off; PowerPoint will not let a script turn it on (see
# _set_textframe_impl). It should disappear the next time the table is
# regenerated.
_AUTO_SIZE = dict(PpAutoSize)
_AUTO_SIZE.setdefault(ppAutoSizeTextToFitShape, k.ppAutoSizeTextToFitShape)

# At module scope rather than inside the branch that uses it, so the name a
# caller passes can be checked before anything is written.
_VERTICAL_ANCHOR_MAP = {
    "top": 1,       # msoAnchorTop
    "middle": 3,    # msoAnchorMiddle
    "bottom": 4,    # msoAnchorBottom
}


# ---------------------------------------------------------------------------
# Small helpers
# ---------------------------------------------------------------------------
def _clean(value):
    """Turn `missing value` into None. Everything else passes through."""
    return None if is_missing(value) else value


def _text_of(text_range) -> str:
    """Read a range's content, treating `missing value` as empty."""
    return _clean(text_range.content()) or ""


def _require_text_frame(shape):
    """Raise the same message COM raises when a shape holds no text."""
    if not shape.has_text_frame():
        raise ValueError(f"Shape '{shape.name()}' does not have a text frame")


def _parts(text_range, each):
    """The paragraphs or lines of a text range, a reference to each.

    Asked for all of them (``text_range.paragraphs.get()``), PowerPoint answers
    with the collection's own reference instead of a list, which ``elements``
    takes for one paragraph however many there are: a text box of two read as
    one. Counting them through the range answers right, and each is then
    taken by index. ``each`` is ``k.paragraph`` or ``k.line``.
    """
    collection = text_range.paragraphs if each == k.paragraph else text_range.lines
    try:
        total = count_of(text_range, each)
    except CommandError:
        return elements(collection)
    return [collection[i] for i in range(1, total + 1)]


def _target_range(text_range, paragraph_index):
    """Return one paragraph, or the whole range when no index was given.

    Out of range says so. Indexing the reference directly would leave the
    caller with -1728, which names nothing.
    """
    if paragraph_index is None:
        return text_range
    paragraphs = _parts(text_range, k.paragraph)
    if paragraph_index < 1 or paragraph_index > len(paragraphs):
        raise ValueError(
            f"Paragraph index {paragraph_index} out of range "
            f"(1-{len(paragraphs)})"
        )
    return paragraphs[paragraph_index - 1]


# ---------------------------------------------------------------------------
# Runs, rebuilt from characters
# ---------------------------------------------------------------------------
# The font properties read for each character, in the order the bulk read
# asks for them and under the names the callers use.
_CHARACTER_FONT = (
    ("bold", k.bold),
    ("italic", k.italic),
    ("underline", k.underline),
    ("font_name", k.font_name),
    ("east_asian_name", k.east_asian_name),
    ("font_size", k.font_size),
    ("font_color", k.font_color),
    ("font_color_theme_index", k.font_color_theme_index),
)

# How many characters are read one at a time before a range is described as a
# whole instead. A character costs about a millisecond (16.114), so a slide's
# worth of text is read in well under a second.
CHARACTER_READ_LIMIT = 2000


def _utf16_length(text) -> int:
    """How many characters PowerPoint counts in ``text``: UTF-16 code units,
    on the Mac as on Windows (an emoji is two)."""
    from ppt_com.text import _utf16_length as units

    return units(text)


def _index_of_unit(content, unit) -> int:
    """The index in ``content`` of PowerPoint's character ``unit`` (0-based)."""
    from ppt_com.text import _index_of_unit as index

    return index(content, unit)


def _units_slice(content, start, length) -> str:
    """The text of PowerPoint's ``characters start thru start+length-1``."""
    return content[_index_of_unit(content, start - 1):_index_of_unit(content, start - 1 + length)]


def _unit_characters(content):
    """``content`` as PowerPoint counts its characters: one entry per UTF-16
    code unit, so an emoji (two units) is itself and then an empty string.

    PowerPoint for Mac's ``character`` elements are UTF-16 code units, and
    each half of an emoji answers the whole emoji as its content, so reading
    them one by one wrote every emoji twice. The text is taken from the
    range's content instead, and the second unit carries none.
    """
    if content.isascii():
        return list(content)
    units = []
    for character in content:
        units.append(character)
        if ord(character) > 0xFFFF:
            units.append("")
    return units


def character_fonts(text_range):
    """Each character of a range with its font, as ``(char, {name: value})``.

    Returns None when PowerPoint will not answer, never a guess.

    The bulk read, ``font color of every character``, is tried first: where
    PowerPoint answers it, it is one event per property for the whole range.
    PowerPoint for Mac 16.114 does not. It answers ``content of every
    character`` with the range's whole text as one string and each font
    property with one value, and the value is not the range's: a colour that
    differs reads back black, and a size that differs reads back as the first
    character's. Taken as the answer, a lead with one pale word in it was
    checked as all black and passed (2026-12-05). So each character is then
    read by index, its whole font record in one event, which follows the
    formatting exactly.
    """
    chars = text_range.characters
    try:
        texts = chars.content.get()
        if isinstance(texts, list) and texts:
            font = chars.font
            columns = [getattr(font, name).get() for name, _code in _CHARACTER_FONT]
            if all(isinstance(c, list) and len(c) == len(texts) for c in columns):
                return [
                    (char, {name: _clean(column[i])
                            for (name, _code), column in zip(_CHARACTER_FONT, columns)})
                    for i, char in enumerate(texts)
                ]
    except Exception:
        logger.debug("Bulk character read refused", exc_info=True)

    try:
        total = count_of(text_range, k.character)
        if not isinstance(total, int) or not 0 < total <= CHARACTER_READ_LIMIT:
            return None
        content = _text_of(text_range)
        units = _unit_characters(content)
        same_count = len(units) == total
        result = []
        for i in range(1, total + 1):
            record = chars[i].font.properties()
            if not isinstance(record, dict):
                return None
            char = units[i - 1] if same_count else _clean(chars[i].content()) or ""
            result.append((char, {name: _clean(record.get(code))
                                  for name, code in _CHARACTER_FONT}))
        return result
    except Exception:
        logger.debug("Character by character read refused", exc_info=True)
        return None


def _character_runs(text_range):
    """Group a range's characters into runs of identical formatting.

    Returns a list of run dicts, or None when PowerPoint will not answer for
    its characters (``character_fonts``). None means "no run detail
    available", not "one plain run", so the caller decides how to degrade
    rather than having a guess handed to it.
    """
    characters = character_fonts(text_range)
    if not characters:
        return None

    runs = []
    position = 1
    for char, font in characters:
        colour = font["font_color"]
        key = (
            font["bold"] is True,
            font["italic"] is True,
            font["underline"] is True,
            font["font_name"],
            font["east_asian_name"],
            font["font_size"],
            tuple(colour) if isinstance(colour, list) else None,
        )
        if runs and runs[-1]["_key"] == key:
            runs[-1]["text"] += char
            runs[-1]["length"] += 1
        else:
            runs.append({
                "_key": key,
                "text": char,
                "start": position,
                "length": 1,
                "font_name": key[3],
                "font_name_fareast": key[4],
                "font_size": key[5],
                "bold": key[0],
                "italic": key[1],
                "underline": key[2],
                "color_hex": rgb_list_to_hex(colour),
            })
        position += 1

    for run in runs:
        del run["_key"]
    return runs


# Characters ppt_get_text reads one at a time before it reads the shape's
# runs through the VBA bridge instead. The run read costs about 0.26 s
# whatever the text, a character about 8.5 ms (16.114, measured 2026-12-11).
_BY_RUN_AFTER = 30


def _runs_by_bridge_impl(slide_index, z, name):
    """A shape's runs as ``_character_runs`` gives them, read through the VBA
    bridge, or None when the shape there is not ``name``.

    VBA's ``TextRange.Runs`` gives each stretch of one formatting, and the
    bridge runs a batch of calls in one event, so the whole text is read in
    about twenty bridge calls rather than an Apple Event a character. Runs
    VBA keeps apart for what is not compared here (a highlight, a language)
    are joined, as the characters would be.
    """
    from backend import vba

    call = vba.current()
    bridge = call.app._b
    shape = call.pres.Slides(slide_index).Shapes(z)
    if shape.Name != name:
        return None
    text_range = shape.TextFrame.TextRange
    every = text_range.Runs()
    count = every.Count

    def get(handles, *members):
        if not handles:
            return [[] for _ in members]
        flat = bridge.run([(h._h, "g", m) for h in handles for m in members])
        return [flat[i::len(members)] for i in range(len(members))]

    runs = bridge.run([(text_range._h, "c", "Runs", j) for j in range(1, count + 1)]) if count else []
    texts, starts, lengths, fonts = get(runs, "Text", "Start", "Length", "Font")
    names, far_east, sizes, bolds, italics, underlines, colours = get(
        fonts, "Name", "NameFarEast", "Size", "Bold", "Italic", "Underline", "Color")
    (rgbs,) = get(colours, "RGB")
    out = []
    for text, start, length, name_, east, size, bold, italic, underline, rgb in zip(
            texts, starts, lengths, names, far_east, sizes, bolds, italics, underlines, rgbs):
        if not isinstance(text, str) or not text:
            continue
        colour = (f"#{rgb & 0xFF:02X}{(rgb >> 8) & 0xFF:02X}{(rgb >> 16) & 0xFF:02X}"
                  if isinstance(rgb, int) else None)
        key = (bold in (True, -1), italic in (True, -1), underline in (True, -1),
               name_ if isinstance(name_, str) else None,
               east if isinstance(east, str) else None,
               float(size) if isinstance(size, (int, float)) else None, colour)
        if out and out[-1]["_key"] == key:
            out[-1]["text"] += text
            out[-1]["length"] += length
            continue
        # Start and Length are both PowerPoint's, in UTF-16 code units (an
        # emoji is two), as ppt_get_text gives them on Windows. Python's
        # len() counted an emoji as one, and every run after it drifted.
        out.append({
            "_key": key, "text": text, "start": start, "length": length,
            "font_name": key[3], "font_name_fareast": key[4], "font_size": key[5],
            "bold": key[0], "italic": key[1], "underline": key[2], "color_hex": colour,
        })
    for run in out:
        del run["_key"]
    return out


def _runs_by_bridge(slide_index, slide, shape, text):
    """``_runs_by_bridge_impl`` for a shape read by Apple Event, or None to
    read it a character at a time: text too short for the run read to pay,
    a name the slide holds more than once, or no bridge."""
    from backend import vba

    if len(text) <= _BY_RUN_AFTER or not vba.ENABLED:
        return None
    try:
        name = shape.name()
        names = slide.shapes.name.get()
        if not isinstance(names, list) or names.count(name) != 1:
            return None
        z = names.index(name) + 1
        if vba.active():
            return _runs_by_bridge_impl(slide_index, z, name)
        return vba.run(_runs_by_bridge_impl, slide_index, z, name)
    except Exception:  # noqa: BLE001 - read by character instead
        logger.debug("Runs through the VBA bridge failed", exc_info=True)
        return None


def _uniform_run(text_range):
    """Describe a range as one run, reading its formatting as a whole.

    The fallback when per character detail is unavailable. A property that
    differs across the range does not always read back as `missing value`:
    16.114 answers a mixed colour as black and a mixed size as the first
    character's, so this is a description of the range, not proof that it is
    uniform.
    """
    text = _text_of(text_range)
    font = text_range.font

    def read(accessor):
        """One property, or None when PowerPoint will not answer for a range."""
        try:
            return _clean(accessor())
        except CommandError:
            return None

    length = read(text_range.text_length)
    return [{
        "text": text,
        "start": 1,
        # PowerPoint's count, in UTF-16 code units, where an emoji is two.
        "length": length if isinstance(length, int) else _utf16_length(text),
        "font_name": read(font.font_name),
        "font_name_fareast": read(font.east_asian_name),
        "font_size": read(font.font_size),
        "bold": read(font.bold) is True,
        "italic": read(font.italic) is True,
        "underline": read(font.underline) is True,
        "color_hex": rgb_list_to_hex(read(font.font_color)),
    }]


# ---------------------------------------------------------------------------
# Font and character range writing
# ---------------------------------------------------------------------------
def _apply_font_props(font, font_name, font_name_fareast, font_size, bold,
                      italic, underline, color, font_color_theme):
    """Apply font properties to a `font of text range` reference.

    Returns a list of sentences for anything that did not land, empty when it
    all did.
    """
    warnings = []
    if font_name is not None:
        font.font_name.set(font_name)
        # Windows' documented behaviour, that a Latin name also becomes the
        # East Asian one unless overridden. It does not always take here.
        # PowerPoint for Mac accepts the write and keeps the old value when the
        # font has no East Asian glyphs, saying nothing about it. Setting
        # Arial left Hiragino Sans in place; setting Meiryo replaced it. So it
        # is asked for and then read back, and a refusal is reported rather
        # than assumed to have worked.
        font.east_asian_name.set(font_name)
        if font_name_fareast is None and not _east_asian_took(font, font_name):
            warnings.append(
                f"The East Asian font was left as it was. '{font_name}' has no "
                "East Asian glyphs, and PowerPoint for Mac keeps the old East "
                "Asian font in that case without reporting anything. Japanese "
                "and Chinese text is still in the previous font. Pass "
                "font_name_fareast to choose one."
            )
    if font_name_fareast is not None:
        font.east_asian_name.set(font_name_fareast)  # override East Asian independently
        if not _east_asian_took(font, font_name_fareast):
            warnings.append(
                f"font_name_fareast '{font_name_fareast}' was not applied. "
                "PowerPoint for Mac keeps the East Asian font it had when the "
                "one it is given has no East Asian glyphs, and says nothing. "
                "Check the spelling, and that the font is installed."
            )
    if font_name is not None and font_name_fareast is not None:
        # PowerPoint for Mac writes the East Asian name over the Latin
        # characters of the range too: "make up # 起動する" given Menlo and
        # Hiragino Sans came back with "make up # " in Hiragino Sans. Writing
        # the Latin name again afterwards leaves the East Asian one in place.
        font.font_name.set(font_name)
        if not _east_asian_took(font, font_name_fareast):
            warnings.append(
                f"'{font_name}' replaced the East Asian font when it was set "
                f"after '{font_name_fareast}', so Japanese and Chinese text is "
                f"in '{font_name}'. Choose a Latin font without East Asian "
                "glyphs, or set the East Asian font alone."
            )
    if font_size is not None:
        font.font_size.set(font_size)
    if bold is not None:
        font.bold.set(bool(bold))
    if italic is not None:
        font.italic.set(bool(italic))
    if underline is not None:
        font.underline.set(bool(underline))
    if color is not None:
        set_mac_color(font, "font_color", color)
    if font_color_theme is not None:
        font.font_color_theme_index.set(
            to_keyword(
                MsoThemeColorIndex,
                get_theme_color_index(font_color_theme),
                "theme color",
            )
        )
    return warnings


def _east_asian_took(font, wanted: str) -> bool:
    """Whether the East Asian font is the one that was just asked for."""
    try:
        current = font.east_asian_name()
    except CommandError:
        # No way to tell, so nothing is claimed either way. A warning that
        # might be wrong is worse than none.
        return True
    return is_missing(current) or str(current) == wanted


def _character_range(text_range, start, length):
    """Reference the characters COM would call ``Characters(start, length)``.

    AppleScript's ``thru`` is inclusive at both ends, so a run of ``length``
    characters beginning at ``start`` ends at ``start + length - 1``.
    """
    return text_range.characters[start:start + length - 1]


def _apply_font_to_range(text_range, start, length, props):
    """Format one character range, one character at a time if it has to be.

    A range specifier is a single reference, so the whole span is normally one
    event. PowerPoint is not documented to accept a property write against a
    plural reference though, so a refusal falls back to writing each character
    on its own rather than reporting a success that never happened.
    """
    if length < 1:
        return []
    try:
        return _apply_font_props(
            _character_range(text_range, start, length).font, **props
        )
    except CommandError:
        logger.debug("Range font write refused; falling back per character",
                     exc_info=True)
    warnings = []
    for i in range(start, start + length):
        for note in _apply_font_props(text_range.characters[i].font, **props):
            # The same refusal once per character is noise, not information.
            if note not in warnings:
                warnings.append(note)
    return warnings


def _apply_highlight(text_range, highlight_color, start=None, length=None):
    """Apply a text highlight, or say why clearing one is not on offer.

    Returns None when the highlight was applied, or a sentence explaining the
    refusal. macOS has a real ``highlight color`` on ``font``, so setting one
    is a single write and needs none of the Windows ClearFormatting dance. What
    it has no word for is removing one. There is no "no highlight" value in the
    dictionary, and guessing at ``missing value`` would be exactly the write
    that reports success and does nothing.
    """
    if highlight_color.lower() == "clear":
        return (
            "highlight_color='clear' was not applied. PowerPoint for Mac's "
            "font carries a highlight color but no word for removing one, and "
            "the Windows workaround goes through a ribbon command that has no "
            "Apple Event equivalent. The existing highlight is unchanged."
        )

    rgb = hex_to_rgb_list(highlight_color)
    if start is not None and length is not None:
        if length < 1:
            return None
        try:
            _character_range(text_range, start, length).font.highlight_color.set(rgb)
        except CommandError:
            for i in range(start, start + length):
                text_range.characters[i].font.highlight_color.set(rgb)
    else:
        text_range.font.highlight_color.set(rgb)
    return None


# ---------------------------------------------------------------------------
# Helpers for ppt_get_all_text
# ---------------------------------------------------------------------------
def _is_all_bold(shape) -> bool:
    """Check if ALL text in a shape is bold.

    One read rather than a walk over runs. A range whose characters disagree
    answers `missing value`, which is precisely the "not all bold" case, so the
    cheap question and the right question are the same one here.
    """
    try:
        tr = shape.text_frame.text_range
        text = _text_of(tr).strip()
        if not text:
            return False
        return _clean(tr.font.bold()) is True
    except Exception:
        return False


def _runs_to_markdown(paragraph) -> str:
    """Convert a paragraph's runs to Markdown with bold/italic markers.

    Merges consecutive runs with identical formatting to avoid
    fragmented markers like **word1****word2**.
    """
    runs = _character_runs(paragraph)
    if runs is None:
        # No per character detail. Describe the paragraph as one run using its
        # formatting as a whole, which loses mixed emphasis rather than
        # inventing it.
        try:
            runs = _uniform_run(paragraph)
        except Exception:
            return _text_of(paragraph).replace("\r", "").replace("\v", "\n")

    raw = []
    for run in runs:
        text = run["text"].replace("\r", "").replace("\v", "\n")
        if not text:
            continue
        raw.append({"text": text, "bold": run["bold"], "italic": run["italic"]})

    if not raw:
        return _text_of(paragraph).replace("\r", "").replace("\v", "\n")
    return _format_runs(raw)


def _format_runs(raw) -> str:
    """Runs as Markdown: utils.deck_text.format_runs, shared with Windows
    and the read from a copy."""
    from utils.deck_text import format_runs

    return format_runs(raw)


def _plain_text(text_range) -> str:
    """Extract plain text from a text range, stripping formatting markers."""
    try:
        return _text_of(text_range).replace("\r", " ").replace("\v", " ").strip()
    except Exception:
        return ""


def _shape_paragraphs_to_markdown(shape, as_heading: str = "") -> str:
    """Convert a shape's paragraphs to Markdown text.

    Args:
        shape: shape reference with a text frame
        as_heading: If set (e.g. "#" or "##"), render as heading
    """
    try:
        tr = shape.text_frame.text_range
    except Exception:
        return ""

    if as_heading:
        # For headings, use plain text (bold markers are redundant for # and ##)
        text = _plain_text(tr)
        if not text:
            return ""
        return f"{as_heading} {text}"

    numbered = to_keyword(PpBulletType, ppBulletNumbered, "bullet type")

    lines = []
    for para in _parts(tr, k.paragraph):
        text = _runs_to_markdown(para).strip()
        if not text:
            # Preserve empty paragraph as blank line
            lines.append("")
            continue

        # Detect bullet. `indent level` lives on the text range here rather
        # than on the paragraph format, which is also where COM reads it.
        indent_level = _clean(para.indent_level()) or 1
        bullet_prefix = ""
        try:
            bullet = para.paragraph_format.bullet_format
            if bullet.visible() is True:
                indent = "  " * max(0, indent_level - 1)
                if bullet.bullet_type() == numbered:
                    bullet_prefix = f"{indent}1. "
                else:
                    bullet_prefix = f"{indent}- "
        except Exception:
            pass

        lines.append(f"{bullet_prefix}{text}")

    return "\n".join(lines)


def _table_to_markdown(shape) -> str:
    """Convert a table shape to a Markdown table.

    Note: Cell text is extracted as plain text; inline bold/italic
    formatting within table cells is not preserved.
    """
    try:
        table = shape.table_object
        rows = shape.number_of_rows()
        cols = shape.number_of_columns()

        md_rows = []
        for r in range(1, rows + 1):
            cells = []
            for c in range(1, cols + 1):
                try:
                    # By index, never `get cell from`. The command answers
                    # with a reference that will not resolve, so every cell
                    # came back empty here. See ppt_mac/tables.py.
                    cell = table.rows[r].cells[c]
                    text = _text_of(cell.shape.text_frame.text_range)
                    text = text.replace("\r", " ").replace("\v", " ").replace("|", "\\|").strip()
                except Exception:
                    text = ""
                cells.append(text)
            md_rows.append("| " + " | ".join(cells) + " |")

            # Add header separator after first row
            if r == 1:
                md_rows.append("| " + " | ".join(["---"] * cols) + " |")

        return "\n".join(md_rows)
    except Exception:
        return ""


def _collect_text_shapes(slide) -> list:
    """Collect all text-bearing shapes from a slide with position info.

    Returns a list of dicts with keys:
        shape, top, left, width, height, is_title, is_subtitle,
        has_table, is_group
    Skips SlideNumber, Header, Footer, Date placeholders.
    """
    from ppt_com.text import (
        _SKIP_PLACEHOLDER_TYPES,
        _SUBTITLE_PLACEHOLDER_TYPES,
        _TITLE_PLACEHOLDER_TYPES,
    )
    placeholder_kind = to_keyword(MsoShapeType, msoPlaceholder, "shape type")
    group_kind = to_keyword(MsoShapeType, msoGroup, "shape type")

    shapes = []

    def _process_shape(shape, offset_top=0.0, offset_left=0.0):
        """Process a single shape (may be called recursively for groups)."""
        # Check placeholder skip / classify
        is_title = False
        is_subtitle = False
        shape_kind = shape.shape_type()
        if shape_kind == placeholder_kind:
            try:
                # `placeholder type` is declared on `place holder`, and a shape
                # reached through `shapes` still answers it when the object
                # really is one. The try/except is what covers the case where
                # it does not, exactly as on the COM side.
                ph_type = _windows_constant(
                    PpPlaceholderType, shape.placeholder_type()
                )
                if ph_type in _SKIP_PLACEHOLDER_TYPES:
                    return
                is_title = ph_type in _TITLE_PLACEHOLDER_TYPES
                is_subtitle = ph_type in _SUBTITLE_PLACEHOLDER_TYPES
            except Exception:
                pass

        # A group answers no members over Apple Events (shapes counts 0), so
        # its members are read from the package `copy shape` writes for it.
        if shape_kind == group_kind:
            try:
                shapes.extend(_group_text_infos(shape))
            except Exception as exc:  # noqa: BLE001 - a group that cannot be read is skipped
                logger.debug("Could not read the text inside a group: %s", exc)
            return

        info = {
            "shape": shape,
            "top": shape.top() + offset_top,
            "left": shape.left_position() + offset_left,
            "width": shape.width(),
            "height": shape.height(),
            "is_title": is_title,
            "is_subtitle": is_subtitle,
            "has_table": False,
        }

        # Check for table
        try:
            if shape.has_table():
                info["has_table"] = True
                shapes.append(info)
                return
        except Exception:
            pass

        # Check for text
        try:
            if shape.has_text_frame():
                if shape.text_frame.has_text():
                    shapes.append(info)
        except Exception:
            pass

    for shape in shapes_of(slide):
        _process_shape(shape)

    return shapes


def _package_paragraphs(member) -> list:
    """A group member's paragraphs, read from the package: each one's runs as
    {"text", "bold", "italic"} (a line break as \\n), the bullet the
    paragraph itself sets ("bullet", "number" or None) and its level."""
    from gvml.package import NS_A

    a = f"{{{NS_A}}}"
    body = member.find(f"{a}txSp/{a}txBody")
    if body is None:
        return []
    out = []
    for paragraph in body.findall(f"{a}p"):
        runs = []
        for child in paragraph:
            if child.tag in (f"{a}r", f"{a}fld"):
                rpr = child.find(f"{a}rPr")
                t = child.find(f"{a}t")
                runs.append({
                    "text": (t.text or "") if t is not None else "",
                    "bold": rpr is not None and rpr.get("b") == "1",
                    "italic": rpr is not None and rpr.get("i") == "1",
                })
            elif child.tag == f"{a}br":
                runs.append({"text": "\n", "bold": False, "italic": False})
        ppr = paragraph.find(f"{a}pPr")
        bullet = None
        if ppr is not None:
            if ppr.find(f"{a}buAutoNum") is not None:
                bullet = "number"
            elif ppr.find(f"{a}buChar") is not None:
                bullet = "bullet"
        level = int(ppr.get("lvl", "0")) + 1 if ppr is not None else 1
        out.append({"runs": runs, "bullet": bullet, "level": level})
    return out


def _text_members(element) -> list:
    """The element itself, or every shape inside it when it is a group."""
    from gvml import shapes as gvml_shapes

    if not element.tag.endswith("}grpSp"):
        return [element]
    found = []
    for child in element:
        if child.tag in gvml_shapes._NON_VISUAL:
            found += _text_members(child)
    return found


def _group_text_infos(group) -> list:
    """The text of a group's members, as _collect_text_shapes reports a shape.

    Each member that holds text is one entry, at its box on the slide (a
    member of a group inside the group at that inner group's box), with its
    paragraphs read from the package rather than a shape reference, since
    there is none to read them from. The clipboard is put back afterwards.
    """
    from gvml import canvas as gvml_canvas
    from gvml import shapes as gvml_shapes
    from ppt_mac.gvml_paste import Clipboard, Refused, copy_shape_package

    clip = Clipboard.take()
    try:
        try:
            package = copy_shape_package(group, clip, "ppt_get_all_text")
        except Refused:
            return []
    finally:
        clip.restore()
    root = gvml_shapes.only_child(
        gvml_canvas.children(gvml_canvas.parse(package.drawing())), "group")
    boxes = gvml_shapes.group_items(root)
    direct = [child for child in root if child.tag in gvml_shapes._NON_VISUAL]

    infos = []
    for child, box in zip(direct, boxes):
        for member in _text_members(child):
            paragraphs = _package_paragraphs(member)
            if not any(run["text"].strip() for p in paragraphs for run in p["runs"]):
                continue
            infos.append({
                "shape": None, "paragraphs": paragraphs,
                "top": box["top"], "left": box["left"],
                "width": box["width"], "height": box["height"],
                "is_title": False, "is_subtitle": False, "has_table": False,
            })
    return infos


def _paragraphs_to_markdown(paragraphs, as_heading: str = "") -> str:
    """_shape_paragraphs_to_markdown for paragraphs read from a package."""
    if as_heading:
        text = " ".join("".join(r["text"] for r in p["runs"]) for p in paragraphs)
        return f"{as_heading} {' '.join(text.split())}"
    lines = []
    for p in paragraphs:
        text = _format_runs([dict(r) for r in p["runs"] if r["text"]]).strip()
        if not text:
            lines.append("")
            continue
        indent = "  " * max(0, p["level"] - 1)
        prefix = {"number": f"{indent}1. ", "bullet": f"{indent}- "}.get(p["bullet"], "")
        lines.append(f"{prefix}{text}")
    return "\n".join(lines)


def _shape_info_to_markdown(info: dict, subheading_level: str = "##") -> str:
    """Convert a single shape_info dict to Markdown text."""
    if info.get("paragraphs") is not None:
        runs = [r for p in info["paragraphs"] for r in p["runs"] if r["text"].strip()]
        if runs and all(r["bold"] for r in runs):
            return _paragraphs_to_markdown(info["paragraphs"], as_heading=subheading_level)
        return _paragraphs_to_markdown(info["paragraphs"])
    shape = info["shape"]

    # Table
    if info["has_table"]:
        return _table_to_markdown(shape)

    # Title
    if info["is_title"]:
        return _shape_paragraphs_to_markdown(shape, as_heading="#")

    # A subtitle is plain text, with no heading marker
    if info["is_subtitle"]:
        return _shape_paragraphs_to_markdown(shape)

    # All-bold → subheading (level depends on context)
    if _is_all_bold(shape):
        return _shape_paragraphs_to_markdown(shape, as_heading=subheading_level)

    # Regular text
    return _shape_paragraphs_to_markdown(shape)


def _slide_to_markdown(slide, slide_index: int) -> str:
    """Convert a single slide to pseudo-Markdown.

    The layout algorithm is the COM module's, unchanged; only the reads moved.
    """
    # The row and column arrangement is pure arithmetic over the dicts above,
    # so it is shared rather than copied. Imported here rather than at module
    # scope because ppt_com/text.py imports this module at the bottom of its
    # own file, so an "import ppt_mac.text first" ordering would otherwise run
    # that swap block against a module that has defined nothing yet, and the
    # swap would silently not happen. By call time both are fully loaded.
    from ppt_com.text import _arrange

    # Check if slide is hidden
    hidden = ""
    try:
        if slide.slide_show_transition.hidden():
            hidden = " (hidden)"
    except Exception:
        pass
    parts = [f"== Slide {slide_index}{hidden} =="]

    shape_infos = _collect_text_shapes(slide)
    if not shape_infos:
        parts.append("(no text)")
        return "\n".join(parts)

    _arrange(parts, shape_infos, _shape_info_to_markdown)
    return "\n".join(parts)


def _copy_deck_impl():
    """None: Apple Events have no SaveCopyAs, so without the add-in the deck
    is read shape by shape. With it, the Windows implementation runs."""
    return None


def _get_all_text_impl(slide_indices) -> str:
    """Extract all text from the presentation as pseudo-Markdown.

    Runs on the Apple Event thread.
    """
    pres = ppt._get_pres_impl()
    total_slides = count(pres.slides)

    if slide_indices is None:
        indices = list(range(1, total_slides + 1))
    else:
        indices = slide_indices

    slide_parts = []
    for idx in indices:
        if idx < 1 or idx > total_slides:
            slide_parts.append(
                f"== Slide {idx} ==\n(invalid slide index, "
                f"presentation has {total_slides} slides)"
            )
            continue
        slide = pres.slides[idx]
        slide_parts.append(_slide_to_markdown(slide, idx))

    return "\n\n".join(slide_parts)


# ---------------------------------------------------------------------------
# Apple Event implementation functions
# ---------------------------------------------------------------------------
def _set_text_impl(slide_index: int, shape_name_or_index, text,
                   start=None, length=None, search_text=None, occurrence=1,
                   runs=None) -> dict:
    from ppt_com.text import (
        _check_format_spec, _for_powerpoint, run_offsets,
    )

    try:
        shape, tr = _text_frame_of(slide_index, shape_name_or_index)
    except ValueError:
        # A group's member is reached through the group's clipboard package
        # (#220), for the whole text or a span inside one line; runs need the
        # live text range, which a member does not have here. Only for a name
        # no shape on the slide has: a shape that is there and holds no text
        # says so.
        if (isinstance(shape_name_or_index, str)
                and shape_name_or_index not in _top_level_names(slide_index)):
            if runs is not None:
                raise ValueError(
                    f"'{shape_name_or_index}' is not on slide {slide_index} at the "
                    "top level. If it is inside a group, its runs cannot be "
                    "written there: set the text, then format it with "
                    "ppt_format_text."
                ) from None
            from ppt_mac.groups import set_member_text

            member = set_member_text(slide_index, shape_name_or_index, text, start,
                                     length, search_text, occurrence)
            if member is not None:
                return member
        raise
    name = shape.name()

    if runs is not None:
        for spec in runs:
            _check_format_spec(spec)
        spans = run_offsets(runs)
        whole = _for_powerpoint("".join(run["text"] for run in runs))
        tr.content.set(whole)
        if whole and not _clean(tr.content()):
            raise RuntimeError(
                f"PowerPoint reported no error but shape '{name}' is still "
                "empty. The text was not written."
            )
        warnings, unsupported = [], []
        for (run_start, run_length), spec in zip(spans, runs):
            if not run_length:
                continue
            _, span_warnings, span_unsupported = _format_span(
                shape, tr, whole, run_start, run_length, spec)
            warnings += span_warnings
            unsupported += span_unsupported
        result = {
            "status": "success",
            "slide_index": slide_index,
            "shape_name": name,
            "text_length": tr.text_length(),
            "paragraph_count": len(_parts(tr, k.paragraph)),
            "runs": [
                {"index": i, "text": _units_slice(whole, run_start, run_length),
                 "start": run_start, "length": run_length}
                for i, (run_start, run_length) in enumerate(spans, start=1)
            ],
        }
        if unsupported:
            result["partial"] = True
            result["unsupported"] = sorted(set(unsupported))
        if warnings:
            result["warnings"] = sorted(set(warnings))
        return result

    text = _for_powerpoint(text)

    if start is not None or search_text is not None:
        full_text = _text_of(tr)
        said = []
        [(start, length)] = _powerpoint_spans(
            slide_index, shape, full_text, [(start, length, search_text, occurrence)], said)
        result = {
            "status": "success",
            "slide_index": slide_index,
            "shape_name": name,
            "start": start,
            "replaced_length": length,
            "written_length": _utf16_length(text),
        }
        if not _insert_or_replace(tr, full_text, start, length, text):
            # The frame is rewritten whole, which is the one case where a
            # span edit costs the formatting it was meant to keep.
            first = _index_of_unit(full_text, start - 1)
            rewritten = (full_text[:first] + text
                         + full_text[_index_of_unit(full_text, start - 1 + length):])
            tr.content.set(rewritten)
            result["warnings"] = [
                f"Shape '{name}' refused a character range write, so its "
                "whole text frame was rewritten and any mixed formatting "
                "inside it is now uniform."
            ]
        if said:
            result["warnings"] = result.get("warnings", []) + said
        result["text"] = _text_of(tr)
        result["text_length"] = tr.text_length()
        return result

    tr.content.set(text)

    # Nothing is trusted because it did not raise.
    written = _clean(tr.content())
    if text and not written:
        raise RuntimeError(
            f"PowerPoint reported no error but shape '{name}' is still "
            "empty. The text was not written."
        )

    return {
        "status": "success",
        "slide_index": slide_index,
        "shape_name": name,
        "text_length": tr.text_length(),
        "paragraph_count": len(_parts(tr, k.paragraph)),
    }


def _measure_text(shape, tr):
    """The macOS half of ppt_com.text._measure_text.

    `bounds width` and `bounds height` are on a text range here, and a line is
    a text range, so the per line sizes come from the same property the whole
    block uses. Each read stands on its own, so a line PowerPoint will not
    measure costs its own two numbers and still reports its text.
    """
    from ppt_com.text import build_measurement
    from ppt_mac.shapes import _text_frame_state

    state = _text_frame_state(shape) or {}

    lines = []
    try:
        line_refs = _parts(tr, k.line)
    except Exception:
        line_refs = []
    for line in line_refs:
        entry = {"text": None, "width_pt": None, "height_pt": None}
        try:
            entry["text"] = _text_of(line)
        except Exception:
            pass
        try:
            entry["width_pt"] = round(line.bounds_width(), 2)
        except Exception:
            pass
        try:
            entry["height_pt"] = round(line.bounds_height(), 2)
        except Exception:
            pass
        lines.append(entry)

    # An empty frame has no bounds, and asking for them is an error rather
    # than a zero.
    text_width = text_height = None
    try:
        text_width = round(tr.bounds_width(), 2)
        text_height = round(tr.bounds_height(), 2)
    except Exception:
        pass

    return build_measurement(
        lines, text_width, text_height,
        round(shape.width(), 2), round(shape.height(), 2),
        state.get("margins"), state.get("word_wrap"), state.get("autofit"),
        state.get("orientation"),
    )


def _get_text_impl(slide_index: int, shape_name_or_index, measure=False) -> dict:
    ppt._get_app_impl()
    pres = ppt._get_pres_impl()
    slide = pres.slides[slide_index]
    shape = _get_shape(slide, shape_name_or_index)

    _require_text_frame(shape)

    tr = shape.text_frame.text_range

    result = {
        "status": "success",
        "shape_name": shape.name(),
        "text": _text_of(tr),
        "text_length": tr.text_length(),
        "paragraph_count": len(_parts(tr, k.paragraph)),
    }

    paragraphs = []
    for i, para in enumerate(_parts(tr, k.paragraph), start=1):
        paragraphs.append({
            "index": i,
            "text": _text_of(para),
            "indent_level": _clean(para.indent_level()),
            "alignment": _windows_constant(
                PpParagraphAlignment, para.paragraph_format.alignment()
            ),
        })
    result["paragraphs"] = paragraphs

    runs = _runs_by_bridge(slide_index, slide, shape, result["text"]) or _character_runs(tr)
    if runs is None:
        runs = _uniform_run(tr)
        result["runs_note"] = (
            "PowerPoint has no run element on macOS, and it did not answer for "
            "this shape's characters, which its runs are rebuilt from (or the "
            f"text is longer than {CHARACTER_READ_LIMIT} characters), so the text "
            "is reported as one run using the formatting of the range as a "
            "whole. Where the formatting differs within it, PowerPoint for Mac "
            "reads a colour as black and a size as the first character's."
        )
    result["runs"] = [dict(run, index=i) for i, run in enumerate(runs, start=1)]

    if measure:
        result["measurement"] = _measure_text(shape, tr)

    return result


def _apply_char_spacing(text_range, spacing, start=None, length=None):
    """Set the space between characters, on the whole range or one span.

    ``spacing`` of ``font`` is in points, as COM's TextFrame2 Font.Spacing,
    and a ``thru`` range takes it in one write and reads it back (16.114).
    """
    from ppt_com.text import _char_spacing_warning

    target = text_range if start is None else _character_range(text_range, start, length)
    target.font.spacing.set(spacing)
    got = _clean(target.font.spacing())
    return _char_spacing_warning(spacing, got if isinstance(got, (int, float)) else None)


def _format_text_impl(slide_index, shape_name_or_index,
                      font_name, font_name_fareast, font_size, bold, italic, underline,
                      color, font_color_theme, highlight_color, char_spacing=None,
                      layout_name=None, design_index=None) -> dict:
    if layout_name is not None:
        if highlight_color is not None or char_spacing is not None:
            what = "highlight_color" if highlight_color is not None else "char_spacing"
            return _refusal(
                "ppt_format_text",
                f"{what} on a layout's shape is out of reach on macOS: Apple Events "
                "answer no shapes for a custom layout, and the VBA add-in that "
                "reaches them cannot write a highlight or character spacing. "
                "Nothing was changed.",
                [
                    f"Call again without {what}: the other font properties reach "
                    "a layout's shape through the add-in",
                    f"Set {what} on the slide's own copy of the text (slide_index, "
                    "no layout_name)",
                ],
                error=f"ppt_format_text cannot take {what} with layout_name on macOS",
            )
        return layout_target_refusal("ppt_format_text")
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.slides[slide_index]
    try:
        shape = _get_shape(slide, shape_name_or_index)
    except ValueError:
        # A group's member, through the group's package as ppt_set_text
        # reaches one (#220). A highlight is not a run property there.
        if (isinstance(shape_name_or_index, str)
                and shape_name_or_index not in _top_level_names(slide_index)):
            if highlight_color is not None or char_spacing is not None:
                what = "a highlight" if highlight_color is not None else "char_spacing"
                raise ValueError(
                    f"'{shape_name_or_index}' is not on slide {slide_index} at the "
                    f"top level. If it is inside a group, {what} cannot be "
                    "written there; everything else ppt_format_text takes can be. "
                    "Ungroup it (ppt_ungroup_shapes), format it, and group it again."
                ) from None
            from ppt_mac.groups import format_member_text

            member = format_member_text(
                slide_index, shape_name_or_index, font_name, font_name_fareast,
                font_size, bold, italic, underline, font_color_theme or color)
            if member is not None:
                return member
        raise

    _require_text_frame(shape)

    tr = shape.text_frame.text_range
    warnings = _apply_font_props(
        tr.font, font_name, font_name_fareast, font_size, bold, italic,
        underline, color, font_color_theme,
    )

    if char_spacing is not None:
        spaced = _apply_char_spacing(tr, char_spacing)
        if spaced:
            warnings.append(spaced)

    warning = None
    if highlight_color is not None:
        warning = _apply_highlight(tr, highlight_color)

    result = {
        "status": "success",
        "shape_name": shape.name(),
        "formatted_text": _text_of(tr),
        # COM reports the range's own start and length; on macOS those are
        # `offset` and `text length` of the same range.
        "start": tr.offset(),
        "length": tr.text_length(),
    }
    if warning:
        result["partial"] = True
        result["unsupported"] = ["highlight_color=clear"]
        warnings.append(warning)
    if warnings:
        result["warnings"] = warnings
    return result


def _top_level_names(slide_index):
    from ppt_mac.shapes import _shape_names

    return _shape_names(ppt._get_pres_impl().slides[slide_index])


def _text_frame_of(slide_index, shape_name_or_index):
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.slides[slide_index]
    shape = _get_shape(slide, shape_name_or_index)
    _require_text_frame(shape)
    return shape, shape.text_frame.text_range


def _spans_by_bridge_impl(slide_index, z, name, spans):
    """Each span as ppt_com.text._text_span gives it on Windows, the same
    code run on the bridge's TextRange, or None when the shape is not ``name``."""
    from backend import vba
    from ppt_com.text import _text_span

    shape = vba.current().pres.Slides(slide_index).Shapes(z)
    if shape.Name != name:
        return None
    text_range = shape.TextFrame.TextRange
    return [_text_span(text_range, name, *span) for span in spans]


def _powerpoint_spans(slide_index, shape, full_text, spans, said=None):
    """Each ``(start, length, search_text, occurrence)`` as PowerPoint counts
    it: 1-based, in UTF-16 code units, where an emoji is two.

    Text is found by PowerPoint through the VBA bridge, with the code Windows
    runs, so its place is PowerPoint's own. With the bridge off, or a name
    the slide holds more than once, it is counted from the text instead,
    Apple Events' characters being UTF-16 code units too. A bridge that was
    wanted and failed is counted from the text as well, and said in ``said``
    (the result's warnings). A search that finds nothing is refused either
    way.
    """
    from backend import vba
    from ppt_com.text import TextNotFound, _unit_span

    name = shape.name()
    if vba.ENABLED and any(span[2] is not None for span in spans):
        try:
            names = ppt._get_pres_impl().slides[slide_index].shapes.name.get()
            if isinstance(names, list) and names.count(name) == 1:
                z = names.index(name) + 1
                found = (_spans_by_bridge_impl(slide_index, z, name, spans)
                         if vba.active()
                         else vba.run(_spans_by_bridge_impl, slide_index, z, name, spans))
                if found is not None:
                    return [tuple(span) for span in found]
        except TextNotFound:
            raise
        except Exception as e:  # noqa: BLE001 - counted from the text, and said
            logger.warning("Find through the VBA bridge failed: %s", e)
            if said is not None:
                said.append(
                    f"The text was found by counting it here, not by PowerPoint's own "
                    f"search through the VBA add-in, which failed ({e}). The two agree "
                    "on plain text; check the result if the text has emoji or characters "
                    "PowerPoint joins.")
    # Apple Events hand paragraph breaks over as PowerPoint holds them, \r,
    # and a caller writes \n; one character for one, so no place moves.
    caller_text = full_text.replace("\r", "\n")
    return [_unit_span(caller_text, name, *span) for span in spans]


def _format_span(shape, tr, full_text, start, length, spec) -> tuple:
    """Apply one span's formatting. Returns (entry, warnings, unsupported)."""
    warnings = _apply_font_to_range(tr, start, length, {
        "font_name": spec.get("font_name"),
        "font_name_fareast": spec.get("font_name_fareast"),
        "font_size": spec.get("font_size"),
        "bold": spec.get("bold"),
        "italic": spec.get("italic"),
        "underline": spec.get("underline"),
        "color": spec.get("color"),
        "font_color_theme": spec.get("font_color_theme"),
    })

    if spec.get("char_spacing") is not None and length >= 1:
        spaced = _apply_char_spacing(tr, spec["char_spacing"], start, length)
        if spaced:
            warnings.append(spaced)

    if spec.get("font_size") is not None:
        aligned = _align_baselines(tr)
        if aligned:
            warnings.append(aligned)

    unsupported = []
    if spec.get("highlight_color") is not None:
        warning = _apply_highlight(tr, spec["highlight_color"], start, length)
        if warning:
            unsupported.append("highlight_color=clear")
            warnings.append(warning)

    entry = {
        # Sliced from the text already read rather than asked for again. A
        # `thru` range answers one value per element, so reading its content
        # back would give a list of single characters instead of a string.
        "formatted_text": _units_slice(full_text, start, length),
        "start": start,
        "length": length,
    }
    return entry, warnings, unsupported


def _align_baselines(tr):
    """Stand characters of every size on one baseline (ppt_com.text's twin).

    Japanese text's default alignment centres an enlarged span on its line,
    so the span's foot sits above the text around it; checked on 16.114.
    """
    pf = tr.paragraph_format
    try:
        pf.baseline_alignment.set(k.text_baseline_align_baseline)
        got = pf.baseline_alignment()
    except CommandError as exc:
        got = f"an error ({exc})"
    from ppt_com.text import _baseline_warning, ppBaselineAlignBaseline

    return _baseline_warning(
        ppBaselineAlignBaseline if got == k.text_baseline_align_baseline else got)


def _format_text_ranges_impl(slide_index, shape_name_or_index, base, ranges) -> dict:
    """The macOS half of ppt_com.text._format_text_ranges_impl.

    Same order, same rule that every span is resolved before anything is
    written. FrozenRedraw is a no-op here, the whole call being one round of
    Apple Events rather than a visible sequence.
    """
    shape, tr = _text_frame_of(slide_index, shape_name_or_index)
    name = shape.name()
    full_text = _text_of(tr)

    said = []
    spans = _powerpoint_spans(slide_index, shape, full_text, [
        (spec.get("start"), spec.get("length"),
         spec.get("search_text"), spec.get("occurrence", 1))
        for spec in ranges
    ], said)

    from ppt_com.text import _check_format_spec

    for spec in ([base] if base else []) + list(ranges):
        _check_format_spec(spec)

    warnings, unsupported, applied = list(said), [], []
    if base:
        _, base_warnings, base_unsupported = _format_span(
            shape, tr, full_text, 1, _utf16_length(full_text), base)
        warnings += base_warnings
        unsupported += base_unsupported

    for (start, length), spec in zip(spans, ranges):
        entry, span_warnings, span_unsupported = _format_span(
            shape, tr, full_text, start, length, spec)
        applied.append(entry)
        warnings += span_warnings
        unsupported += span_unsupported

    result = {
        "status": "success",
        "shape_name": name,
        "count": len(applied),
        "ranges": applied,
    }
    if unsupported:
        result["partial"] = True
        result["unsupported"] = sorted(set(unsupported))
    if warnings:
        result["warnings"] = sorted(set(warnings))
    return result


def _format_text_range_impl(slide_index, shape_name_or_index, start, length,
                            search_text, occurrence,
                            font_name, font_name_fareast, font_size, bold, italic, underline,
                            color, font_color_theme, highlight_color,
                            char_spacing=None) -> dict:
    shape, tr = _text_frame_of(slide_index, shape_name_or_index)
    full_text = _text_of(tr)
    said = []
    [(start, length)] = _powerpoint_spans(
        slide_index, shape, full_text, [(start, length, search_text, occurrence)], said)

    entry, warnings, unsupported = _format_span(
        shape, tr, full_text, start, length, {
            "font_name": font_name, "font_name_fareast": font_name_fareast,
            "font_size": font_size, "bold": bold, "italic": italic,
            "underline": underline, "color": color,
            "font_color_theme": font_color_theme,
            "highlight_color": highlight_color,
            "char_spacing": char_spacing,
        })

    result = {"status": "success", "shape_name": shape.name(), **entry}
    if unsupported:
        result["partial"] = True
        result["unsupported"] = unsupported
    warnings = said + warnings
    if warnings:
        result["warnings"] = warnings
    return result


def _set_paragraph_format_impl(slide_index, shape_name_or_index, paragraph_index,
                               alignment, line_spacing, space_before, space_after,
                               indent_level, first_line_indent, direction=None,
                               line_spacing_pt=None) -> dict:
    from ppt_com.text import ALIGNMENT_MAP

    # Translated before goto_slide, so a misspelled alignment costs neither an
    # Apple Event nor a jump to a slide the caller was not looking at.
    align_word = None
    if alignment is not None:
        align_val = ALIGNMENT_MAP.get(alignment)
        if align_val is None:
            raise ValueError(
                f"Invalid alignment '{alignment}'. "
                f"Valid values: {list(ALIGNMENT_MAP.keys())}"
            )
        align_word = to_keyword(
            PpParagraphAlignment, align_val, "paragraph alignment"
        )

    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.slides[slide_index]
    shape = _get_shape(slide, shape_name_or_index)

    _require_text_frame(shape)

    tr = shape.text_frame.text_range

    target = _target_range(tr, paragraph_index)

    pf = target.paragraph_format
    applied = 0

    if direction is not None:
        # PowerPoint mirrors a paragraph's alignment when its direction
        # changes, so right-set Hebrew set right to left jumps to the left.
        # What was drawn on the right stays there.
        if paragraph_index is not None:
            paragraphs = [target]
        else:
            paragraphs = [tr.paragraphs[i] for i in range(1, count(tr.paragraphs) + 1)]
        kept = [p.paragraph_format.alignment() for p in paragraphs]
        pf.text_direction.set(k.right_to_left if direction == "rtl" else k.left_to_right)
        if align_word is None:
            for paragraph, value in zip(paragraphs, kept):
                paragraph.paragraph_format.alignment.set(value)
        applied += 1

    if align_word is not None:
        pf.alignment.set(align_word)
        applied += 1

    warnings = []
    for asked, exact in ((line_spacing, False), (line_spacing_pt, True)):
        if asked is None:
            continue
        from ppt_com.text import _line_spacing_warning

        # `line rule within` false makes `space within` a height in points,
        # the same switch as COM's LineRuleWithin.
        pf.line_rule_within.set(not exact)
        pf.space_within.set(asked)
        warning = _line_spacing_warning(asked, exact, _clean(pf.line_rule_within()) is True,
                                        _clean(pf.space_within()))
        if warning:
            warnings.append(warning)
        applied += 1

    if space_before is not None:
        pf.line_rule_before.set(False)
        pf.space_before.set(space_before)
        applied += 1

    if space_after is not None:
        pf.line_rule_after.set(False)
        pf.space_after.set(space_after)
        applied += 1

    if indent_level is not None:
        # `indent level` is on the text range here, not on the paragraph
        # format, which is also where the COM code sets it.
        target.indent_level.set(indent_level)
        applied += 1


    if first_line_indent is None:
        result = {
            "status": "success",
            "shape_name": shape.name(),
            "paragraph_index": paragraph_index or "all",
        }
        if warnings:
            result["warnings"] = warnings
        return result

    reason = (
        "PowerPoint for Mac's paragraph format has no first line indent, and "
        "none of left indent, right indent or tab stops either. The text "
        "frame's ruler carries a first margin per indent level, but that "
        "applies to every paragraph at that level rather than to this one, so "
        "it is not used as a substitute here."
    )
    if applied == 0:
        return _refusal("ppt_set_paragraph_format", reason)

    return {
        "status": "success",
        "shape_name": shape.name(),
        "paragraph_index": paragraph_index or "all",
        "partial": True,
        "unsupported": ["first_line_indent"],
        "warnings": warnings + [reason],
    }


def _set_bullet_impl(slide_index, shape_name_or_index, paragraph_index,
                     bullet_type, bullet_char, bullet_start_value,
                     indent_level, color, size, font_name,
                     numbered_style, use_text_color, use_text_font,
                     text_gap=None) -> dict:
    from ppt_com.text import BULLET_TYPE_MAP, NUMBERED_STYLE_MAP, bullet_look

    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.slides[slide_index]
    shape = _get_shape(slide, shape_name_or_index)

    _require_text_frame(shape)

    tr = shape.text_frame.text_range

    target = _target_range(tr, paragraph_index)

    font_name, size, gap_follows_text = bullet_look(
        bullet_type, bullet_char, font_name, size, use_text_font)
    if text_gap is None and gap_follows_text:
        try:
            text_gap = round(float(target.paragraphs[1].font.font_size() or 0)) or None
        except (CommandError, TypeError, ValueError):
            text_gap = None

    # bullet_type has already been coerced to "numbered" at the Pydantic
    # layer when numbered_style is set, so we can trust it here.
    bullet_type_val = BULLET_TYPE_MAP[bullet_type]

    bullet = target.paragraph_format.bullet_format

    if bullet_type_val == ppBulletNone:
        bullet.visible.set(False)
    else:
        bullet.visible.set(True)
        bullet.bullet_type.set(
            to_keyword(PpBulletType, bullet_type_val, "bullet type")
        )

    if bullet_char is not None:
        # COM takes the character's code point; macOS takes the character.
        bullet.bullet_character.set(bullet_char[0])

    if bullet_start_value is not None:
        bullet.bullet_start_value.set(bullet_start_value)

    if indent_level is not None:
        target.indent_level.set(indent_level)

    if numbered_style is not None:
        bullet.bullet_style.set(
            to_keyword(
                PpNumberedBulletStyle,
                NUMBERED_STYLE_MAP[numbered_style],
                "numbered bullet style",
            )
        )

    if size is not None:
        bullet.relative_size.set(size)

    # Apply UseText* toggles first; an explicit color/font_name below
    # supersedes them.
    if use_text_color is not None:
        bullet.use_text_color.set(bool(use_text_color))
    if use_text_font is not None:
        bullet.use_text_font.set(bool(use_text_font))

    if color is not None:
        bullet.bullet_font.font_color.set(hex_to_rgb_list(color))

    if font_name is not None:
        bullet.bullet_font.font_name.set(font_name)

    # An explicit color or font_name turns the corresponding UseText* flag off.
    # Reflect that effective state so callers see what was applied rather than
    # what they asked for.
    effective_use_text_color = False if color is not None else use_text_color
    effective_use_text_font = False if font_name is not None else use_text_font

    # Read back the two that decide whether the paragraph is bulleted at all,
    # plus the indent when one was asked for. Those are the properties this
    # module already reads elsewhere, so the route is known to work. The rest
    # of the bullet format is written blind and the warning below says so
    # rather than letting the echo pass for evidence.
    measured_type = _measured_bullet_type(bullet)
    measured_indent = indent_level
    if indent_level is not None:
        try:
            measured_indent = _clean(target.indent_level()) or indent_level
        except CommandError:
            pass

    result = {
        "status": "success",
        "shape_name": shape.name(),
        "paragraph_index": paragraph_index or "all",
        "bullet_type": measured_type or bullet_type,
        "numbered_style": numbered_style,
        "indent_level": measured_indent,
        "color_hex": color,
        "size": size,
        "font_name": font_name,
        "use_text_color": effective_use_text_color,
        "use_text_font": effective_use_text_font,
        "text_gap": text_gap,
    }

    warnings = []
    if text_gap is not None and bullet_type_val != ppBulletNone:
        for level in _gap_levels(target, paragraph_index, indent_level):
            warning = _set_text_gap(shape, level, text_gap)
            if warning:
                warnings.append(warning)
    measured = _measured_bullet_look(target)
    if measured.get("size") is not None and size is not None \
            and abs(measured["size"] - size) < 0.01:
        size_read = True
    else:
        size_read = False
    font_read = font_name is not None and measured.get("font_name") == font_name
    if measured_type is not None and measured_type != bullet_type:
        warnings.append(
            f"A {bullet_type} bullet was asked for and the paragraph reads "
            f"back as {measured_type}, so PowerPoint did not take it."
        )
    unmeasured = [
        name for name, value in (
            ("numbered_style", numbered_style), ("color_hex", color),
            ("size", None if size_read else size),
            ("font_name", None if font_read else font_name),
            ("use_text_color", use_text_color), ("use_text_font", use_text_font),
        )
        if value is not None
    ]
    if unmeasured:
        warnings.append(
            f"{', '.join(unmeasured)} is what was asked for rather than a "
            "measurement. PowerPoint for Mac answers nothing for those parts "
            "of a bullet format, so only the bullet type and the indent level "
            "above were read back."
        )
    if warnings:
        result["warnings"] = warnings
    return result


def _gap_levels(target, paragraph_index, indent_level):
    """The ruler levels a bullet's text gap goes on: the paragraphs' own.

    The ruler keeps one first and left margin per indent level, so a gap set
    on level 1 leaves a level-2 paragraph's bullet where it was.
    """
    if indent_level is not None:
        return [indent_level]
    paragraphs = [target] if paragraph_index is not None else _parts(target, k.paragraph)
    levels = set()
    for para in paragraphs:
        try:
            levels.add(_clean(para.indent_level()) or 1)
        except CommandError:
            levels.add(1)
    return sorted(levels) or [1]


def _set_text_gap(shape, level, gap):
    """Hang the text ``gap`` points after the bullet, on the shape's ruler.

    The Mac's paragraph format has no indents; the text frame's ruler has a
    first and a left margin per indent level (2026-12-05, 16.114).
    """
    from ppt_com.text import gap_warning

    ruler_level = shape.text_frame.ruler.ruler_levels[level]
    ruler_level.left_margin.set(ruler_level.first_margin() + gap)
    try:
        got = ruler_level.left_margin() - ruler_level.first_margin()
    except (CommandError, TypeError):
        got = None
    return gap_warning(gap, got)


def _measured_bullet_look(target):
    """The first paragraph's bullet font and size, where the Mac answers them.

    The whole range's bullet format answers nothing for these; one
    paragraph's does.
    """
    try:
        bullet = target.paragraphs[1].paragraph_format.bullet_format
        return {"font_name": bullet.bullet_font.font_name(),
                "size": float(bullet.relative_size())}
    except (CommandError, TypeError, ValueError, AttributeError):
        return {}


def _measured_bullet_type(bullet):
    """Read a bullet back, in the words the tool takes it in.

    ``visible`` and ``bullet type`` are the pair ``ppt_get_slide_markdown``
    already reads, which is why these two are read and the rest of the bullet
    format is not. None means PowerPoint would not say.
    """
    from ppt_com.text import BULLET_TYPE_MAP

    try:
        if not bullet.visible():
            return "none"
        word = bullet.bullet_type()
    except (CommandError, AttributeError):
        return None
    if is_missing(word):
        return None
    for value, keyword in PpBulletType.items():
        if keyword == word:
            for name, mapped in BULLET_TYPE_MAP.items():
                if mapped == value:
                    return name
            return None
    return None


def _insert_or_replace(text_range, full_text, start, length, new_text):
    """Write `new_text` over a span, or insert it when the span is empty.

    `thru` is inclusive at both ends, so there is no such thing as a range of
    no characters to write into; asking for one is refused and the caller
    falls back to rewriting the whole frame, which flattens exactly the
    formatting an insertion is meant to keep.

    So an insertion is done as a replacement of the character next to it,
    rewritten with the new text beside it. The character in front is the one
    used, which is what an insertion inherits on Windows too. At the very
    front of the frame there is nothing in front, so the character after it
    is used instead and the insertion takes that formatting.
    """
    if length:
        return _replace_characters(text_range, start, length, new_text)

    if not full_text:
        text_range.content.set(new_text)
        return True

    # The neighbour is a whole character, so an emoji's two units are
    # rewritten together rather than split.
    if start > 1:
        before = _index_of_unit(full_text, start - 1)
        neighbour = full_text[before - 1]
        width = _utf16_length(neighbour)
        return _replace_characters(
            text_range, start - width, width, neighbour + new_text)

    neighbour = full_text[0]
    return _replace_characters(
        text_range, 1, _utf16_length(neighbour), new_text + neighbour)


def _replace_characters(text_range, start, length, new_text):
    """Overwrite one character range, keeping the formatting around it.

    Returns True when the range write was accepted, False when PowerPoint
    refused it and the caller has to rewrite the whole frame instead, which
    flattens the shape's formatting to whatever the first run carries.
    """
    try:
        _character_range(text_range, start, length).content.set(new_text)
        return True
    except CommandError:
        logger.debug("Character range write refused; rewriting the frame",
                     exc_info=True)
        return False


def _find_replace_text_impl(
    find_text,
    replace_text,
    dry_run,
    match_case,
    whole_words,
    slide_indices,
    shape_name,
    context_chars,
    include_groups,
) -> dict:
    from ppt_com.text import _build_context

    pres = ppt._get_pres_impl()
    find_only = replace_text is None or dry_run

    # PowerPoint's dictionary has no Find and no Replace on `text range`, so
    # both are done here over the text the shape hands back. match_case and
    # whole_words become regex flags, which is as close as the two get.
    pattern = re.escape(find_text)
    if whole_words:
        pattern = r"\b" + pattern + r"\b"
    matcher = re.compile(pattern, 0 if match_case else re.IGNORECASE)

    total = count(pres.slides)
    if slide_indices is not None:
        for i in slide_indices:
            if i > total:
                raise ValueError(
                    f"slide_indices entry {i} out of range (1-{total})"
                )
        indices = list(slide_indices)
    else:
        indices = list(range(1, total + 1))

    hits = []
    warnings = []
    groups_passed = []
    for slide_index in indices:
        slide = pres.slides[slide_index]
        for shape in shapes_of(slide):
            # A group is walked past, not into, the way ppt_check_typography
            # walks past one. Apple Events answer no members for a real group,
            # so there is no way in from here. Said out loud rather than
            # quietly skipped, because include_groups asked for the opposite.
            if include_groups:
                try:
                    if shape.shape_type() == MsoShapeType[msoGroup]:
                        groups_passed.append(shape.name())
                        continue
                except CommandError:
                    pass
            if shape_name is not None and shape.name() != shape_name:
                continue
            if not shape.has_text_frame():
                continue
            tr = shape.text_frame.text_range
            content = _text_of(tr)
            if not content:
                continue

            if find_only:
                for match in matcher.finditer(content):
                    hit = {
                        "slide_index": slide_index,
                        "shape_name": shape.name(),
                        # Every shape reached here is at the top level.
                        "shape_path": shape.name(),
                        # PowerPoint's units, as on Windows: an emoji is two.
                        "start": _utf16_length(content[:match.start()]) + 1,
                        "length": _utf16_length(match.group(0)),
                    }
                    if context_chars > 0:
                        hit["context"] = _build_context(
                            content, match.start() + 1, len(match.group(0)),
                            context_chars,
                        )
                    hits.append(hit)
            else:
                # Walk forward the way COM does, so a replacement containing
                # the search text ("foo" -> "foobar") cannot loop forever, and
                # a deletion still makes progress.
                cursor = 0
                while True:
                    match = matcher.search(content, cursor)
                    if match is None:
                        break
                    start = match.start()
                    matched_length = match.end() - match.start()

                    if not _replace_characters(
                        tr, _utf16_length(content[:start]) + 1,
                        _utf16_length(match.group(0)), replace_text
                    ):
                        rewritten = (
                            content[:start] + replace_text
                            + content[start + matched_length:]
                        )
                        tr.content.set(rewritten)
                        note = (
                            f"Shape '{shape.name()}' on slide {slide_index} "
                            "refused a character range write, so its whole "
                            "text frame was rewritten and any mixed formatting "
                            "inside it is now uniform."
                        )
                        if note not in warnings:
                            warnings.append(note)

                    # Nothing is trusted because it did not raise.
                    content = _text_of(tr)
                    if content[start:start + len(replace_text)] != replace_text:
                        raise RuntimeError(
                            "PowerPoint reported no error but the replacement "
                            f"did not land in shape '{shape.name()}' on slide "
                            f"{slide_index}."
                        )

                    hit = {
                        "slide_index": slide_index,
                        "shape_name": shape.name(),
                        "shape_path": shape.name(),
                        "start": _utf16_length(content[:start]) + 1,
                        "length": _utf16_length(replace_text),
                    }
                    if context_chars > 0:
                        hit["context"] = _build_context(
                            content, start + 1, len(replace_text), context_chars
                        )
                    hits.append(hit)
                    cursor = start + max(len(replace_text), 1)

    if groups_passed:
        named = ", ".join(sorted(set(groups_passed))[:5])
        more = "" if len(set(groups_passed)) <= 5 else ", and others"
        warnings.append(
            f"include_groups was asked for and {len(set(groups_passed))} "
            f"grouped shape(s) were still not looked inside ({named}{more}). "
            "PowerPoint for Mac reports no members for a group over Apple "
            "Events, so their text was neither searched nor replaced. Ungroup "
            "with ppt_ungroup_shapes to include it."
        )

    result = {
        "status": "success",
        "mode": "find" if find_only else "replace",
        "find_text": find_text,
        "replace_text": replace_text,
        "match_count": len(hits),
        "matches": hits,
    }
    if warnings:
        result["warnings"] = warnings
    return result


def _set_textframe_impl(slide_index, shape_name_or_index,
                        auto_size, word_wrap,
                        margin_left, margin_right, margin_top, margin_bottom,
                        orientation, vertical_anchor) -> dict:
    from ppt_com.text import AUTO_SIZE_MAP, ORIENTATION_MAP

    # All three names are checked before the first write. Checked where they
    # were used, a misspelled one handed the caller an error and a text frame
    # that had already taken four new margins and a new wrap setting.
    orient_val = None
    if orientation is not None:
        orient_val = ORIENTATION_MAP.get(orientation)
        if orient_val is None:
            raise ValueError(
                f"Invalid orientation '{orientation}'. "
                f"Valid values: {list(ORIENTATION_MAP.keys())}"
            )
    auto_size_val = None
    if auto_size is not None:
        auto_size_val = AUTO_SIZE_MAP.get(auto_size)
        if auto_size_val is None:
            raise ValueError(
                f"Invalid auto_size '{auto_size}'. "
                f"Valid values: {list(AUTO_SIZE_MAP.keys())}"
            )
        if auto_size_val == ppAutoSizeTextToFitShape:
            # Refused before the first write, like a misspelled name. Both
            # spellings the dictionary gives, `text to fit shape` and
            # `ppAutoSizeTextToFitShape`, answer -1708 through appscript and
            # "Can't set auto size" through AppleScript, on a text box and a
            # placeholder alike; 'none' and 'shape_to_fit' set fine.
            return _refusal(
                "ppt_set_textframe",
                "PowerPoint for Mac does not let a script turn on shrink text on "
                "overflow: it refuses the setting however it is named.",
                error="ppt_set_textframe cannot take auto_size='shrink_to_fit' on macOS",
                alternatives=[
                    "ppt_set_textframe auto_size='shape_to_fit', so the box grows to its text",
                    ("ppt_update_shape to make the box larger, or ppt_format_text to make "
                     "the text smaller"),
                ],
            )
    anchor_val = None
    if vertical_anchor is not None:
        anchor_val = _VERTICAL_ANCHOR_MAP.get(vertical_anchor.lower())
        if anchor_val is None:
            raise ValueError(
                f"Invalid vertical_anchor '{vertical_anchor}'. "
                f"Must be one of: {sorted(_VERTICAL_ANCHOR_MAP)}"
            )

    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.slides[slide_index]
    shape = _get_shape(slide, shape_name_or_index)

    _require_text_frame(shape)

    tf = shape.text_frame

    if margin_left is not None:
        tf.margin_left.set(margin_left)
    if margin_right is not None:
        tf.margin_right.set(margin_right)
    if margin_top is not None:
        tf.margin_top.set(margin_top)
    if margin_bottom is not None:
        tf.margin_bottom.set(margin_bottom)
    if word_wrap is not None:
        tf.word_wrap.set(bool(word_wrap))
    if orient_val is not None:
        # `orientation` is read only here; `text orientation` is the settable
        # one and carries the same enumerators.
        tf.text_orientation.set(
            to_keyword(MsoTextOrientation, orient_val, "text orientation")
        )

    if auto_size_val is not None:
        # No TextFrame2 detour is needed, because `auto size` is on the text
        # frame itself and covers shrink to fit as well.
        tf.auto_size.set(to_keyword(_AUTO_SIZE, auto_size_val, "auto size"))

    if anchor_val is not None:
        tf.vertical_anchor.set(
            to_keyword(MsoVerticalAnchor, anchor_val, "vertical anchor")
        )

    return {
        "status": "success",
        "shape_name": shape.name(),
    }


# ---------------------------------------------------------------------------
# Typography check (widow line detection)
# ---------------------------------------------------------------------------
class _Lines(list):
    """The lines of a text range; ``unread`` when where PowerPoint wrapped
    them could not be found out, so a wrapped paragraph reads as one line."""

    unread = False


def _line_texts(text_range) -> list:
    """Return the text of every line in a range, in order, as drawn.

    A soft return comes back as "\n", as it does on Windows, so the checks
    that tell typed breaks from wrapping read both platforms alike.

    The bulk read (``lines.content``) answers the whole text as one string on
    PowerPoint for Mac 16.114, wherever it wraps, so it is used only when it
    answers a list or the range has one line. Otherwise each line is read by
    index, which does follow the wrapping. The count comes first and is one
    event, so a one-line box, the common case, still costs two.
    """
    def clean(text):
        return ("" if is_missing(text) else text).replace("\x0b", "\n")

    try:
        values = text_range.lines.content.get()
    except CommandError:
        values = None
    if isinstance(values, list):
        return _Lines(clean(v) for v in values)
    try:
        total = count_of(text_range, k.line)
    except CommandError:
        total = None
    if values is not None and not is_missing(values) and total is not None and total <= 1:
        return _Lines([clean(values)])
    if total is None:
        # Neither read says where the text wraps: answer what there is, and
        # say so, rather than report a wrapped paragraph as one clean line.
        lines = _Lines([] if values is None or is_missing(values) else [clean(values)])
        lines.unread = True
        return lines
    lines = text_range.lines
    return _Lines(clean(_text_of(lines[i])) for i in range(1, total + 1))


def _get_widows(shape, max_chars, max_words, lines=None):
    """Return list of widow issues for a single shape."""
    from ppt_com.text import _is_latin

    if lines is None:
        lines = _line_texts(shape.text_frame.text_range)
    if len(lines) < 2:
        return []

    widows = []
    for li in range(2, len(lines) + 1):
        prev_text = lines[li - 2]
        # An explicit break (\r = paragraph, \n = soft return) is not a widow.
        if prev_text.endswith("\r") or prev_text.endswith("\n"):
            continue

        cur_text = lines[li - 1].rstrip("\r\n")
        if not cur_text:
            continue

        is_widow = False
        if _is_latin(cur_text):
            if len(cur_text.split()) <= max_words:
                is_widow = True
        else:
            if len(cur_text) <= max_chars:
                is_widow = True

        if is_widow:
            widows.append({
                "line_index": li,
                "line_text": cur_text,
                "char_count": len(cur_text),
                "prev_line_text": prev_text.rstrip("\r\n"),
            })
    return widows


def _get_short_vbreaks(shape, max_chars, max_words, lines=None):
    """Return list of lines after an explicit \\v that are too short."""
    from ppt_com.text import _is_latin

    if lines is None:
        lines = _line_texts(shape.text_frame.text_range)
    if len(lines) < 2:
        return []

    short_breaks = []
    for li in range(2, len(lines) + 1):
        prev_text = lines[li - 2]
        # Only flag lines after an explicit \v (which reads back as \n).
        # \r is a paragraph break, which is deliberate structure, so it is skipped.
        if not prev_text.endswith("\n"):
            continue

        cur_text = lines[li - 1].rstrip("\r\n")
        if not cur_text:
            continue

        is_short = False
        if _is_latin(cur_text):
            if len(cur_text.split()) <= max_words:
                is_short = True
        else:
            if len(cur_text) <= max_chars:
                is_short = True

        if is_short:
            short_breaks.append({
                "line_index": li,
                "line_text": cur_text,
                "char_count": len(cur_text),
                "prev_line_text": prev_text.rstrip("\r\n"),
                "issue_type": "short_after_vbreak",
            })
    return short_breaks


def _right_neighbor_gap(shape, slide):
    """Find the gap (pt) to the nearest shape on the right that vertically overlaps."""
    s_left = shape.left_position()
    s_right = s_left + shape.width()
    s_top = shape.top()
    s_bottom = s_top + shape.height()
    name = shape.name()
    min_gap = float("inf")

    for other in shapes_of(slide):
        if other.name() == name:
            continue
        o_top = other.top()
        o_left = other.left_position()
        # Must vertically overlap
        if o_top + other.height() <= s_top or o_top >= s_bottom:
            continue
        # Must be to the right
        if o_left > s_right - 1:
            gap = o_left - s_right
            if gap < min_gap:
                min_gap = gap

    return min_gap


# A shape is allowed to sit right on the slide edge, so a fraction of a point
# past it is rounding rather than a mistake.
_OFF_SLIDE_TOLERANCE = 0.5


def _off_slide_edges(shape, slide_w, slide_h) -> list:
    """Which slide edges a shape hangs over, by name, or an empty list."""
    if not slide_w or not slide_h:
        return []
    try:
        left, top = _shape_left_top(shape)
        width, height = _shape_width_height(shape)
    except Exception:  # noqa: BLE001 - a shape that will not answer is skipped
        return []
    edges = []
    if left < -_OFF_SLIDE_TOLERANCE:
        edges.append("left")
    if top < -_OFF_SLIDE_TOLERANCE:
        edges.append("top")
    if left + width > slide_w + _OFF_SLIDE_TOLERANCE:
        edges.append("right")
    if top + height > slide_h + _OFF_SLIDE_TOLERANCE:
        edges.append("bottom")
    return edges


def _shape_left_top(shape):
    return shape.left_position(), shape.top()


def _shape_width_height(shape):
    return shape.width(), shape.height()


def _check_typography_impl(slide_indices, max_chars, max_words,
                           fix, max_expand_pt):
    """Scan shapes for widow lines and for text that does not fit its box."""
    from ppt_com.text import _find_best_vbreak

    app = ppt._get_app_impl()
    pres = ppt._get_pres_impl()
    total_slides = count(pres.slides)
    slide_w = pres.page_setup.slide_width()
    slide_h = pres.slide_master.height()
    issues = []
    groups_passed = []
    unread = []
    fixed = []

    shrink_to_fit = to_keyword(_AUTO_SIZE, ppAutoSizeTextToFitShape, "auto size")
    no_auto_size = to_keyword(_AUTO_SIZE, ppAutoSizeNone, "auto size")

    for si in slide_indices:
        if si < 1 or si > total_slides:
            continue
        goto_slide(app, si)
        slide = pres.slides[si]

        for shape in shapes_of(slide):

            # A group is walked past, not into. On macOS a group answers no
            # members over Apple Events, so there is no way in from here, and
            # the text in one is simply not looked at. That is survivable; what
            # is not is answering "no issues" for a slide whose only problem is
            # in a group, which is what this did. Counted, and said out loud
            # below, the way ppt_replace_font says it.
            try:
                if shape.shape_type() == MsoShapeType[msoGroup]:
                    groups_passed.append(shape.name())
                    continue
            except CommandError:
                pass

            # Before the text frame check, because a picture hanging off the
            # slide is as wrong as a paragraph doing it. A box set to grow with
            # its text is the usual way in: nothing overflows, because the box
            # keeps growing, and it walks off the bottom of the slide instead.
            edges = _off_slide_edges(shape, slide_w, slide_h)
            if edges:
                issues.append({
                    "slide_index": si,
                    "shape_name": shape.name(),
                    "shape_width": round(shape.width(), 2),
                    "type": "off_slide",
                    "edges": edges,
                    "fixable": False,
                })

            if not shape.has_text_frame():
                continue
            tf = shape.text_frame
            tr = tf.text_range
            if not _text_of(tr).strip():
                continue

            # Detect auto-shrink, only when text is actually being
            # compressed (natural height exceeds available space).
            # The same measurement answers two questions. Text that does not
            # fit is either being shrunk to make it fit, which is worth saying
            # because the reader gets smaller than the deck was designed for,
            # or it is spilling out of the box, which is worse and used to go
            # unreported. Only shrink-to-fit has to be turned off first, so
            # that the natural height is what gets measured.
            try:
                shrinking = tf.auto_size() == shrink_to_fit
                if shrinking:
                    tf.auto_size.set(no_auto_size)
                try:
                    natural_h = tr.bounds_height()
                    margin_h = tf.margin_top() + tf.margin_bottom()
                    avail_h = shape.height() - margin_h
                finally:
                    if shrinking:
                        tf.auto_size.set(shrink_to_fit)
                if natural_h > avail_h:
                    issues.append({
                        "slide_index": si,
                        "shape_name": shape.name(),
                        "shape_width": round(shape.width(), 2),
                        "type": "auto_shrink" if shrinking else "overflow",
                        "natural_height": round(natural_h, 2),
                        "available_height": round(avail_h, 2),
                        "fixable": False,
                    })
            except Exception:
                logger.debug("Cannot measure text height for shape '%s'",
                             shape.name(), exc_info=True)

            lines = _line_texts(tr)
            if getattr(lines, "unread", False):
                unread.append(shape.name())
            widows = _get_widows(shape, max_chars, max_words, lines)

            # Detect short lines after explicit \v breaks
            # (when fix=True, we re-check after fix and report then)
            if not fix:
                vbreak_shorts = _get_short_vbreaks(shape, max_chars, max_words, lines)
                for vb in vbreak_shorts:
                    issues.append({
                        "slide_index": si,
                        "shape_name": shape.name(),
                        "shape_width": round(shape.width(), 2),
                        **vb,
                    })
                from ppt_com.text import split_phrases

                for sp in split_phrases(list(lines)):
                    issues.append({
                        "slide_index": si,
                        "shape_name": shape.name(),
                        "shape_width": round(shape.width(), 2),
                        **sp,
                    })

            if not widows:
                continue

            if fix:
                # Calculate safe expansion room
                gap = _right_neighbor_gap(shape, slide)
                room = min(gap - 2, max_expand_pt)  # 2pt margin
                if room < 1:
                    room = 0  # skip widen step, go straight to \v

                original_width = shape.width()
                resolved = False
                for step in range(1, int(room) + 1):
                    shape.width.set(original_width + step)
                    remaining = _get_widows(shape, max_chars, max_words)
                    if not remaining:
                        fixed.append({
                            "slide_index": si,
                            "shape_name": shape.name(),
                            "old_width": round(original_width, 2),
                            "new_width": round(shape.width(), 2),
                            "expanded_by": step,
                        })
                        resolved = True
                        break

                if not resolved:
                    # Revert the width and try inserting a soft return instead
                    shape.width.set(original_width)
                    remaining = widows
                    # Strategy 2: insert \v at word boundary
                    # Process widows in reverse order (later positions first)
                    # so that earlier character positions remain valid.
                    remaining.sort(
                        key=lambda w: w["line_index"], reverse=True,
                    )
                    vbreak_applied = False
                    for w in remaining:
                        brk = _find_best_vbreak(
                            w["prev_line_text"], w["line_text"],
                        )
                        if brk is None:
                            issues.append({
                                "slide_index": si,
                                "shape_name": shape.name(),
                                "shape_width": round(original_width, 2),
                                "fix_status": "no_break_point",
                                **w,
                            })
                            continue
                        # Find the fragment in the full text and get the
                        # character position for insertion.
                        # NOTE: find() returns the first occurrence of old_frag.
                        # If identical text appears multiple times in the shape,
                        # the wrong position may be used. This is rare in practice.
                        brk_pos, before, after = brk
                        old_frag = w["prev_line_text"] + w["line_text"]
                        full_text = _text_of(tr)
                        idx = full_text.find(old_frag)
                        if idx == -1:
                            issues.append({
                                "slide_index": si,
                                "shape_name": shape.name(),
                                "shape_width": round(original_width, 2),
                                "fix_status": "text_not_found",
                                **w,
                            })
                            continue
                        # 1-based character position for the break point.
                        # PowerPoint for Mac refuses `insert text` on a
                        # character (-50 on 16.114), so the break goes in as
                        # a rewrite of the character in front of it, which
                        # keeps that character's formatting.
                        char_pos = idx + brk_pos + 1
                        if not _insert_or_replace(tr, full_text, char_pos, 0, "\v"):
                            issues.append({
                                "slide_index": si,
                                "shape_name": shape.name(),
                                "shape_width": round(original_width, 2),
                                "fix_status": "insert_refused",
                                **w,
                            })
                            continue
                        vbreak_applied = True
                        fixed.append({
                            "slide_index": si,
                            "shape_name": shape.name(),
                            "fix_method": "soft_return",
                            "before": before,
                            "after": after,
                        })
                    # After \v insertions, re-check for remaining widows
                    # and new short_after_vbreak issues
                    if vbreak_applied:
                        still_remaining = _get_widows(
                            shape, max_chars, max_words,
                        )
                        for w in still_remaining:
                            issues.append({
                                "slide_index": si,
                                "shape_name": shape.name(),
                                "shape_width": round(shape.width(), 2),
                                "fix_status": "remaining",
                                **w,
                            })

                # Always report short_after_vbreak in fix mode
                # (covers both width-expanded and \v-inserted shapes)
                post_fix_vbreaks = _get_short_vbreaks(
                    shape, max_chars, max_words,
                )
                for vb in post_fix_vbreaks:
                    issues.append({
                        "slide_index": si,
                        "shape_name": shape.name(),
                        "shape_width": round(shape.width(), 2),
                        **vb,
                    })
            else:
                for w in widows:
                    issues.append({
                        "slide_index": si,
                        "shape_name": shape.name(),
                        "shape_width": round(shape.width(), 2),
                        **w,
                    })

    result = {"issues": issues, "total": len(issues)}
    warnings = []
    if unread:
        named = ", ".join(sorted(set(unread))[:5])
        more = "" if len(set(unread)) <= 5 else ", and others"
        warnings.append(
            f"Where PowerPoint wrapped the lines of {len(set(unread))} shape(s) "
            f"({named}{more}) could not be read, so a word wrapped alone onto "
            "a last line there would not appear above. Look at them with "
            "ppt_get_slide_preview.")
    if groups_passed:
        named = ", ".join(sorted(set(groups_passed))[:5])
        more = "" if len(set(groups_passed)) <= 5 else ", and others"
        warnings += [
            f"{len(set(groups_passed))} grouped shape(s) were not looked "
            f"inside ({named}{more}). PowerPoint for Mac reports no members "
            "for a group over Apple Events, so their text was not checked and "
            "a problem in one would not appear above. Ungroup with "
            "ppt_ungroup_shapes to include it."
        ]
    if warnings:
        result["warnings"] = warnings
    if fix:
        result["fixed"] = fixed
        result["fixed_count"] = len(fixed)
        result["remaining"] = len(issues)
    return result


def _slide_count_impl() -> int:
    """How many slides the target presentation has.

    The counterpart of the COM helper of the same name. It exists on both sides
    because the public functions need a slide count before they know which
    slide to look at, and a lambda there could not be swapped.
    """
    return count(ppt._get_pres_impl().slides)
