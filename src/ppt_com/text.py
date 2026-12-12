"""Text content, formatting, and manipulation tools for PowerPoint COM automation."""

import json
import logging
import os
import re
import shutil
import tempfile
import time
import unicodedata
from typing import Annotated, List, Literal, Optional, Union

from pydantic import (
    BaseModel, ConfigDict, Field, StringConstraints,
    field_validator, model_validator,
)
from ppt_com.layout_target import (
    check_target, design_index_field, layout_name_field,
    reaches_layout, slide_index_field, target_of,
)

from utils import deck_text
from utils.offload import run_offloaded
from backend import ppt
from utils.navigation import goto_slide
from utils.redraw import FrozenRedraw
from utils.color import COLOR_OR_THEME, check_color, get_theme_color_index, hex_to_int, int_to_hex, int_to_rgb, set_com_color
from utils.validation import font_size_warning
from ppt_com.layout_check import report_layout, report_layouts, touched_names
from ppt_com.constants import (
    msoTrue, msoFalse, msoTriStateMixed,
    msoPlaceholder, msoGroup,
    ppAlignLeft, ppAlignCenter, ppAlignRight, ppAlignJustify, ppAlignDistribute,
    ppDirectionLeftToRight, ppDirectionRightToLeft,
    ppAutoSizeNone, ppAutoSizeShapeToFitText, ppAutoSizeTextToFitShape,
    ppBulletNone, ppBulletUnnumbered, ppBulletNumbered,
    ppBulletAlphaLCPeriod, ppBulletAlphaUCPeriod,
    ppBulletArabicParenRight, ppBulletArabicPeriod,
    ppBulletRomanLCParenBoth, ppBulletRomanLCParenRight,
    ppBulletRomanLCPeriod, ppBulletRomanUCPeriod,
    ppBulletAlphaLCParenBoth, ppBulletAlphaLCParenRight,
    ppBulletAlphaUCParenBoth, ppBulletAlphaUCParenRight,
    ppBulletArabicParenBoth, ppBulletArabicPlain,
    ppBulletRomanUCParenBoth, ppBulletRomanUCParenRight,
    ppBulletKanjiKoreanPlain, ppBulletKanjiKoreanPeriod,
    ppBulletArabicDBPlain, ppBulletArabicDBPeriod,
    msoTextOrientationHorizontal, msoTextOrientationVertical,
    msoTextOrientationUpward, msoTextOrientationDownward,
    msoAnchorTop, msoAnchorMiddle, msoAnchorBottom,
    msoAnchorTopBaseline, msoAnchorBottomBaseLine,
    ppBaselineAlignBaseline,
)
from ppt_com.shape_lookup import (
    PATH_SEPARATOR, resolve_shape as _get_shape, walk_group_children,
)

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Alignment / orientation / auto-size maps
# ---------------------------------------------------------------------------
DIRECTION_MAP = {
    "ltr": ppDirectionLeftToRight,
    "rtl": ppDirectionRightToLeft,
}

ALIGNMENT_MAP = {
    "left": ppAlignLeft,
    "center": ppAlignCenter,
    "right": ppAlignRight,
    "justify": ppAlignJustify,
    "distribute": ppAlignDistribute,
}

ORIENTATION_MAP = {
    "horizontal": msoTextOrientationHorizontal,
    "vertical": msoTextOrientationVertical,
    "upward": msoTextOrientationUpward,
    "downward": msoTextOrientationDownward,
}

AUTO_SIZE_MAP = {
    "none": ppAutoSizeNone,
    "shape_to_fit": ppAutoSizeShapeToFitText,
    "shrink_to_fit": ppAutoSizeTextToFitShape,
}

# Module scope so the read side in ppt_com.shapes can name an anchor the same
# way ppt_set_textframe does, instead of growing a second spelling.
VERTICAL_ANCHOR_MAP = {
    "top": msoAnchorTop,
    "middle": msoAnchorMiddle,
    "bottom": msoAnchorBottom,
}

# The read side of the three maps above. ppt_get_shape_info reports a text
# frame in the words ppt_set_textframe accepts, so what is read back can be
# written again without a second vocabulary in between.
AUTO_SIZE_NAMES = {value: name for name, value in AUTO_SIZE_MAP.items()}
ORIENTATION_NAMES = {value: name for name, value in ORIENTATION_MAP.items()}
VERTICAL_ANCHOR_NAMES = {value: name for name, value in VERTICAL_ANCHOR_MAP.items()}
# PowerPoint has two more anchors that ppt_set_textframe does not write. They
# are named here so reading one reports what it is rather than nothing, and a
# caller that feeds the name back gets told the name is not writable.
VERTICAL_ANCHOR_NAMES[msoAnchorTopBaseline] = "top_baseline"
VERTICAL_ANCHOR_NAMES[msoAnchorBottomBaseLine] = "bottom_baseline"

BULLET_TYPE_MAP = {
    "none": ppBulletNone,
    "unnumbered": ppBulletUnnumbered,
    "numbered": ppBulletNumbered,
}

# Curated subset of PpNumberedBulletStyle. CJK/Hindi/Hebrew/Thai variants are
# omitted; they require corresponding language support in Office and add no
# value for an LLM-facing API. Add more here if a use case appears.
NUMBERED_STYLE_MAP = {
    "arabic_plain":          ppBulletArabicPlain,        # 1 2 3
    "arabic_period":         ppBulletArabicPeriod,       # 1. 2. 3.
    "arabic_paren_right":    ppBulletArabicParenRight,   # 1) 2) 3)
    "arabic_paren_both":     ppBulletArabicParenBoth,    # (1) (2) (3)
    "arabic_db_plain":       ppBulletArabicDBPlain,      # full-width 1 2 3
    "arabic_db_period":      ppBulletArabicDBPeriod,     # full-width 1. 2. 3.
    "alpha_lc_period":       ppBulletAlphaLCPeriod,      # a. b. c.
    "alpha_uc_period":       ppBulletAlphaUCPeriod,      # A. B. C.
    "alpha_lc_paren_right":  ppBulletAlphaLCParenRight,  # a) b) c)
    "alpha_uc_paren_right":  ppBulletAlphaUCParenRight,  # A) B) C)
    "alpha_lc_paren_both":   ppBulletAlphaLCParenBoth,   # (a) (b) (c)
    "alpha_uc_paren_both":   ppBulletAlphaUCParenBoth,   # (A) (B) (C)
    "roman_lc_period":       ppBulletRomanLCPeriod,      # i. ii. iii.
    "roman_uc_period":       ppBulletRomanUCPeriod,      # I. II. III.
    "roman_lc_paren_right":  ppBulletRomanLCParenRight,  # i) ii) iii)
    "roman_uc_paren_right":  ppBulletRomanUCParenRight,  # I) II) III)
    "roman_lc_paren_both":   ppBulletRomanLCParenBoth,   # (i) (ii) (iii)
    "roman_uc_paren_both":   ppBulletRomanUCParenBoth,   # (I) (II) (III)
    "kanji_korean_plain":    ppBulletKanjiKoreanPlain,   # 一 二 三
    "kanji_korean_period":   ppBulletKanjiKoreanPeriod,  # 一. 二. 三.
}


# ---------------------------------------------------------------------------
# Pydantic input models
# ---------------------------------------------------------------------------
class TextFormatSpec(BaseModel):
    """The formatting a span can be given, with no span attached."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    font_name: Optional[str] = Field(default=None, description="Latin font name. Also sets the East Asian font unless font_name_fareast is provided.")
    font_name_fareast: Optional[str] = Field(default=None, description="East Asian (CJK) font name (e.g. 'BIZ UDPゴシック').")
    font_size: Optional[float] = Field(default=None, description="Font size in points")
    bold: Optional[bool] = Field(default=None, description="Bold on/off")
    italic: Optional[bool] = Field(default=None, description="Italic on/off")
    underline: Optional[bool] = Field(default=None, description="Underline on/off")
    color: Optional[str] = Field(default=None, description="Text color: " + COLOR_OR_THEME + ".")
    font_color_theme: Optional[str] = Field(default=None, description="Theme color name (e.g. 'accent1', 'dark1')")
    highlight_color: Optional[str] = Field(
        default=None,
        description="Text highlight (marker) color as '#RRGGBB' hex string, or 'clear' to remove highlight. Requires Office 2019+.",
    )

    @field_validator("color")
    @classmethod
    def validate_colours(cls, value):
        return check_color(value)

    @field_validator("highlight_color")
    @classmethod
    def validate_highlight_color(cls, v):
        if v is None or v.lower() == "clear":
            return v
        if not re.fullmatch(r"#[0-9A-Fa-f]{6}", v):
            raise ValueError("highlight_color must be '#RRGGBB' hex string or 'clear'")
        return v


class SpanFormatSpec(TextFormatSpec):
    """The formatting ppt_format_text_range gives a span or the frame."""

    char_spacing: Optional[float] = Field(
        default=None,
        ge=-20.0,
        le=100.0,
        description=(
            "Space between characters, in points: positive spreads the text, "
            "negative tightens it, 0 is the font's own spacing. A large "
            "Japanese heading often reads better at 1 to 3."
        ),
    )


class RunSpec(TextFormatSpec):
    """A piece of text and the formatting it is written with."""

    # Not stripped, unlike every other string on these models. A run is a
    # fragment of a sentence, so its leading and trailing spaces are the gaps
    # between words, and a trailing newline is the paragraph break the caller
    # put there. Stripping them silently rewrote the text.
    text: Annotated[str, StringConstraints(strip_whitespace=False, min_length=1)] = Field(
        ...,
        description="The text of this run, kept exactly as given. Use \n for a paragraph break and \v for a line break inside one.",
    )


class TextRangeSpec(SpanFormatSpec):
    """One span of a text frame, and what to do to it.

    Prefer search_text. start is a 1-based character offset into a string
    where \v counts as one character, so every edit shifts every offset
    after it, and a miscount colours the wrong words.
    """

    search_text: Optional[str] = Field(default=None, description="Text to find in the shape. The matching span is formatted. Prefer this over start/length.")
    occurrence: int = Field(default=1, ge=1, description="Which occurrence of search_text to take (1 = first). Only with search_text.")
    start: Optional[int] = Field(default=None, description="1-based character start position (mutually exclusive with search_text)")
    length: Optional[int] = Field(default=None, description="Number of characters (mutually exclusive with search_text)")

    @field_validator("search_text")
    @classmethod
    def validate_search_text_not_empty(cls, v):
        if v is not None and v == "":
            raise ValueError("search_text must not be empty")
        return v

    @model_validator(mode="after")
    def validate_span(self):
        return _check_span(self)


def _check_span(spec):
    """Either search_text, or start and length together. Shared by both models."""
    has_search = spec.search_text is not None
    if has_search:
        if spec.start is not None or spec.length is not None:
            raise ValueError(
                "search_text is mutually exclusive with start/length. "
                "Use either search_text or start+length, not both."
            )
    else:
        if spec.start is None or spec.length is None:
            raise ValueError(
                "Either search_text or both start and length must be provided."
            )
        if spec.occurrence != 1:
            raise ValueError(
                "occurrence is only valid with search_text, not with start/length."
            )
    return spec


# Text written or matched as given: the model's str_strip_whitespace took a
# soft return off the front of "\vスタッフに", so a span edit meant to break a
# line before a word wrote the word alone and still answered success
# (round 5, 2026-12-05). \v and \n are whitespace to str.strip().
VerbatimText = Annotated[str, StringConstraints(strip_whitespace=False)]


class SetTextInput(BaseModel):
    """Input for setting text content of a shape."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., description="1-based slide index")
    shape_name_or_index: Union[str, int] = Field(
        ..., description="Shape name (str) or 1-based index (int). Prefer name — indices shift when shapes are added/removed"
    )
    text: Optional[VerbatimText] = Field(
        default=None,
        description=(
            "Text content. Use \n for paragraph breaks (Enter) "
            "and \v for line breaks within the same paragraph (Shift+Enter). "
            "Replaces the whole frame, and with it every run's formatting, "
            "unless a span is given."
        ),
    )
    search_text: Optional[VerbatimText] = Field(
        default=None,
        description=(
            "Replace the span matching this text instead of the whole frame. "
            "The formatting of the replaced text is kept, so a wording change "
            "costs one call and no offset arithmetic."
        ),
    )
    occurrence: int = Field(default=1, ge=1, description="Which occurrence of search_text to replace (1 = first). Only with search_text.")

    @field_validator("search_text")
    @classmethod
    def validate_search_text_not_empty(cls, v):
        # An empty one matches at position 1 with no length, which would
        # insert at the front of the shape rather than report the mistake.
        if v is not None and v == "":
            raise ValueError("search_text must not be empty")
        return v
    start: Optional[int] = Field(
        default=None, ge=1,
        description=(
            "1-based character position of the span to replace. With "
            "length=0 this inserts, and the inserted text takes the "
            "formatting of the text before it."
        ),
    )
    length: Optional[int] = Field(
        default=None, ge=0,
        description="How many characters the span covers. 0 inserts at start without removing anything.",
    )
    runs: Optional[list[RunSpec]] = Field(
        default=None,
        min_length=1,
        description=(
            "Write the frame as a list of runs, each with its own text and "
            "formatting, in one call. Use this to build a box whose design "
            "puts differently sized or coloured words in one sentence, "
            "instead of setting the text and then formatting each span. "
            "Mutually exclusive with text."
        ),
    )

    @model_validator(mode="after")
    def validate_what_to_write(self):
        if (self.text is None) == (self.runs is None):
            raise ValueError("Provide either text or runs, not both and not neither")

        has_span = (self.start is not None or self.length is not None
                    or self.search_text is not None)
        if has_span:
            if self.runs is not None:
                raise ValueError(
                    "runs writes the whole frame, so it cannot take a span. "
                    "Use text with start/length or search_text to edit part "
                    "of one."
                )
            _check_span(self)
        elif self.occurrence != 1:
            raise ValueError("occurrence is only valid with search_text")
        return self


class GetTextInput(BaseModel):
    """Input for getting text from a shape."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., description="1-based slide index")
    shape_name_or_index: Union[str, int] = Field(
        ..., description="Shape name (str) or 1-based index (int). Prefer name — indices shift when shapes are added/removed"
    )
    measure: bool = Field(
        default=False,
        description=(
            "Also measure the text as PowerPoint draws it: line_count, the "
            "text and size of every line, the width and height of the whole "
            "block, the usable width and height (the shape less its margins) "
            "and whether it overflows. Use this instead of exporting a "
            "preview image to find out whether a headline wraps. Costs extra "
            "round trips, so it is off by default."
        ),
    )


class FormatTextInput(BaseModel):
    """Input for formatting all text in a shape."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: Optional[int] = slide_index_field()
    shape_name_or_index: Union[str, int] = Field(
        ..., description="Shape name (str) or 1-based index (int). Prefer name — indices shift when shapes are added/removed"
    )
    font_name: Optional[str] = Field(default=None, description="Latin font name (e.g. 'Arial'). Also sets the East Asian font unless font_name_fareast is provided.")
    font_name_fareast: Optional[str] = Field(default=None, description="East Asian (CJK) font name (e.g. 'BIZ UDPゴシック'). Overrides the Far East font independently of font_name.")
    font_size: Optional[float] = Field(default=None, description="Font size in points")
    bold: Optional[bool] = Field(default=None, description="Bold on/off")
    italic: Optional[bool] = Field(default=None, description="Italic on/off")
    underline: Optional[bool] = Field(default=None, description="Underline on/off")
    color: Optional[str] = Field(default=None, description="Text color: " + COLOR_OR_THEME + ".")
    font_color_theme: Optional[str] = Field(
        default=None,
        description="Theme color name (e.g. 'accent1', 'dark1')"
    )
    highlight_color: Optional[str] = Field(
        default=None,
        description="Text highlight (marker) color as '#RRGGBB' hex string, or 'clear' to remove highlight. Requires Office 2019+.",
    )
    char_spacing: Optional[float] = Field(
        default=None,
        ge=-20.0,
        le=100.0,
        description=(
            "Space between characters, in points: positive spreads the text, "
            "negative tightens it, 0 is the font's own spacing. A large "
            "Japanese heading often reads better at 1 to 3."
        ),
    )

    @field_validator("color")
    @classmethod
    def validate_colours(cls, value):
        return check_color(value)

    @field_validator("highlight_color")
    @classmethod
    def validate_highlight_color(cls, v):
        if v is None:
            return v
        if v.lower() == "clear":
            return v
        if not re.fullmatch(r"#[0-9A-Fa-f]{6}", v):
            raise ValueError("highlight_color must be '#RRGGBB' hex string or 'clear'")
        return v

    layout_name: Optional[str] = layout_name_field()
    design_index: Optional[int] = design_index_field()

    @model_validator(mode="after")
    def check_slide_or_layout(self):
        check_target(self.slide_index, self.layout_name, self.design_index)
        return self


class FormatTextRangeInput(BaseModel):
    """Input for formatting a specific character range within a shape.

    Range can be specified either by start/length or by search_text.
    When search_text is provided, the matching text position is used
    automatically (start and length must not be set).
    """
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., description="1-based slide index")
    shape_name_or_index: Union[str, int] = Field(
        ..., description="Shape name (str) or 1-based index (int). Prefer name — indices shift when shapes are added/removed"
    )
    start: Optional[int] = Field(default=None, description="1-based character start position (mutually exclusive with search_text)")
    length: Optional[int] = Field(default=None, description="Number of characters to format (mutually exclusive with search_text)")
    search_text: Optional[str] = Field(default=None, description="Text to search for in the shape. The matching range is formatted automatically. Mutually exclusive with start/length.")
    occurrence: int = Field(default=1, description="Which occurrence of search_text to target (1 = first). Only used with search_text.", ge=1)
    font_name: Optional[str] = Field(default=None, description="Latin font name. Also sets the East Asian font unless font_name_fareast is provided.")
    font_name_fareast: Optional[str] = Field(default=None, description="East Asian (CJK) font name (e.g. 'BIZ UDPゴシック'). Overrides the Far East font independently of font_name.")
    font_size: Optional[float] = Field(default=None, description="Font size in points")
    bold: Optional[bool] = Field(default=None, description="Bold on/off")
    italic: Optional[bool] = Field(default=None, description="Italic on/off")
    underline: Optional[bool] = Field(default=None, description="Underline on/off")
    color: Optional[str] = Field(default=None, description="Text color: " + COLOR_OR_THEME + ".")
    font_color_theme: Optional[str] = Field(
        default=None,
        description="Theme color name (e.g. 'accent1', 'dark1')"
    )
    highlight_color: Optional[str] = Field(
        default=None,
        description="Text highlight (marker) color as '#RRGGBB' hex string, or 'clear' to remove highlight. Requires Office 2019+.",
    )

    char_spacing: Optional[float] = Field(
        default=None,
        ge=-20.0,
        le=100.0,
        description=(
            "Space between characters, in points: positive spreads the text, "
            "negative tightens it, 0 is the font's own spacing. A large "
            "Japanese heading often reads better at 1 to 3."
        ),
    )

    base: Optional[SpanFormatSpec] = Field(
        default=None,
        description=(
            "Formatting for the whole text frame, applied before ranges. Set "
            "the ground here and punch the exceptions in ranges, instead of "
            "a separate ppt_format_text call first. Only with ranges."
        ),
    )
    ranges: Optional[list[TextRangeSpec]] = Field(
        default=None,
        description=(
            "Several spans of one shape, each with its own formatting, in one "
            "call. Applied in the order given, so a later entry wins where "
            "they overlap. Use this when a text box carries differently sized "
            "or coloured words, which is one call rather than one per span, "
            "and the shape is never seen half styled."
        ),
    )

    @field_validator("color")
    @classmethod
    def validate_colours(cls, value):
        return check_color(value)

    @field_validator("highlight_color")
    @classmethod
    def validate_highlight_color(cls, v):
        if v is None:
            return v
        if v.lower() == "clear":
            return v
        if not re.fullmatch(r"#[0-9A-Fa-f]{6}", v):
            raise ValueError("highlight_color must be '#RRGGBB' hex string or 'clear'")
        return v

    @field_validator("search_text")
    @classmethod
    def validate_search_text_not_empty(cls, v):
        if v is not None and v == "":
            raise ValueError("search_text must not be empty")
        return v

    @model_validator(mode="after")
    def validate_range_specification(self):
        """Ensure either start/length or search_text is provided, not both.

        Stands down when ranges is used, where each entry carries its own
        span and the fields out here would have nothing to apply to.
        """
        if self.ranges is not None:
            single = [
                name for name in (
                    "start", "length", "search_text", "font_name",
                    "font_name_fareast", "font_size", "bold", "italic",
                    "underline", "color", "font_color_theme",
                    "highlight_color", "char_spacing",
                ) if getattr(self, name) is not None
            ]
            if single:
                raise ValueError(
                    f"{', '.join(single)} formats one span, so it cannot be "
                    "used with ranges. Put the span in ranges, or the "
                    "frame-wide formatting in base."
                )
            if self.occurrence != 1:
                raise ValueError("occurrence belongs to a ranges entry, not beside it")
            if not self.ranges:
                raise ValueError("ranges must not be empty if provided")
            return self

        if self.base is not None:
            raise ValueError(
                "base is the ground under ranges, so it only means something "
                "with ranges. Formatting one span needs no base."
            )
        return _check_span(self)


class SetParagraphFormatInput(BaseModel):
    """Input for setting paragraph formatting."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., description="1-based slide index")
    shape_name_or_index: Union[str, int] = Field(
        ..., description="Shape name (str) or 1-based index (int). Prefer name — indices shift when shapes are added/removed"
    )
    paragraph_index: Optional[int] = Field(
        default=None, description="1-based paragraph index. Omit to format all paragraphs."
    )
    alignment: Optional[str] = Field(
        default=None, description="'left', 'center', 'right', 'justify', or 'distribute'"
    )
    line_spacing: Optional[float] = Field(default=None, gt=0, description="Line spacing multiplier")
    line_spacing_pt: Optional[float] = Field(
        default=None,
        gt=0,
        description=(
            "Line spacing as an exact height in points, instead of a multiple. "
            "Every line is then that tall whatever its characters' sizes, so a "
            "number enlarged inside a sentence rises above the line instead of "
            "pushing the line down. About 1.5 times the text's size: 30 for "
            "20 pt text. Not with line_spacing."
        ),
    )
    space_before: Optional[float] = Field(default=None, description="Space before paragraph in points")
    space_after: Optional[float] = Field(default=None, description="Space after paragraph in points")
    indent_level: Optional[int] = Field(default=None, ge=1, le=9, description="Indent level (1-9)")
    first_line_indent: Optional[float] = Field(default=None, description="First line indent in points")
    direction: Optional[Literal["rtl", "ltr"]] = Field(
        default=None,
        description=(
            "Reading direction: 'rtl' for Hebrew, Arabic and other right-to-left "
            "text, 'ltr' otherwise. PowerPoint for Windows draws a paragraph "
            "left to right unless it is set 'rtl', whatever its letters, so a "
            "Hebrew line with a number or punctuation in it reads wrong there "
            "until it is. Set it on every right-to-left paragraph."
        ),
    )

    @model_validator(mode="after")
    def one_kind_of_line_spacing(self):
        if self.line_spacing is not None and self.line_spacing_pt is not None:
            raise ValueError(
                "line_spacing is a multiple and line_spacing_pt an exact height "
                "in points; give one of them, not both"
            )
        return self


class SetBulletInput(BaseModel):
    """Input for setting bullet/numbering on paragraphs."""
    # extra='forbid' so typos like `font_nme` fail loudly at the MCP
    # boundary instead of being silently dropped. Silent drops would mask
    # the appearance change the caller intended and ship a bullet that
    # doesn't match expectations.
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., description="1-based slide index")
    shape_name_or_index: Union[str, int] = Field(
        ..., description="Shape name (str) or 1-based index (int). Prefer name — indices shift when shapes are added/removed"
    )
    paragraph_index: Optional[int] = Field(
        default=None, description="1-based paragraph index. Omit to set for all paragraphs."
    )
    bullet_type: str = Field(
        ..., description="'none', 'unnumbered', or 'numbered'"
    )
    bullet_char: Optional[str] = Field(
        default=None, min_length=1,
        description="Bullet character (e.g. '●', '■')"
    )
    bullet_start_value: Optional[int] = Field(
        default=None, description="Starting number for numbered bullets"
    )
    indent_level: Optional[int] = Field(
        default=None, ge=1, le=9,
        description="Indent level 1-9. Sets the nesting depth of the bullet. "
        "Level 1 = top-level bullet, level 2 = first sub-bullet, etc.",
    )
    color: Optional[str] = Field(
        default=None,
        description=(
            "Bullet color as hex, with or without leading '#' "
            "(e.g. '#FF0000' or 'FF0000'). Setting this implicitly disables "
            "UseTextColor."
        ),
    )
    size: Optional[float] = Field(
        default=None, ge=0.25, le=4.0,
        description="Bullet size relative to paragraph text (RelativeSize). 0.25 – 4.0.",
    )
    font_name: Optional[str] = Field(
        default=None, min_length=1,
        description=(
            "Font used to render the bullet glyph (e.g. 'Wingdings'). Setting "
            "this implicitly disables UseTextFont. An unnumbered bullet with "
            "no bullet_char and no font_name is drawn in Arial at size 1.2: "
            "the theme's font, which PowerPoint uses otherwise, draws the dot "
            "too small to see (Hiragino Sans, Helvetica Neue)."
        ),
    )
    numbered_style: Optional[str] = Field(
        default=None,
        description=(
            "Numbered list style alias (PpNumberedBulletStyle). "
            "When set, bullet_type is forced to 'numbered'. "
            f"Allowed: {sorted(NUMBERED_STYLE_MAP)}"
        ),
    )
    use_text_color: Optional[bool] = Field(
        default=None,
        description="If true, bullet inherits the paragraph text color. Overridden by an explicit color.",
    )
    use_text_font: Optional[bool] = Field(
        default=None,
        description="If true, bullet inherits the paragraph text font. Overridden by an explicit font_name.",
    )
    text_gap: Optional[float] = Field(
        default=None, ge=0, le=144,
        description=(
            "Space from the bullet to the text, in points. Sets the hanging "
            "indent of the shape's text ruler at this indent level, so it "
            "applies to every paragraph of the shape at that level. Omitted "
            "with an unnumbered bullet and no bullet_char or font_name, it is "
            "the text's size; otherwise the gap is left as it is."
        ),
    )

    @field_validator("bullet_type")
    @classmethod
    def _validate_bullet_type(cls, v):
        if v not in BULLET_TYPE_MAP:
            raise ValueError(
                f"Invalid bullet_type {v!r}. Allowed: {sorted(BULLET_TYPE_MAP)}"
            )
        return v

    @field_validator("color")
    @classmethod
    def _validate_color(cls, v):
        if v is None:
            return v
        s = v.lstrip("#")
        if len(s) != 6:
            raise ValueError(f"color must be a 6-digit hex (got {v!r})")
        try:
            int(s, 16)
        except ValueError as e:
            raise ValueError(f"color is not valid hex: {v!r}") from e
        return v

    @field_validator("numbered_style")
    @classmethod
    def _validate_numbered_style(cls, v):
        if v is None:
            return v
        if v not in NUMBERED_STYLE_MAP:
            raise ValueError(
                f"Invalid numbered_style {v!r}. Allowed: {sorted(NUMBERED_STYLE_MAP)}"
            )
        return v

    @model_validator(mode="after")
    def _coerce_bullet_type_when_numbered_style_set(self):
        """numbered_style implies a numbered list — coerce here so the
        returned schema reflects the actual effect instead of having
        _set_bullet_impl silently override the caller's bullet_type.
        """
        if self.numbered_style is not None and self.bullet_type != "numbered":
            self.bullet_type = "numbered"
        return self


class FindReplaceTextInput(BaseModel):
    """Input for find and replace text."""
    # extra='forbid' rejects unknown fields. This matters for the breaking
    # rename `slide_index` → `slide_indices`: without it, a caller still
    # passing the old `slide_index=5` would have the field silently dropped
    # and the search would fall back to ALL slides — disastrous in replace
    # mode. With forbid, the legacy field raises a clear ValidationError.
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    find_text: VerbatimText = Field(..., min_length=1, description="Text to find")
    replace_text: Optional[VerbatimText] = Field(
        default=None,
        description="Replacement text. Omit (or use dry_run) to run in find-only mode.",
    )
    dry_run: bool = Field(
        default=False,
        description="If true, find matches without writing — even when replace_text is provided.",
    )
    match_case: bool = Field(
        default=False, description="If true, match is case-sensitive (COM MatchCase)."
    )
    whole_words: bool = Field(
        default=False,
        description=(
            "If true, match whole words only: the text found may not be part "
            "of a longer word. Works for phrases with spaces too."
        ),
    )
    slide_indices: Optional[List[int]] = Field(
        default=None,
        description="1-based slide indices to search. Omit to search all slides.",
    )
    shape_name: Optional[str] = Field(
        default=None,
        min_length=1,
        description="Limit search to a shape with this Name, or, with include_groups, its 'Group/Child' path. Applied within each targeted slide.",
    )
    context_chars: int = Field(
        default=0,
        ge=0,
        le=500,
        description="Include N characters of context before/after each hit in the result.",
    )
    include_groups: bool = Field(
        default=False,
        description=(
            "Also search the shapes inside groups. Off by default because it "
            "widens what a replace touches; turn it on when text you can see "
            "on the slide is not being found."
        ),
    )

    @field_validator("slide_indices")
    @classmethod
    def _validate_slide_indices(cls, v):
        if v is None:
            return v
        if len(v) == 0:
            raise ValueError("slide_indices must not be empty if provided")
        for i in v:
            if i < 1:
                raise ValueError(f"slide_indices entries must be >= 1 (got {i})")
        return v


class SetTextframeInput(BaseModel):
    """Input for configuring text frame properties (auto-fit, margins, etc.)."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., description="1-based slide index")
    shape_name_or_index: Union[str, int] = Field(
        ..., description="Shape name (str) or 1-based index (int). Prefer name — indices shift when shapes are added/removed"
    )
    auto_size: Optional[str] = Field(
        default=None,
        description=(
            "Text auto-fit mode: "
            "'none' (no auto-fit), "
            "'shrink_to_fit' (shrink text to fit the shape), "
            "'shape_to_fit' (resize shape to fit text)"
        ),
    )
    word_wrap: Optional[bool] = Field(
        default=None, description="Enable/disable word wrapping"
    )
    margin_left: Optional[float] = Field(default=None, description="Left margin in points")
    margin_right: Optional[float] = Field(default=None, description="Right margin in points")
    margin_top: Optional[float] = Field(default=None, description="Top margin in points")
    margin_bottom: Optional[float] = Field(default=None, description="Bottom margin in points")
    orientation: Optional[str] = Field(
        default=None, description="'horizontal', 'vertical', 'upward', or 'downward'"
    )
    vertical_anchor: Optional[str] = Field(
        default=None,
        description="Vertical text anchor: 'top', 'middle', or 'bottom'.",
    )


class GetAllTextInput(BaseModel):
    """Input for extracting all text from the presentation as pseudo-Markdown."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_indices: Optional[List[int]] = Field(
        default=None,
        description=(
            "1-based slide indices to extract. "
            "Omit to extract all slides."
        ),
    )
    output_path: Optional[str] = Field(
        default=None,
        description=(
            "File path to write the markdown text to (UTF-8). "
            "When provided, the result is written to the file and a JSON "
            "confirmation is returned instead of the text itself. "
            "Relative paths are resolved from the MCP server's working "
            "directory. Parent directories must already exist."
        ),
    )

    @model_validator(mode="after")
    def check_slide_indices(self):
        """Validate slide_indices values."""
        if self.slide_indices is not None:
            if len(self.slide_indices) == 0:
                raise ValueError("slide_indices must not be empty")
            for idx in self.slide_indices:
                if idx < 1:
                    raise ValueError(
                        f"slide_indices values must be >= 1, got {idx}"
                    )
        return self


class CheckTypographyInput(BaseModel):
    """Input for checking typographic issues (widow lines) on slides."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: Optional[int] = Field(
        default=None, ge=1,
        description="1-based slide index to check. Omit to check all slides.",
    )
    max_chars: int = Field(
        default=3, ge=1, le=10,
        description="Max characters for a line to be flagged as a widow (default 3).",
    )
    max_words: int = Field(
        default=2, ge=1, le=5,
        description="Max words for an English line to be flagged as a widow (default 2).",
    )
    fix: bool = Field(
        default=False,
        description="If true, attempt to fix widows by widening shapes to the right. "
        "Left edge stays fixed. Expansion is limited by neighboring shapes.",
    )
    max_expand_pt: float = Field(
        default=20.0, ge=1, le=50,
        description="Max points to expand shape width when fix=true (default 20).",
    )


# ---------------------------------------------------------------------------
# Placeholder types to skip (non-content)
# ---------------------------------------------------------------------------
_SKIP_PLACEHOLDER_TYPES = {13, 14, 15, 16}  # SlideNumber, Header, Footer, Date
_TITLE_PLACEHOLDER_TYPES = {1, 3, 5}  # Title, CenterTitle, VerticalTitle
_SUBTITLE_PLACEHOLDER_TYPES = {4}  # Subtitle

# Max slides per COM batch — keep under the 30-second COM call timeout
_GET_ALL_TEXT_BATCH_SIZE = 15
# A deck larger than this on disk is read shape by shape: writing a copy of
# one full of video could take longer than a call is allowed.
_COPY_SIZE_LIMIT = 150 * 1024 * 1024


# ---------------------------------------------------------------------------
# Helpers for ppt_get_all_text
# ---------------------------------------------------------------------------
def _is_all_bold(shape) -> bool:
    """Check if ALL text runs in a shape are bold."""
    try:
        tr = shape.TextFrame.TextRange
        text = tr.Text.strip()
        if not text:
            return False
        run_count = tr.Runs().Count
        if run_count == 0:
            return False
        for i in range(1, run_count + 1):
            run = tr.Runs(i)
            # Skip whitespace-only runs
            if not run.Text.strip():
                continue
            if run.Font.Bold != msoTrue:
                return False
        return True
    except Exception:
        return False


def _runs_to_markdown(paragraph) -> str:
    """Convert a paragraph's runs to Markdown with bold/italic markers.

    Merges consecutive runs with identical formatting to avoid
    fragmented markers like **word1****word2**.
    """
    raw = []
    try:
        run_count = paragraph.Runs().Count
    except Exception:
        return paragraph.Text.replace("\r", "").replace("\v", "\n")

    if run_count == 0:
        return paragraph.Text.replace("\r", "").replace("\v", "\n")

    for i in range(1, run_count + 1):
        try:
            run = paragraph.Runs(i)
            text = run.Text.replace("\r", "").replace("\v", "\n")
            if not text:
                continue
            font = run.Font
            is_bold = font.Bold == msoTrue
            is_italic = font.Italic == msoTrue
            raw.append({"text": text, "bold": is_bold, "italic": is_italic})
        except Exception:
            continue

    return deck_text.format_runs(raw)


def _plain_text(text_range) -> str:
    """Extract plain text from a TextRange, stripping formatting markers."""
    try:
        return text_range.Text.replace("\r", " ").replace("\v", " ").strip()
    except Exception:
        return ""


def _shape_paragraphs_to_markdown(shape, as_heading: str = "") -> str:
    """Convert a shape's paragraphs to Markdown text.

    Args:
        shape: COM shape with text frame
        as_heading: If set (e.g. "#" or "##"), render as heading
    """
    try:
        tr = shape.TextFrame.TextRange
    except Exception:
        return ""

    if as_heading:
        # For headings, use plain text (bold markers are redundant for # and ##)
        text = _plain_text(tr)
        if not text:
            return ""
        return f"{as_heading} {text}"

    lines = []
    para_count = tr.Paragraphs().Count
    for i in range(1, para_count + 1):
        para = tr.Paragraphs(i)
        text = _runs_to_markdown(para).strip()
        if not text:
            # Preserve empty paragraph as blank line
            lines.append("")
            continue

        # Detect bullet
        indent_level = para.IndentLevel
        bullet_prefix = ""
        try:
            bullet = para.ParagraphFormat.Bullet
            if bullet.Visible == msoTrue:
                indent = "  " * max(0, indent_level - 1)
                if bullet.Type == ppBulletNumbered:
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
        table = shape.Table
        rows = table.Rows.Count
        cols = table.Columns.Count

        md_rows = []
        for r in range(1, rows + 1):
            cells = []
            for c in range(1, cols + 1):
                try:
                    text = table.Cell(r, c).Shape.TextFrame.TextRange.Text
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
    shapes = []

    def _process_shape(shape):
        """Process a single shape (called again for each member of a group)."""
        # Check placeholder skip / classify in a single COM read
        is_title = False
        is_subtitle = False
        if shape.Type == msoPlaceholder:
            try:
                ph_type = shape.PlaceholderFormat.Type
                if ph_type in _SKIP_PLACEHOLDER_TYPES:
                    return
                is_title = ph_type in _TITLE_PLACEHOLDER_TYPES
                is_subtitle = ph_type in _SUBTITLE_PLACEHOLDER_TYPES
            except Exception:
                pass

        # Recurse into groups early (no need to build info dict). A member's
        # Top and Left are already on the slide, not relative to its group.
        if shape.Type == msoGroup:
            try:
                for gi in range(1, shape.GroupItems.Count + 1):
                    _process_shape(shape.GroupItems(gi))
            except Exception:
                pass
            return

        info = {
            "shape": shape,
            "top": shape.Top,
            "left": shape.Left,
            "width": shape.Width,
            "height": shape.Height,
            "is_title": is_title,
            "is_subtitle": is_subtitle,
            "has_table": False,
        }

        # Check for table
        try:
            if shape.HasTable:
                info["has_table"] = True
                shapes.append(info)
                return
        except Exception:
            pass

        # Check for text
        try:
            if shape.HasTextFrame:
                if shape.TextFrame.HasText:
                    shapes.append(info)
        except Exception:
            pass

    for i in range(1, slide.Shapes.Count + 1):
        _process_shape(slide.Shapes(i))

    return shapes


def _group_into_rows(shape_infos: list, threshold: float = 0.4) -> list:
    """Group shapes into rows based on vertical overlap.

    Two shapes are in the same row if their vertical overlap exceeds
    `threshold` of the shorter shape's height.

    Returns a list of rows, each row is a list of shape_infos sorted
    left-to-right. Rows are sorted top-to-bottom.
    """
    if not shape_infos:
        return []

    # Sort by top position
    sorted_shapes = sorted(shape_infos, key=lambda s: (s["top"], s["left"]))

    rows = []
    used = set()

    for i, s in enumerate(sorted_shapes):
        if i in used:
            continue
        row = [s]
        used.add(i)

        s_top = s["top"]
        s_bottom = s_top + s["height"]

        for j in range(i + 1, len(sorted_shapes)):
            if j in used:
                continue
            other = sorted_shapes[j]
            o_top = other["top"]
            o_bottom = o_top + other["height"]

            # Calculate vertical overlap
            overlap_top = max(s_top, o_top)
            overlap_bottom = min(s_bottom, o_bottom)
            overlap = max(0, overlap_bottom - overlap_top)

            shorter_height = min(s["height"], other["height"])
            if shorter_height > 0 and overlap / shorter_height >= threshold:
                row.append(other)
                used.add(j)

        # Sort row by left position
        row.sort(key=lambda x: x["left"])
        rows.append(row)

    # Sort rows by average top position
    rows.sort(key=lambda row: sum(s["top"] for s in row) / len(row))
    return rows


def _shape_info_to_markdown(info: dict, subheading_level: str = "##") -> str:
    """Convert a single shape_info dict to Markdown text.

    Args:
        info: Shape info dict from _collect_text_shapes.
        subheading_level: Heading prefix for all-bold non-title shapes.
            Use "##" for full-width (default), "###" for column shapes.
    """
    shape = info["shape"]

    # Table
    if info["has_table"]:
        return _table_to_markdown(shape)

    # Title
    if info["is_title"]:
        return _shape_paragraphs_to_markdown(shape, as_heading="#")

    # Subtitle — plain text (no heading marker)
    if info["is_subtitle"]:
        return _shape_paragraphs_to_markdown(shape)

    # All-bold → subheading (level depends on context)
    if _is_all_bold(shape):
        return _shape_paragraphs_to_markdown(shape, as_heading=subheading_level)

    # Regular text
    return _shape_paragraphs_to_markdown(shape)


def _group_into_columns(shapes: list, threshold: float = 50.0) -> list:
    """Group shapes by X-position proximity into columns.

    Args:
        shapes: Flat list of shape_info dicts (column shapes only).
        threshold: Maximum difference in Left values (points) for
            shapes to be considered the same column.

    Returns:
        List of columns (each a list of shape_infos sorted top-to-bottom),
        columns sorted left-to-right.
    """
    if not shapes:
        return []

    sorted_shapes = sorted(shapes, key=lambda s: s["left"])

    columns = []
    current_col = [sorted_shapes[0]]
    col_avg_left = sorted_shapes[0]["left"]

    for s in sorted_shapes[1:]:
        if abs(s["left"] - col_avg_left) <= threshold:
            current_col.append(s)
            # Update rolling average so drifting X values stay grouped
            col_avg_left = sum(x["left"] for x in current_col) / len(current_col)
        else:
            columns.append(current_col)
            current_col = [s]
            col_avg_left = s["left"]
    columns.append(current_col)

    # Sort each column by Y position (top-to-bottom)
    for col in columns:
        col.sort(key=lambda s: s["top"])

    # Sort columns left-to-right
    columns.sort(key=lambda col: sum(s["left"] for s in col) / len(col))

    # Reading down the columns is right for a layout that is columns. It is
    # badly wrong for a layout that is rows, and clustering on the left edge
    # cannot tell them apart on its own.
    #
    # The case that broke it: three labels down the left, each with a number at
    # the end of its own bar. The numbers sat at three unrelated X positions,
    # so each became a column of one, and the columns were then sorted by X.
    # The output paired every label with the wrong number and read as fact.
    rows = _group_into_rows(shapes)
    if _columns_would_scramble(columns, rows):
        return [[s for row in rows for s in row]]
    return columns


def _columns_would_scramble(columns: list, rows: list) -> bool:
    """Whether reading down these columns would break up what sits on a row.

    A column holding one shape that shares its row with something else is not
    a column at all; it is one cell of a row that happened to land at its own
    X. Reading down the columns then separates it from the shape it belongs
    with and files it by X, which is how a label met the wrong number.

    Columns of two or more are left alone. Two headings side by side, each
    over its own paragraph, is the layout the column reading exists for, and
    nothing here disturbs it.
    """
    lone = [col[0] for col in columns if len(col) == 1]
    if not lone:
        return False
    for row in rows:
        if len(row) < 2:
            continue
        for shape in lone:
            if any(other is shape for other in row):
                return True
    return False


def _arrange(parts: list, shape_infos: list, render) -> None:
    """Append each shape's text to ``parts`` in reading order.

    ``render(info, subheading_level)`` writes one shape. Rows are taken in
    Y-order; a single-shape row is written where it stands, and consecutive
    multi-shape rows are collected, then grouped by X into columns so a
    heading and its body stay together. All-bold shapes in columns use ###.
    """
    rows = _group_into_rows(shape_infos)
    pending_column_shapes = []

    def _flush_columns():
        """Group pending column shapes by X and append to parts."""
        if not pending_column_shapes:
            return
        columns = _group_into_columns(pending_column_shapes)
        for col_idx, col in enumerate(columns):
            if col_idx > 0:
                parts.append("")  # blank line between columns
            for info in col:
                md = render(info, "###")
                if md.strip():
                    parts.append(md)
        pending_column_shapes.clear()

    for row in rows:
        if len(row) == 1:
            # Flush any pending column shapes before this full-width row
            _flush_columns()
            md = render(row[0], "##")
            if md.strip():
                parts.append(md)
        else:
            # Collect column shapes from consecutive multi-shape rows
            pending_column_shapes.extend(row)

    # Flush remaining column shapes at the end
    _flush_columns()


def _slide_to_markdown(slide, slide_index: int) -> str:
    """Convert a single slide to pseudo-Markdown.

    Layout algorithm:
    - Rows are processed in Y-order to preserve vertical position.
    - Single-shape rows: rendered inline at their natural position.
    - Consecutive multi-shape rows: collected together, then grouped
      by X-position into columns so heading + body from the same
      column appear together.  All-bold shapes in columns use ###.
    """
    # Check if slide is hidden
    hidden = ""
    try:
        if slide.SlideShowTransition.Hidden:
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


def _copy_deck_impl() -> Optional[dict]:
    """Write the deck as it is now to a temporary .pptx, for reading.

    Answers its path, the folder to delete after, and how many slides the
    deck has; or None for a deck this is not for: one saved in another format,
    whose copy would ask about macros, and one so large that writing it could
    outlast the call. SaveCopyAs leaves the deck open, unsaved and as it was.
    """
    pres = ppt._get_pres_impl()
    full_name = pres.FullName
    if any(c in full_name for c in "/\\"):  # saved somewhere; a new deck has no path
        if os.path.splitext(full_name)[1].lower() != ".pptx":
            return None
        try:
            if os.path.getsize(full_name) > _COPY_SIZE_LIMIT:
                return None
        except OSError:
            pass  # on a server, or moved: its size is not known here
    folder = tempfile.mkdtemp(prefix="ppt-mcp-read-")
    path = os.path.join(folder, "copy.pptx")
    try:
        # No format: PowerPoint for Mac's VBA refuses ppSaveAsOpenXMLPresentation
        # here, and a deck that reached this line is written as .pptx by default.
        pres.SaveCopyAs(path)
        return {"path": path, "folder": folder, "slides": pres.Slides.Count}
    except Exception:
        shutil.rmtree(folder, ignore_errors=True)
        raise


def _markdown_of_copy(path, slide_indices, slides) -> Optional[str]:
    """The text of a copy from ``_copy_deck_impl``, or None if it is not the deck."""
    total, read = deck_text.read_slides(path, slide_indices)
    if total != slides:
        logger.warning("The copy has %d slides and the deck %d; reading the deck itself", total, slides)
        return None
    out = []
    for index in (range(1, total + 1) if slide_indices is None else slide_indices):
        if not 1 <= index <= total:
            out.append(f"== Slide {index} ==\n(invalid slide index, presentation has {total} slides)")
            continue
        slide = read[index]
        parts = [f"== Slide {index}{' (hidden)' if slide['hidden'] else ''} =="]
        if slide["shapes"]:
            _arrange(parts, slide["shapes"], deck_text.shape_markdown)
        else:
            parts.append("(no text)")
        out.append("\n".join(parts))
    return "\n\n".join(out)


def _all_text_from_a_copy(slide_indices) -> Optional[str]:
    """The deck's text read from a copy of it, or None to read the deck itself.

    Asking PowerPoint shape by shape takes seconds, and minutes on the newest
    PowerPoint for Mac. Anything that stops the copy (no add-in on the Mac,
    a protected deck, a file that will not parse) is only a reason to read
    the deck the slow way, so it never fails the tool.
    """
    try:
        copy = ppt.execute(_copy_deck_impl)
    except Exception as exc:  # noqa: BLE001 - the deck is read the other way
        logger.info("Could not copy the deck to read its text: %s", exc)
        return None
    if not isinstance(copy, dict):
        return None
    try:
        return _markdown_of_copy(copy["path"], slide_indices, copy["slides"])
    except Exception as exc:  # noqa: BLE001 - the deck is read the other way
        logger.warning("Could not read the copy of the deck: %s", exc)
        return None
    finally:
        shutil.rmtree(copy["folder"], ignore_errors=True)


def _slide_count_impl() -> int:
    """How many slides the target presentation has.

    A named impl rather than an inline lambda so that macOS can swap it like
    everything else. A lambda in the public function would keep reaching for
    COM's `Slides.Count` whatever platform it ran on.
    """
    return ppt._get_pres_impl().Slides.Count


def _get_all_text_impl(slide_indices) -> str:
    """Extract all text from the presentation as pseudo-Markdown.

    Runs on the COM thread.
    """
    pres = ppt._get_pres_impl()
    total_slides = pres.Slides.Count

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
        slide = pres.Slides(idx)
        slide_parts.append(_slide_to_markdown(slide, idx))

    return "\n\n".join(slide_parts)


# ---------------------------------------------------------------------------
# COM implementation functions (run on COM thread)
# ---------------------------------------------------------------------------
def _for_powerpoint(text):
    """A paragraph break is \n to a caller and \r to PowerPoint.

    \v is a line break inside a paragraph and goes through as it is.
    """
    return text.replace(chr(10), chr(13))


def _from_powerpoint(text):
    """The other way: PowerPoint's \r paragraph breaks as the \n a caller sent.

    \v comes back as it went in.
    """
    return text.replace("\r\n", "\n").replace("\r", "\n")


def run_offsets(runs):
    """The 1-based (start, length) of each run in the text they make together.

    Pure arithmetic, so the part that is easy to get wrong can be tested
    without PowerPoint. A paragraph break counts as the one character
    PowerPoint stores, and an emoji as the two UTF-16 code units PowerPoint
    counts, so the runs after it are formatted where they are.
    """
    spans = []
    at = 1
    for run in runs:
        length = _utf16_length(_for_powerpoint(run["text"]))
        spans.append((at, length))
        at += length
    return spans


def _set_text_impl(slide_index: int, shape_name_or_index, text,
                   start=None, length=None, search_text=None, occurrence=1,
                   runs=None) -> dict:
    shape, tr = _text_frame_of(slide_index, shape_name_or_index)

    if runs is not None:
        for spec in runs:
            _check_format_spec(spec)
        spans = run_offsets(runs)
        with FrozenRedraw():
            tr.Text = _for_powerpoint("".join(run["text"] for run in runs))
            for (run_start, run_length), spec in zip(spans, runs):
                if run_length:
                    _format_span(shape, tr, run_start, run_length, spec)
        return {
            "status": "success",
            "slide_index": slide_index,
            "shape_name": shape.Name,
            "text_length": tr.Length,
            "paragraph_count": tr.Paragraphs().Count,
            # The spans as written, not PowerPoint's own runs. Two adjacent
            # pieces asking for the same formatting come back from COM as one
            # run, which is true and unhelpful when the question is where
            # each piece of the request landed.
            "runs": [
                {"index": i, "text": run["text"],
                 "start": run_start, "length": run_length}
                for i, ((run_start, run_length), run)
                in enumerate(zip(spans, runs), start=1)
            ],
        }

    text = _for_powerpoint(text)

    if start is not None or search_text is not None:
        start, length = _text_span(
            tr, shape.Name, start, length, search_text, occurrence)
        # PowerPoint keeps the formatting of the characters being replaced and
        # shifts everything after them itself. An empty span inherits what is
        # in front of it, which is what appending to a run means.
        tr.Characters(Start=start, Length=length).Text = text
        return {
            "status": "success",
            "slide_index": slide_index,
            "shape_name": shape.Name,
            "text": tr.Text,
            "text_length": tr.Length,
            "start": start,
            "replaced_length": length,
            "written_length": _utf16_length(text),
        }

    tr.Text = text

    return {
        "status": "success",
        "slide_index": slide_index,
        "shape_name": shape.Name,
        "text_length": tr.Length,
        "paragraph_count": tr.Paragraphs().Count,
    }


# Half a point of slack. PowerPoint reports bounds it computed in EMU, so a
# line that fits exactly can come back a hundredth of a point over.
_FIT_TOLERANCE_PT = 0.5


# The orientations whose lines run down the box rather than across it. In a
# vertical frame a line is a column, so wrapping is limited by the height and
# the block grows sideways. Upward and downward rotate the glyphs and keep
# that same geometry, which PowerPoint's own bounds confirm.
_VERTICAL_FLOW = frozenset({"vertical", "upward", "downward"})


def build_measurement(lines, text_width, text_height,
                      shape_width, shape_height, margins,
                      word_wrap, autofit, orientation):
    """Turn measured bounds into the answer a caller asked the question for.

    Kept apart from the reading so the arithmetic can be tested without
    PowerPoint, and so both platforms compute overflow the same way.

    `margins` is the four sided dict ppt_get_shape_info reports, or None when
    PowerPoint would not answer. Without it there is no usable size and no
    honest overflow answer, so both come back None rather than guessed.

    Overflow shows on the axis wrapping does not control. Wrapping ends a
    horizontal line at the box width, so what is left to overflow is the
    height; in a vertical frame it ends a column at the box height and the
    width is what is left. The other axis is only checked once wrapping is
    off, because with it on a long line becomes another line rather than a
    line that sticks out.

    A bound PowerPoint would not answer makes the verdict None. Reporting
    "fits" for something that was never measured is the one answer that
    cannot be recovered from.
    """
    measurement = {
        "line_count": len(lines),
        "lines": lines,
        "text_width_pt": text_width,
        "text_height_pt": text_height,
        "usable_width_pt": None,
        "usable_height_pt": None,
        "overflows": None,
        "autofit": autofit,
    }

    if margins is None:
        return measurement

    usable_width = round(shape_width - margins["left"] - margins["right"], 2)
    usable_height = round(shape_height - margins["top"] - margins["bottom"], 2)
    measurement["usable_width_pt"] = usable_width
    measurement["usable_height_pt"] = usable_height

    if orientation in _VERTICAL_FLOW:
        checks = [(text_width, usable_width)]
        if word_wrap is False:
            checks.append((text_height, usable_height))
    else:
        checks = [(text_height, usable_height)]
        if word_wrap is False:
            checks.append((text_width, usable_width))

    if any(measured is None for measured, _ in checks):
        return measurement

    measurement["overflows"] = any(
        measured > limit + _FIT_TOLERANCE_PT for measured, limit in checks
    )

    return measurement


def _measure_text(shape, tf, tr):
    """Measure a text frame as PowerPoint currently draws it.

    The numbers are the drawn ones. A frame set to shrink text to fit and
    actually shrinking it answers the shrunk size, and then `overflows` is
    false because the shrinking is what made it fit. `autofit` is in the block
    so that reads the right way round; ppt_check_typography is what measures
    the size the text would have wanted.
    """
    from ppt_com.shapes import _text_frame_state

    state = _text_frame_state(shape) or {}

    lines = []
    try:
        line_count = tr.Lines().Count
    except Exception:
        line_count = 0
    for i in range(1, line_count + 1):
        line = tr.Lines(i)
        entry = {"text": None, "width_pt": None, "height_pt": None}
        try:
            entry["text"] = line.Text
        except Exception:
            pass
        try:
            entry["width_pt"] = round(line.BoundWidth, 2)
        except Exception:
            pass
        try:
            entry["height_pt"] = round(line.BoundHeight, 2)
        except Exception:
            pass
        lines.append(entry)

    # An empty frame has no bounds to report, and asking for them raises.
    text_width = text_height = None
    try:
        text_width = round(tr.BoundWidth, 2)
        text_height = round(tr.BoundHeight, 2)
    except Exception:
        pass

    return build_measurement(
        lines, text_width, text_height,
        round(shape.Width, 2), round(shape.Height, 2),
        state.get("margins"), state.get("word_wrap"), state.get("autofit"),
        state.get("orientation"),
    )


def _get_text_impl(slide_index: int, shape_name_or_index, measure=False) -> dict:
    app = ppt._get_app_impl()
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, shape_name_or_index)

    if not shape.HasTextFrame:
        raise ValueError(f"Shape '{shape.Name}' does not have a text frame")

    tf = shape.TextFrame
    tr = tf.TextRange

    result = {
        "status": "success",
        "shape_name": shape.Name,
        "text": tr.Text,
        "text_length": tr.Length,
        "paragraph_count": tr.Paragraphs().Count,
    }

    paragraphs = []
    for i in range(1, tr.Paragraphs().Count + 1):
        para = tr.Paragraphs(i)
        para_info = {
            "index": i,
            "text": para.Text,
            "indent_level": para.IndentLevel,
            "alignment": para.ParagraphFormat.Alignment,
        }
        paragraphs.append(para_info)
    result["paragraphs"] = paragraphs

    runs = []
    run_count = tr.Runs().Count
    for i in range(1, run_count + 1):
        run = tr.Runs(i)
        font = run.Font
        color_int = font.Color.RGB
        run_info = {
            "index": i,
            "text": run.Text,
            "start": run.Start,
            "length": run.Length,
            "font_name": font.Name,
            "font_name_fareast": font.NameFarEast,
            "font_size": font.Size,
            "bold": font.Bold == msoTrue,
            "italic": font.Italic == msoTrue,
            "underline": font.Underline == msoTrue,
            "color_hex": int_to_hex(color_int),
        }
        runs.append(run_info)
    result["runs"] = runs

    if measure:
        result["measurement"] = _measure_text(shape, tf, tr)

    return result


def _apply_highlight(shape, highlight_color, start=None, length=None):
    """Apply or clear text highlight color via TextFrame2.

    Args:
        shape: PowerPoint Shape COM object.
        highlight_color: Hex color string (e.g. '#FFFF00'), or 'clear' to remove.
        start: 1-based start position (None for full range).
        length: Number of characters (None for full range).
    """
    if highlight_color.lower() == "clear":
        _clear_highlight(shape, start, length)
        return

    # Imported locally — only available on Windows where COM is used
    import win32com.client
    tr2 = shape.TextFrame2.TextRange
    if start is not None and length is not None:
        target = _get_textrange2_characters(tr2, start, length)
    else:
        target = tr2
    target.Font.Highlight.RGB = hex_to_int(highlight_color)


def _get_textrange2_characters(tr2, start, length):
    """Get a TextRange2.Characters sub-range via InvokeTypes.

    pywin32 late-binding dispatches Characters(start, length) incorrectly,
    so we call the COM method directly via InvokeTypes.
    """
    import win32com.client
    oleobj = tr2._oleobj_
    dispid = oleobj.GetIDsOfNames('Characters')
    # InvokeTypes args:
    #   2 = DISPATCH_PROPERTYGET
    #   (9, 0) = return type VT_DISPATCH, no flags
    #   (12, 17) = VT_VARIANT, PARAMFLAG_FIN|PARAMFLAG_FHASDEFAULT (optional input)
    result = oleobj.InvokeTypes(
        dispid, 0, 2,
        (9, 0),
        ((12, 17), (12, 17)),
        start, length,
    )
    return win32com.client.Dispatch(result)


def _clear_highlight(shape, start=None, length=None):
    """Clear text highlight by using ClearFormatting and restoring font properties.

    COM does not expose a direct method to remove highlights. This workaround:
    1. Saves per-run font formatting of the target range.
    2. Selects the text and executes ClearFormatting (clears highlight + all formatting).
    3. Restores the saved formatting so only the highlight is removed.

    Note: Select() + ExecuteMso("ClearFormatting") operates through the UI
    layer, so this is one of the few paths that must activate the target
    window (and therefore brings PowerPoint to the foreground).  Everything
    else navigates without stealing focus — see issue #183.
    """
    ppt._activate_target_window_impl()
    app = shape.Application
    tr = shape.TextFrame.TextRange

    if start is not None and length is not None:
        target = tr.Characters(start, length)
    else:
        target = tr

    # Step 1: Save per-run formatting
    runs = _save_run_formatting(target)

    # Step 2: Select text and clear formatting (removes highlight + all formatting).
    # Sleep durations give the COM/UI layer time to process the selection and
    # ribbon command. These are empirically chosen minimums that work reliably
    # on typical hardware; very slow machines may need longer.
    target.Select()
    time.sleep(0.15)
    app.CommandBars.ExecuteMso("ClearFormatting")
    time.sleep(0.05)

    # Step 3: Restore saved formatting
    # Re-fetch the range after ClearFormatting (COM object may be stale)
    if start is not None and length is not None:
        target = shape.TextFrame.TextRange.Characters(start, length)
    else:
        target = shape.TextFrame.TextRange
    _restore_run_formatting(target, runs)


def _save_run_formatting(text_range):
    """Save per-run font formatting for later restoration.

    Groups consecutive characters with identical formatting into runs
    to minimize the number of COM calls during restore.
    """
    total = text_range.Length
    if total == 0:
        return []

    runs = []
    i = 1
    while i <= total:
        ch = text_range.Characters(i, 1)
        font = ch.Font
        fmt = {
            'start': i,
            'bold': font.Bold,
            'italic': font.Italic,
            'underline': font.Underline,
            'size': font.Size,
            'color_rgb': font.Color.RGB,
            'name': font.Name,
        }
        try:
            fmt['name_far_east'] = font.NameFarEast
        except Exception as e:
            logger.debug("NameFarEast unavailable at char %d: %s", i, e)

        # Extend run while formatting matches
        j = i + 1
        while j <= total:
            ch2 = text_range.Characters(j, 1)
            f2 = ch2.Font
            if not (f2.Bold == fmt['bold'] and
                    f2.Italic == fmt['italic'] and
                    f2.Underline == fmt['underline'] and
                    f2.Size == fmt['size'] and
                    f2.Color.RGB == fmt['color_rgb'] and
                    f2.Name == fmt['name']):
                break
            # Compare NameFarEast if available
            if 'name_far_east' in fmt:
                try:
                    if f2.NameFarEast != fmt['name_far_east']:
                        break
                except Exception as e:
                    logger.debug("NameFarEast comparison failed at char %d: %s", j, e)
                    break
            j += 1

        fmt['length'] = j - i
        runs.append(fmt)
        i = j

    return runs


def _restore_run_formatting(text_range, runs):
    """Restore per-run font formatting saved by _save_run_formatting."""
    for r in runs:
        chars = text_range.Characters(r['start'], r['length'])
        font = chars.Font
        font.Bold = r['bold']
        font.Italic = r['italic']
        font.Underline = r['underline']
        font.Size = r['size']
        font.Color.RGB = r['color_rgb']
        font.Name = r['name']
        if 'name_far_east' in r:
            try:
                font.NameFarEast = r['name_far_east']
            except Exception as e:
                logger.debug("Failed to restore NameFarEast: %s", e)


def _set_complex_script_font(font, font_name):
    """Set the font Hebrew and Arabic are drawn in, as Name does for Latin.

    PowerPoint draws right-to-left letters in the run's complex script font,
    so without this a Hebrew title asked for in David is drawn in the
    theme's font.
    """
    try:
        font.NameComplexScript = font_name
    except Exception as e:
        logger.debug("Failed to set NameComplexScript: %s", e)


def _apply_font_props(font, font_name, font_name_fareast, font_size, bold, italic, underline, color, font_color_theme):
    """Apply font properties to a Font COM object."""
    if font_name is not None:
        font.Name = font_name
        font.NameFarEast = font_name  # default: match Latin unless overridden
        _set_complex_script_font(font, font_name)
    if font_name_fareast is not None:
        font.NameFarEast = font_name_fareast  # override East Asian font independently
    if font_size is not None:
        font.Size = font_size
    if bold is not None:
        font.Bold = msoTrue if bold else msoFalse
    if italic is not None:
        font.Italic = msoTrue if italic else msoFalse
    if underline is not None:
        font.Underline = msoTrue if underline else msoFalse
    if color is not None:
        set_com_color(font.Color, color)
    if font_color_theme is not None:
        font.Color.ObjectThemeColor = get_theme_color_index(font_color_theme)


def _char_spacing_warning(asked, got):
    """A sentence when the character spacing read back is not the one asked for."""
    if got is None or abs(got - asked) > 0.05:
        return (f"char_spacing {asked} was asked for and the text reads back "
                f"{got}. Set it again with ppt_format_text_range.")
    return None


def _apply_char_spacing(shape, spacing, start=None, length=None):
    """Set the space between characters, on the whole frame or one span.

    The legacy TextRange's Font has no spacing; TextFrame2's has, in points,
    and counts characters the same way as TextRange.Characters. Its span is
    taken through InvokeTypes: late-bound ``Characters(start, length)``
    answers "does not support a collection" on Windows.
    """
    target = shape.TextFrame2.TextRange
    if start is not None:
        target = _get_textrange2_characters(target, start, length)
    target.Font.Spacing = spacing
    return _char_spacing_warning(spacing, target.Font.Spacing)


@reaches_layout
def _format_text_impl(slide_index, shape_name_or_index,
                       font_name, font_name_fareast, font_size, bold, italic, underline,
                       color, font_color_theme, highlight_color, char_spacing=None,
                       layout_name=None, design_index=None) -> dict:
    app = ppt._get_app_impl()
    pres = ppt._get_pres_impl()
    if layout_name is None:
        goto_slide(app, slide_index)
    slide = target_of(pres, slide_index, layout_name, design_index)
    shape = _get_shape(slide, shape_name_or_index)

    if not shape.HasTextFrame:
        raise ValueError(f"Shape '{shape.Name}' does not have a text frame")

    tr = shape.TextFrame.TextRange
    _apply_font_props(tr.Font, font_name, font_name_fareast, font_size, bold, italic, underline, color, font_color_theme)

    if highlight_color is not None:
        _apply_highlight(shape, highlight_color)

    warning = None
    if char_spacing is not None:
        warning = _apply_char_spacing(shape, char_spacing)

    result = {
        "status": "success",
        "shape_name": shape.Name,
        "formatted_text": tr.Text,
        "start": tr.Start,
        "length": tr.Length,
    }
    if warning:
        result["warnings"] = [warning]
    return result


def _resolve_span(full_text, shape_name, start, length, search_text, occurrence):
    """Turn a span description into 1-based (start, length).

    Kept apart because a batch resolves every span against the text as it
    stands before anything is written, so one entry cannot shift another.
    """
    if search_text is None:
        return start, length

    pos = -1
    search_from = 0
    for i in range(occurrence):
        pos = full_text.find(search_text, search_from)
        if pos == -1:
            _not_found(search_text, shape_name, i, occurrence)
        search_from = pos + len(search_text)
    # COM Characters() is 1-based
    return pos + 1, len(search_text)


class TextNotFound(ValueError):
    """search_text is not in the shape, or not that many times."""


def _not_found(search_text, shape_name, found, occurrence):
    if found == 0:
        raise TextNotFound(
            f"search_text '{search_text}' not found in shape '{shape_name}'"
        )
    raise TextNotFound(
        f"search_text '{search_text}' has only {found} occurrence(s) "
        f"in shape '{shape_name}', but occurrence={occurrence} was requested"
    )


def _text_span(text_range, shape_name, start, length, search_text, occurrence):
    """A span as PowerPoint counts it, for TextRange.Characters: 1-based
    (start, length) in UTF-16 code units, where an emoji is two.

    Text found is found by PowerPoint itself (TextRange.Find, matching case,
    and never WholeWords, which misses a phrase with a space in it), so its
    Start and Length are PowerPoint's own and nothing is counted here. On the
    Mac ``text_range`` is the VBA bridge's, and this is the same code. A span
    given as start and length is the caller's, in PowerPoint's units.

    A match counts only when its text is ``search_text`` exactly: Find may
    match what only looks alike (full-width ＡＢＣ for ABC, in an East Asian
    PowerPoint), and that is passed over, as the text search before it did.
    """
    if search_text is None:
        return start, length
    wanted = _for_powerpoint(search_text)
    after = 0
    found = 0
    while True:
        match = text_range.Find(wanted, after, msoTrue, msoFalse)
        if match is None or match.Start <= after:
            _not_found(search_text, shape_name, found, occurrence)
        if match.Text == wanted:
            found += 1
            if found == occurrence:
                return match.Start, match.Length
            after = match.Start + match.Length - 1
        else:
            # Only alike: the exact text may still start inside it.
            after = match.Start


def _unit_span(full_text, shape_name, start, length, search_text, occurrence):
    """``_text_span`` counted from the text, for the Mac with no VBA bridge:
    Apple Events have no Find, and their characters are UTF-16 code units as
    well, while Python counts an emoji as one."""
    start, length = _resolve_span(full_text, shape_name, start, length, search_text, occurrence)
    if search_text is None or full_text.isascii():
        return start, length
    return _utf16_length(full_text[:start - 1]) + 1, _utf16_length(search_text)


def _check_format_spec(spec):
    """Run the conversions that can refuse a value, and throw the result away.

    A colour is only rejected when it is written, so in a batch a bad value
    in the fourth entry used to leave the first three applied. Every entry is
    checked here before the first one is written.
    """
    if spec.get("color") is not None:
        check_color(spec["color"])
    if spec.get("font_color_theme") is not None:
        get_theme_color_index(spec["font_color_theme"])


def _format_span(shape, tr, start, length, spec) -> dict:
    """Apply one span's formatting and report what it landed on."""
    target = tr.Characters(Start=start, Length=length)
    _apply_font_props(
        target.Font, spec.get("font_name"), spec.get("font_name_fareast"),
        spec.get("font_size"), spec.get("bold"), spec.get("italic"),
        spec.get("underline"), spec.get("color"), spec.get("font_color_theme"),
    )
    if spec.get("highlight_color") is not None:
        _apply_highlight(shape, spec["highlight_color"], start, length)
    entry = {
        "formatted_text": target.Text,
        "start": target.Start,
        "length": target.Length,
    }
    warnings = []
    if spec.get("char_spacing") is not None:
        warning = _apply_char_spacing(shape, spec["char_spacing"], start, length)
        if warning:
            warnings.append(warning)
    if spec.get("font_size") is not None:
        warning = _align_baselines(tr)
        if warning:
            warnings.append(warning)
    if warnings:
        entry["warnings"] = warnings
    return entry


def _baseline_warning(got) -> Optional[str]:
    return None if got == ppBaselineAlignBaseline else (
        "The text's paragraphs did not take baseline alignment (read back "
        f"{got!r}), so an enlarged span may sit higher than the text around it. "
        "Set Format > Paragraph > Text alignment to Baseline in PowerPoint.")


def _align_baselines(tr) -> Optional[str]:
    """Stand characters of every size on one baseline.

    A span set larger than its line (a number in a lead sentence) is centred
    on the line by Japanese text's default alignment, so its foot sits above
    the text around it. Baseline alignment stands it on the same line.
    Returns a warning when PowerPoint does not keep it.
    """
    pf = tr.ParagraphFormat
    pf.BaseLineAlignment = ppBaselineAlignBaseline
    return _baseline_warning(pf.BaseLineAlignment)


def _text_frame_of(slide_index, shape_name_or_index):
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, shape_name_or_index)
    if not shape.HasTextFrame:
        raise ValueError(f"Shape '{shape.Name}' does not have a text frame")
    return shape, shape.TextFrame.TextRange


def _format_text_ranges_impl(slide_index, shape_name_or_index, base, ranges) -> dict:
    """Format several spans of one shape, with an optional ground under them.

    Every span is resolved against the text before anything is written, so a
    search that fails leaves the shape alone rather than half styled. The
    writes then go inside one freeze, because a box restyled a span at a time
    is visibly restyled a span at a time to anyone watching the window.
    """
    shape, tr = _text_frame_of(slide_index, shape_name_or_index)

    spans = [
        _text_span(tr, shape.Name, spec.get("start"),
                   spec.get("length"), spec.get("search_text"),
                   spec.get("occurrence", 1))
        for spec in ranges
    ]
    for spec in ([base] if base else []) + list(ranges):
        _check_format_spec(spec)

    with FrozenRedraw():
        if base:
            _format_span(shape, tr, 1, tr.Length, base)
        applied = [
            _format_span(shape, tr, start, length, spec)
            for (start, length), spec in zip(spans, ranges)
        ]

    return {
        "status": "success",
        "shape_name": shape.Name,
        "count": len(applied),
        "ranges": applied,
    }


def _format_text_range_impl(slide_index, shape_name_or_index, start, length,
                              search_text, occurrence,
                              font_name, font_name_fareast, font_size, bold, italic, underline,
                              color, font_color_theme, highlight_color,
                              char_spacing=None) -> dict:
    shape, tr = _text_frame_of(slide_index, shape_name_or_index)

    start, length = _text_span(
        tr, shape.Name, start, length, search_text, occurrence)
    applied = _format_span(shape, tr, start, length, {
        "font_name": font_name, "font_name_fareast": font_name_fareast,
        "font_size": font_size, "bold": bold, "italic": italic,
        "underline": underline, "color": color,
        "font_color_theme": font_color_theme,
        "highlight_color": highlight_color,
        "char_spacing": char_spacing,
    })
    return {"status": "success", "shape_name": shape.Name, **applied}


def _line_spacing_warning(asked, exact, rule_lines, got):
    """A sentence when the line spacing read back is not the one asked for."""
    if bool(rule_lines) == exact or got is None or abs(got - asked) > 0.05:
        kind = "an exact height of" if exact else "a multiple of"
        return (f"Line spacing of {kind} {asked} was asked for and the paragraph "
                f"reads back {got} {'lines' if rule_lines else 'pt'}. Set it again "
                "with ppt_set_paragraph_format.")
    return None


def _set_paragraph_format_impl(slide_index, shape_name_or_index, paragraph_index,
                                 alignment, line_spacing, space_before, space_after,
                                 indent_level, first_line_indent, direction=None,
                                 line_spacing_pt=None) -> dict:
    # Checked before anything is written, so a bad value changes nothing.
    if alignment is not None and alignment not in ALIGNMENT_MAP:
        raise ValueError(
            f"Invalid alignment '{alignment}'. "
            f"Valid values: {list(ALIGNMENT_MAP.keys())}"
        )
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, shape_name_or_index)

    if not shape.HasTextFrame:
        raise ValueError(f"Shape '{shape.Name}' does not have a text frame")

    tr = shape.TextFrame.TextRange

    if paragraph_index is not None:
        target = tr.Paragraphs(paragraph_index)
    else:
        target = tr

    pf = target.ParagraphFormat

    if direction is not None:
        # PowerPoint mirrors a paragraph's alignment when its direction
        # changes, so right-set Hebrew set right to left jumps to the left.
        # What was drawn on the right stays there.
        if paragraph_index is not None:
            paragraphs = [target]
        else:
            paragraphs = [tr.Paragraphs(i) for i in range(1, tr.Paragraphs().Count + 1)]
        kept = [p.ParagraphFormat.Alignment for p in paragraphs]
        pf.TextDirection = DIRECTION_MAP[direction]
        if alignment is None:
            for paragraph, value in zip(paragraphs, kept):
                paragraph.ParagraphFormat.Alignment = value

    if alignment is not None:
        pf.Alignment = ALIGNMENT_MAP[alignment]

    warnings = []
    for asked, exact in ((line_spacing, False), (line_spacing_pt, True)):
        if asked is None:
            continue
        pf.LineRuleWithin = msoFalse if exact else msoTrue
        pf.SpaceWithin = asked
        warning = _line_spacing_warning(asked, exact, pf.LineRuleWithin == msoTrue,
                                        pf.SpaceWithin)
        if warning:
            warnings.append(warning)

    if space_before is not None:
        pf.LineRuleBefore = msoFalse
        pf.SpaceBefore = space_before

    if space_after is not None:
        pf.LineRuleAfter = msoFalse
        pf.SpaceAfter = space_after

    if indent_level is not None:
        target.IndentLevel = indent_level

    if first_line_indent is not None:
        pf.FirstLineIndent = first_line_indent

    result = {
        "status": "success",
        "shape_name": shape.Name,
        "paragraph_index": paragraph_index or "all",
    }
    if warnings:
        result["warnings"] = warnings
    return result


BULLET_FONT = "Arial"
BULLET_SIZE = 1.2


def bullet_look(bullet_type, bullet_char, font_name, size, use_text_font):
    """The font and size to give the bullet, and whether its gap follows the text.

    A plain unnumbered bullet takes the theme's font when none is named, and
    in Hiragino Sans or Helvetica Neue that dot is about 1.5 pt across at
    20 pt text: there, but too small to see (2026-12-05). Arial at 1.2 reads
    as a bullet. A caller who names a character, a font or the text's font
    keeps what they asked for.
    """
    plain = (bullet_type == "unnumbered" and bullet_char is None
             and font_name is None and not use_text_font)
    if not plain:
        return font_name, size, False
    return BULLET_FONT, BULLET_SIZE if size is None else size, True


def gap_warning(asked, got) -> Optional[str]:
    if got is None or abs(got - asked) > 0.5:
        return (f"text_gap {asked:g} did not take: the ruler reads {got}. "
                "The bullet may sit at another distance from the text.")
    return None


def _set_text_gap(shape, level, gap) -> Optional[str]:
    ruler_level = shape.TextFrame.Ruler.Levels(level)
    ruler_level.LeftMargin = ruler_level.FirstMargin + gap
    return gap_warning(gap, ruler_level.LeftMargin - ruler_level.FirstMargin)


def _gap_levels(target, indent_level):
    """The ruler levels a bullet's text gap goes on: the paragraphs' own.

    The ruler keeps one first and left margin per indent level, so a gap set
    on level 1 leaves a level-2 paragraph's bullet where it was.
    """
    if indent_level is not None:
        return [indent_level]
    count = target.Paragraphs().Count
    levels = {int(target.Paragraphs(i).IndentLevel or 1) for i in range(1, count + 1)}
    return sorted(levels) or [1]


def _set_bullet_impl(slide_index, shape_name_or_index, paragraph_index,
                       bullet_type, bullet_char, bullet_start_value,
                       indent_level, color, size, font_name,
                       numbered_style, use_text_color, use_text_font,
                       text_gap=None) -> dict:
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, shape_name_or_index)

    if not shape.HasTextFrame:
        raise ValueError(f"Shape '{shape.Name}' does not have a text frame")

    tr = shape.TextFrame.TextRange

    if paragraph_index is not None:
        target = tr.Paragraphs(paragraph_index)
    else:
        target = tr

    font_name, size, gap_follows_text = bullet_look(
        bullet_type, bullet_char, font_name, size, use_text_font)
    if text_gap is None and gap_follows_text:
        text_gap = round(float(target.Paragraphs(1).Font.Size or 0)) or None

    # bullet_type has already been coerced to "numbered" at the Pydantic
    # layer when numbered_style is set, so we can trust it here.
    bullet_type_val = BULLET_TYPE_MAP[bullet_type]

    pf = target.ParagraphFormat
    bullet = pf.Bullet

    if bullet_type_val == ppBulletNone:
        bullet.Visible = msoFalse
    else:
        bullet.Visible = msoTrue
        bullet.Type = bullet_type_val

    if bullet_char is not None:
        bullet.Character = ord(bullet_char[0])

    if bullet_start_value is not None:
        bullet.StartValue = bullet_start_value

    if indent_level is not None:
        target.IndentLevel = indent_level

    if numbered_style is not None:
        bullet.Style = NUMBERED_STYLE_MAP[numbered_style]

    if size is not None:
        bullet.RelativeSize = size

    # Apply UseText* toggles first; an explicit color/font_name below
    # supersedes them (setting Font.Color flips UseTextColor to False
    # automatically per the COM spec).
    if use_text_color is not None:
        bullet.UseTextColor = msoTrue if use_text_color else msoFalse
    if use_text_font is not None:
        bullet.UseTextFont = msoTrue if use_text_font else msoFalse

    if color is not None:
        bullet.Font.Color.RGB = hex_to_int(color)

    if font_name is not None:
        bullet.Font.Name = font_name

    # When an explicit color or font_name is provided, COM flips the
    # corresponding UseText* flag back to False. Reflect that effective state
    # in the response so callers see what COM actually applied, not what
    # they asked for.
    effective_use_text_color = False if color is not None else use_text_color
    effective_use_text_font = False if font_name is not None else use_text_font

    warnings = []
    if text_gap is not None and bullet_type_val != ppBulletNone:
        for level in _gap_levels(target, indent_level):
            warning = _set_text_gap(shape, level, text_gap)
            if warning:
                warnings.append(warning)

    result = {
        "status": "success",
        "shape_name": shape.Name,
        "paragraph_index": paragraph_index or "all",
        "bullet_type": bullet_type,
        "numbered_style": numbered_style,
        "indent_level": indent_level,
        "color_hex": color,
        "size": size,
        "font_name": font_name,
        "use_text_color": effective_use_text_color,
        "use_text_font": effective_use_text_font,
        "text_gap": text_gap,
    }
    if warnings:
        result["warnings"] = warnings
    return result


def _searchable_shapes(slide, include_groups):
    """Every shape on the slide that a text search should look at.

    Yields (shape, path). The path is the name for a shape at the top level
    and "Group/Child" for one inside a group, which is what a caller feeds
    back to reach it again.

    Groups used to be skipped without saying so: a group has no text frame of
    its own, so the loop walked past it and the text inside was simply never
    searched. Nothing reported that, and filtering by a child's name returned
    no matches rather than an error.
    """
    for si in range(1, slide.Shapes.Count + 1):
        shape = slide.Shapes(si)
        yield shape, shape.Name
        if include_groups:
            yield from walk_group_children(shape, shape.Name + PATH_SEPARATOR)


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
    pres = ppt._get_pres_impl()
    find_only = replace_text is None or dry_run

    match_case_flag = msoTrue if match_case else msoFalse
    # PowerPoint's WholeWords finds nothing at all when the text has a space
    # in it ("acme corp": no match, no error). A phrase is found without it,
    # and each place is kept only if it starts and ends on a word boundary.
    phrase = whole_words and any(c.isspace() for c in find_text)
    whole_words_flag = msoTrue if whole_words and not phrase else msoFalse

    if slide_indices is not None:
        max_index = pres.Slides.Count
        for i in slide_indices:
            if i > max_index:
                raise ValueError(
                    f"slide_indices entry {i} out of range (1-{max_index})"
                )
        slides_to_search = [pres.Slides(i) for i in slide_indices]
    else:
        slides_to_search = [pres.Slides(i) for i in range(1, pres.Slides.Count + 1)]

    hits = []
    for slide in slides_to_search:
        for shape, path in _searchable_shapes(slide, include_groups):
            # A child answers to its own name and to its path, so a caller
            # that read either out of ppt_get_group_items can filter with it.
            if shape_name is not None and shape_name not in (shape.Name, path):
                continue
            if not shape.HasTextFrame:
                continue
            tr = shape.TextFrame.TextRange

            if find_only:
                after = 0
                content = tr.Text if phrase else None
                while True:
                    match = tr.Find(find_text, after, match_case_flag, whole_words_flag)
                    if match is None:
                        break
                    if phrase and not _whole_phrase_at(content, match.Start, match.Length):
                        after = match.Start
                        continue
                    hit = {
                        "slide_index": slide.SlideIndex,
                        "shape_name": shape.Name,
                        "shape_path": path,
                        "start": match.Start,
                        "length": match.Length,
                    }
                    if context_chars > 0:
                        hit["context"] = _build_context(tr.Text, match.Start, match.Length, context_chars)
                    hits.append(hit)
                    after = match.Start + match.Length - 1
            else:
                # Track cursor with `after` so the search advances past each
                # replacement. With `after=0` fixed we would loop forever when
                # `replace_text` contains `find_text` (e.g. "foo" -> "foobar").
                # `max(match.Length, 1)` guarantees forward progress even for
                # deletions where the replacement length is 0.
                after = 0
                while True:
                    if phrase:
                        match = _replace_whole_phrase(
                            tr, find_text, replace_text, after, match_case_flag
                        )
                    else:
                        match = tr.Replace(
                            find_text, replace_text, after, match_case_flag, whole_words_flag
                        )
                    if match is None:
                        break
                    hit = {
                        "slide_index": slide.SlideIndex,
                        "shape_name": shape.Name,
                        "shape_path": path,
                        "start": match.Start,
                        "length": match.Length,
                    }
                    if context_chars > 0:
                        hit["context"] = _build_context(tr.Text, match.Start, match.Length, context_chars)
                    hits.append(hit)
                    after = match.Start + max(match.Length, 1) - 1

    return {
        "status": "success",
        "mode": "find" if find_only else "replace",
        "find_text": find_text,
        "replace_text": replace_text,
        "match_count": len(hits),
        "matches": hits,
    }


def _is_word_character(c) -> bool:
    return c.isalnum() or c == "_"


def _utf16_length(text) -> int:
    """How many UTF-16 code units ``text`` takes: how PowerPoint counts it."""
    return len(text.encode("utf-16-le")) // 2


def _index_of_unit(content, unit) -> int:
    """The index in ``content`` of UTF-16 code unit ``unit`` (0-based).

    PowerPoint's Start and Length count UTF-16 code units, and pywin32 hands
    the text over with each surrogate pair joined into one character, so
    every emoji before a match puts PowerPoint's place one past Python's.
    """
    if content.isascii():
        return unit
    counted = 0
    for index, character in enumerate(content):
        if counted >= unit:
            return index
        counted += 2 if ord(character) > 0xFFFF else 1
    return len(content)


def _whole_phrase_at(content, start, length) -> bool:
    """Whether the text found at ``start`` (1-based, as PowerPoint counts) is
    not part of a longer word: a letter, digit or underscore at either end of
    it has none beside it. The same boundary as the Mac's ``\\b`` where the
    phrase starts and ends with one."""
    s0 = _index_of_unit(content, start - 1)
    e0 = _index_of_unit(content, start - 1 + length)
    found = content[s0:e0]
    if not found:
        return False
    if _is_word_character(found[0]) and s0 > 0 and _is_word_character(content[s0 - 1]):
        return False
    if _is_word_character(found[-1]) and e0 < len(content) and _is_word_character(content[e0]):
        return False
    return True


class _Replaced:
    """Where a replacement went, as TextRange.Replace answers it."""

    def __init__(self, start, length):
        self.Start, self.Length = start, length


def _replace_whole_phrase(tr, find_text, replace_text, after, match_case_flag):
    """Replace the next whole-word place of a phrase after ``after``, or
    answer None when there is none. The text found is replaced through its
    own range, which keeps its formatting, as Replace does."""
    while True:
        match = tr.Find(find_text, after, match_case_flag, msoFalse)
        if match is None:
            return None
        start, length = match.Start, match.Length
        if _whole_phrase_at(tr.Text, start, length):
            # A paragraph break goes in as PowerPoint's \r, and so is read back.
            stored = _for_powerpoint(replace_text)
            match.Text = stored
            # Read back: what PowerPoint holds there now, not what was asked.
            units = _utf16_length(stored)
            written = tr.Characters(start, units).Text if units else ""
            if written != stored:
                raise RuntimeError(
                    f"PowerPoint did not take the replacement at character {start}: it holds "
                    f"{written!r} there, not {replace_text!r}.")
            return _Replaced(start, units)
        after = start


def _build_context(full_text, start, length, n):
    """Build a context string around a match.

    PowerPoint TextRange uses 1-based Start; convert to Python 0-based slicing.
    """
    s0 = max(0, start - 1 - n)
    e0 = min(len(full_text), start - 1 + length + n)
    match_start = start - 1
    match_end = start - 1 + length
    return (
        full_text[s0:match_start]
        + "[" + full_text[match_start:match_end] + "]"
        + full_text[match_end:e0]
    )


def _set_textframe_impl(slide_index, shape_name_or_index,
                        auto_size, word_wrap,
                        margin_left, margin_right, margin_top, margin_bottom,
                        orientation, vertical_anchor) -> dict:
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, shape_name_or_index)

    if not shape.HasTextFrame:
        raise ValueError(f"Shape '{shape.Name}' does not have a text frame")

    # Every name is checked before the first write, so a wrong one changes nothing.
    orient_val = auto_size_val = anchor_val = None
    if orientation is not None:
        orient_val = ORIENTATION_MAP.get(orientation)
        if orient_val is None:
            raise ValueError(
                f"Invalid orientation '{orientation}'. "
                f"Valid values: {list(ORIENTATION_MAP.keys())}"
            )
    if auto_size is not None:
        auto_size_val = AUTO_SIZE_MAP.get(auto_size)
        if auto_size_val is None:
            raise ValueError(
                f"Invalid auto_size '{auto_size}'. "
                f"Valid values: {list(AUTO_SIZE_MAP.keys())}"
            )
    if vertical_anchor is not None:
        anchor_val = VERTICAL_ANCHOR_MAP.get(vertical_anchor.lower())
        if anchor_val is None:
            raise ValueError(
                f"Invalid vertical_anchor '{vertical_anchor}'. "
                f"Must be one of: {sorted(VERTICAL_ANCHOR_MAP)}"
            )

    tf = shape.TextFrame

    if margin_left is not None:
        tf.MarginLeft = margin_left
    if margin_right is not None:
        tf.MarginRight = margin_right
    if margin_top is not None:
        tf.MarginTop = margin_top
    if margin_bottom is not None:
        tf.MarginBottom = margin_bottom
    if word_wrap is not None:
        tf.WordWrap = msoTrue if word_wrap else msoFalse
    if orient_val is not None:
        tf.Orientation = orient_val

    # Use TextFrame2 for auto_size (supports shrink_to_fit)
    if auto_size_val is not None:
        shape.TextFrame2.AutoSize = auto_size_val

    if anchor_val is not None:
        tf.VerticalAnchor = anchor_val

    return {
        "status": "success",
        "shape_name": shape.Name,
    }


# ---------------------------------------------------------------------------
# MCP tool functions
# ---------------------------------------------------------------------------
def set_text(params: SetTextInput) -> str:
    """Set the text of a shape, of a span of it, or write it as runs.

    With no span, this replaces the whole frame and with it every run's
    formatting. A span, given as start and length or as search_text, replaces
    only that much and PowerPoint keeps the formatting of what it replaced,
    so changing a word costs one call. length=0 inserts, taking the
    formatting of the text in front of it.

    runs writes the frame as a list of pieces, each with its own formatting,
    which is the rebuild in one call rather than one per run with offsets to
    recompute after every edit.
    """
    try:
        result = ppt.execute(
            _set_text_impl, params.slide_index, params.shape_name_or_index,
            params.text, params.start, params.length,
            params.search_text, params.occurrence,
            [run.model_dump() for run in params.runs]
            if params.runs is not None else None,
        )
        sizes = [run.font_size for run in params.runs] if params.runs else []
        warnings = [w for w in (font_size_warning(size) for size in sizes) if w]
        if warnings:
            result["warnings"] = sorted(
                set(result.get("warnings", [])) | set(warnings))
        report_layout(result, params.slide_index, touched_names(result))
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def get_text(params: GetTextInput) -> str:
    """Get text content and formatting info from a shape.

    With measure=True the result also carries a measurement block: line_count,
    every line with its own width and height, the width and height of the
    whole block, the usable width and height (the shape less its margins),
    whether it overflows, and the frame's autofit setting. The numbers are
    what PowerPoint draws now, so a frame that is shrinking text answers the
    shrunk size and then does not overflow; ppt_check_typography is what
    measures the size the text wanted.
    """
    try:
        result = ppt.execute(
            _get_text_impl, params.slide_index, params.shape_name_or_index,
            params.measure,
        )
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def format_text(params: FormatTextInput) -> str:
    """Format all text in a shape."""
    try:
        result = ppt.execute(
            _format_text_impl,
            params.slide_index, params.shape_name_or_index,
            params.font_name, params.font_name_fareast,
            params.font_size, params.bold, params.italic,
            params.underline, params.color, params.font_color_theme,
            params.highlight_color, params.char_spacing,
            params.layout_name, params.design_index,
        )
        warn = font_size_warning(params.font_size)
        if warn:
            result["warning"] = warn
        if params.layout_name is None:
            report_layout(result, params.slide_index, touched_names(result))
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def format_text_range(params: FormatTextRangeInput) -> str:
    """Format a character range within a shape's text, or several at once.

    With ranges, every span is formatted in one call, over an optional base
    applied to the whole frame first. That is the shape of a text box whose
    design puts a word at 50pt in magenta inside a sentence at 28pt, which
    otherwise costs one call for the frame and one per span, repeated in full
    after every wording change.
    """
    try:
        if params.ranges is not None:
            result = ppt.execute(
                _format_text_ranges_impl,
                params.slide_index, params.shape_name_or_index,
                params.base.model_dump() if params.base else None,
                [spec.model_dump() for spec in params.ranges],
            )
            sizes = [params.base.font_size] if params.base else []
            sizes += [spec.font_size for spec in params.ranges]
            warnings = [w for w in (font_size_warning(size) for size in sizes) if w]
            if warnings:
                # Merged, not assigned: macOS answers here with its own
                # warnings for formatting that did not land, and losing those
                # would hide that part of the call did nothing.
                result["warnings"] = sorted(
                    set(result.get("warnings", [])) | set(warnings))
            report_layout(result, params.slide_index, touched_names(result))
            return json.dumps(result)

        result = ppt.execute(
            _format_text_range_impl,
            params.slide_index, params.shape_name_or_index,
            params.start, params.length,
            params.search_text, params.occurrence,
            params.font_name, params.font_name_fareast,
            params.font_size, params.bold, params.italic,
            params.underline, params.color, params.font_color_theme,
            params.highlight_color, params.char_spacing,
        )
        warn = font_size_warning(params.font_size)
        if warn:
            result["warning"] = warn
        report_layout(result, params.slide_index, touched_names(result))
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def set_paragraph_format(params: SetParagraphFormatInput) -> str:
    """Set paragraph formatting for a shape."""
    try:
        result = ppt.execute(
            _set_paragraph_format_impl,
            params.slide_index, params.shape_name_or_index, params.paragraph_index,
            params.alignment, params.line_spacing, params.space_before,
            params.space_after, params.indent_level, params.first_line_indent,
            params.direction, params.line_spacing_pt,
        )
        report_layout(result, params.slide_index,
                      touched_names(result) or [params.shape_name_or_index])
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def set_bullet(params: SetBulletInput) -> str:
    """Set bullet/numbering and appearance for paragraphs in a shape."""
    try:
        result = ppt.execute(
            _set_bullet_impl,
            params.slide_index, params.shape_name_or_index, params.paragraph_index,
            params.bullet_type, params.bullet_char, params.bullet_start_value,
            params.indent_level, params.color, params.size, params.font_name,
            params.numbered_style, params.use_text_color, params.use_text_font,
            params.text_gap,
        )
        report_layout(result, params.slide_index,
                      touched_names(result) or [params.shape_name_or_index])
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def find_replace_text(params: FindReplaceTextInput) -> str:
    """Find (and optionally replace) text across slides.

    Modes:
    - Omit `replace_text`, or set `dry_run=True`, to run in find-only mode.
    - Provide `replace_text` to perform replacement.

    Filters:
    - `slide_indices`: limit to specific slides.
    - `shape_name`: limit to a single named shape per slide.
    - `match_case` / `whole_words`: surfaces COM Find/Replace flags.
    - `context_chars`: include surrounding text in the result for each hit.
    """
    try:
        result = ppt.execute(
            _find_replace_text_impl,
            params.find_text,
            params.replace_text,
            params.dry_run,
            params.match_case,
            params.whole_words,
            params.slide_indices,
            params.shape_name,
            params.context_chars,
            params.include_groups,
        )
        if isinstance(result, dict) and result.get("mode") == "replace":
            changed = {}
            for hit in result.get("matches") or []:
                changed.setdefault(hit.get("slide_index"), set()).add(hit.get("shape_name"))
            report_layouts(result, {index: sorted(n for n in names if n)
                                    for index, names in changed.items() if index})
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def set_textframe(params: SetTextframeInput) -> str:
    """Configure text frame properties (auto-fit, word wrap, margins, orientation)."""
    try:
        result = ppt.execute(
            _set_textframe_impl,
            params.slide_index, params.shape_name_or_index,
            params.auto_size, params.word_wrap,
            params.margin_left, params.margin_right, params.margin_top, params.margin_bottom,
            params.orientation, params.vertical_anchor,
        )
        report_layout(result, params.slide_index, touched_names(result))
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def get_all_text(params: GetAllTextInput) -> str:
    """Extract all text from the presentation as pseudo-Markdown.

    Batches COM calls to avoid the 30-second timeout on large presentations.
    Optionally writes the result to a file if output_path is specified.
    """
    try:
        text = _all_text_from_a_copy(params.slide_indices)
        if text is not None:
            slide_count = text.count("\n\n== Slide ") + 1
        else:
            if params.slide_indices is not None:
                indices = params.slide_indices
            else:
                # Get total slide count first
                total = ppt.execute(_slide_count_impl)
                indices = list(range(1, total + 1))

            # Process in batches to stay under the 30s COM timeout
            all_parts = []
            for i in range(0, len(indices), _GET_ALL_TEXT_BATCH_SIZE):
                batch = indices[i:i + _GET_ALL_TEXT_BATCH_SIZE]
                part = ppt.execute(_get_all_text_impl, batch)
                all_parts.append(part)

            text = "\n\n".join(all_parts)
            slide_count = len(indices)

        if params.output_path:
            abs_path = os.path.abspath(params.output_path)
            with open(abs_path, "w", encoding="utf-8") as f:
                f.write(text)
            return json.dumps({
                "status": "success",
                "output_path": abs_path,
                "slide_count": slide_count,
            })

        return text
    except Exception as e:
        return json.dumps({"error": str(e)})


# ---------------------------------------------------------------------------
# Typography check (widow line detection)
# ---------------------------------------------------------------------------

def _is_latin(text: str) -> bool:
    """Return True if text is primarily Latin characters.

    A line with any Japanese or Chinese in it is not: 「Node.jsを導入」 and
    「Slackで聞く」 are mostly Latin letters, yet counted as one or two words
    they were reported as too short after a line break.
    """
    if any(ord(c) >= 0x3000 for c in text):
        return False
    latin = sum(1 for c in text if c.isascii() and c.isalpha())
    return latin > len(text) * 0.5


def _char_type(c):
    """Classify a character for word-boundary detection."""
    if c in "\u3001\u3002\uff0c\uff0e\uff01\uff1f\uff09\u300d\u300f\u3011\u3009\u300b\u30fb":
        return "punct_close"
    if c in "\uff08\u300c\u300e\u3010\u3008\u300a":
        return "punct_open"
    cp = ord(c)
    if cp < 0x80:
        return "latin" if c.isalpha() else ("digit" if c.isdigit() else "ascii")
    if 0x30A0 <= cp <= 0x30FF or 0x31F0 <= cp <= 0x31FF:
        return "katakana"
    if 0x3040 <= cp <= 0x309F:
        return "hiragana"
    if unicodedata.category(c).startswith("Lo"):
        return "kanji"
    return "other"


def _find_best_vbreak(prev_line_text, widow_text):
    """Find the best position in prev_line_text to insert \\v.

    Returns (break_pos, before, after) or None.
    The break is chosen at a character-type transition in the second half
    of prev_line_text, preferring punctuation > type changes.
    """
    candidates = []
    for i in range(1, len(prev_line_text)):
        pt = _char_type(prev_line_text[i - 1])
        ct = _char_type(prev_line_text[i])
        score = 0
        if pt == "punct_close":
            score = 5
        elif ct == "punct_open":
            score = 5
        elif pt != ct:
            if pt == "hiragana" and ct == "katakana":
                score = 4
            elif pt == "hiragana" and ct == "kanji":
                score = 3
            elif pt == "katakana" and ct in ("hiragana", "kanji"):
                score = 3
            elif pt == "kanji" and ct == "hiragana":
                score = 2
            elif pt == "latin" and ct in ("hiragana", "katakana", "kanji"):
                score = 3
            elif pt in ("hiragana", "katakana", "kanji") and ct == "latin":
                score = 3
            else:
                score = 1
        if score > 0:
            candidates.append((i, score))

    if not candidates:
        return None

    min_pos = len(prev_line_text) // 2
    valid = [(p, s) for p, s in candidates if p >= min_pos]
    if not valid:
        valid = [(p, s) for p, s in candidates if p >= len(prev_line_text) // 3]
    if not valid:
        return None

    valid.sort(key=lambda x: (x[1], x[0]), reverse=True)
    pos = valid[0][0]
    return pos, prev_line_text[:pos], prev_line_text[pos:] + widow_text


# A particle belongs to the word in front of it, so a wrapped line that starts
# with one splits a phrase: 「スタッフ／に1人ずつ」 (round 5, 2026-12-05).
# Longest first, so 「から」 is matched before 「か」 could be.
_PARTICLES = ("から", "まで", "より", "を", "に", "が", "は", "の", "へ", "で", "と", "も", "や")
# Words that start with a particle's kana and are not one.
_NOT_PARTICLES = ("でき", "では", "でも", "とき", "とても", "ともに", "もの", "もし", "もっと",
                  "もう", "はじめ", "はず", "には", "のみ", "やす", "よう")
_WORD_TYPES = ("kanji", "katakana", "digit", "latin")


def split_phrases(lines):
    """Wrapped lines that start with a particle torn from the word before it.

    ``lines`` are the text of each line as drawn, a typed break ending a line
    with \r (paragraph) or \n (soft return). A soft return put in the wrong
    place tears a phrase as wrapping does (「スタッフが締切／までに」, round 5),
    so both are looked at; a new paragraph is a new thought and is not.
    """
    found = []
    for li in range(2, len(lines) + 1):
        prev = lines[li - 2]
        if prev.endswith("\r"):
            continue
        prev, cur = prev.rstrip(), lines[li - 1].rstrip("\r\n")
        if not prev or not cur:
            continue
        last = _char_type(prev[-1]) if prev[-1] != "\u30fc" else "katakana"
        if last not in _WORD_TYPES:
            continue
        particle = next((p for p in _PARTICLES if cur.startswith(p)), None)
        if particle is None or cur.startswith(_NOT_PARTICLES):
            continue
        start = len(prev)
        while start > 0 and (_char_type(prev[start - 1]) == last
                             or (last == "katakana" and prev[start - 1] == "\u30fc")):
            start -= 1
        word = prev[start:]
        found.append({
            "line_index": li,
            "line_text": cur,
            "prev_line_text": prev,
            "type": "split_phrase",
            "particle": particle,
            "word": word,
            "fix": (f"The line starts with 「{particle}」, torn from 「{word}」 at the end of the "
                    f"line before: put a soft return (\\u000b) in front of 「{word}」, or "
                    "reword or widen the box so the phrase stays on one line."),
        })
    return found


def _get_widows(shape, max_chars, max_words):
    """Return list of widow issues for a single shape."""
    tr = shape.TextFrame.TextRange
    lines_count = tr.Lines().Count
    if lines_count < 2:
        return []

    widows = []
    for li in range(2, lines_count + 1):
        prev_line = tr.Lines(li - 1)
        prev_text = prev_line.Text
        # Explicit break (\r = paragraph, \n = soft return) — not a widow.
        if prev_text.endswith("\r") or prev_text.endswith("\n"):
            continue

        cur_line = tr.Lines(li)
        cur_text = cur_line.Text.rstrip("\r\n")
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


def _get_short_vbreaks(shape, max_chars, max_words):
    """Return list of lines after an explicit \\v that are too short.

    These are the opposite of widows — explicit breaks that leave the
    following line unnecessarily sparse. Removing the \\v would let text
    flow naturally.
    """
    tr = shape.TextFrame.TextRange
    lines_count = tr.Lines().Count
    if lines_count < 2:
        return []

    short_breaks = []
    for li in range(2, lines_count + 1):
        prev_line = tr.Lines(li - 1)
        prev_text = prev_line.Text
        # Only flag lines after an explicit \v (shows as \n in COM).
        # Skip \r (paragraph break) — those are intentional structural breaks.
        if not prev_text.endswith("\n"):
            continue

        cur_line = tr.Lines(li)
        cur_text = cur_line.Text.rstrip("\r\n")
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
    s_right = shape.Left + shape.Width
    s_top = shape.Top
    s_bottom = shape.Top + shape.Height
    min_gap = float("inf")

    for j in range(1, slide.Shapes.Count + 1):
        other = slide.Shapes(j)
        if other.Name == shape.Name:
            continue
        # Must vertically overlap
        if other.Top + other.Height <= s_top or other.Top >= s_bottom:
            continue
        # Must be to the right
        if other.Left > s_right - 1:
            gap = other.Left - s_right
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
    return shape.Left, shape.Top


def _shape_width_height(shape):
    return shape.Width, shape.Height


def _check_typography_impl(slide_indices, max_chars, max_words,
                           fix, max_expand_pt):
    """Scan shapes for widow lines and for text that does not fit its box."""
    app = ppt._get_app_impl()
    pres = ppt._get_pres_impl()
    slide_w = pres.PageSetup.SlideWidth
    slide_h = pres.PageSetup.SlideHeight
    issues = []
    fixed = []

    for si in slide_indices:
        if si < 1 or si > pres.Slides.Count:
            continue
        goto_slide(app, si)
        slide = pres.Slides(si)

        for j in range(1, slide.Shapes.Count + 1):
            shape = slide.Shapes(j)

            # Before the text frame check, because a picture hanging off the
            # slide is as wrong as a paragraph doing it. A box set to grow with
            # its text is the usual way in: nothing overflows, because the box
            # keeps growing, and it walks off the bottom of the slide instead.
            edges = _off_slide_edges(shape, slide_w, slide_h)
            if edges:
                issues.append({
                    "slide_index": si,
                    "shape_name": shape.Name,
                    "shape_width": round(shape.Width, 2),
                    "type": "off_slide",
                    "edges": edges,
                    "fixable": False,
                })

            if not shape.HasTextFrame:
                continue
            tr = shape.TextFrame.TextRange
            if not tr.Text.strip():
                continue

            # Detect auto-shrink — only when text is actually being
            # compressed (natural height exceeds available space).
            # The same measurement answers two questions. Text that does not
            # fit is either being shrunk to make it fit, which is worth saying
            # because the reader gets smaller than the deck was designed for,
            # or it is spilling out of the box, which is worse and used to go
            # unreported. Only shrink-to-fit has to be turned off first, so
            # that the natural height is what gets measured.
            try:
                tf2 = shape.TextFrame2
                shrinking = tf2.AutoSize == ppAutoSizeTextToFitShape
                if shrinking:
                    tf2.AutoSize = ppAutoSizeNone
                try:
                    natural_h = tf2.TextRange.BoundHeight
                    margin_h = tf2.MarginTop + tf2.MarginBottom
                    avail_h = shape.Height - margin_h
                finally:
                    if shrinking:
                        tf2.AutoSize = ppAutoSizeTextToFitShape
                if natural_h > avail_h:
                    issues.append({
                        "slide_index": si,
                        "shape_name": shape.Name,
                        "shape_width": round(shape.Width, 2),
                        "type": "auto_shrink" if shrinking else "overflow",
                        "natural_height": round(natural_h, 2),
                        "available_height": round(avail_h, 2),
                        "fixable": False,
                    })
            except Exception:
                logger.debug("Cannot measure text height for shape '%s'",
                             shape.Name, exc_info=True)

            widows = _get_widows(shape, max_chars, max_words)

            # Detect short lines after explicit \v breaks
            # (when fix=True, we re-check after fix and report then)
            if not fix:
                vbreak_shorts = _get_short_vbreaks(shape, max_chars, max_words)
                for vb in vbreak_shorts:
                    issues.append({
                        "slide_index": si,
                        "shape_name": shape.Name,
                        "shape_width": round(shape.Width, 2),
                        **vb,
                    })
                lines = [tr.Lines(i).Text for i in range(1, tr.Lines().Count + 1)]
                for sp in split_phrases(lines):
                    issues.append({
                        "slide_index": si,
                        "shape_name": shape.Name,
                        "shape_width": round(shape.Width, 2),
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

                original_width = shape.Width
                resolved = False
                for step in range(1, int(room) + 1):
                    shape.Width = original_width + step
                    remaining = _get_widows(shape, max_chars, max_words)
                    if not remaining:
                        fixed.append({
                            "slide_index": si,
                            "shape_name": shape.Name,
                            "old_width": round(original_width, 2),
                            "new_width": round(shape.Width, 2),
                            "expanded_by": step,
                        })
                        resolved = True
                        break

                if not resolved:
                    # Revert width — try soft-return insertion instead
                    shape.Width = original_width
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
                                "shape_name": shape.Name,
                                "shape_width": round(original_width, 2),
                                "fix_status": "no_break_point",
                                **w,
                            })
                            continue
                        # Find the fragment in the full text and get
                        # the COM character position for insertion.
                        # NOTE: find() returns the first occurrence of old_frag.
                        # If identical text appears multiple times in the shape,
                        # the wrong position may be used. This is rare in practice.
                        brk_pos, before, after = brk
                        old_frag = w["prev_line_text"] + w["line_text"]
                        full_text = tr.Text
                        idx = full_text.find(old_frag)
                        if idx == -1:
                            issues.append({
                                "slide_index": si,
                                "shape_name": shape.Name,
                                "shape_width": round(original_width, 2),
                                "fix_status": "text_not_found",
                                **w,
                            })
                            continue
                        # COM position (1-based) for the break point
                        com_pos = idx + brk_pos + 1
                        tr.Characters(com_pos, 0).InsertBefore("\v")
                        vbreak_applied = True
                        fixed.append({
                            "slide_index": si,
                            "shape_name": shape.Name,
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
                                "shape_name": shape.Name,
                                "shape_width": round(shape.Width, 2),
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
                        "shape_name": shape.Name,
                        "shape_width": round(shape.Width, 2),
                        **vb,
                    })
            else:
                for w in widows:
                    issues.append({
                        "slide_index": si,
                        "shape_name": shape.Name,
                        "shape_width": round(shape.Width, 2),
                        **w,
                    })

    result = {"issues": issues, "total": len(issues)}
    if fix:
        result["fixed"] = fixed
        result["fixed_count"] = len(fixed)
        result["remaining"] = len(issues)
    return result


def check_typography(params: CheckTypographyInput) -> str:
    """Check slides for typographic widow lines."""
    try:
        if params.slide_index is not None:
            indices = [params.slide_index]
        else:
            total = ppt.execute(_slide_count_impl)
            indices = list(range(1, total + 1))

        result = ppt.execute(
            _check_typography_impl, indices,
            params.max_chars, params.max_words,
            params.fix, params.max_expand_pt,
        )
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": str(e)})


# ---------------------------------------------------------------------------
# Tool registration
# ---------------------------------------------------------------------------
def register_tools(mcp):
    """Register all text tools with the MCP server."""

    @mcp.tool(
        name="ppt_set_text",
        annotations={
            "title": "Set Shape Text",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_set_text(params: SetTextInput) -> str:
        """Set the text of a shape, of a span of it, or write it as runs.

        \n = paragraph break (Enter), starts a new paragraph with its own
        bullet/numbering and indent level.
        \v = line break (Shift+Enter), a soft return inside one paragraph,
        keeping its bullet and indent.

        **Text alone replaces the whole frame, and flattens it to one run.**
        Everything below exists so that a wording change need not cost the
        formatting.

        - **search_text**: replace the span that matches. PowerPoint keeps the
          formatting of the replaced text, so this is one call and no offsets.
        - **start + length**: replace that span. length=0 inserts at start,
          and the inserted text takes the formatting of the text in front of
          it, which is what appending to a run means.
        - **runs**: write the frame as a list of pieces, each with its own
          font, size and colour, in one call.

        To change the same wording everywhere rather than in one shape, use
        ppt_find_replace_text, which also keeps the runs it does not touch.
        """
        return await run_offloaded(set_text, params)

    @mcp.tool(
        name="ppt_get_text",
        annotations={
            "title": "Get Shape Text",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_get_text(params: GetTextInput) -> str:
        """Get text content from a shape, including paragraph and run details.

        Returns the full text, paragraph info (alignment, indent level),
        and per-run formatting (font, size, bold, italic, color).

        Pass measure=True to also get the text measured as drawn: line_count,
        per-line width and height, the block's width and height, the usable
        width and height, and overflows. That answers "does this headline
        wrap" without exporting a preview image and reading the picture.
        """
        return await run_offloaded(get_text, params)

    @mcp.tool(
        name="ppt_format_text",
        annotations={
            "title": "Format All Text in Shape",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_format_text(params: FormatTextInput) -> str:
        """Apply formatting to ALL text in a shape.

        Sets font properties (name, size, bold, italic, underline, color)
        for the entire text content of the shape.
        """
        return await run_offloaded(format_text, params)

    @mcp.tool(
        name="ppt_format_text_range",
        annotations={
            "title": "Format Partial Text (Characters)",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_format_text_range(params: FormatTextRangeInput) -> str:
        """Format a character range within a shape's text, or several at once.

        Target a range in two ways (mutually exclusive):
        1. **search_text**: the matching span is formatted. Prefer this. Use
           occurrence for the Nth match (default: 1st).
        2. **start + length**: Characters(start, length), start is 1-based
           and counts  as one character, so every edit shifts every offset
           after it.

        For a box with several differently formatted spans, pass **ranges**,
        a list of entries each carrying its own span and formatting, plus an
        optional **base** applied to the whole frame first. Set the ground in
        base, punch the exceptions in ranges. Entries apply in order, so a
        later one wins where they overlap. One call instead of one for the
        frame and one per span, and the box is never seen half styled.
        """
        return await run_offloaded(format_text_range, params)

    @mcp.tool(
        name="ppt_set_paragraph_format",
        annotations={
            "title": "Set Paragraph Format",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_set_paragraph_format(params: SetParagraphFormatInput) -> str:
        """Set paragraph-level formatting for a shape.

        Applies alignment, line spacing, space before/after, indent level,
        first-line indent and reading direction. Omit paragraph_index to
        format all paragraphs.
        """
        return await run_offloaded(set_paragraph_format, params)

    @mcp.tool(
        name="ppt_set_bullet",
        annotations={
            "title": "Set Bullet/Numbering",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_set_bullet(params: SetBulletInput) -> str:
        """Set bullet/numbering and appearance for paragraphs in a shape.

        Core:
        - bullet_type: 'none', 'unnumbered', or 'numbered'.
        - bullet_char: custom symbol (e.g. '●').
        - bullet_start_value: starting number for numbered lists.
        - indent_level (1-9): nesting depth.

        Appearance:
        - color: hex like '#FF0000'. Setting this flips UseTextColor to False
          automatically (COM behavior).
        - size: RelativeSize 0.25–4.0 (text-size ratio).
        - font_name: glyph font (e.g. 'Wingdings').
        - numbered_style: PpNumberedBulletStyle alias such as 'arabic_period',
          'roman_uc_period', 'kanji_korean_period'. Implies bullet_type='numbered'.
        - use_text_color / use_text_font: inherit the paragraph's color/font.

        Nested bullet example — first use ppt_set_text to create paragraphs
        separated by \\n, then call ppt_set_bullet per paragraph:
          ppt_set_bullet(..., paragraph_index=1, bullet_type='unnumbered', indent_level=1)
          ppt_set_bullet(..., paragraph_index=2, bullet_type='unnumbered', indent_level=2)
        """
        return await run_offloaded(set_bullet, params)

    @mcp.tool(
        name="ppt_find_replace_text",
        annotations={
            "title": "Find or Replace Text",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_find_replace_text(params: FindReplaceTextInput) -> str:
        """Find (and optionally replace) text in shapes that have a text frame.

        Modes:
        - Find-only: omit `replace_text`, or pass `dry_run=True`.
        - Replace: pass `replace_text` (and leave `dry_run=False`).

        Targeting:
        - `slide_indices` (list of 1-based indices) — omit to search every slide.
        - `shape_name` — limit to a shape with this exact Name on each targeted slide.

        Match options surfaced from COM Find/Replace:
        - `match_case` — case-sensitive match.
        - `whole_words` — whole-word match.

        Output:
        - `match_count` and `matches` (each with `slide_index`, `shape_name`,
          `shape_path`, `start`, `length`, and `context` when
          `context_chars > 0`). `shape_path` is the name for a shape at the
          top level and `Group/Child` for one inside a group.
        - In replace mode, `length` and the bracketed segment in `context`
          reflect the replacement text (i.e. what is now in the slide), not
          the original `find_text`.

        Targets only shapes where `HasTextFrame` is true. Table cells,
        speaker notes and SmartArt are not searched. Shapes inside a group are
        not either, until `include_groups` is set; text that is plainly on the
        slide and reported as not found is usually in one.

        Note: `readOnlyHint` is `False` because the tool can write. In
        find-only / dry-run mode the tool performs no writes, but the hint is
        not adjusted dynamically — clients that gate on the hint may prompt
        unnecessarily for find-only calls.
        """
        return await run_offloaded(find_replace_text, params)

    @mcp.tool(
        name="ppt_set_textframe",
        annotations={
            "title": "Set TextFrame Properties",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_set_textframe(params: SetTextframeInput) -> str:
        """Configure text frame auto-fit, word wrap, margins, orientation, and vertical anchor.

        Controls how text fits within a shape:
        - auto_size='shrink_to_fit': shrink text font to fit the shape
        - auto_size='shape_to_fit': resize the shape to fit all text
        - auto_size='none': no auto-fitting (text may overflow)
        - word_wrap: enable/disable text wrapping at shape boundary
        - vertical_anchor: 'top', 'middle', or 'bottom' — controls vertical text alignment
        Also sets inner margins (points) and text orientation.
        """
        return await run_offloaded(set_textframe, params)

    @mcp.tool(
        name="ppt_get_all_text",
        annotations={
            "title": "Get All Text as Markdown",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_get_all_text(params: GetAllTextInput) -> str:
        """Extract all text from the presentation as pseudo-Markdown.

        Returns a structured overview of every slide's content:
        - `# Heading` for slide titles, meaning the layout's title
          placeholder. A deck built on a blank layout out of plain text
          boxes has none, so its headings come back as `##` and `###`
          instead and nothing is a `#`.
        - `## Subheading` for all-bold full-width shapes
        - `### Subheading` for all-bold shapes in multi-column layouts
        - `**bold**` and `*italic*` inline formatting
        - `- bullet` items with indentation
        - Markdown tables for table shapes

        Column shapes are grouped by X-position so heading + body from
        the same column appear together.

        Set output_path to write the result to a UTF-8 file instead of
        returning the text directly.

        Omit slide_indices to get all slides.
        """
        return await run_offloaded(get_all_text, params)

    @mcp.tool(
        name="ppt_check_typography",
        annotations={
            "title": "Check Typography",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_check_typography(params: CheckTypographyInput) -> str:
        """Detect and optionally fix typography issues on slides.

        Detects five issue types:
        - **widow**: a line with only 1-3 characters caused by word
          wrapping (e.g. "サー / バー" — "バー" alone on the last line).
        - **short_after_vbreak**: a line that is too short after an
          explicit soft return. Often a side-effect of widow fixes.
        - **auto_shrink**: text silently compressed by PowerPoint's
          shrink_to_fit setting (reported with fixable=false).
        - **overflow**: text taller than the box it is in, spilling out
          of the shape (reported with fixable=false). Both this and
          auto_shrink carry natural_height and available_height.
        - **off_slide**: a shape hanging over a slide edge, so part of it
          will not be seen (reported with fixable=false, and `edges`
          naming which sides). A box set to grow with its text is the
          usual way in; it never overflows, it walks off the slide.

        With fix=false (default), detection is read-only. Set fix=true
        to auto-fix widows: first tries widening shapes (left edge
        fixed, stops at neighbors with 2pt margin), then inserts soft
        returns at word boundaries. Unfixable shapes are reported with
        fix_status='no_break_point' or 'text_not_found'.
        """
        return await run_offloaded(check_typography, params)


# ---------------------------------------------------------------------------
# macOS
# ---------------------------------------------------------------------------
# The implementations above walk COM. Their Apple Event counterparts have the
# same names and signatures, so on macOS they simply take their place; nothing
# else in this module changes.
from backend import IS_MACOS, use_mac_impls  # noqa: E402

if IS_MACOS:  # pragma: no cover - platform specific
    from ppt_mac import text as _mac_text

    use_mac_impls(globals(), _mac_text)
