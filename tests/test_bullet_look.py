"""A plain bullet that can be seen, and the gap from it to the text.

PowerPoint draws an unnumbered bullet with no font of its own in the theme's
font, and in Hiragino Sans or Helvetica Neue that dot is about 1.5 pt across
at 20 pt text: there, but too small to see (16.114, 2026-12-05). The tool now
draws it in Arial at 1.2 and hangs the text the text's size after it, unless
the caller names a character, a font or the text's font.
"""

import sys
from pathlib import Path
from types import SimpleNamespace

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

macos_only = pytest.mark.skipif(
    sys.platform != "darwin", reason="the Apple Event backend needs appscript"
)
windows_only = pytest.mark.skipif(
    sys.platform != "win32",
    reason="on macOS the Apple Event impl takes the place of the COM one",
)


def test_a_plain_bullet_is_drawn_in_arial_at_1_2():
    from ppt_com.text import bullet_look

    assert bullet_look("unnumbered", None, None, None, None) == ("Arial", 1.2, True)
    assert bullet_look("unnumbered", None, None, 1.0, None) == ("Arial", 1.0, True)


def test_a_bullet_the_caller_styled_is_left_alone():
    from ppt_com.text import bullet_look

    assert bullet_look("unnumbered", "■", None, None, None) == (None, None, False)
    assert bullet_look("unnumbered", None, "Wingdings", None, None) == ("Wingdings", None, False)
    assert bullet_look("unnumbered", None, None, None, True) == (None, None, False)
    assert bullet_look("numbered", None, None, None, None) == (None, None, False)


def test_text_gap_is_checked_before_anything_is_written():
    from pydantic import ValidationError

    from ppt_com.text import SetBulletInput

    base = dict(slide_index=1, shape_name_or_index="Side", bullet_type="unnumbered")
    assert SetBulletInput(**base, text_gap=16).text_gap == 16
    with pytest.raises(ValidationError):
        SetBulletInput(**base, text_gap=-4)


def test_a_gap_that_did_not_take_is_reported():
    from ppt_com.text import gap_warning

    assert gap_warning(16, 16.2) is None
    assert "text_gap 16" in gap_warning(16, 27)
    assert "text_gap 16" in gap_warning(16, None)


# ---------------------------------------------------------------------------
# The Mac: the gap is the ruler's left margin past its first margin.
# ---------------------------------------------------------------------------
class _Value:
    def __init__(self, value, takes=True):
        self.value, self.takes = value, takes

    def __call__(self):
        return self.value

    def set(self, value):
        if self.takes:
            self.value = value


def _mac_shape(takes=True):
    level = SimpleNamespace(first_margin=_Value(0.0), left_margin=_Value(27.0, takes))
    ruler = SimpleNamespace(ruler_levels={1: level, 2: level})
    return SimpleNamespace(text_frame=SimpleNamespace(ruler=ruler)), level


@macos_only
def test_the_mac_hangs_the_text_on_the_ruler():
    from ppt_mac.text import _set_text_gap

    shape, level = _mac_shape()
    assert _set_text_gap(shape, 1, 16) is None
    assert level.left_margin() == 16


@macos_only
def test_the_mac_reports_a_ruler_that_does_not_move():
    from ppt_mac.text import _set_text_gap

    shape, _ = _mac_shape(takes=False)
    assert "text_gap 16" in _set_text_gap(shape, 1, 16)


@macos_only
def test_the_mac_reads_one_paragraphs_bullet_look():
    from ppt_mac.text import _measured_bullet_look

    bullet = SimpleNamespace(bullet_font=SimpleNamespace(font_name=lambda: "Arial"),
                             relative_size=lambda: 1.2)
    paragraph = SimpleNamespace(paragraph_format=SimpleNamespace(bullet_format=bullet))
    target = SimpleNamespace(paragraphs={1: paragraph})
    assert _measured_bullet_look(target) == {"font_name": "Arial", "size": 1.2}


# ---------------------------------------------------------------------------
# Windows: the same through TextFrame.Ruler.Levels(level).
# ---------------------------------------------------------------------------
class _RulerLevel:
    def __init__(self, takes=True):
        self.FirstMargin, self._left, self._takes = 0.0, 27.0, takes

    @property
    def LeftMargin(self):  # noqa: N802 - COM's name
        return self._left

    @LeftMargin.setter
    def LeftMargin(self, value):  # noqa: N802 - COM's name
        if self._takes:
            self._left = value


def _com_shape(takes=True):
    level = _RulerLevel(takes)
    ruler = SimpleNamespace(Levels=lambda i: level)
    return SimpleNamespace(TextFrame=SimpleNamespace(Ruler=ruler)), level


@windows_only
def test_com_hangs_the_text_on_the_ruler():
    from ppt_com.text import _set_text_gap

    shape, level = _com_shape()
    assert _set_text_gap(shape, 1, 16) is None
    assert level.LeftMargin == 16


@windows_only
def test_com_reports_a_ruler_that_does_not_move():
    from ppt_com.text import _set_text_gap

    shape, _ = _com_shape(takes=False)
    assert "text_gap 16" in _set_text_gap(shape, 1, 16)


# ---------------------------------------------------------------------------
# The gap goes on the ruler levels the paragraphs are at, not on level 1.
# ---------------------------------------------------------------------------
@macos_only
@pytest.mark.parametrize("paragraph_index, indent_level, levels", [
    (None, None, [2, 3]), (1, None, [2]), (None, 1, [1]),
])
def test_the_mac_puts_the_gap_on_the_paragraphs_own_levels(paragraph_index, indent_level, levels):
    from unittest.mock import patch

    from ppt_mac import text

    paragraphs = [SimpleNamespace(indent_level=lambda: 2), SimpleNamespace(indent_level=lambda: 3),
                  SimpleNamespace(indent_level=lambda: 2)]
    target = paragraphs[0] if paragraph_index else SimpleNamespace()
    with patch.object(text, "_parts", return_value=paragraphs):
        assert text._gap_levels(target, paragraph_index, indent_level) == levels


def test_com_puts_the_gap_on_the_paragraphs_own_levels():
    from ppt_com.text import _gap_levels

    paragraphs = [SimpleNamespace(IndentLevel=2), SimpleNamespace(IndentLevel=3),
                  SimpleNamespace(IndentLevel=2)]

    def paragraph(i=None):
        return SimpleNamespace(Count=len(paragraphs)) if i is None else paragraphs[i - 1]

    target = SimpleNamespace(Paragraphs=paragraph)
    assert _gap_levels(target, None) == [2, 3]
    assert _gap_levels(target, 1) == [1]


@macos_only
def test_the_mac_bullet_call_hangs_each_level_it_touches():
    from unittest.mock import MagicMock, patch

    from ppt_mac import text

    touched = []

    class Levels:
        def __getitem__(self, level):
            touched.append(level)
            return SimpleNamespace(first_margin=_Value(0.0), left_margin=_Value(27.0))

    shape = MagicMock()
    shape.text_frame.ruler.ruler_levels = Levels()
    paragraphs = [SimpleNamespace(indent_level=lambda: 1), SimpleNamespace(indent_level=lambda: 2)]
    with patch.object(text.ppt, "_get_app_impl"), patch.object(text.ppt, "_get_pres_impl"), \
            patch.object(text, "goto_slide"), patch.object(text, "_get_shape", return_value=shape), \
            patch.object(text, "_require_text_frame"), patch.object(text, "_parts", return_value=paragraphs):
        text._set_bullet_impl(1, "Body", None, "unnumbered", None, None, None, None, None,
                              None, None, None, None, text_gap=16)
    assert touched == [1, 2]
