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
