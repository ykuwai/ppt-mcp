"""Character spacing on ppt_format_text and ppt_format_text_range.

A large Japanese heading reads better spread a little, and no tool could set
the space between characters. COM has it on TextFrame2's Font.Spacing, the
Mac's dictionary on ``spacing`` of ``font``; both are read back.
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


def test_char_spacing_is_checked_before_anything_is_written():
    from pydantic import ValidationError

    from ppt_com.text import FormatTextInput, FormatTextRangeInput

    assert FormatTextInput(slide_index=1, shape_name_or_index="T", char_spacing=3).char_spacing == 3
    with pytest.raises(ValidationError):
        FormatTextInput(slide_index=1, shape_name_or_index="T", char_spacing=500)
    ranged = FormatTextRangeInput(slide_index=1, shape_name_or_index="T",
                                  base={"char_spacing": 1},
                                  ranges=[{"search_text": "後", "char_spacing": 4}])
    assert ranged.base.char_spacing == 1 and ranged.ranges[0].char_spacing == 4
    with pytest.raises(ValidationError, match="char_spacing"):
        FormatTextRangeInput(slide_index=1, shape_name_or_index="T", char_spacing=2,
                             ranges=[{"search_text": "後"}])


def test_runs_of_ppt_set_text_do_not_take_it():
    from pydantic import ValidationError

    from ppt_com.text import RunSpec

    with pytest.raises(ValidationError):
        RunSpec(text="導入後", char_spacing=2)


def test_a_group_member_with_char_spacing_stays_off_the_vba_route():
    from backend.vba.routes import group_member

    assert group_member({"shape_name_or_index": "Group/Box", "char_spacing": 2}) is False


class _Value:
    def __init__(self, value, takes=True):
        self.value, self.takes = value, takes

    def __call__(self):
        return self.value

    def set(self, value):
        if self.takes:
            self.value = value


class _Range:
    def __init__(self, takes=True):
        self.font = SimpleNamespace(spacing=_Value(0.0, takes))
        self.spans = {}

    @property
    def characters(self):
        outer = self

        class _Chars:
            def __getitem__(self, key):
                return outer.spans.setdefault((key.start, key.stop), _Range())
        return _Chars()


@macos_only
def test_the_mac_sets_spacing_on_the_span_it_was_given():
    from ppt_mac.text import _apply_char_spacing

    text = _Range()
    assert _apply_char_spacing(text, 6, 5, 3) is None
    assert text.spans[(5, 7)].font.spacing() == 6
    assert text.font.spacing() == 0.0


@macos_only
def test_spacing_the_mac_does_not_keep_is_reported():
    from ppt_mac.text import _apply_char_spacing

    assert "char_spacing 3" in _apply_char_spacing(_Range(takes=False), 3)


class _Font2:
    def __init__(self, takes):
        self._spacing, self._takes = 0.0, takes

    @property
    def Spacing(self):  # noqa: N802 - COM's name
        return self._spacing

    @Spacing.setter
    def Spacing(self, value):  # noqa: N802 - COM's name
        if self._takes:
            self._spacing = value


@windows_only
def test_com_sets_spacing_through_textframe2():
    from ppt_com.text import _apply_char_spacing

    from unittest.mock import patch

    span = SimpleNamespace(Font=_Font2(True))
    whole = SimpleNamespace(Font=_Font2(True))
    shape = SimpleNamespace(TextFrame2=SimpleNamespace(TextRange=whole))

    # Late-bound Characters(start, length) fails on Windows; the span is
    # taken through the InvokeTypes helper, which is what this stands in for.
    with patch("ppt_com.text._get_textrange2_characters",
               lambda tr2, start, length: span if (start, length) == (5, 3) else None):
        assert _apply_char_spacing(shape, 6, 5, 3) is None
    assert span.Font.Spacing == 6 and whole.Font.Spacing == 0.0


@windows_only
def test_com_spacing_that_does_not_take_is_reported():
    from ppt_com.text import _apply_char_spacing

    whole = SimpleNamespace(Font=_Font2(False))
    shape = SimpleNamespace(TextFrame2=SimpleNamespace(TextRange=whole))
    assert "char_spacing 3" in _apply_char_spacing(shape, 3)


# ---------------------------------------------------------------------------
# An enlarged span stands on the text's baseline. Japanese text's default
# alignment centred a 32 pt digit in a 20 pt lead, so its foot sat above the
# words around it (16.114, 2026-12-05).
# ---------------------------------------------------------------------------
class _Alignment:
    def __init__(self, takes=True):
        self.value, self.takes = None, takes

    def __call__(self):
        return self.value

    def set(self, value):
        if self.takes:
            self.value = value


@macos_only
def test_the_mac_stands_an_enlarged_span_on_the_baseline():
    from appscript import k

    from ppt_mac.text import _align_baselines

    tr = SimpleNamespace(paragraph_format=SimpleNamespace(baseline_alignment=_Alignment()))
    assert _align_baselines(tr) is None
    assert tr.paragraph_format.baseline_alignment() == k.text_baseline_align_baseline


@macos_only
def test_a_baseline_the_mac_does_not_keep_is_reported():
    from ppt_mac.text import _align_baselines

    tr = SimpleNamespace(paragraph_format=SimpleNamespace(baseline_alignment=_Alignment(False)))
    assert "baseline" in _align_baselines(tr)


class _ParagraphFormat2:
    def __init__(self, takes):
        self._value, self._takes = 5, takes

    @property
    def BaseLineAlignment(self):  # noqa: N802 - COM's name
        return self._value

    @BaseLineAlignment.setter
    def BaseLineAlignment(self, value):  # noqa: N802 - COM's name
        if self._takes:
            self._value = value


@windows_only
def test_com_stands_an_enlarged_span_on_the_baseline():
    from ppt_com.text import _align_baselines, ppBaselineAlignBaseline

    tr = SimpleNamespace(ParagraphFormat=_ParagraphFormat2(True))
    assert _align_baselines(tr) is None
    assert tr.ParagraphFormat.BaseLineAlignment == ppBaselineAlignBaseline


@windows_only
def test_com_reports_a_baseline_that_does_not_take():
    from ppt_com.text import _align_baselines

    assert "baseline" in _align_baselines(SimpleNamespace(ParagraphFormat=_ParagraphFormat2(False)))
