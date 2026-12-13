"""Reading each character's font on macOS.

PowerPoint for Mac 16.114 answers ``content of every character`` with the
range's whole text as one string, and ``font color of every character`` with
one value: black when the colours differ, and the first character's size when
the sizes differ. Taken as the answer, a lead with one pale word in it was
checked as all black and passed, and ppt_get_text reported one black run.
Each character read by index answers its own font. These fakes answer the way
the real application did on 2026-12-05.
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

macos_only = pytest.mark.skipif(
    sys.platform != "darwin", reason="the Apple Event backend needs appscript"
)

DARK = [64, 64, 64]
PALE = [159, 208, 245]


class _Value:
    def __init__(self, value):
        self.value = value

    def __call__(self):
        return self.value

    def get(self):
        return self.value


class _BulkFont:
    """``font of every character``: one value for the range, not one each."""

    def __init__(self, first):
        from appscript import k

        self.bold = _Value(first[k.bold])
        self.italic = _Value(first[k.italic])
        self.underline = _Value(first[k.underline])
        self.font_name = _Value(first[k.font_name])
        self.east_asian_name = _Value(first[k.east_asian_name])
        self.font_size = _Value(first[k.font_size])
        self.font_color = _Value([0, 0, 0])
        self.font_color_theme_index = _Value(k.theme_color_unset)


class _CharFont:
    def __init__(self, record):
        self.record = record

    def properties(self):
        return dict(self.record)


class _Char:
    def __init__(self, text, record):
        self.content = _Value(text)
        self.font = _CharFont(record)


class _Characters:
    def __init__(self, text, records):
        self.text, self.records = text, records
        self.content = _Value(text)
        self.font = _BulkFont(records[0])

    def __getitem__(self, index):
        return _Char(self.text[index - 1], self.records[index - 1])


class _Range:
    def __init__(self, parts):
        from appscript import k

        self.text = "".join(text for text, _colour, _size in parts)
        records = []
        for text, colour, size in parts:
            for _char in text:
                records.append({
                    k.bold: True, k.italic: False, k.underline: False,
                    k.font_name: "Hiragino Sans", k.east_asian_name: "Hiragino Sans",
                    k.font_size: size, k.font_color: colour,
                    k.font_color_theme_index: k.no_theme_color,
                })
        self.characters = _Characters(self.text, records)
        self.content = _Value(self.text)

    def count(self, each):
        return len(self.text)


LEAD = [("物流コストは5年で", DARK, 20.0), ("1.6倍", PALE, 20.0), ("に増えました。", DARK, 20.0)]


@macos_only
def test_a_pale_word_in_a_dark_lead_is_its_own_style():
    from ppt_mac.layout_check import _run_styles

    styles = _run_styles(_Range(LEAD))

    assert sorted(s["color_hex"] for s in styles) == ["#404040", "#9FD0F5"]
    assert "#000000" not in [s["color_hex"] for s in styles]


@macos_only
def test_enlarged_digits_are_their_own_size():
    from ppt_mac.layout_check import _run_styles

    styles = _run_styles(_Range([("売上は", DARK, 16.0), ("120", DARK, 40.0), ("億円", DARK, 16.0)]))

    assert sorted(s["size"] for s in styles) == [16.0, 40.0]


@macos_only
def test_ppt_get_text_runs_follow_the_colours():
    from ppt_mac.text import _character_runs

    runs = _character_runs(_Range(LEAD))

    assert [(r["text"], r["color_hex"]) for r in runs] == [
        ("物流コストは5年で", "#404040"), ("1.6倍", "#9FD0F5"), ("に増えました。", "#404040"),
    ]
    assert [r["start"] for r in runs] == [1, 10, 14]


class _UnitRange(_Range):
    """PowerPoint for Mac's characters are UTF-16 code units: an emoji is
    two, and each of them answers the whole emoji as its content (16.115.3,
    2026-12-12)."""

    def __init__(self, parts):
        from appscript import k

        super().__init__(parts)
        units, records = [], []
        for text, colour, size in parts:
            for char in text:
                for _unit in range(2 if ord(char) > 0xFFFF else 1):
                    units.append(char)
                    records.append({
                        k.bold: True, k.italic: False, k.underline: False,
                        k.font_name: "Hiragino Sans", k.east_asian_name: "Hiragino Sans",
                        k.font_size: size, k.font_color: colour,
                        k.font_color_theme_index: k.no_theme_color,
                    })
        self.characters = _Characters(units, records)

    def count(self, each):
        return len(self.characters.text)


@macos_only
def test_an_emoji_is_read_once_and_counted_as_two():
    """#424: the run held the emoji twice ("Hi 😀😀 there,"), one per unit."""
    from ppt_mac.text import _character_runs

    runs = _character_runs(_UnitRange([
        ("Hi \U0001F600 there,", DARK, 20.0), (" pale", PALE, 20.0), (" dark", DARK, 20.0),
    ]))

    assert [(r["text"], r["start"], r["length"]) for r in runs] == [
        ("Hi \U0001F600 there,", 1, 12), (" pale", 13, 5), (" dark", 18, 5),
    ]


@macos_only
def test_a_range_too_long_to_read_is_not_guessed(monkeypatch):
    import ppt_mac.text as text

    monkeypatch.setattr(text, "CHARACTER_READ_LIMIT", 5)
    assert text.character_fonts(_Range(LEAD)) is None


def test_the_contrast_fix_names_the_theme_colour():
    from ppt_com.layout_check import _colour_argument

    theme = {"dark1": "#404040", "light1": "#FFFFFF", "dark2": "#666666", "light2": "#F2F2F2"}
    assert _colour_argument("#404040", theme) == "dark1"
    assert _colour_argument("#000000", theme) == "#000000"
    assert _colour_argument("#404040", None) == "#404040"


# ---------------------------------------------------------------------------
# Exact line spacing: a number enlarged in a lead pushed the line down,
# because a multiple grows with the tallest character. An exact height does
# not (16.114, 2026-12-05).
# ---------------------------------------------------------------------------
class _ParagraphFormat:
    def __init__(self, takes=True):
        self.line_rule_within = _Value(True)
        self.space_within = _Value(1.0)
        self.takes = takes
        self.line_rule_within.set = self._set_rule
        self.space_within.set = self._set_space

    def _set_rule(self, value):
        if self.takes:
            self.line_rule_within.value = value

    def _set_space(self, value):
        if self.takes:
            self.space_within.value = value


def _paragraph_call(monkeypatch, takes=True, **kwargs):
    import ppt_mac.text as text
    from types import SimpleNamespace

    pf = _ParagraphFormat(takes)
    target = SimpleNamespace(paragraph_format=pf)
    shape = SimpleNamespace(text_frame=SimpleNamespace(text_range=target),
                            name=lambda: "Lead", has_text_frame=lambda: True)
    monkeypatch.setattr(text.ppt, "_get_app_impl", lambda: None)
    monkeypatch.setattr(text.ppt, "_get_pres_impl",
                        lambda: SimpleNamespace(slides={1: object()}))
    monkeypatch.setattr(text, "goto_slide", lambda app, index: None)
    monkeypatch.setattr(text, "_get_shape", lambda slide, name: shape)
    monkeypatch.setattr(text, "_require_text_frame", lambda shape: None)
    monkeypatch.setattr(text, "_target_range", lambda tr, index: target)
    result = text._set_paragraph_format_impl(
        1, "Lead", None, None, None, None, None, None, None, None, **kwargs)
    return pf, result


@macos_only
def test_line_spacing_in_points_is_an_exact_height(monkeypatch):
    pf, result = _paragraph_call(monkeypatch, line_spacing_pt=30)

    assert pf.line_rule_within() is False
    assert pf.space_within() == 30
    assert "warnings" not in result


@macos_only
def test_line_spacing_that_does_not_take_is_reported(monkeypatch):
    _, result = _paragraph_call(monkeypatch, takes=False, line_spacing_pt=30)

    assert any("exact height of 30" in w for w in result["warnings"])


def test_line_spacing_is_a_multiple_or_points_not_both():
    from pydantic import ValidationError

    from ppt_com.text import SetParagraphFormatInput

    base = dict(slide_index=1, shape_name_or_index="Lead")
    assert SetParagraphFormatInput(**base, line_spacing_pt=30).line_spacing_pt == 30
    with pytest.raises(ValidationError):
        SetParagraphFormatInput(**base, line_spacing=1.2, line_spacing_pt=30)
    with pytest.raises(ValidationError):
        SetParagraphFormatInput(**base, line_spacing_pt=0)
