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
