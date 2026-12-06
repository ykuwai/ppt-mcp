"""A Latin and an East Asian font given together, on macOS.

PowerPoint for Mac writes the East Asian name over the Latin characters of a
range as well. On 2026-12-06, "make up # 起動する" given font_name Menlo and
font_name_fareast Hiragino Sans came back as "make up # " in Hiragino Sans
and "起動する" in Hiragino Sans, Menlo nowhere. Writing the Latin name again
after the East Asian one gave Menlo for the Latin and kept Hiragino Sans for
the Japanese. A Latin font that has East Asian glyphs (Meiryo) takes the East
Asian slot too when it is written.
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

pytestmark = pytest.mark.skipif(
    sys.platform != "darwin", reason="the Apple Event backend needs appscript"
)

# Fonts that carry East Asian glyphs, so a Latin write of one of them takes
# the East Asian slot as well.
_EAST_ASIAN_CAPABLE = {"Hiragino Sans", "Meiryo"}


class _Slot:
    def __init__(self, font, name):
        self._font = font
        self._name = name

    def __call__(self):
        return getattr(self._font, self._name)

    def set(self, value):
        self._font.write(self._name, value)


class _MacFont:
    """The font of a range holding Latin and Japanese text, as the Mac keeps it."""

    def __init__(self):
        self.latin = "Calibri"
        self.east = "Hiragino Sans"
        self.font_name = _Slot(self, "latin")
        self.east_asian_name = _Slot(self, "east")
        self.font_size = _Slot(self, "size")
        self.bold = _Slot(self, "bold")
        self.italic = _Slot(self, "italic")
        self.underline = _Slot(self, "underline")

    def write(self, name, value):
        if name == "east":
            if value not in _EAST_ASIAN_CAPABLE:
                return  # kept, without a word
            self.east = value
            self.latin = value  # lands on the Latin characters as well
        elif name == "latin":
            self.latin = value
            if value in _EAST_ASIAN_CAPABLE:
                self.east = value
        else:
            setattr(self, name, value)


def _apply(font, latin, east):
    from ppt_mac.text import _apply_font_props

    return _apply_font_props(font, latin, east, None, None, None, None, None, None)


def test_the_latin_font_survives_the_east_asian_one():
    font = _MacFont()
    warnings = _apply(font, "Menlo", "Hiragino Sans")
    assert (font.latin, font.east) == ("Menlo", "Hiragino Sans")
    assert warnings == []


def test_a_latin_font_that_takes_the_east_asian_slot_is_reported():
    font = _MacFont()
    warnings = _apply(font, "Meiryo", "Hiragino Sans")
    assert font.east == "Meiryo"
    assert any("replaced the East Asian font" in w for w in warnings)


def test_a_table_cell_keeps_both():
    from ppt_mac.tables import _apply_cell_font

    font = _MacFont()
    text_range = type("R", (), {"font": font})()
    cell = type("C", (), {})()
    cell.shape = type("S", (), {})()
    cell.shape.text_frame = type("F", (), {"text_range": text_range})()
    _apply_cell_font(cell, "Menlo", "Hiragino Sans", None, None, None, None)
    assert (font.latin, font.east) == ("Menlo", "Hiragino Sans")
