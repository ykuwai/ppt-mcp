"""ppt_check_typography on macOS: the lines of a text range, as drawn.

PowerPoint for Mac 16.114 answers `lines.content` of a wrapped paragraph as
the whole text in one string, while counting the lines and reading each by
index follows the wrapping. Read in bulk, a word wrapped alone onto the last
line was never seen, and the check answered no issues. These fakes answer the
way the real application did on 2026-12-05.
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

macos_only = pytest.mark.skipif(
    sys.platform != "darwin", reason="the Apple Event backend needs appscript"
)


class _Content:
    def __init__(self, value):
        self.value = value

    def __call__(self):
        return self.value

    def get(self):
        return self.value


class _Line:
    def __init__(self, text):
        self.content = _Content(text)


class _Lines:
    def __init__(self, drawn, bulk):
        self.drawn = drawn
        self.content = _Content(bulk)

    def __getitem__(self, index):
        return _Line(self.drawn[index - 1])


class _Range:
    """A text range drawn as ``drawn`` lines, whose bulk read answers ``bulk``."""

    def __init__(self, drawn, bulk=None, counts=True):
        self.lines = _Lines(drawn, "".join(drawn) if bulk is None else bulk)
        self.counts = counts

    def count(self, each):
        if not self.counts:
            from appscript.reference import CommandError

            raise CommandError(None, None, Exception("-1708"), None)
        return len(self.lines.drawn)


class _Shape:
    def __init__(self, text_range):
        self.text_frame = type("TF", (), {"text_range": text_range})()


@macos_only
class TestLineTexts:
    def test_a_wrapped_paragraph_reads_as_its_lines(self):
        from ppt_mac.text import _line_texts

        drawn = ["作り方の知見を3スキル・11ファイルにまとめ、サーバーから直接", "配る"]
        assert _line_texts(_Range(drawn)) == drawn

    def test_a_soft_return_reads_back_as_newline_as_on_windows(self):
        from ppt_mac.text import _line_texts

        lines = _line_texts(_Range(["一行目\r", "作り方の知見を\x0b", "残したまま"]))
        assert lines == ["一行目\r", "作り方の知見を\n", "残したまま"]

    def test_one_line_is_one_read_and_a_count(self):
        from ppt_mac.text import _line_texts

        assert _line_texts(_Range(["短い"])) == ["短い"]

    def test_a_list_from_the_bulk_read_is_used_as_it_is(self):
        from ppt_mac.text import _line_texts

        assert _line_texts(_Range(["a", "b"], bulk=["a", "b"])) == ["a", "b"]

    def test_when_the_lines_cannot_be_counted_it_says_so(self):
        from ppt_mac.text import _line_texts

        lines = _line_texts(_Range(["one long paragraph"], counts=False))
        assert lines.unread is True


@macos_only
class TestWidows:
    def test_a_word_wrapped_alone_is_a_widow(self):
        from ppt_mac.text import _get_widows

        drawn = ["作り方の知見を3スキル・11ファイルにまとめ、サーバーから直接", "配る"]
        widows = _get_widows(_Shape(_Range(drawn)), 3, 1)
        assert [(w["line_text"], w["line_index"]) for w in widows] == [("配る", 2)]

    def test_a_short_line_after_a_typed_break_is_not_a_widow(self):
        from ppt_mac.text import _get_short_vbreaks, _get_widows

        shape = _Shape(_Range(["作り方の知見を\x0b", "配る"]))
        assert _get_widows(shape, 3, 1) == []
        # It is the other finding: a short line after a soft return.
        assert [v["line_text"] for v in _get_short_vbreaks(shape, 3, 1)] == ["配る"]
