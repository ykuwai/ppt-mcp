"""Where a span of text is on macOS, as PowerPoint counts it (#424).

PowerPoint counts UTF-16 code units, so an emoji is two, on the Mac as on
Windows, and Python counts it as one. A span found by search_text is found by
PowerPoint itself through the VBA bridge, with the code Windows runs
(ppt_com.text._text_span); only with no bridge is it counted from the text.
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

from test_whole_word_phrases import TextRange  # noqa: E402

pytestmark = pytest.mark.skipif(
    sys.platform != "darwin", reason="the Apple Event backend needs appscript"
)

TEXT = "Hi \U0001F600 there, BOLD after the emoji"


class _Names:
    def __init__(self, names):
        self.names = names

    def get(self):
        return self.names


class _Shape:
    def __init__(self, name):
        self._name = name

    def name(self):
        return self._name


@pytest.fixture
def deck(monkeypatch):
    """A slide holding ``names``, and the bridge's view of its shape ``z``."""
    from backend import ppt, vba

    def use(names, text_range, bridge_name=None):
        slide = type("Slide", (), {"shapes": type("S", (), {"name": _Names(names)})()})()
        pres = type("Pres", (), {"slides": {1: slide}})()
        monkeypatch.setattr(ppt, "_get_pres_impl", lambda: pres, raising=False)
        bridge_shape = type("Shape", (), {
            "Name": bridge_name or names[0],
            "TextFrame": type("TF", (), {"TextRange": text_range})()})()
        call = type("Call", (), {"pres": type("P", (), {
            "Slides": staticmethod(lambda i: type("Sl", (), {
                "Shapes": staticmethod(lambda z: bridge_shape)})())})()})()
        monkeypatch.setattr(vba, "ENABLED", True)
        monkeypatch.setattr(vba, "active", lambda: False)
        monkeypatch.setattr(vba, "current", lambda: call)
        monkeypatch.setattr(vba, "run", lambda impl, *args: impl(*args))

    return use


def test_text_found_is_where_powerpoint_finds_it(deck):
    from ppt_mac.text import _powerpoint_spans

    tr = TextRange(TEXT)
    deck(["Body"], tr)
    assert _powerpoint_spans(1, _Shape("Body"), TEXT, [
        (None, None, "BOLD", 1), (2, 3, None, 1)]) == [(14, 4), (2, 3)]
    assert len(tr.finds) == 1


def test_text_not_found_is_refused_not_counted(deck):
    from ppt_mac.text import _powerpoint_spans

    deck(["Body"], TextRange(TEXT))
    with pytest.raises(ValueError, match="not found in shape 'Body'"):
        _powerpoint_spans(1, _Shape("Body"), TEXT, [(None, None, "bold", 1)])


@pytest.mark.parametrize("names, bridge_name", [
    (["Body", "Body"], None),   # the name is not one shape
    (["Body"], "Other"),        # the bridge sees another shape there
])
def test_otherwise_it_is_counted_from_the_text(deck, names, bridge_name):
    from ppt_mac.text import _powerpoint_spans

    tr = TextRange(TEXT)
    deck(names, tr, bridge_name)
    assert _powerpoint_spans(1, _Shape("Body"), TEXT, [(None, None, "BOLD", 1)]) == [(14, 4)]
    if bridge_name is None:
        assert tr.finds == []


def test_with_the_bridge_off_it_is_counted_from_the_text(deck, monkeypatch):
    from backend import vba
    from ppt_mac.text import _powerpoint_spans

    deck(["Body"], TextRange(TEXT))
    monkeypatch.setattr(vba, "ENABLED", False)
    monkeypatch.setattr(vba, "run", lambda *a: pytest.fail("bridge used"))
    assert _powerpoint_spans(1, _Shape("Body"), TEXT, [(None, None, "BOLD", 1)]) == [(14, 4)]


class _Characters:
    def __init__(self, owner):
        self.owner = owner

    def __getitem__(self, span):
        owner = self.owner

        class Content:
            def set(self, value):
                owner.writes.append((span.start, span.stop, value))

        return type("Range", (), {"content": Content()})()


def test_an_insertion_after_an_emoji_rewrites_the_whole_emoji():
    """Inserting is done by rewriting the character in front: an emoji's two
    units, not the second half of it."""
    from ppt_mac.text import _insert_or_replace

    tr = type("TR", (), {"writes": []})()
    tr.characters = _Characters(tr)
    assert _insert_or_replace(tr, "a\U0001F600b", 4, 0, "X")
    assert tr.writes == [(2, 3, "\U0001F600X")]


def test_formatted_text_is_the_span_powerpoint_formatted():
    from ppt_mac.text import _units_slice

    assert _units_slice(TEXT, 14, 4) == "BOLD"
    assert _units_slice(TEXT, 4, 2) == "\U0001F600"


@pytest.mark.parametrize("failure", ["unavailable", "bad_answer"])
def test_a_bridge_that_fails_is_counted_from_the_text_and_said(deck, monkeypatch, failure):
    # Counted from the text, never quietly: the result's warnings say the
    # bridge failed. A ValueError of the bridge's own is not "not found".
    from backend import vba
    from ppt_mac.text import _powerpoint_spans

    deck(["Body"], TextRange(TEXT))

    def broken(impl, *args):
        if failure == "unavailable":
            raise vba.VbaUnavailable("the add-in did not load")
        raise ValueError("Expecting value: line 1 column 1")

    monkeypatch.setattr(vba, "run", broken)
    said = []
    assert _powerpoint_spans(1, _Shape("Body"), TEXT, [(None, None, "BOLD", 1)], said) == [(14, 4)]
    assert len(said) == 1 and "VBA add-in, which failed" in said[0]


def test_a_bridge_that_finds_nothing_says_nothing_more(deck):
    from ppt_com.text import TextNotFound
    from ppt_mac.text import _powerpoint_spans

    deck(["Body"], TextRange(TEXT))
    said = []
    with pytest.raises(TextNotFound):
        _powerpoint_spans(1, _Shape("Body"), TEXT, [(None, None, "bold", 1)], said)
    assert said == []


def test_with_no_bridge_a_search_across_paragraphs_is_found(deck, monkeypatch):
    # Apple Events give the text with \r between paragraphs; a caller's
    # search_text has \n there.
    from backend import vba
    from ppt_mac.text import _powerpoint_spans

    monkeypatch.setattr(vba, "ENABLED", False)
    assert _powerpoint_spans(1, _Shape("Body"), "line one\rline two",
                             [(None, None, "one\nline", 1)]) == [(6, 8)]
