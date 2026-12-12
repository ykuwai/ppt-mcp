"""The Mac text tools after an emoji, end to end over a stand-in PowerPoint.

PowerPoint for Mac's characters are UTF-16 code units, so an emoji is two,
and Python counts it as one. Find and replace, ppt_set_text and the two
format tools answer and write PowerPoint's places: a return to Python's count
(``match.start() + 1``) rewrote the wrong characters after an emoji.
"""

import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "darwin", reason="the Apple Event backend needs appscript"
)

ROCKET = "\U0001F680"


def _units(text):
    return text.encode("utf-16-le")


class _Content:
    def __init__(self, get, put):
        self._get, self._put = get, put

    def __call__(self):
        return self._get()

    def set(self, value):
        self._put(value)


class _Characters:
    """``characters start thru end`` of a frame: UTF-16 code units."""

    def __init__(self, frame, start, end):
        self.frame, self.start, self.end = frame, start, end
        self.content = _Content(self._read, self._write)

    def _read(self):
        return _units(self.frame.text)[2 * (self.start - 1):2 * self.end].decode("utf-16-le")

    def _write(self, value):
        if self.frame.refuse:
            from appscript.reference import CommandError

            raise CommandError(None, None, Exception("refused"), None)
        data = _units(self.frame.text)
        self.frame.text = (data[:2 * (self.start - 1)] + _units(value)
                           + data[2 * self.end:]).decode("utf-16-le")
        self.frame.writes.append((self.start, self.end - self.start + 1, value))


class _Slicer:
    def __init__(self, frame):
        self.frame = frame

    def __getitem__(self, span):
        return _Characters(self.frame, span.start, span.stop)


class _Frame:
    """A shape's text range, as Apple Events hand it over."""

    def __init__(self, text, refuse=False):
        self.text, self.refuse, self.writes = text, refuse, []
        self.content = _Content(lambda: self.text, self._set_all)
        self.characters = _Slicer(self)

    def _set_all(self, value):
        self.text = value
        self.writes.append(("all", value))

    def text_length(self):
        return len(_units(self.text)) // 2


class _Shape:
    def __init__(self, name, frame):
        self._name, self.frame = name, frame
        self.text_frame = type("TF", (), {"text_range": frame})()

    def name(self):
        return self._name

    def has_text_frame(self):
        return True


@pytest.fixture
def slide(monkeypatch):
    """One slide holding one shape, "Body", with ``text``; no VBA bridge."""
    from backend import ppt, vba
    from ppt_mac import text as mac_text

    monkeypatch.setattr(vba, "ENABLED", False)

    def use(text, refuse=False):
        frame = _Frame(text, refuse)
        shape = _Shape("Body", frame)
        pres = type("Pres", (), {"slides": {1: object()}})()
        monkeypatch.setattr(ppt, "_get_pres_impl", lambda: pres, raising=False)
        monkeypatch.setattr(mac_text, "count", lambda ref: 1)
        monkeypatch.setattr(mac_text, "shapes_of", lambda s: [shape])
        monkeypatch.setattr(mac_text, "_text_frame_of", lambda i, n: (shape, frame))
        return frame

    return use


def _find_replace(find, replace, dry_run=False):
    from ppt_mac.text import _find_replace_text_impl

    return _find_replace_text_impl(find, replace, dry_run, True, False, None, None, 0, False)


def test_find_answers_powerpoints_places_after_an_emoji(slide):
    slide(f"{ROCKET} ACME and ACME")
    hits = _find_replace("ACME", None)["matches"]
    assert [(h["start"], h["length"]) for h in hits] == [(4, 4), (13, 4)]


def test_replace_writes_powerpoints_characters_after_an_emoji(slide):
    frame = slide(f"{ROCKET} ACME and ACME")
    hits = _find_replace("ACME", f"{ROCKET}Co")["matches"]
    assert frame.text == f"{ROCKET} {ROCKET}Co and {ROCKET}Co"
    assert frame.writes == [(4, 4, f"{ROCKET}Co"), (13, 4, f"{ROCKET}Co")]
    assert [(h["start"], h["length"]) for h in hits] == [(4, 4), (13, 4)]


def test_a_refused_range_write_rewrites_the_frame_with_the_right_text(slide):
    frame = slide(f"{ROCKET} ACME", refuse=True)
    _find_replace("ACME", "Co")
    assert frame.text == f"{ROCKET} Co"


def test_set_text_answers_and_writes_powerpoints_places(slide):
    from ppt_mac.text import _set_text_impl

    frame = slide(f"{ROCKET} ACME")
    result = _set_text_impl(1, "Body", f"{ROCKET}Co", search_text="ACME")
    assert frame.text == f"{ROCKET} {ROCKET}Co"
    assert (result["start"], result["replaced_length"], result["written_length"]) == (4, 4, 4)


def test_set_text_rewritten_whole_keeps_the_text_around_the_emoji(slide):
    from ppt_mac.text import _set_text_impl

    frame = slide(f"{ROCKET} ACME end", refuse=True)
    result = _set_text_impl(1, "Body", "Co", start=4, length=4)
    assert frame.text == f"{ROCKET} Co end" and result["warnings"]


@pytest.mark.parametrize("tool", ["one", "many"])
def test_the_format_tools_find_their_span_as_powerpoint_counts(slide, monkeypatch, tool):
    from ppt_mac import text as mac_text

    slide(f"{ROCKET} plain BOLD")
    formatted = []
    monkeypatch.setattr(mac_text, "_format_span", lambda shape, tr, full, start, length, spec: (
        formatted.append((start, length)) or ({"start": start, "length": length}, [], [])))
    if tool == "one":
        mac_text._format_text_range_impl(1, "Body", None, None, "BOLD", 1, None, None, None,
                                         True, None, None, None, None, None)
    else:
        mac_text._format_text_ranges_impl(1, "Body", None, [{"search_text": "BOLD", "bold": True}])
    assert formatted == [(10, 4)]
