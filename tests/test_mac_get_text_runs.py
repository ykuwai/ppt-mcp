"""ppt_get_text reads a long text's runs through the VBA bridge on macOS.

Its runs were rebuilt from each character's font, read with an Apple Event of
its own (about 8.5 ms on 16.114): 4.3 s for a 498-character body
(2026-12-11). TextRange.Runs through the bridge gave the same runs in 0.44 s.
Text of 30 characters or fewer is still read a character at a time, which
costs less there than the run read does.
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

pytestmark = pytest.mark.skipif(
    sys.platform != "darwin", reason="the Apple Event backend needs appscript"
)

LONG = "x" * 40


class Handle:
    """An object the add-in holds: what each member answers."""

    def __init__(self, **members):
        self._h = f"h{id(self)}"
        self.members = members

    def __getattr__(self, name):
        try:
            value = self.__dict__["members"][name]
        except KeyError:
            raise AttributeError(name) from None
        return value


class Bridge:
    def __init__(self, handles):
        self.handles = {h._h: h for h in handles}

    def run(self, requests):
        out = []
        for handle, kind, member, *args in requests:
            value = self.handles[handle].members[member]
            out.append(value(*args) if callable(value) else value)
        return out


def _units(text):
    return len(text.encode("utf-16-le")) // 2


def a_shape(name, runs):
    """A shape whose runs are (text, start, name, far east, size, bold,
    italic, underline, BGR). Each run's Length is PowerPoint's: UTF-16 code
    units, where an emoji is two."""
    handles, run_handles = [], []
    for text, start, font, east, size, bold, italic, underline, bgr in runs:
        colour = Handle(RGB=bgr)
        font_h = Handle(Name=font, NameFarEast=east, Size=size, Bold=bold,
                        Italic=italic, Underline=underline, Color=colour)
        run_handles.append(Handle(Text=text, Start=start, Length=_units(text), Font=font_h))
        handles += [colour, font_h]
    every = Handle(Count=len(run_handles))
    text_range = Handle(Runs=lambda *j: run_handles[j[0] - 1] if j else every)
    shape = Handle(Name=name, TextFrame=Handle(TextRange=text_range))
    return shape, [*handles, *run_handles, every, text_range, shape.members["TextFrame"]]


@pytest.fixture
def text(monkeypatch):
    from backend import vba
    from ppt_mac import text as module

    def use(shape, parts):
        bridge = Bridge([shape, *parts])
        slide = Handle(Shapes=lambda z: shape)
        call = type("Call", (), {
            "app": type("App", (), {"_b": bridge})(),
            "pres": type("Pres", (), {"Slides": staticmethod(lambda i: slide)})()})()
        monkeypatch.setattr(vba, "current", lambda: call)

    module.use = use
    return module


def test_runs_vba_keeps_apart_for_a_highlight_are_one(text):
    """The characters would be one run: a highlight is not compared."""
    body, parts = a_shape("Body", [
        ("Margins ", 1, "Calibri", "", 18.0, 0, 0, 0, 0x000000),
        ("held", 9, "Calibri", "", 18.0, 0, 0, 0, 0x000000),
        (" firm", 13, "Calibri", "", 18.0, -1, 0, 0, 0x0000C0),
    ])
    text.use(body, parts)
    runs = text._runs_by_bridge_impl(1, 2, "Body")
    assert runs == [
        {"text": "Margins held", "start": 1, "length": 12, "font_name": "Calibri",
         "font_name_fareast": "", "font_size": 18.0, "bold": False, "italic": False,
         "underline": False, "color_hex": "#000000"},
        {"text": " firm", "start": 13, "length": 5, "font_name": "Calibri",
         "font_name_fareast": "", "font_size": 18.0, "bold": True, "italic": False,
         "underline": False, "color_hex": "#C00000"},
    ]


def test_a_run_after_an_emoji_starts_and_ends_as_powerpoint_counts(text):
    """#424: Start came from VBA in UTF-16 code units and the length from
    Python, which counts an emoji as one, so a run ended a place early."""
    body, parts = a_shape("Body", [
        ("Hi \U0001F600 there,", 1, "Calibri", "", 18.0, 0, 0, 0, 0),
        (" BOLD", 13, "Calibri", "", 18.0, -1, 0, 0, 0),
        (" and \U0001F680", 18, "Calibri", "", 18.0, -1, 0, 0, 0),
        (" plain", 25, "Calibri", "", 18.0, 0, 0, 0, 0),
    ])
    text.use(body, parts)
    runs = text._runs_by_bridge_impl(1, 2, "Body")
    assert [(r["text"], r["start"], r["length"]) for r in runs] == [
        ("Hi \U0001F600 there,", 1, 12),
        (" BOLD and \U0001F680", 13, 12),
        (" plain", 25, 6),
    ]
    for run, after in zip(runs, runs[1:]):
        assert run["start"] + run["length"] == after["start"]


def test_another_shape_in_its_place_is_not_read(text):
    body, parts = a_shape("Other", [("Text", 1, "Calibri", "", 18.0, 0, 0, 0, 0)])
    text.use(body, parts)
    assert text._runs_by_bridge_impl(1, 2, "Body") is None


class Slide:
    def __init__(self, names):
        self.shapes = Handle(name=Handle(get=lambda: names))


def test_short_text_is_read_by_character(text, monkeypatch):
    # With the bridge on: conftest turns it off, and with it off these
    # would pass whatever the length and name checks did.
    monkeypatch.setattr("backend.vba.ENABLED", True)
    monkeypatch.setattr("backend.vba.active", lambda: False)
    monkeypatch.setattr("backend.vba.run", lambda *a: pytest.fail("bridge used"))
    shape = Handle(name=lambda: "Body")
    assert text._runs_by_bridge(1, Slide(["Body"]), shape, "Short label") is None


def test_a_name_the_slide_holds_twice_is_read_by_character(text, monkeypatch):
    # With the bridge on: conftest turns it off, and with it off these
    # would pass whatever the length and name checks did.
    monkeypatch.setattr("backend.vba.ENABLED", True)
    monkeypatch.setattr("backend.vba.active", lambda: False)
    monkeypatch.setattr("backend.vba.run", lambda *a: pytest.fail("bridge used"))
    shape = Handle(name=lambda: "Body")
    assert text._runs_by_bridge(1, Slide(["Body", "Body"]), shape, LONG) is None


def test_long_text_is_read_by_run_at_its_place(text, monkeypatch):
    asked = []
    monkeypatch.setattr("backend.vba.ENABLED", True)
    monkeypatch.setattr("backend.vba.active", lambda: False)
    monkeypatch.setattr("backend.vba.run", lambda impl, *args: asked.append(args) or ["runs"])
    shape = Handle(name=lambda: "Body")
    assert text._runs_by_bridge(3, Slide(["Title", "Body"]), shape, LONG) == ["runs"]
    assert asked == [(3, 2, "Body")]


def test_without_the_bridge_it_is_read_by_character(text, monkeypatch):
    def unavailable(*a):
        from backend.vba import VbaUnavailable
        raise VbaUnavailable("no add-in")

    monkeypatch.setattr("backend.vba.ENABLED", True)
    monkeypatch.setattr("backend.vba.active", lambda: False)
    monkeypatch.setattr("backend.vba.run", unavailable)
    shape = Handle(name=lambda: "Body")
    assert text._runs_by_bridge(1, Slide(["Body"]), shape, LONG) is None
