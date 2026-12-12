"""The layout check reads a slide's text styles by run on macOS.

Read one character at a time, each with an Apple Event of its own (about
8.5 ms on 16.114), a 434-character body made every write that touched it take
4 s, and ppt_check_layout 4 s a slide (2026-12-11). Through the VBA bridge,
TextRange.Runs gives the same styles for the whole slide in about twenty
bridge calls. A slide's first 30 characters are still read one at a time,
since a short label costs less that way than the run read does.
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

pytestmark = pytest.mark.skipif(
    sys.platform != "darwin", reason="the Apple Event backend needs appscript"
)

BY_CHARACTER = [{"color_hex": "#000000", "size": 18.0, "bold": False, "font": "Calibri", "theme": True}]
BY_RUN = [{"color_hex": "#C00000", "size": 18.0, "bold": True, "font": "Calibri", "theme": False}]


@pytest.fixture
def lc(monkeypatch):
    from ppt_mac import layout_check

    asked = {"runs": 0, "characters": 0}

    def by_run(slide_index):
        asked["runs"] += 1
        return {2: ("Body", BY_RUN), 3: ("Label", BY_RUN)}

    def by_character(text_range):
        asked["characters"] += 1
        return [("x", {"font_color": [0, 0, 0], "font_size": 18.0, "font_name": "Calibri",
                       "bold": False, "font_color_theme_index": None})]

    monkeypatch.setattr(layout_check, "_styles_by_run", by_run)
    monkeypatch.setattr("ppt_mac.text.character_fonts", by_character)
    monkeypatch.setattr(layout_check, "_theme_flag", lambda index: True)
    layout_check.asked = asked
    return layout_check


def read(lc, slide, z, name, chars):
    token = lc._SHAPE_Z.set((z, name))
    try:
        return lc._run_styles(object(), chars)
    finally:
        lc._SHAPE_Z.reset(token)


def test_a_long_text_is_read_by_run(lc):
    token = lc._SLIDE_STYLES.set({"index": 1})
    try:
        assert read(lc, None, 2, "Body", 434) == BY_RUN
    finally:
        lc._SLIDE_STYLES.reset(token)
    assert lc.asked == {"runs": 1, "characters": 0}


def test_a_short_label_is_read_by_character(lc):
    token = lc._SLIDE_STYLES.set({"index": 1})
    try:
        assert read(lc, None, 3, "Label", 12) == BY_CHARACTER
    finally:
        lc._SLIDE_STYLES.reset(token)
    assert lc.asked == {"runs": 0, "characters": 1}


def test_once_a_slide_s_short_texts_add_up_the_rest_go_by_run(lc):
    """One run read serves every shape after it on the slide."""
    token = lc._SLIDE_STYLES.set({"index": 1})
    try:
        assert read(lc, None, 1, "Title", 20) == BY_CHARACTER
        assert read(lc, None, 2, "Body", 20) == BY_RUN
        assert read(lc, None, 3, "Label", 5) == BY_RUN
    finally:
        lc._SLIDE_STYLES.reset(token)
    assert lc.asked == {"runs": 1, "characters": 1}


def test_a_shape_whose_name_differs_is_read_by_character(lc):
    """The two sides count the slide's shapes alike; a name that differs says
    they did not, and nothing read for another shape is used."""
    token = lc._SLIDE_STYLES.set({"index": 1})
    try:
        assert read(lc, None, 2, "Other", 434) == BY_CHARACTER
    finally:
        lc._SLIDE_STYLES.reset(token)


def test_without_the_bridge_every_shape_is_read_by_character(lc, monkeypatch):
    monkeypatch.setattr(lc, "_styles_by_run", lambda slide_index: None)
    token = lc._SLIDE_STYLES.set({"index": 1})
    try:
        assert read(lc, None, 2, "Body", 434) == BY_CHARACTER
    finally:
        lc._SLIDE_STYLES.reset(token)


class Handle:
    """An object the add-in holds: what each member answers."""

    def __init__(self, **members):
        self._h = f"h{id(self)}"
        self.members = members

    def __getattr__(self, name):
        # Read directly, as a Proxy does (shapes.Count).
        try:
            return self.__dict__["members"][name]
        except KeyError:
            raise AttributeError(name) from None


class Bridge:
    """Runs a batch of (handle, kind, member, *args) as the add-in does."""

    def __init__(self, handles):
        self.handles = {h._h: h for h in handles}
        self.batches = 0

    def run(self, requests):
        self.batches += 1
        out = []
        for handle, kind, member, *args in requests:
            value = self.handles[handle].members[member]
            out.append(value(*args) if callable(value) else value)
        return out


def text_shape(name, runs):
    """A shape with text, its runs given as (text, name, size, bold, BGR, theme)."""
    run_handles = []
    for text, font, size, bold, bgr, theme in runs:
        colour = Handle(RGB=bgr, ObjectThemeColor=theme)
        run_handles.append(Handle(Text=text, Font=Handle(Name=font, Size=size, Bold=bold, Color=colour)))
    every = Handle(Count=len(run_handles))
    text_range = Handle(Runs=lambda *j: run_handles[j[0] - 1] if j else every)
    shape = Handle(Name=name, HasTextFrame=-1, TextFrame=Handle(TextRange=text_range))
    return shape, [every, text_range, shape.members["TextFrame"], *run_handles,
                   *(r.members["Font"] for r in run_handles),
                   *(r.members["Font"].members["Color"] for r in run_handles)]


def test_the_run_read_gives_each_shape_s_styles(monkeypatch):
    from backend import vba
    from ppt_mac import layout_check

    body, body_parts = text_shape("Body", [
        ("Revenue grew ", "Calibri", 18.0, 0, 0x000000, 13),
        ("12%", "Calibri", 18.0, -1, 0x0000C0, 0),  # BGR: red C0
        ("   ", "Courier New", 30.0, 0, 0xFFFFFF, 0),  # only spaces: not drawn
    ])
    picture = Handle(Name="Logo", HasTextFrame=0)
    shapes = Handle(Count=2, Item=lambda i: [body, picture][i - 1])
    bridge = Bridge([shapes, body, picture, *body_parts])
    slides = lambda i: type("Slide", (), {"Shapes": shapes})()
    call = type("Call", (), {"app": type("App", (), {"_b": bridge})(),
                             "pres": type("Pres", (), {"Slides": staticmethod(slides)})()})()
    monkeypatch.setattr(vba, "current", lambda: call)

    styles = layout_check._styles_by_run_impl(1)

    assert styles == {1: ("Body", [
        {"color_hex": "#000000", "size": 18.0, "bold": False, "font": "Calibri", "theme": True},
        {"color_hex": "#C00000", "size": 18.0, "bold": True, "font": "Calibri", "theme": False},
    ])}
    assert bridge.batches <= 12
