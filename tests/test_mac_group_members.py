"""The Mac layout check reads inside groups through the VBA bridge.

A group answers no members over Apple Events, so the shapes inside one were
read only from the deck's saved file: their words and fonts, not where they
are drawn, and nothing at all while the deck had unsaved changes, as it does
while it is being built. Text spilling out of a box inside a group was never
reported on the Mac (2026-12-11), and neither was white text on a light card
whose white came from the shape's style. VBA's GroupItems reaches them.
"""

import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

pytestmark = pytest.mark.skipif(
    sys.platform != "darwin", reason="the Apple Event backend needs appscript"
)

msoGroup, msoAutoShape, msoTextBox = 6, 1, 17
WHITE, DARK, LIGHT = 0xFFFFFF, 0x794E1F, 0xDDDDDD  # BGR


class Handle:
    def __init__(self, **members):
        self._h = f"h{id(self)}"
        self.members = members

    def __getattr__(self, name):
        try:
            return self.__dict__["members"][name]
        except KeyError:
            raise AttributeError(name) from None


class Bridge:
    def __init__(self):
        self.handles, self.batches = {}, 0

    def keep(self, *handles):
        for h in handles:
            self.handles[h._h] = h
        return handles[0] if len(handles) == 1 else handles

    def run(self, requests):
        self.batches += 1
        out = []
        for handle, kind, member, *args in requests:
            value = self.handles[handle].members[member]
            out.append(value(*args) if callable(value) else value)
        return out


def a_member(bridge, name, box, text="", size=18.0, colour=0, theme=0, fill=WHITE,
             text_height=21.6, kind=msoAutoShape, auto_size=0):
    color = bridge.keep(Handle(RGB=colour, ObjectThemeColor=theme))
    font = bridge.keep(Handle(Name="Calibri", Size=size, Bold=0, Color=color))
    run = bridge.keep(Handle(Text=text, Font=font))
    runs = bridge.keep(Handle(Count=1 if text else 0))
    text_range = bridge.keep(Handle(
        Text=text, BoundLeft=box[0] + 7.2, BoundTop=box[1] + 3.6, BoundWidth=box[2] - 14.4,
        BoundHeight=text_height, Runs=lambda *j: run if j else runs))
    frame = bridge.keep(Handle(
        TextRange=text_range, MarginLeft=7.2, MarginRight=7.2, MarginTop=3.6,
        MarginBottom=3.6, WordWrap=-1, VerticalAnchor=3, Orientation=1))
    frame2 = bridge.keep(Handle(AutoSize=auto_size))
    fore = bridge.keep(Handle(RGB=fill))
    fill_h = bridge.keep(Handle(Visible=-1, Type=1, ForeColor=fore, Transparency=0.0))
    line = bridge.keep(Handle(Visible=-1))
    return bridge.keep(Handle(
        Name=name, Type=kind, Left=box[0], Top=box[1], Width=box[2], Height=box[3],
        Rotation=0.0, Visible=-1, Connector=0, HasTextFrame=-1 if text is not None else 0,
        Fill=fill_h, Line=line, TextFrame=frame, TextFrame2=frame2))


def a_slide(bridge, groups):
    """``groups``: (name, [members]) at z 1, 2..."""
    shapes = []
    for name, members in groups:
        items = bridge.keep(Handle(Count=len(members), Item=lambda j, m=members: m[j - 1]))
        shapes.append(bridge.keep(Handle(Name=name, GroupItems=items)))
    collection = bridge.keep(Handle(Count=len(shapes), Item=lambda z: shapes[z - 1]))
    return Handle(Shapes=collection)


@pytest.fixture
def lc(monkeypatch):
    from backend import vba
    from ppt_mac import layout_check

    def use(bridge, slide):
        call = type("Call", (), {
            "app": type("App", (), {"_b": bridge})(),
            "pres": type("Pres", (), {"Slides": staticmethod(lambda i: slide)})()})()
        monkeypatch.setattr(vba, "current", lambda: call)
        monkeypatch.setattr(vba, "ENABLED", True)
        monkeypatch.setattr(vba, "active", lambda: True)

    layout_check.use = use
    return layout_check


def test_text_that_spills_out_of_a_box_in_a_group_is_reported(lc):
    from ppt_com.layout_check import _inside_groups

    bridge = Bridge()
    spills = a_member(bridge, "Shape_0", (40, 200, 100, 60), "A long text that cannot fit",
                      size=28.0, colour=WHITE, fill=DARK, text_height=201.6)
    fits = a_member(bridge, "Shape_1", (160, 200, 100, 60), "B", colour=WHITE, fill=DARK)
    lc.use(bridge, a_slide(bridge, [("Group 7", [spills, fits])]))
    inner = lc._members_by_bridge_impl(1, [(1, "Group 7")])
    assert [m["name"] for m in inner] == ["Group 7/Shape_0", "Group 7/Shape_1"]
    assert inner[0]["text"]["height"] == 201.6
    assert inner[0]["reachable"] is False
    slide = {"slide_index": 1, "shapes": [], "inner": inner, "template": [],
             "background_hex": "#FFFFFF"}
    found = [(f["type"], f["shapes"]) for f in _inside_groups(1, slide, 960, 540)]
    assert found == [("overflow", ["Group 7/Shape_0"])]


def test_white_text_on_a_light_card_in_a_group_is_reported(lc):
    from ppt_com.layout_check import _inside_groups

    bridge = Bridge()
    card = a_member(bridge, "Shape_2", (40, 320, 200, 80), "Card fits", colour=WHITE,
                    theme=2, fill=LIGHT)
    lc.use(bridge, a_slide(bridge, [("Group 8", [card])]))
    inner = lc._members_by_bridge_impl(1, [(1, "Group 8")])
    assert inner[0]["text"]["runs"] == [
        {"color_hex": "#FFFFFF", "size": 18.0, "bold": False, "theme": True, "font": "Calibri"}]
    slide = {"slide_index": 1, "shapes": [], "inner": inner, "template": [],
             "background_hex": "#FFFFFF"}
    assert [f["type"] for f in _inside_groups(1, slide, 960, 540)] == ["low_contrast"]


def test_every_member_is_read_in_a_fixed_number_of_batches(lc):
    counts = []
    for members in (2, 12):
        bridge = Bridge()
        made = [a_member(bridge, f"Box {i}", (10 * i, 10, 50, 50), f"Text {i}")
                for i in range(members)]
        lc.use(bridge, a_slide(bridge, [("Group 1", made)]))
        assert len(lc._members_by_bridge_impl(1, [(1, "Group 1")])) == members
        counts.append(bridge.batches)
    assert counts[0] == counts[1]


def test_another_shape_where_the_group_was_is_not_read(lc):
    bridge = Bridge()
    lc.use(bridge, a_slide(bridge, [("Group 2", [a_member(bridge, "A", (0, 0, 9, 9), "x")])]))
    assert lc._members_by_bridge_impl(1, [(1, "Group 1")]) is None


def saved_member(name, groups, content):
    return {"name": name, "z": 0, "type": msoAutoShape, "left": 0.0, "top": 0.0,
            "width": 0.0, "height": 0.0, "rotation": 0.0, "visible": True,
            "connector": False, "placeholder_type": None, "fill": None,
            "line_visible": None, "in_group": groups[0], "groups": groups, "reachable": False,
            "text": {"chars": len(content), "content": content, "runs": [{"font": "Arial"}],
                     "left": None, "top": None, "width": None, "height": None}}


def test_the_files_members_get_where_they_are_drawn(lc):
    bridge = Bridge()
    lc.use(bridge, a_slide(bridge, [("Group 7", [
        a_member(bridge, "Shape_0", (40, 200, 100, 60), "Spills", text_height=201.6),
        a_member(bridge, "TextBox 3", (300, 200, 150, 30), "Label")])]))
    drawn = lc._members_by_bridge_impl(1, [(1, "Group 7")])
    saved = [saved_member("Group 7/Group 6/Shape_0", ["Group 7", "Group 6"], "Spills"),
             saved_member("Group 7/TextBox 3", ["Group 7"], "Label")]
    merged = lc._with_drawn(saved, drawn)
    assert [m["name"] for m in merged] == ["Group 7/Group 6/Shape_0", "Group 7/TextBox 3"]
    assert merged[0]["groups"] == ["Group 7", "Group 6"]
    assert (merged[0]["width"], merged[0]["text"]["height"]) == (100, 201.6)
    assert merged[0]["text"]["content"] == "Spills"


def test_members_without_text_in_the_group_do_not_stop_the_pairing(lc):
    # The file lists only the members with a text body; the bridge every one.
    # A card with an icon and a line kept the file's facts only, so a saved
    # deck lost the overflow in it.
    bridge = Bridge()
    lc.use(bridge, a_slide(bridge, [("Group 7", [
        a_member(bridge, "Rectangle 1", (40, 200, 200, 120), ""),
        a_member(bridge, "Graphic 2", (50, 210, 40, 40), None, kind=28),
        a_member(bridge, "Straight Connector 3", (50, 260, 180, 0), None),
        a_member(bridge, "TextBox 4", (100, 210, 120, 30), "Spills", text_height=201.6)])]))
    drawn = lc._members_by_bridge_impl(1, [(1, "Group 7")])
    saved = [saved_member("Group 7/Rectangle 1", ["Group 7"], ""),
             saved_member("Group 7/TextBox 4", ["Group 7"], "Spills")]
    merged = lc._with_drawn(saved, drawn)
    assert [m["name"] for m in merged] == ["Group 7/Rectangle 1", "Group 7/TextBox 4"]
    assert (merged[1]["width"], merged[1]["text"]["height"]) == (120, 201.6)
    assert merged[0]["width"] == 200


def test_members_that_do_not_pair_up_keep_the_files_facts(lc):
    bridge = Bridge()
    lc.use(bridge, a_slide(bridge, [("Group 7", [a_member(bridge, "Other", (1, 1, 5, 5), "x")])]))
    drawn = lc._members_by_bridge_impl(1, [(1, "Group 7")])
    saved = [saved_member("Group 7/Shape_0", ["Group 7"], "Spills")]
    assert lc._with_drawn(saved, drawn)[0]["width"] == 0.0


def test_a_slide_without_groups_does_not_use_the_bridge(lc, monkeypatch):
    monkeypatch.setattr(lc, "_saved_groups", lambda i, cache: [])
    monkeypatch.setattr(lc, "_members_by_bridge", lambda *a: pytest.fail("bridge used"))
    assert lc._inside_groups(1, [{"z": 1, "name": "Box", "type": msoAutoShape}], {}) == []


def test_without_the_bridge_the_files_members_are_kept(lc, monkeypatch):
    from backend import vba

    def unavailable(*a):
        raise vba.VbaUnavailable("no add-in")

    saved = [saved_member("Group 1/A", ["Group 1"], "x")]
    monkeypatch.setattr(lc, "_saved_groups", lambda i, cache: saved)
    monkeypatch.setattr(vba, "active", lambda: False)
    monkeypatch.setattr(vba, "run", unavailable)
    assert lc._inside_groups(1, [{"z": 1, "name": "Group 1", "type": msoGroup}], {}) == saved
