"""ppt_add_layout: the page frame on a layout of the slide master.

Covers the argument checks everywhere, and the COM implementation against
stand-ins on Windows: the copy and its name, the title and lead placed and
styled, the frame shapes drawn and taken away again on replace, and the
values that did not take named in warnings.
"""

import json
import sys

import pytest
from pydantic import ValidationError

sys.path.insert(0, "src")

from ppt_com import layouts  # noqa: E402
from ppt_com.layouts import AddLayoutInput  # noqa: E402

windows_only = pytest.mark.skipif(
    sys.platform != "win32", reason="drives the COM implementation through fakes")


# ---------------------------------------------------------------------------
# Arguments
# ---------------------------------------------------------------------------
class TestArguments:
    def test_a_name_alone_copies_title_only(self):
        m = AddLayoutInput(name="タイトルと罫線")
        assert (m.based_on, m.design_index, m.replace) == ("title_only", 1, False)

    def test_theme_colours_and_hex_are_taken(self):
        m = AddLayoutInput(
            name="x", title={"left": 36, "top": 12, "width": 760, "height": 52, "color": "accent1"},
            lines=[{"begin_x": 36, "begin_y": 68, "end_x": 924, "end_y": 68, "color": "#a3d2f6"}])
        assert m.title.color == "accent1"
        assert m.lines[0].color.upper() == "#A3D2F6"

    def test_a_bad_colour_is_refused(self):
        with pytest.raises(ValidationError):
            AddLayoutInput(name="x", background_color="blueish")

    def test_a_rectangle_must_draw_something(self):
        with pytest.raises(ValidationError, match="fill_color, line_color or both"):
            AddLayoutInput(name="x", rectangles=[{"left": 0, "top": 0, "width": 12, "height": 540}])

    def test_line_weight_needs_a_line(self):
        with pytest.raises(ValidationError, match="line_weight needs line_color"):
            AddLayoutInput(name="x", rectangles=[
                {"left": 0, "top": 0, "width": 12, "height": 540, "fill_color": "accent1", "line_weight": 2}])

    def test_unknown_arguments_are_refused(self):
        with pytest.raises(ValidationError):
            AddLayoutInput(name="x", title={"left": 0, "top": 0, "width": 1, "height": 1, "size": 28})

    def test_an_empty_name_is_refused(self):
        with pytest.raises(ValidationError):
            AddLayoutInput(name="  ")


# ---------------------------------------------------------------------------
# COM stand-ins
# ---------------------------------------------------------------------------
class _Color:
    def __init__(self):
        self.RGB = 0
        self.ObjectThemeColor = 0


class _Font:
    def __init__(self):
        self.Name = "游ゴシック Light"
        self.NameFarEast = "游ゴシック Light"
        self.NameComplexScript = ""
        self.Size = 44
        self.Bold = 0
        self.Color = _Color()
        self.Spacing = 0


class _Bullet:
    Visible = -1


class _Paragraph:
    def __init__(self):
        self.Alignment = 1
        self.Bullet = _Bullet()
        self.LineRuleWithin = -1
        self.SpaceWithin = 0.9


class _Range:
    def __init__(self):
        self.Font = _Font()
        self.ParagraphFormat = _Paragraph()
        self.IndentLevel = 2
        self.Text = ""


class _Level:
    FirstMargin = 18
    LeftMargin = 18


class _Ruler:
    def __init__(self):
        self._level = _Level()

    def Levels(self, i):
        return self._level


class _Frame:
    def __init__(self):
        self.TextRange = _Range()
        self.MarginLeft = self.MarginRight = 7.2
        self.MarginTop = self.MarginBottom = 3.6
        self.VerticalAnchor = 1
        self.Ruler = _Ruler()


class _Frame2:
    """TextFrame2: its TextRange.Font.Spacing is the legacy font's, here."""
    def __init__(self, frame):
        self.TextRange = frame.TextRange


class _Line:
    def __init__(self):
        self.ForeColor = _Color()
        self.Weight = 0.75
        self.Visible = -1
        self.Transparency = 0


class _Fill:
    def __init__(self):
        self.ForeColor = _Color()
        self.Visible = -1
        self.Transparency = 0
        self.solid = False

    def Solid(self):
        self.solid = True


class _PlaceholderFormat:
    def __init__(self, kind):
        self.Type = kind


class _Shape:
    def __init__(self, name, left=0, top=0, width=100, height=20, kind=None):
        self.Name = name
        self.Left, self.Top, self.Width, self.Height = left, top, width, height
        self.PlaceholderFormat = _PlaceholderFormat(kind) if kind else None
        self.TextFrame = _Frame()
        self.TextFrame2 = _Frame2(self.TextFrame)
        self.Line = _Line()
        self.Fill = _Fill()
        self.deleted = False
        self._owner = None

    def Delete(self):
        self._owner._items.remove(self)


class _Placeholders:
    def __init__(self, shapes):
        self._shapes = shapes

    @property
    def Count(self):
        return len(self._list())

    def _list(self):
        return [s for s in self._shapes._items if s.PlaceholderFormat is not None]

    def __call__(self, i):
        return self._list()[i - 1]


class _Shapes:
    def __init__(self, items):
        self._items = []
        for s in items:
            self._add(s)

    def _add(self, shape):
        shape._owner = self
        self._items.append(shape)
        return shape

    @property
    def Count(self):
        return len(self._items)

    def __call__(self, i):
        if isinstance(i, str):
            return next(s for s in self._items if s.Name == i)
        return self._items[i - 1]

    @property
    def Placeholders(self):
        return _Placeholders(self)

    def AddPlaceholder(self, kind, left, top, width, height):
        return self._add(_Shape(f"Text Placeholder {self.Count + 1}", left, top, width, height, kind))

    def AddLine(self, x1, y1, x2, y2):
        return self._add(_Shape(f"Straight Connector {self.Count + 1}",
                                min(x1, x2), min(y1, y2), abs(x2 - x1), abs(y2 - y1)))

    def AddShape(self, kind, left, top, width, height):
        return self._add(_Shape(f"Rectangle {self.Count + 1}", left, top, width, height))


class _Background:
    def __init__(self):
        self.Fill = _Fill()


class _Layout:
    def __init__(self, name, master, kinds):
        self.Name = name
        self._master = master
        shapes = []
        for k in kinds:
            shapes.append(_Shape({1: "Title 1", 2: "Text 2", 7: "Content 2", 13: "Slide Number 4",
                                  15: "Footer 3", 16: "Date 2"}[k], 66, 29, 828, 104, k))
        self.Shapes = _Shapes(shapes)
        self.FollowMasterBackground = -1
        self.Background = _Background()

    def Duplicate(self):
        import copy
        twin = _Layout("1_" + self.Name, self._master, [])
        twin.Shapes = _Shapes([copy.deepcopy(s) for s in self.Shapes._items])
        at = self._master._layouts.index(self) + 1
        self._master._layouts.insert(at, twin)
        return twin


class _Layouts:
    def __init__(self, master):
        self._master = master

    @property
    def Count(self):
        return len(self._master._layouts)

    def __call__(self, i):
        return self._master._layouts[i - 1]


class _Master:
    def __init__(self):
        self._layouts = []
        self._layouts.append(_Layout("タイトル スライド", self, [1, 2, 16, 15, 13]))
        self._layouts.append(_Layout("タイトルとコンテンツ", self, [1, 7, 16, 15, 13]))
        self._layouts.append(_Layout("タイトルのみ", self, [1, 16, 15, 13]))
        self._layouts.append(_Layout("白紙", self, [16, 15, 13]))
        self.CustomLayouts = _Layouts(self)


class _Design:
    def __init__(self):
        self.SlideMaster = _Master()


class _Designs:
    def __init__(self):
        self._d = [_Design()]

    @property
    def Count(self):
        return len(self._d)

    def __call__(self, i):
        return self._d[i - 1]


class _Pres:
    def __init__(self):
        self.Designs = _Designs()


@pytest.fixture
def pres(monkeypatch):
    p = _Pres()
    monkeypatch.setattr(layouts.ppt, "_get_pres_impl", lambda: p)
    return p


def _run(**kwargs):
    m = AddLayoutInput(**kwargs)
    return layouts._add_layout_impl(
        m.name, m.based_on, m.design_index, m.title, m.lead, m.slide_number,
        m.lines, m.rectangles, m.background_color, m.replace)


FRAME = dict(
    name="タイトルと罫線",
    title={"left": 36, "top": 12, "width": 760, "height": 52, "font_size": 28, "bold": True,
           "color": "accent1", "font_name": "Segoe UI", "font_name_fareast": "BIZ UDPゴシック",
           "char_spacing": 2, "vertical_anchor": "bottom", "margin_left": 0, "margin_right": 0,
           "margin_top": 0, "margin_bottom": 2},
    lines=[{"begin_x": 36, "begin_y": 68, "end_x": 924, "end_y": 68, "color": "#A3D2F6", "weight": 2.25}],
)


@windows_only
class TestCom:
    def test_title_only_is_copied_named_and_styled(self, pres):
        result = _run(**FRAME)
        master = pres.Designs(1).SlideMaster
        assert result["created"] is True
        assert result["layout_name"] == "タイトルと罫線"
        assert [l.Name for l in master._layouts][3] == "タイトルと罫線"
        title = result["placeholders"]["title"]
        assert (title["left"], title["top"], title["width"], title["height"]) == (36, 12, 760, 52)
        assert title["font_size"] == 28 and title["bold"] is True
        assert title["font_name_fareast"] == "BIZ UDPゴシック"
        assert title["vertical_anchor"] == "bottom" and title["char_spacing"] == 2
        assert "warnings" not in result

    def test_the_rule_is_drawn_with_a_frame_name(self, pres):
        result = _run(**FRAME)
        assert result["shapes"][0]["name"] == "Frame Line 1"
        assert result["shapes"][0]["weight"] == 2.25

    def test_an_existing_name_is_refused_without_replace(self, pres):
        _run(**FRAME)
        again = _run(**FRAME)
        assert "already exists" in again["error"] and "replace" in again["error"]

    def test_replace_rebuilds_in_place_and_takes_away_its_own_shapes(self, pres):
        _run(**FRAME)
        layout = pres.Designs(1).SlideMaster._layouts[3]
        layout.Shapes._add(_Shape("Logo", 880, 20, 40, 20))  # the user's own shape stays
        result = _run(**{**FRAME, "replace": True,
                         "lines": [{"begin_x": 36, "begin_y": 72, "end_x": 924, "end_y": 72, "color": "accent1"}]})
        names = [s.Name for s in layout.Shapes._items]
        assert result["created"] is False
        assert names.count("Frame Line 1") == 1 and "Logo" in names
        assert layout.Shapes("Frame Line 1").Top == 72
        assert len(pres.Designs(1).SlideMaster._layouts) == 5

    def test_a_lead_placeholder_has_no_bullet_and_no_indent(self, pres):
        result = _run(name="タイトルとリード", lead={
            "left": 36, "top": 84, "width": 888, "height": 64, "font_size": 20, "bold": True,
            "margin_left": 0, "line_spacing_pt": 30})
        layout = pres.Designs(1).SlideMaster._layouts[3]
        lead = layout.Shapes("Lead")
        assert lead.PlaceholderFormat.Type == 2
        assert lead.TextFrame.TextRange.ParagraphFormat.Bullet.Visible == 0
        assert lead.TextFrame.Ruler.Levels(1).LeftMargin == 0
        assert result["placeholders"]["lead"]["font_size"] == 20
        assert result["placeholders"]["lead"]["line_spacing_pt"] == 30
        assert lead.TextFrame.TextRange.ParagraphFormat.LineRuleWithin == 0

    def test_a_variant_is_based_on_the_first_layout(self, pres):
        _run(**FRAME)
        result = _run(name="強調", based_on="タイトルと罫線", rectangles=[
            {"left": 4, "top": 4, "width": 952, "height": 532, "line_color": "accent1", "line_weight": 8}])
        layout = pres.Designs(1).SlideMaster._layouts[4]
        names = [s.Name for s in layout.Shapes._items]
        assert result["layout_name"] == "強調"
        assert "Frame Line 1" in names and "Frame Rectangle 1" in names
        border = layout.Shapes("Frame Rectangle 1")
        assert border.Fill.Visible == 0 and border.Line.Weight == 8

    def test_a_title_on_a_base_without_one_is_refused_before_the_copy(self, pres):
        master = pres.Designs(1).SlideMaster
        before = [l.Name for l in master._layouts]
        result = _run(name="x", based_on="blank", title=FRAME["title"])
        assert "no title placeholder" in result["error"]
        assert [l.Name for l in master._layouts] == before

    def test_a_refused_replace_keeps_the_frame(self, pres):
        _run(name="罫線だけ", based_on="blank", lines=FRAME["lines"])
        layout = pres.Designs(1).SlideMaster._layouts[4]
        result = _run(name="罫線だけ", based_on="blank", title=FRAME["title"], replace=True)
        assert "nothing was changed" in result["error"]
        assert "Frame Line 1" in [s.Name for s in layout.Shapes._items]

    def test_an_unknown_base_names_the_layouts(self, pres):
        with pytest.raises(ValueError, match="タイトルのみ"):
            _run(name="x", based_on="Title Only Wide")

    def test_a_background_is_set_and_read_back(self, pres):
        result = _run(name="grey", background_color="#F7F7F7")
        layout = pres.Designs(1).SlideMaster._layouts[3]
        assert layout.FollowMasterBackground == 0
        assert result["placeholders"]["background_color"] == "#F7F7F7"

    def test_a_value_that_does_not_take_is_named(self, pres, monkeypatch):
        real = layouts._style_box

        def stubborn(shape, spec, body=False):
            real(shape, spec, body)
            shape.Top = 20  # PowerPoint kept it somewhere else
        monkeypatch.setattr(layouts, "_style_box", stubborn)
        result = _run(**FRAME)
        assert any("top 12" in w for w in result["warnings"])

    def test_the_tool_answers_json(self, pres, monkeypatch):
        monkeypatch.setattr(layouts.ppt, "execute", lambda fn, *a, **k: fn(*a, **k))
        out = json.loads(layouts.add_layout(AddLayoutInput(**FRAME)))
        assert out["success"] is True


# ---------------------------------------------------------------------------
# macOS: through VBA, refused without it
# ---------------------------------------------------------------------------
def test_the_mac_takes_the_vba_route():
    from backend.vba import routes
    assert routes.ROUTES[("ppt_com.layouts", "_add_layout_impl")] is routes.ALWAYS


def test_without_vba_the_mac_refuses_and_names_the_way_round():
    from ppt_mac import layouts as mac
    m = AddLayoutInput(**FRAME)
    out = mac._add_layout_impl(m.name, m.based_on, m.design_index, m.title, m.lead,
                               m.slide_number, m.lines, m.rectangles,
                               m.background_color, m.replace)
    assert "ppt_add_layout" in out["error"]
    assert any("ppt_duplicate_slide" in a for a in out["alternatives"])


@windows_only
def test_replace_names_the_copies_that_do_not_follow(pres):
    _run(**FRAME)
    _run(name="強調", based_on="タイトルと罫線", rectangles=[
        {"left": 4, "top": 4, "width": 952, "height": 532, "line_color": "accent1"}])
    result = _run(**{**FRAME, "replace": True})
    assert any("強調" in w and "replace true" in w for w in result["warnings"])
