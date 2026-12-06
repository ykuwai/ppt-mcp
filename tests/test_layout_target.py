"""layout_name on the shape tools: drawing on a custom layout instead of a slide.

Covers the argument checks, finding the layout by its exact name, what an edit
on a layout says about the slides that show it, the Mac's route through VBA
and its refusal without it, and on Windows the COM implementations drawing
on the layout's own shapes.
"""

import sys

import pytest
from pydantic import ValidationError

sys.path.insert(0, "src")

from backend.vba import routes  # noqa: E402
from ppt_com import layout_target  # noqa: E402
from ppt_com.formatting import SetFillInput  # noqa: E402
from ppt_com.shapes import AddLineInput, AddShapeInput, ShapeIdentifierInput  # noqa: E402
from ppt_com.text import FormatTextInput  # noqa: E402

windows_only = pytest.mark.skipif(
    sys.platform != "win32", reason="drives the COM implementation through fakes")


# ---------------------------------------------------------------------------
# Stand-ins
# ---------------------------------------------------------------------------
class _Shape:
    def __init__(self, shapes, name):
        self._shapes, self.Name, self.Type = shapes, name, 1
        self.Left = self.Top = 0

    @property
    def ZOrderPosition(self):
        return self._shapes.items.index(self) + 1

    def Delete(self):
        self._shapes.items.remove(self)

    def Duplicate(self):
        # As on a custom layout: the copy keeps the original's name.
        copy = _Shape(self._shapes, self.Name)
        copy.Left, copy.Top = self.Left, self.Top
        self._shapes.items.append(copy)
        return lambda i: copy


class _Shapes:
    def __init__(self, names=()):
        self.items = []
        for n in names:
            self.items.append(_Shape(self, n))

    @property
    def Count(self):
        return len(self.items)

    def __call__(self, i):
        return self.items[i - 1]

    def AddLine(self, BeginX, BeginY, EndX, EndY):
        shape = _Shape(self, f"Straight Connector {len(self.items) + 1}")
        shape.line = (BeginX, BeginY, EndX, EndY)
        self.items.append(shape)
        return shape


class _Layout:
    def __init__(self, name, shapes=()):
        self.Name, self.Shapes = name, _Shapes(shapes)


class _Collection:
    def __init__(self, items):
        self.items = items

    @property
    def Count(self):
        return len(self.items)

    def __call__(self, i):
        return self.items[i - 1]


class _Design:
    def __init__(self, index, layouts):
        self.Index = index
        self.SlideMaster = type("M", (), {"CustomLayouts": _Collection(layouts)})()


class _Slide:
    def __init__(self, layout, design):
        self.CustomLayout, self.Design, self.Shapes = layout, design, _Shapes()


class _Pres:
    def __init__(self):
        self.frame = _Layout("タイトルと罫線", ["Frame Line 1"])
        self.lead = _Layout("タイトルとリード")
        d1 = _Design(1, [_Layout("タイトル スライド"), self.frame, self.lead])
        d2 = _Design(2, [_Layout("タイトルとリード")])
        self.Designs = _Collection([d1, d2])
        self.Slides = _Collection([
            _Slide(d1.SlideMaster.CustomLayouts(1), d1),
            _Slide(self.frame, d1),
            _Slide(self.frame, d1),
            _Slide(self.lead, d1),
        ])


@pytest.fixture
def pres(monkeypatch):
    p = _Pres()
    monkeypatch.setattr(layout_target.ppt, "_get_pres_impl", lambda: p)
    return p


# ---------------------------------------------------------------------------
# Arguments
# ---------------------------------------------------------------------------
class TestArguments:
    def test_a_layout_takes_the_place_of_a_slide(self):
        m = AddLineInput(layout_name="タイトルと罫線", begin_x=36, begin_y=68,
                         end_x=924, end_y=68)
        assert (m.slide_index, m.layout_name, m.design_index) == (None, "タイトルと罫線", None)

    def test_neither_is_refused(self):
        with pytest.raises(ValidationError, match="slide_index for a slide, or layout_name"):
            ShapeIdentifierInput(shape_name="a")

    def test_both_are_refused(self):
        with pytest.raises(ValidationError, match="not both"):
            SetFillInput(slide_index=2, layout_name="タイトルと罫線",
                         shape_name_or_index="a", fill_type="none")

    def test_design_index_without_a_layout_is_refused(self):
        with pytest.raises(ValidationError, match="leave it out for a slide"):
            FormatTextInput(slide_index=2, design_index=1, shape_name_or_index="a", bold=True)

    def test_a_slide_still_works_as_before(self):
        m = AddShapeInput(slide_index=3, shape_type="rectangle", left=0, top=0,
                          width=10, height=10)
        assert m.layout_name is None


# ---------------------------------------------------------------------------
# Finding the layout
# ---------------------------------------------------------------------------
class TestFindLayout:
    def test_found_by_its_exact_name(self, pres):
        layout, design = layout_target.find_layout(pres, "タイトルと罫線", None)
        assert (layout, design) == (pres.frame, 1)

    def test_an_unknown_name_lists_the_layouts(self, pres):
        with pytest.raises(ValueError) as err:
            layout_target.find_layout(pres, "タイトルのみ", None)
        assert "design 1: タイトル スライド, タイトルと罫線, タイトルとリード" in str(err.value)
        assert "ppt_add_layout" in str(err.value)

    def test_a_name_in_two_designs_asks_which(self, pres):
        with pytest.raises(ValueError, match="Say which with design_index"):
            layout_target.find_layout(pres, "タイトルとリード", None)
        assert layout_target.find_layout(pres, "タイトルとリード", 1) == (pres.lead, 1)

    def test_a_design_past_the_last_is_refused(self, pres):
        with pytest.raises(ValueError, match="out of range"):
            layout_target.find_layout(pres, "タイトルと罫線", 3)

    def test_a_slide_or_a_layout(self, pres):
        assert layout_target.target_of(pres, None, "タイトルと罫線", None) is pres.frame
        assert layout_target.target_of(pres, 2, None, None) is pres.Slides(2)


# ---------------------------------------------------------------------------
# What an edit on a layout says
# ---------------------------------------------------------------------------
class TestReach:
    def test_the_slides_that_show_it_are_named(self, pres):
        result = layout_target.layout_reach({"success": True}, "タイトルと罫線", None)
        assert result["slides_on_layout"] == [2, 3]
        assert result["design_index"] == 1
        assert "ppt_check_layout on a slide" in result["note"]
        assert "(slide 2)" in result["note"]

    def test_a_layout_no_slide_follows_says_so(self, pres):
        result = layout_target.layout_reach({}, "タイトルとリード", 2)
        assert result["slides_on_layout"] == []
        assert "ppt_add_slide layout_name" in result["note"]

    def test_the_decorator_leaves_a_slide_edit_alone(self, pres):
        @layout_target.reaches_layout
        def impl(slide_index, layout_name=None, design_index=None):
            return {"success": True}

        assert impl(2) == {"success": True}
        assert impl(None, "タイトルと罫線")["slides_on_layout"] == [2, 3]

    def test_the_decorator_leaves_an_error_alone(self, pres):
        @layout_target.reaches_layout
        def impl(slide_index, layout_name=None, design_index=None):
            return {"error": "no"}

        assert impl(None, "タイトルと罫線") == {"error": "no", "layout_name": "タイトルと罫線"}
        assert impl(2) == {"error": "no"}

    def test_a_missing_shape_says_the_layout_was_searched(self, pres):
        from ppt_com.shape_lookup import ShapeNotFound

        @layout_target.reaches_layout
        def impl(slide_index, layout_name=None, design_index=None):
            raise ShapeNotFound("Shape 'Band' not found on slide")

        with pytest.raises(ShapeNotFound) as err:
            impl(None, "タイトルと罫線")
        assert "on the layout 'タイトルと罫線', not on a slide" in str(err.value)
        assert "ppt_list_shapes with layout_name" in str(err.value)
        with pytest.raises(ShapeNotFound) as err:
            impl(2)
        assert str(err.value) == "Shape 'Band' not found on slide"


# ---------------------------------------------------------------------------
# macOS
# ---------------------------------------------------------------------------
LAYOUT_ROUTED = [
    ("ppt_com.shapes", "_add_shape_impl"), ("ppt_com.shapes", "_add_textbox_impl"),
    ("ppt_com.shapes", "_add_picture_impl"), ("ppt_com.shapes", "_add_line_impl"),
    ("ppt_com.shapes", "_list_shapes_impl"), ("ppt_com.shapes", "_get_shape_info_impl"),
    ("ppt_com.shapes", "_update_many_impl"), ("ppt_com.shapes", "_update_shape_impl"),
    ("ppt_com.shapes", "_delete_shape_impl"), ("ppt_com.shapes", "_duplicate_shape_impl"),
    ("ppt_com.shapes", "_set_zorder_impl"), ("ppt_com.formatting", "_set_fill_impl"),
    ("ppt_com.formatting", "_set_line_impl"), ("ppt_com.text", "_format_text_impl"),
]


@pytest.mark.parametrize("key", LAYOUT_ROUTED, ids=lambda k: k[1])
def test_the_mac_takes_the_vba_route_for_a_layout(key):
    condition = routes.ROUTES[key]
    assert condition({"layout_name": "タイトルと罫線", "slide_index": None})


def test_a_slide_keeps_its_own_route():
    assert not routes.ROUTES[("ppt_com.shapes", "_add_line_impl")]({"slide_index": 2})


@pytest.mark.parametrize("module, impl, args", [
    ("shapes", "_add_line_impl", (None, 36, 68, 924, 68, "front")),
    ("shapes", "_delete_shape_impl", (None, "Frame Line 1", None)),
    ("formatting", "_set_fill_impl", (None, "a", "none", None, None, None, None, None)),
    ("text", "_format_text_impl", (None, "a", None, None, None, True, None, None,
                                   None, None, None, None)),
])
def test_without_vba_the_mac_refuses_layout_name(module, impl, args):
    import importlib

    pytest.importorskip("appscript")
    mac = importlib.import_module(f"ppt_mac.{module}")
    result = getattr(mac, impl)(*args, "タイトルと罫線", None)
    assert "layout_name" in result["error"]
    assert any("VBA add-in" in a for a in result["alternatives"])


# ---------------------------------------------------------------------------
# COM
# ---------------------------------------------------------------------------
@windows_only
class TestCom:
    @pytest.fixture
    def com(self, pres, monkeypatch):
        from ppt_com import shapes

        monkeypatch.setattr(shapes.ppt, "_get_pres_impl", lambda: pres)
        monkeypatch.setattr(shapes.ppt, "_get_app_impl", lambda: None)
        monkeypatch.setattr(shapes, "goto_slide", lambda *a, **k: pytest.fail("moved the window"))
        return shapes

    def test_a_line_is_drawn_on_the_layout(self, com, pres):
        result = com._add_line_impl(None, 36, 68, 924, 68, "front", "タイトルと罫線", None)
        assert pres.frame.Shapes.Count == 2
        assert pres.frame.Shapes(2).line == (36, 68, 924, 68)
        assert pres.Slides(2).Shapes.Count == 0
        assert result["slides_on_layout"] == [2, 3]

    def test_a_layout_shape_is_deleted(self, com, pres):
        result = com._delete_shape_impl(None, "Frame Line 1", None, "タイトルと罫線", None)
        assert result["deleted"] == "Frame Line 1"
        assert pres.frame.Shapes.Count == 0

    def test_a_copy_on_a_layout_gets_its_own_name(self, com, pres):
        result = com._duplicate_shape_impl(None, "Frame Line 1", None, "タイトルと罫線", None)
        assert result["new_shape_name"] == "Frame Line 2"
        assert [x.Name for x in pres.frame.Shapes.items] == ["Frame Line 1", "Frame Line 2"]


def test_own_name_counts_past_the_names_taken():
    from ppt_com.shapes import _give_own_name

    shapes = _Shapes(["Edge Band", "Edge Band 2", "Edge Band"])
    slide = type("S", (), {"Shapes": shapes})()
    _give_own_name(slide, shapes(3))
    assert [x.Name for x in shapes.items] == ["Edge Band", "Edge Band 2", "Edge Band 3"]
    _give_own_name(slide, shapes(3))
    assert shapes(3).Name == "Edge Band 3"


@pytest.mark.parametrize("impl", ["_list_layouts_impl", "_list_designs_impl"])
def test_the_mac_lists_layouts_through_vba(impl):
    """Apple Events name no layout and miss the ones ppt_add_layout made."""
    assert routes.ROUTES[("ppt_com.placeholders", impl)] is routes.ALWAYS


def test_the_mac_sets_alt_text_through_vba():
    """Apple Events have no alt text; VBA's AlternativeText is saved."""
    condition = routes.ROUTES[("ppt_com.shapes", "_update_shape_impl")]
    assert condition({"slide_index": 2, "alt_text": "Our team"})
    assert not condition({"slide_index": 2, "left": 10})


def test_an_icon_with_alt_text_is_refused_without_the_add_in(monkeypatch):
    pytest.importorskip("appscript")
    from backend import vba
    from ppt_mac import advanced_ops

    monkeypatch.setattr(vba, "unavailable_reason", lambda: "no add-in here")
    monkeypatch.setattr(advanced_ops.ppt, "_get_app_impl",
                        lambda: pytest.fail("touched PowerPoint"))
    result = advanced_ops._add_svg_icon_impl(1, "receipt_long", 0, 0, 64, 64, "accent1",
                                             "rounded", True, "front", "レシート")
    assert "alt_text" in result["error"]
    assert "no add-in here" in result["reason"]
