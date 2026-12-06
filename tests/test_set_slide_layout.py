"""ppt_set_slide_layout: putting an existing slide on another layout in place.

Before this tool there was no way to change a slide's layout at all, only to
add a new slide on one, so a model asked to "switch this slide to Title Only"
deleted and rebuilt it. These tests cover the argument checks, the account of
placeholders a layout change leaves over, the Mac's route choice, and both
implementations against stand-ins: the COM one on Windows, the Apple Event
one on macOS.
"""

import sys
import types

import pytest
from pydantic import ValidationError

sys.path.insert(0, "src")

from backend.vba import routes  # noqa: E402
from ppt_com import slides  # noqa: E402
from ppt_com.slides import (  # noqa: E402
    SetSlideLayoutInput,
    layout_change_warning,
    placeholders_left_over,
)

windows_only = pytest.mark.skipif(
    sys.platform != "win32", reason="drives the COM implementation through fakes")
macos_only = pytest.mark.skipif(
    sys.platform != "darwin", reason="the Apple Event backend needs appscript")


# ---------------------------------------------------------------------------
# Arguments
# ---------------------------------------------------------------------------
class TestArguments:
    def test_one_slide_and_a_layout_name(self):
        m = SetSlideLayoutInput(slide_index=2, layout_name="Title Only")
        assert (m.slide_index, m.layout_name) == (2, "Title Only")

    def test_a_name_in_layout_moves_to_layout_name(self):
        m = SetSlideLayoutInput(slide_index=2, layout="title_only")
        assert (m.layout, m.layout_name) == (None, "title_only")

    def test_a_numeric_string_is_the_constant(self):
        assert SetSlideLayoutInput(slide_index=1, layout="11").layout == 11

    def test_several_slides(self):
        assert SetSlideLayoutInput(slide_indices=[1, 3], like_slide_index=2).slide_indices == [1, 3]

    def test_a_layout_is_required(self):
        # No default: a slide quietly put on 'blank' would look emptied.
        with pytest.raises(ValidationError, match="exactly one of layout, layout_name or like_slide_index"):
            SetSlideLayoutInput(slide_index=2)

    def test_only_one_layout(self):
        with pytest.raises(ValidationError, match="exactly one of layout"):
            SetSlideLayoutInput(slide_index=2, layout=11, like_slide_index=1)

    def test_one_way_of_naming_the_slides(self):
        with pytest.raises(ValidationError, match="slide_index or slide_indices"):
            SetSlideLayoutInput(layout_name="blank")
        with pytest.raises(ValidationError, match="slide_index or slide_indices"):
            SetSlideLayoutInput(slide_index=1, slide_indices=[2], layout_name="blank")

    def test_indices_are_one_based_and_not_repeated(self):
        with pytest.raises(ValidationError):
            SetSlideLayoutInput(slide_index=0, layout_name="blank")
        with pytest.raises(ValidationError, match="1-based"):
            SetSlideLayoutInput(slide_indices=[0, 1], layout_name="blank")
        with pytest.raises(ValidationError, match="more than once"):
            SetSlideLayoutInput(slide_indices=[2, 2], layout_name="blank")

    def test_design_index_goes_with_layout_name(self):
        with pytest.raises(ValidationError, match="design_index only applies"):
            SetSlideLayoutInput(slide_index=1, layout=11, design_index=2)

    def test_an_empty_layout_is_refused(self):
        with pytest.raises(ValidationError, match="layout is empty"):
            SetSlideLayoutInput(slide_index=1, layout="  ")


def test_out_of_range_slides_are_refused_before_any_write():
    assert slides._target_slides(3, None, [1, 3]) == [1, 3]
    with pytest.raises(ValueError, match="Slide index 4, 5 out of range"):
        slides._target_slides(3, None, [1, 4, 5])


# ---------------------------------------------------------------------------
# Placeholders the new layout has no place for
# ---------------------------------------------------------------------------
class TestPlaceholdersLeftOver:
    def test_a_filled_body_on_a_title_only_layout_is_left_over(self):
        left = placeholders_left_over(
            [("Title 1", 1, True), ("Content 2", 7, True)], [1])
        assert left == [{"family": "content", "extra": 1,
                         "placeholders": ["Content 2"], "layout_offers": 0}]

    def test_a_body_moved_into_a_content_placeholder_is_not(self):
        # Text placeholders and content placeholders fill the same role.
        assert placeholders_left_over(
            [("Title 1", 1, True), ("Text 2", 2, True)], [1, 7]) == []

    def test_a_center_title_counts_as_a_title(self):
        assert placeholders_left_over([("Title 1", 3, True)], [1]) == []

    def test_empty_placeholders_and_footers_do_not_count(self):
        assert placeholders_left_over(
            [("Title 1", 1, True), ("Text 2", 2, False), ("Footer", 15, True),
             ("Number", 13, True)], [1]) == []

    def test_a_blank_layout_leaves_everything_filled(self):
        left = placeholders_left_over([("Title 1", 1, True), ("Text 2", 2, True)], [])
        assert {entry["family"] for entry in left} == {"title", "content"}

    def test_the_warning_names_slide_and_shapes_and_the_fix(self):
        warning = layout_change_warning([
            {"slide_index": 4, "placeholders_left_over": placeholders_left_over(
                [("Title 1", 1, True), ("Content 2", 7, True)], [1])},
            {"slide_index": 5},
        ])
        assert "slide 4" in warning and "Content 2" in warning
        assert "ppt_delete_shape" in warning and "slide 5" not in warning
        assert layout_change_warning([{"slide_index": 1}]) is None

    def test_with_nowhere_to_move_it_the_warning_does_not_say_move(self):
        # A blank layout offers no body: the text has nowhere to go.
        warning = layout_change_warning([{"slide_index": 2, "placeholders_left_over":
                                          placeholders_left_over([("Content 2", 7, True)], [])}])
        assert "has no placeholder of that kind" in warning and "pick a layout" in warning


# ---------------------------------------------------------------------------
# The Mac's route
# ---------------------------------------------------------------------------
class TestRoute:
    def test_a_templates_own_layout_goes_through_vba(self):
        assert routes.template_layout({"layout_name": "Agenda with Photo"})
        assert routes.template_layout({"layout_name": "タイトルのみ"})
        assert routes.template_layout({"like_slide_index": 3})
        # A design named is a template's layout even under a friendly name.
        assert routes.template_layout({"layout_name": "Title Only", "design_index": 2})

    def test_a_built_in_layout_stays_on_apple_events(self):
        assert not routes.template_layout({"layout_name": "title_only"})
        # A friendly name is matched with spaces for underscores, as
        # ppt_add_slide matches it.
        assert not routes.template_layout({"layout_name": "Title Only"})
        assert not routes.template_layout({"layout_name": "Two Column Text"})
        assert not routes.template_layout({"layout": 11})

    def test_it_is_in_the_table(self):
        assert routes.ROUTES[("ppt_com.slides", "_set_slide_layout_impl")] is routes.template_layout


# ---------------------------------------------------------------------------
# Windows: the COM implementation
# ---------------------------------------------------------------------------
class _Coll:
    def __init__(self, items):
        self._items = items

    @property
    def Count(self):
        return len(self._items)

    def __call__(self, i):
        return self._items[i - 1]


def _placeholder(name, kind, text=""):
    return types.SimpleNamespace(
        Name=name, Type=14, PlaceholderFormat=types.SimpleNamespace(Type=kind), HasTextFrame=True,
        TextFrame=types.SimpleNamespace(HasText=bool(text)))


class _Shapes(_Coll):
    """A slide's Shapes. On a real deck a placeholder the layout has no place
    for drops out of Placeholders and stays in Shapes, so the fake's
    Placeholders answers nothing: what reads it sees no left-over."""

    Placeholders = _Coll([])


class _Layout:
    def __init__(self, name, kinds, constant):
        self.Name = name
        self.constant = constant
        self.Shapes = types.SimpleNamespace(
            Placeholders=_Coll([_placeholder(f"{name} {i}", k) for i, k in enumerate(kinds)]))


class _ComSlide:
    def __init__(self, slide_id, layout, design, placeholders):
        self.SlideID = slide_id
        self._layout = layout
        self.Design = design
        self.Shapes = _Shapes(placeholders)
        self.layouts_by_constant = {}

    @property
    def CustomLayout(self):
        return self._layout

    @CustomLayout.setter
    def CustomLayout(self, layout):
        self._layout = layout

    @property
    def Layout(self):
        return self._layout.constant

    @Layout.setter
    def Layout(self, constant):
        self._layout = self.layouts_by_constant[constant]


@pytest.fixture
def com_deck(monkeypatch):
    title_only = _Layout("Title Only", [1], 11)
    content = _Layout("Title and Content", [1, 7], 16)
    blank = _Layout("Blank", [], 12)
    other_title_only = _Layout("Title Only", [1], 11)
    # A template's own layout, in both designs: a name no friendly key
    # covers, so it is looked up by name.
    agenda = _Layout("Agenda", [1, 2], 32)
    other_agenda = _Layout("Agenda", [1, 2], 32)
    design_a = types.SimpleNamespace(
        Name="Design A", SlideMaster=types.SimpleNamespace(
            Name="Master A", CustomLayouts=_Coll([content, title_only, blank, agenda])))
    design_b = types.SimpleNamespace(
        Name="Design B", SlideMaster=types.SimpleNamespace(
            Name="Master B", CustomLayouts=_Coll([other_title_only, other_agenda])))
    deck = types.SimpleNamespace(
        Designs=_Coll([design_a, design_b]), SlideMaster=design_a.SlideMaster)
    made = [
        _ComSlide(256, content, design_a, [_placeholder("Title 1", 1, "Hi"),
                                           _placeholder("Content 2", 7, "Body"),
                                           types.SimpleNamespace(Name="Arrow 3", Type=1)]),
        _ComSlide(257, content, design_b, [_placeholder("Title 1", 1, "Two")]),
        _ComSlide(258, blank, design_a, []),
    ]
    for slide in made:
        slide.layouts_by_constant = {11: title_only, 12: blank, 16: content}
    deck.Slides = _Coll(made)
    deck.layouts = types.SimpleNamespace(title_only=title_only, other=other_title_only,
                                         agenda=agenda, other_agenda=other_agenda,
                                         blank=blank, content=content)
    monkeypatch.setattr(slides.ppt, "_get_app_impl", lambda: object(), raising=False)
    monkeypatch.setattr(slides, "_resolve_presentation", lambda app: deck)
    monkeypatch.setattr(slides, "nav_goto_slide", lambda app, index: None)
    return deck


@windows_only
class TestComImplementation:
    def test_a_layout_by_name_is_applied_and_read_back(self, com_deck):
        result = slides._set_slide_layout_impl(1, None, None, "Title Only", None, None)
        assert com_deck.Slides(1).CustomLayout is com_deck.layouts.title_only
        assert result["success"] is True
        entry = result["slides"][0]
        assert (entry["layout_before"], entry["layout_name"]) == ("Title and Content", "Title Only")
        # The body had text and Title Only has no place for it.
        assert entry["placeholders_left_over"][0]["placeholders"] == ["Content 2"]
        assert "Content 2" in result["warnings"][0]

    def test_an_ambiguous_name_prefers_the_slides_own_design(self, com_deck):
        # "Title Only" is a friendly name and goes by type; "Agenda" goes by
        # name, and slide 2 is on design B.
        result = slides._set_slide_layout_impl(2, None, None, "Agenda", None, None)
        assert com_deck.Slides(2).CustomLayout is com_deck.layouts.other_agenda
        assert result["layout_ambiguous"] is True

    def test_a_design_named_is_used_even_for_a_friendly_name(self, com_deck):
        # 'Title Only' is an English template's name and a friendly name too.
        slides._set_slide_layout_impl(1, None, None, "Title Only", 2, None)
        assert com_deck.Slides(1).CustomLayout is com_deck.layouts.other

    def test_add_slide_with_a_design_named_uses_that_design_too(self, com_deck):
        added = []

        def add_slide(Index, pCustomLayout):
            slide = _ComSlide(300, pCustomLayout, None, [])
            slide.SlideIndex = Index
            com_deck.Slides._items.insert(Index - 1, slide)
            added.append(slide)
            return slide

        com_deck.Slides.AddSlide = add_slide
        result = slides._add_slide_impl(None, None, "Title Only", 2)
        assert added[0].CustomLayout is com_deck.layouts.other
        assert result["design_name"] == "Design B"

    def test_like_slide_index_takes_that_slides_layout(self, com_deck):
        slides._set_slide_layout_impl(None, [1, 2], None, None, None, 3)
        assert com_deck.Slides(1).CustomLayout is com_deck.layouts.blank
        assert com_deck.Slides(2).CustomLayout is com_deck.layouts.blank

    def test_a_friendly_name_sets_the_built_in_type(self, com_deck):
        result = slides._set_slide_layout_impl(3, None, None, "title_only", None, None)
        assert com_deck.Slides(3).Layout == 11
        assert result["slides"][0]["layout_name"] == "Title Only"

    def test_an_unknown_name_changes_nothing_and_lists_the_layouts(self, com_deck):
        with pytest.raises(ValueError, match="not found.*Title and Content"):
            slides._set_slide_layout_impl(1, None, None, "Nope", None, None)
        assert com_deck.Slides(1).CustomLayout is com_deck.layouts.content

    def test_a_bad_index_changes_nothing(self, com_deck):
        with pytest.raises(ValueError, match="out of range"):
            slides._set_slide_layout_impl(None, [1, 9], None, "blank", None, None)
        assert com_deck.Slides(1).CustomLayout is com_deck.layouts.content


# ---------------------------------------------------------------------------
# macOS: the Apple Event implementation
# ---------------------------------------------------------------------------
@macos_only
class TestAppleEventImplementation:
    @pytest.fixture
    def mac(self, monkeypatch):
        from appscript import k

        from ppt_mac import slides as mac

        class Slide:
            def __init__(self, slide_id, layout, placeholders):
                self.id, self.value, self.placeholders = slide_id, layout, placeholders
                outer = self

                class Layout:
                    def __call__(self):
                        return outer.value

                    def set(self, value):
                        outer.value = value
                self.layout = Layout()

            def slide_ID(self):
                return self.id

        deck = types.SimpleNamespace(slides={
            1: Slide(256, k.slide_layout_text_slide, [("Title 1", 1, True), ("Text 2", 2, True)]),
            2: Slide(257, k.slide_layout_title_only, [("Title 1", 1, True)]),
        })
        monkeypatch.setattr(mac.ppt, "_get_app_impl", lambda: object())
        monkeypatch.setattr(mac, "_resolve_presentation", lambda app: deck)
        monkeypatch.setattr(mac, "_slide_count", lambda pres: len(pres.slides))
        monkeypatch.setattr(mac, "nav_goto_slide", lambda app, index: None)
        monkeypatch.setattr(mac, "_ae_slide_placeholders", lambda slide: slide.placeholders)
        return mac, deck, k

    def test_a_built_in_layout_is_set_and_read_back(self, mac):
        impl, deck, k = mac
        result = impl._set_slide_layout_impl(None, [1, 2], None, "two_column_text", None, None)
        assert deck.slides[1].value == k.slide_layout_two_column_text
        assert result["success"] is True and result["slides_changed"] == 2
        assert result["slides"][0]["layout_before"] == "text"
        assert result["slides"][0]["layout_before_type"] == 2
        assert result["slides"][0]["layout"] == 3
        assert "warnings" not in result

    def test_a_filled_body_on_title_only_is_reported(self, mac):
        impl, deck, _ = mac
        result = impl._set_slide_layout_impl(1, None, 11, None, None, None)
        assert result["slides"][0]["placeholders_left_over"][0]["placeholders"] == ["Text 2"]

    def test_a_write_that_did_not_land_is_an_error(self, mac):
        impl, deck, k = mac
        deck.slides[1].layout.set = lambda value: None
        result = impl._set_slide_layout_impl(1, None, None, "blank", None, None)
        assert result["success"] is False and "not on PpSlideLayout 12" in result["error"]

    def test_a_templates_own_layout_is_refused_without_writing(self, mac):
        impl, deck, k = mac
        for args in ((1, None, None, "タイトルのみ", None, None), (1, None, None, None, None, 2),
                     (1, None, None, "title_only", 2, None)):
            result = impl._set_slide_layout_impl(*args)
            assert "without the VBA add-in" in result["error"]
            assert result["alternatives"]
        assert deck.slides[1].value == k.slide_layout_text_slide
