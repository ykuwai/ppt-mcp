"""ppt_set_chart_data swaps a chart's data without Excel where it can (#299).

The chart is copied, its XML gets the new data, and it is pasted back as a
new shape holding it. What decides that, what
the copy takes over, and what happens when it cannot, are checked here against
stand-ins for PowerPoint. The live checks are in the PR.
"""

import sys
from pathlib import Path
from types import SimpleNamespace
import xml.etree.ElementTree as ET

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="drives the COM impls, which macOS replaces with its own")

CATS = ["A", "B"]
SERIES = [{"name": "S", "values": [1, 2]}]


class Tags:
    def __init__(self, pairs=()):
        self.pairs = list(pairs)

    @property
    def Count(self):
        return len(self.pairs)

    def Name(self, i):
        return self.pairs[i - 1][0]

    def Value(self, i):
        return self.pairs[i - 1][1]

    def Add(self, name, value):
        self.pairs = [p for p in self.pairs if p[0] != name] + [(name, value)]


class Action:
    def __init__(self, action=0, address="", sub=""):
        self.Action = action
        self.Hyperlink = SimpleNamespace(Address=address, SubAddress=sub)


def chart_shape(name="Chart 1", shape_id=3, z=2, chart_type=51, **extra):
    shape = SimpleNamespace(
        Name=name, Id=shape_id, ZOrderPosition=z, Type=3, Child=0, HasChart=True, Connector=0,
        Left=10.0, Top=20.0, Width=300.0, Height=200.0, Rotation=0.0, Visible=-1,
        LockAspectRatio=0, AlternativeText="", Title="", Tags=Tags(),
        Chart=SimpleNamespace(ChartType=chart_type, ChartData=SimpleNamespace(IsLinked=False)),
    )
    actions = {1: Action(), 2: Action()}
    shape.ActionSettings = lambda i: actions[i]
    for key, value in extra.items():
        setattr(shape, key, value)
    return shape


class Sequence:
    def __init__(self, shapes=()):
        self.effects = [SimpleNamespace(Shape=s, Timing=SimpleNamespace(TriggerShape=None))
                        for s in shapes]

    @property
    def Count(self):
        return len(self.effects)

    def __call__(self, i):
        return self.effects[i - 1]


def group_of(items, shape_id=9, name="Panel"):
    """A top-level group of ``items``, as COM lists them: every leaf."""
    group = SimpleNamespace(Id=shape_id, Name=name, Type=6, Connector=0, Child=0)
    group.GroupItems = type("Items", (), {
        "Count": property(lambda self: len(items)),
        "__call__": lambda self, i: items[i - 1]})()
    return group


def slide_with(shapes, animated=(), interactive=(), comments=0):
    sequences = [Sequence(interactive)] if interactive else []
    slide = SimpleNamespace(
        TimeLine=SimpleNamespace(
            MainSequence=Sequence(animated),
            InteractiveSequences=type("I", (), {
                "Count": len(sequences), "__call__": lambda self, i: sequences[i - 1]})()),
        Comments=SimpleNamespace(Count=comments),
    )
    slide.Shapes = type("Shapes", (), {
        "Count": property(lambda self: len(shapes)),
        "__call__": lambda self, i: shapes[i - 1]})()
    return slide


@pytest.fixture
def charts():
    from ppt_com import charts as module

    return module


class TestWhenExcelIsStillNeeded:
    def test_a_plain_chart_needs_none(self, charts):
        shape = chart_shape()
        assert charts._excel_needed(slide_with([shape]), shape) is None

    @pytest.mark.parametrize("chart_type, needed", [
        (51, False), (5, False), (-4120, False), (4, False), (1, False), (-4151, False),
        (-4169, False), (74, False), (15, False), (87, False), (54, False), (-4102, False),
        (-4100, False), (60, False), (-4098, False), (70, False), (68, False),
        (99, False), (92, False), (112, False), (84, False), (86, False),
        (83, False), (85, False),
        (88, False), (89, False), (90, False), (91, False), (118, True),
    ])
    def test_only_unknown_types_do(self, charts, chart_type, needed):
        """Swapping rewrites the chart's own series, so it needs no template.
        Filled surfaces keep their band formats in the copy, and a stock
        chart's series keep their places (#323); a type not listed, such as
        the Office 2016 kinds, still goes through Excel."""
        shape = chart_shape(chart_type=chart_type)
        assert (charts._excel_needed(slide_with([shape]), shape) is not None) is needed

    @pytest.mark.parametrize("own_type, series_types, needed", [
        (-4111, (51, 51, 4), False),     # columns and a line
        (51, (51, 65), False),
        (-4111, (51, 88), False),        # a stock series: its plot keeps its places
        (-4111, (51, 51), True),         # one type only, and that unknown
    ])
    def test_a_combo_chart_by_the_types_of_its_series(self, charts, own_type, series_types, needed):
        """What a combo chart answers for its own type says nothing of what it holds."""
        shape = chart_shape(chart_type=own_type)
        each = [SimpleNamespace(ChartType=t) for t in series_types]
        shape.Chart.SeriesCollection = lambda i=None: (
            SimpleNamespace(Count=len(each)) if i is None else each[i - 1])
        assert (charts._excel_needed(slide_with([shape]), shape) is not None) is needed

    def test_linked_data(self, charts):
        shape = chart_shape()
        shape.Chart.ChartData.IsLinked = True
        assert "linked" in charts._excel_needed(slide_with([shape]), shape)

    def test_a_placeholder_chart_needs_none(self, charts, monkeypatch):
        """Its copy is pasted back into the placeholder (#323)."""
        monkeypatch.setattr(charts.ppt, "_get_target_window_impl", lambda: object())
        placeholder = chart_shape(Type=14)
        assert charts._excel_needed(slide_with([placeholder]), placeholder) is None

    def test_an_animated_placeholder_chart_needs_none(self, charts, monkeypatch):
        """Its effects wait on a stand-in while it leaves the placeholder."""
        monkeypatch.setattr(charts.ppt, "_get_target_window_impl", lambda: object())
        placeholder = chart_shape(Type=14)
        assert charts._excel_needed(slide_with([placeholder], animated=[placeholder]), placeholder) is None

    def test_a_placeholder_chart_in_a_deck_without_a_window_needs_excel(self, charts, monkeypatch):
        monkeypatch.setattr(charts.ppt, "_get_target_window_impl", lambda: None)
        placeholder = chart_shape(Type=14)
        reason = charts._excel_needed(slide_with([placeholder]), placeholder)
        assert reason == "it fills a placeholder, and the deck has no window to paste into it"

    def test_a_grouped_chart_needs_none(self, charts):
        """The whole group is copied and pasted back."""
        chart = chart_shape(Child=-1, shape_id=3)
        box = SimpleNamespace(Id=4, Type=1, Connector=0, Child=-1, Name="Box")
        group = group_of([chart, box])
        assert charts._excel_needed(slide_with([group]), chart) is None

    def test_a_connector_inside_the_group_comes_along(self, charts):
        chart = chart_shape(Child=-1, shape_id=3)
        ends = SimpleNamespace(BeginConnected=-1, BeginConnectedShape=chart, EndConnected=0)
        inside = SimpleNamespace(Id=5, Type=1, Connector=-1, ConnectorFormat=ends, Child=-1)
        group = group_of([chart, inside])
        assert charts._excel_needed(slide_with([group]), chart) is None

    def test_a_connector_outside_glued_to_the_group_needs_none(self, charts):
        """It is glued again to the same item in the group's copy."""
        chart = chart_shape(Child=-1, shape_id=3)
        box = SimpleNamespace(Id=4, Type=1, Connector=0, Child=-1, Name="Box")
        ends = SimpleNamespace(BeginConnected=-1, BeginConnectedShape=box, EndConnected=0)
        outside = SimpleNamespace(Id=8, Type=1, Connector=-1, ConnectorFormat=ends, Child=0)
        group = group_of([chart, box])
        assert charts._excel_needed(slide_with([group, outside]), chart) is None

    def test_animations_and_connectors_no_longer_need_it(self, charts):
        """They are handed to the copy (#343)."""
        shape = chart_shape()
        assert charts._excel_needed(slide_with([shape], animated=[shape]), shape) is None
        assert charts._excel_needed(slide_with([shape], interactive=[shape]), shape) is None
        ends = SimpleNamespace(BeginConnected=-1, BeginConnectedShape=shape, EndConnected=0)
        connector = SimpleNamespace(Type=1, Connector=-1, ConnectorFormat=ends)
        assert charts._excel_needed(slide_with([shape, connector]), shape) is None

    def test_a_check_that_cannot_be_made_means_excel(self, charts):
        class Broken:
            Name = "Chart 1"

            @property
            def Chart(self):
                raise RuntimeError("busy")

        shape = Broken()
        reason = charts._excel_needed(slide_with([]), shape)
        assert reason.startswith("it could not be checked") and "busy" in reason

    def test_comments_anchored_elsewhere_need_none(self, charts, monkeypatch):
        """On the slide or on another shape: the swap leaves them as they are."""
        monkeypatch.setattr(charts, "_comment_anchors", lambda slide: {7})
        shape = chart_shape()
        assert charts._excel_needed(slide_with([shape], comments=2), shape) is None

    def test_a_comment_anchored_to_the_chart_needs_excel(self, charts, monkeypatch):
        monkeypatch.setattr(charts, "_comment_anchors", lambda slide: {3})
        shape = chart_shape(shape_id=3)
        reason = charts._excel_needed(slide_with([shape], comments=1), shape)
        assert reason == "a comment is anchored to it, and would be left on the old chart"

    def test_a_comment_on_another_item_of_its_group_needs_excel(self, charts, monkeypatch):
        """The whole group is replaced, so every item in it gets a new id."""
        monkeypatch.setattr(charts, "_comment_anchors", lambda slide: {4})
        chart = chart_shape(Child=-1, shape_id=3)
        box = SimpleNamespace(Id=4, Type=1, Connector=0, Child=-1, Name="Box")
        group = group_of([chart, box])
        assert "comment is anchored" in charts._excel_needed(slide_with([group], comments=1), chart)

    def test_comments_that_cannot_be_read_need_excel(self, charts, monkeypatch):
        monkeypatch.setattr(charts, "_comment_anchors", lambda slide: None)
        shape = chart_shape()
        assert "could not be saved aside" in charts._excel_needed(slide_with([shape], comments=1), shape)


class TestCarryingOver:
    def test_everything_is_carried(self, charts):
        old = chart_shape(AlternativeText="alt", Title="t", Rotation=5.0, Tags=Tags([("K", "V")]))
        old.ActionSettings(1).Action = 7
        old.ActionSettings(1).Hyperlink.Address = "https://example.com/"
        new = chart_shape(name="Chart 9", shape_id=8, Left=0.0, Top=0.0)
        assert charts._carry_over(charts._shape_state(old), new) == []
        assert charts._shape_state(new) == charts._shape_state(old)

    def test_what_does_not_take_is_named(self, charts):
        old = chart_shape(AlternativeText="alt")

        class Stubborn(SimpleNamespace):
            def __setattr__(self, name, value):
                if name in ("AlternativeText", "Name") and hasattr(self, name):
                    return
                super().__setattr__(name, value)

        base = chart_shape(name="Chart 9")
        new = Stubborn(**vars(base))
        failed = charts._carry_over(charts._shape_state(old), new)
        assert failed == ["AlternativeText", "Name"]


WORKBOOK = "clipboard/embeddings/Microsoft_Excel_Worksheet.xlsx"


def copied(chart_type=51, workbook=True, plots=1):
    """A package as PowerPoint copies a chart: with its workbook, by default."""
    from gvml import charts as gvml_charts
    from gvml import package

    xml = gvml_charts.chart_xml(chart_type)
    if plots > 1:
        # A second plot group, as a combo chart has.
        xml = xml.replace("</c:barChart>", "</c:barChart><c:lineChart><c:grouping val=\"standard\"/>"
                          "<c:varyColors val=\"0\"/><c:axId val=\"10\"/><c:axId val=\"20\"/></c:lineChart>")
    if workbook:
        xml = xml.replace("</c:chartSpace>", '<c:externalData r:id="rId9"><c:autoUpdate val="0"/>'
                          "</c:externalData></c:chartSpace>")
    raw = package.read(gvml_charts.chart_package("Chart 1", 0, 0, 100, 100, xml))
    if workbook:
        raw.parts[WORKBOOK] = b"xlsx"
        part = raw.chart_part()
        raw.parts[part.rsplit("/", 1)[0] + "/_rels/" + part.rsplit("/", 1)[1] + ".rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            'relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet.xlsx"/>'
            "</Relationships>").encode()
    return raw


def combo_xml():
    """A column series and a line series, one plot group each."""
    from gvml import charts as gvml_charts

    xml = gvml_charts.chart_xml(51)
    root = gvml_charts.load(xml.encode())
    c = "{%s}" % gvml_charts.NS_C
    area = root.find(f"{c}chart/{c}plotArea")
    bar = area.find(f"{c}barChart")
    sers = bar.findall(f"{c}ser")
    bar.remove(sers[2])
    moved = sers[1]
    bar.remove(moved)
    line = ET.fromstring(
        f'<c:lineChart xmlns:c="{gvml_charts.NS_C}"><c:grouping val="standard"/>'
        '<c:varyColors val="0"/><c:axId val="10"/><c:axId val="20"/></c:lineChart>')
    line.insert(2, moved)
    area.insert(list(area).index(bar) + 1, line)
    return gvml_charts.dump(root).decode("utf-8")


def replace(charts, monkeypatch, *, check=None, carry=None, fail_at=None, copy_z=4,
            colours=None, stuck=False, state=None, chart_type=51, package=None,
            categories=CATS, series=SERIES):
    import contextlib

    from gvml import package as gvml_package

    old = chart_shape(z=2, chart_type=chart_type)
    copy = chart_shape(name="Chart 1", shape_id=7, z=copy_z)
    copy.deleted = False
    copy.Delete = lambda: setattr(copy, "deleted", True)
    old.deleted = False

    def delete_old():
        old.deleted = True
        copy.ZOrderPosition -= 1  # everything above it moves down one

    old.Delete = delete_old

    steps = []

    def send_backward(how):
        steps.append(how)
        if len(steps) > 50:
            raise AssertionError("the stacking loop does not end")
        if not stuck:
            copy.ZOrderPosition -= 1

    copy.ZOrder = send_backward
    slide = slide_with([old, copy])
    seen = {"put": [], "pasted": False}

    def copied_package(shape):
        assert shape is old
        if fail_at == "copy":
            raise RuntimeError("Copying the chart put no Art::GVML ClipFormat on the clipboard")
        return package if package is not None else copied(chart_type)

    def paste_from(put, target):
        put()
        if fail_at == "paste back":
            raise RuntimeError("Could not paste the chart")
        seen["pasted"] = True
        return copy

    @contextlib.contextmanager
    def kept():
        yield []

    monkeypatch.setattr(charts, "_copied_package", copied_package)
    monkeypatch.setattr(charts, "_paste_from", paste_from)
    monkeypatch.setattr(charts, "kept_clipboard", kept)
    monkeypatch.setattr(charts.clipboard, "put", lambda fmt, raw: seen["put"].append(
        (fmt, gvml_package.read(raw))))
    monkeypatch.setattr(charts, "_check_chart_data", check or (lambda chart, c, s: (None, None)))
    if carry is not None:
        monkeypatch.setattr(charts, "_carry_over", carry)
    if state is not None:
        monkeypatch.setattr(charts, "_shape_state", state)
    shown = iter(colours or [[(1, 2)], [(1, 2)]])
    seen["lines"] = []
    monkeypatch.setattr(charts, "_series_colours",
                        lambda chart, lines=True: seen["lines"].append(lines) or next(shown))
    pres = SimpleNamespace(PageSetup=SimpleNamespace(SlideWidth=960, SlideHeight=540))
    run = lambda: charts._replace_chart_data("app", pres, slide, old, categories, series)  # noqa: E731
    return old, copy, seen, run


def stock_xml(volume=False):
    """A stock chart as AddChart2 writes one: a column plot of volume first
    when it has one, then the stock plot of high, low and close."""
    from gvml import charts as gvml_charts

    xml = gvml_charts.chart_xml(4)
    line = xml[xml.index("<c:lineChart>"):xml.index("</c:lineChart>") + len("</c:lineChart>")]
    sers = line[line.index("<c:ser>"):line.rindex("</c:ser>") + len("</c:ser>")]
    stock = line.replace("c:lineChart>", "c:stockChart>").replace('<c:grouping val="standard"/>', "")
    if volume:
        bar = ('<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>'
               '<c:varyColors val="0"/>' + sers[:sers.index("</c:ser>") + 8]
               + '<c:axId val="10"/><c:axId val="20"/></c:barChart>')
        stock = bar + stock
    return xml.replace(line, stock)


class TestReplacing:
    def test_the_copy_takes_the_old_chart_s_place(self, charts, monkeypatch):
        old, copy, seen, run = replace(charts, monkeypatch)
        new, warnings = run()
        assert new is copy and not copy.deleted
        assert old.deleted
        assert copy.ZOrderPosition == 2, "in the old chart's place in the stacking order"
        assert warnings == []

    def test_what_is_pasted_holds_the_new_data_and_no_workbook(self, charts, monkeypatch):
        from gvml import charts as gvml_charts

        old, copy, seen, run = replace(charts, monkeypatch)
        run()
        [(fmt, pasted)] = seen["put"]
        assert fmt == "Art::GVML ClipFormat"
        data = gvml_charts.read_chart(pasted.chart())
        assert data == {"categories": CATS, "series": [{"name": "S", "values": [1.0, 2.0]}]}
        assert gvml_charts.external_data_id(pasted.chart()) is None
        assert WORKBOOK not in pasted.parts, "the old workbook would say something else"

    @pytest.mark.parametrize("how, match", [
        ("check", "does not show the data"),
        ("carry", "could not carry over Name"),
        ("paste back", "Could not paste"),
        ("copy", "put no Art::GVML ClipFormat"),
    ])
    def test_a_copy_that_falls_short_is_removed_and_the_old_chart_kept(
            self, charts, monkeypatch, how, match):
        kwargs = {}
        if how == "check":
            kwargs["check"] = lambda chart, c, s: ("it has 0 categories, not 2", None)
        elif how == "carry":
            kwargs["carry"] = lambda state, shape: ["Name"]
        else:
            kwargs["fail_at"] = how
        old, copy, seen, run = replace(charts, monkeypatch, **kwargs)
        with pytest.raises(charts._NotCarried, match=match):
            run()
        assert not old.deleted
        assert copy.deleted is (how in ("check", "carry"))

    def test_animations_are_handed_over_before_the_old_chart_goes(self, charts, monkeypatch):
        calls = []
        carry = charts.animation_carry
        monkeypatch.setattr(carry, "animated", lambda slide, shape_id: True)
        monkeypatch.setattr(carry, "timeline", lambda slide, chart_id, leave_out=None, names=None: ["same"])
        monkeypatch.setattr(carry, "copy_animations", lambda slide, old, new: calls.append("copy"))
        monkeypatch.setattr(carry, "move_links", lambda slide, old, new, c, undo, ends_of=None: calls.append("links"))
        old, copy, seen, run = replace(charts, monkeypatch)
        new, warnings = run()
        assert calls == ["copy", "links"] and old.deleted and not copy.deleted

    def test_animations_that_did_not_come_over_leave_the_old_chart_as_it_was(
            self, charts, monkeypatch):
        """The copy goes, which takes its effects along, and what was pointed
        at it is pointed back first, while it is still there to point from."""
        events = []
        carry = charts.animation_carry
        timelines = iter([["before"], ["after"]])
        monkeypatch.setattr(carry, "animated", lambda slide, shape_id: True)
        monkeypatch.setattr(carry, "timeline", lambda slide, chart_id, leave_out=None, names=None: next(timelines))
        monkeypatch.setattr(carry, "copy_animations", lambda slide, old, new: None)
        monkeypatch.setattr(carry, "move_links",
                            lambda slide, old, new, c, undo, ends_of=None: undo.append(lambda: events.append("pointed back")))
        old, copy, seen, run = replace(charts, monkeypatch)
        copy.Delete = lambda: (events.append("copy deleted"), setattr(copy, "deleted", True))
        with pytest.raises(charts._NotCarried, match="animations did not come over"):
            run()
        assert events == ["pointed back", "copy deleted"]
        assert not old.deleted

    def test_links_that_cannot_be_pointed_back_leave_both_charts_and_say_so(
            self, charts, monkeypatch):
        carry = charts.animation_carry
        timelines = iter([["before"], ["after"]])
        monkeypatch.setattr(carry, "animated", lambda slide, shape_id: True)
        monkeypatch.setattr(carry, "timeline", lambda slide, chart_id, leave_out=None, names=None: next(timelines))
        monkeypatch.setattr(carry, "copy_animations", lambda slide, old, new: None)

        def stuck():
            raise RuntimeError("busy")

        monkeypatch.setattr(carry, "move_links", lambda slide, old, new, c, undo, ends_of=None: undo.append(stuck))
        old, copy, seen, run = replace(charts, monkeypatch)
        with pytest.raises(RuntimeError, match=r"could not all be pointed back \(busy\)"):
            run()
        assert not old.deleted and not copy.deleted

    def test_links_that_fail_halfway_are_pointed_back(self, charts, monkeypatch):
        events = []
        carry = charts.animation_carry
        monkeypatch.setattr(carry, "animated", lambda slide, shape_id: False)

        def halfway(slide, old, new, c, undo, ends_of=None):
            undo.append(lambda: events.append("pointed back"))
            raise RuntimeError("the second connector would not move")

        monkeypatch.setattr(carry, "move_links", halfway)
        old, copy, seen, run = replace(charts, monkeypatch)
        with pytest.raises(charts._NotCarried, match="second connector"):
            run()
        assert events == ["pointed back"] and copy.deleted and not old.deleted

    def test_an_old_chart_that_will_not_go_gets_its_links_back(self, charts, monkeypatch):
        events = []
        carry = charts.animation_carry
        monkeypatch.setattr(carry, "animated", lambda slide, shape_id: False)
        monkeypatch.setattr(carry, "move_links",
                            lambda slide, old, new, c, undo, ends_of=None: undo.append(lambda: events.append("pointed back")))
        old, copy, seen, run = replace(charts, monkeypatch)

        def refuse():
            raise RuntimeError("locked")

        old.Delete = refuse
        copy.Delete = lambda: (events.append("copy deleted"), setattr(copy, "deleted", True))
        with pytest.raises(charts._NotCarried, match="could not be removed"):
            run()
        assert events == ["pointed back", "copy deleted"]

    def test_data_that_does_not_fit_the_chart_leaves_it_as_it_was(self, charts, monkeypatch):
        """A scatter chart given labels for x, say: Excel then, as before."""
        old, copy, seen, run = replace(charts, monkeypatch, chart_type=-4169)
        with pytest.raises(charts._NotCarried, match="'A' is not a number"):
            run()
        assert not old.deleted and not copy.deleted and not seen["pasted"], "nothing was pasted back"

    def test_a_bubble_chart_needs_its_sizes(self, charts, monkeypatch):
        old, copy, seen, run = replace(charts, monkeypatch, chart_type=15, categories=["1", "2"])
        with pytest.raises(charts._NotCarried, match="no sizes for its bubbles"):
            run()
        assert not old.deleted and not seen["pasted"]

    def test_a_bubble_chart_with_sizes_is_swapped(self, charts, monkeypatch):
        from gvml import charts as gvml_charts

        old, copy, seen, run = replace(
            charts, monkeypatch, chart_type=15, categories=["1", "2.5"],
            series=[{"name": "S", "values": [1, 2], "sizes": [3, "4"]}])
        run()
        xml = seen["put"][0][1].chart().decode("utf-8")
        assert "<c:v>2.5</c:v>" in xml and "<c:v>4</c:v>" in xml
        assert old.deleted
        assert gvml_charts.read_chart(seen["put"][0][1].chart())["categories"] == ["1.0", "2.5"]

    def test_a_3d_area_chart_is_swapped_in_its_own_kind(self, charts, monkeypatch):
        """A kind gvml cannot add is still rewritten in place (#343)."""
        from gvml import charts as gvml_charts
        from gvml import package

        xml = gvml_charts.chart_xml(1).replace("c:areaChart>", "c:area3DChart>")
        assert xml.count("c:area3DChart>") == 2
        raw = package.read(gvml_charts.chart_package("Chart 1", 0, 0, 100, 100, xml))
        old, copy, seen, run = replace(charts, monkeypatch, chart_type=-4098, package=raw)
        run()
        new = seen["put"][0][1].chart()
        assert gvml_charts.plot_kinds(new) == ["area3DChart"]
        assert gvml_charts.read_chart(new)["categories"] == CATS
        assert old.deleted

    def test_a_stock_chart_keeps_its_series_in_their_places(self, charts, monkeypatch):
        from gvml import charts as gvml_charts
        from gvml import package

        xml = stock_xml(volume=True)
        raw = package.read(gvml_charts.chart_package("Chart 1", 0, 0, 100, 100, xml))
        stock = [{"name": n, "values": [1, 2]} for n in ("Volume", "High", "Low", "Close")]
        old, copy, seen, run = replace(charts, monkeypatch, chart_type=90, package=raw, series=stock)
        run()
        new = seen["put"][0][1].chart()
        assert gvml_charts.plot_kinds(new) == ["barChart", "stockChart"]
        data = gvml_charts.read_chart(new)
        assert [s["name"] for s in data["series"]] == ["Volume", "High", "Low", "Close"]
        assert old.deleted

    def test_a_filled_surface_is_judged_by_its_fills(self, charts, monkeypatch):
        """Its series' lines turn white on any new data, through Excel too."""
        old, copy, seen, run = replace(charts, monkeypatch, chart_type=83,
                                       package=copied(83), colours=[[(1, None)], [(1, None)]])
        run()
        assert seen["lines"] == [False, False] and old.deleted
        old, copy, seen, run = replace(charts, monkeypatch, chart_type=51)
        run()
        assert seen["lines"] == [True, True], "other charts compare their lines too"

    def test_a_combo_chart_with_no_series_in_a_group_goes_through_excel(self, charts, monkeypatch):
        old, copy, seen, run = replace(charts, monkeypatch, package=copied(plots=2))
        with pytest.raises(charts._NotCarried, match="holds no series"):
            run()
        assert not old.deleted and not seen["pasted"]

    def test_a_combo_chart_takes_its_series_group_by_group(self, charts, monkeypatch):
        from gvml import charts as gvml_charts
        from gvml import package

        raw = package.read(gvml_charts.chart_package("Chart 1", 0, 0, 100, 100, combo_xml()))
        series = [{"name": n, "values": [i, i + 1]} for i, n in enumerate("XY")]
        old, copy, seen, run = replace(charts, monkeypatch, package=raw, series=series)
        run()
        new = seen["put"][0][1].chart()
        assert gvml_charts.plot_kinds(new) == ["barChart", "lineChart"]
        assert [s["name"] for s in gvml_charts.read_chart(new)["series"]] == ["X", "Y"]
        assert old.deleted

    def test_a_combo_chart_given_fewer_series_is_swapped_without_the_empty_type(self, charts, monkeypatch):
        """One series for a column and a line: the line, left with none, goes."""
        from gvml import charts as gvml_charts
        from gvml import package

        raw = package.read(gvml_charts.chart_package("Chart 1", 0, 0, 100, 100, combo_xml()))
        old, copy, seen, run = replace(charts, monkeypatch, package=raw)
        run()
        assert old.deleted and seen["pasted"]
        assert gvml_charts.plot_kinds(seen["put"][0][1].chart()) == ["barChart"]

    def test_a_combo_with_a_scatter_group_goes_through_excel(self, charts, monkeypatch):
        from gvml import charts as gvml_charts
        from gvml import package

        xml = combo_xml().replace("c:lineChart>", "c:scatterChart>")
        raw = package.read(gvml_charts.chart_package("Chart 1", 0, 0, 100, 100, xml))
        old, copy, seen, run = replace(charts, monkeypatch, package=raw)
        with pytest.raises(charts._NotCarried, match="scatter or bubble"):
            run()
        assert not old.deleted and not seen["pasted"]

    def test_series_that_come_back_in_other_colours_are_not_kept(self, charts, monkeypatch):
        old, copy, seen, run = replace(charts, monkeypatch, colours=[[(1, 2), (3, 4)], [(1, 2), (9, 9)]])
        with pytest.raises(charts._NotCarried, match="other colours"):
            run()
        assert copy.deleted and not old.deleted

    def test_a_series_more_or_fewer_is_no_colour_change(self, charts, monkeypatch):
        old, copy, seen, run = replace(charts, monkeypatch, colours=[[(1, 2)], [(1, 2), (5, 6)]])
        run()
        assert old.deleted

    def test_a_stacking_step_that_does_not_move_ends_the_loop(self, charts, monkeypatch):
        old, copy, seen, run = replace(charts, monkeypatch, stuck=True)
        with pytest.raises(charts._NotCarried, match="stacking order"):
            run()
        assert copy.deleted and not old.deleted

    def test_what_cannot_be_read_off_the_old_chart_is_not_carried(self, charts, monkeypatch):
        def no_title(shape):
            raise AttributeError("Title")

        old, copy, seen, run = replace(charts, monkeypatch, state=no_title)
        with pytest.raises(charts._NotCarried, match="could not read what it has to take over"):
            run()
        assert not old.deleted and seen["put"] == []

    def test_an_old_chart_and_copy_that_both_stay_name_the_copy(self, charts, monkeypatch):
        old, copy, seen, run = replace(charts, monkeypatch)

        def refuse():
            raise RuntimeError("cannot delete")

        old.Delete = refuse
        copy.Delete = refuse
        with pytest.raises(RuntimeError, match=r"delete the shape 'Chart 1' \(id 7\), which is the copy"):
            run()

    def test_a_copy_that_cannot_be_removed_is_named(self, charts, monkeypatch):
        old, copy, seen, run = replace(
            charts, monkeypatch, check=lambda chart, c, s: ("empty", None))

        def refuse():
            raise RuntimeError("cannot delete")

        copy.Delete = refuse
        with pytest.raises(RuntimeError, match=r"delete the shape 'Chart 1' \(id 7\)"):
            run()
        assert not old.deleted


class TestTheResultSaysWhatWasDone:
    def deck(self, charts, monkeypatch, shape):
        monkeypatch.setattr(charts.ppt, "_get_app_impl", lambda *a, **k: "app", raising=False)
        monkeypatch.setattr(charts.ppt, "_get_pres_impl", lambda *a, **k: SimpleNamespace(
            Slides=lambda i: "slide"), raising=False)
        monkeypatch.setattr(charts, "goto_slide", lambda *a: None)
        monkeypatch.setattr(charts, "_get_chart_shape", lambda slide, ref: shape)

    def test_replaced_without_excel(self, charts, monkeypatch):
        shape = chart_shape(shape_id=3)
        self.deck(charts, monkeypatch, shape)
        monkeypatch.setattr(charts, "_excel_needed", lambda slide, s: None)
        monkeypatch.setattr(charts, "_replace_chart_data", lambda *a: (
            SimpleNamespace(Name="Chart 1", Id=11), []))
        result = charts._set_chart_data_impl(1, "Chart 1", CATS, SERIES)
        assert result["method"] == "replaced without Excel"
        assert (result["replaced"], result["shape_id"], result["previous_shape_id"]) == (True, 11, 3)

    def test_a_copy_that_fell_short_goes_through_excel_and_says_why(self, charts, monkeypatch):
        shape = chart_shape()
        self.deck(charts, monkeypatch, shape)
        monkeypatch.setattr(charts, "_excel_needed", lambda slide, s: None)

        def fall_short(*a):
            raise charts._NotCarried("could not carry over Tags")

        monkeypatch.setattr(charts, "_replace_chart_data", fall_short)
        monkeypatch.setattr(charts, "_set_chart_data_through_excel",
                            lambda slide, s, c, ser: {"success": True, "shape_name": "Chart 1"})
        result = charts._set_chart_data_impl(1, "Chart 1", CATS, SERIES)
        assert result["method"] == "Excel"
        assert result["reason"] == "swapping it without Excel failed: could not carry over Tags"
        assert "shape_id" not in result

    def test_a_failure_through_excel_says_why_excel_was_used(self, charts, monkeypatch):
        shape = chart_shape()
        self.deck(charts, monkeypatch, shape)
        monkeypatch.setattr(charts, "_excel_needed", lambda slide, s: "it is animated")

        def fail(*a):
            raise RuntimeError("The chart did not take the data")

        monkeypatch.setattr(charts, "_set_chart_data_through_excel", fail)
        with pytest.raises(RuntimeError, match=r"since it is animated"):
            charts._set_chart_data_impl(1, "Chart 1", CATS, SERIES)

    def test_a_placeholder_chart_in_a_deck_without_a_window_is_refused(self, charts, monkeypatch):
        """Not written through Excel: the error says how to give it a window."""
        shape = chart_shape(Type=14)
        self.deck(charts, monkeypatch, shape)
        monkeypatch.setattr(charts, "_excel_needed", lambda slide, s: charts._NO_WINDOW)
        monkeypatch.setattr(charts, "_set_chart_data_through_excel",
                            lambda *a: pytest.fail("went through Excel"))
        with pytest.raises(RuntimeError, match="with_window true.*Nothing was changed"):
            charts._set_chart_data_impl(1, "Chart 1", CATS, SERIES)

    def test_bubble_sizes_are_refused_rather_than_dropped_through_excel(self, charts, monkeypatch):
        shape = chart_shape(chart_type=15)
        self.deck(charts, monkeypatch, shape)
        monkeypatch.setattr(charts, "_excel_needed", lambda slide, s: "it is animated")
        written = []
        monkeypatch.setattr(charts, "_set_chart_data_through_excel",
                            lambda *a: written.append(a) or {"success": True})
        with pytest.raises(RuntimeError, match=r"Bubble sizes .* since it is animated"):
            charts._set_chart_data_impl(
                1, "Chart 1", ["1", "2"], [{"name": "S", "values": [1, 2], "sizes": [3, 4]}])
        assert written == [], "nothing was written"

    @pytest.mark.parametrize("chart_type, count", [(88, 3), (89, 4), (90, 4), (91, 5)])
    def test_a_stock_chart_takes_as_many_series_as_it_has(self, charts, monkeypatch, chart_type, count):
        shape = chart_shape(chart_type=chart_type)
        self.deck(charts, monkeypatch, shape)
        written = []
        monkeypatch.setattr(charts, "_replace_chart_data", lambda *a: written.append(a))
        monkeypatch.setattr(charts, "_set_chart_data_through_excel", lambda *a: written.append(a))
        two = [{"name": f"S{i}", "values": [1, 2]} for i in range(count - 1)]
        with pytest.raises(ValueError, match=rf"takes {count} series, in this order: .*close.*Nothing was changed"):
            charts._set_chart_data_impl(1, "Chart 1", ["1", "2"], two)
        assert written == []

    def test_a_bubble_chart_with_no_sizes_is_refused_too(self, charts, monkeypatch):
        shape = chart_shape(chart_type=15)
        self.deck(charts, monkeypatch, shape)
        monkeypatch.setattr(charts, "_excel_needed", lambda slide, s: "it is animated")
        written = []
        monkeypatch.setattr(charts, "_set_chart_data_through_excel",
                            lambda *a: written.append(a) or {"success": True})
        with pytest.raises(ValueError, match="Nothing was changed"):
            charts._set_chart_data_impl(1, "Chart 1", ["1", "2"], [{"name": "S", "values": [1, 2]}])
        assert written == [], "the Excel way would drop the sizes"


class Series:
    def __init__(self, name, values, labels):
        self.Name, self.Values, self.XValues = name, tuple(values), tuple(labels)


def chart_of(chart_type, *series):
    collection = type("Collection", (), {
        "Count": len(series), "__call__": lambda self, i: series[i - 1]})()
    return SimpleNamespace(
        ChartType=chart_type, SeriesCollection=lambda *i: collection(*i) if i else collection)


class TestReadingTheChartBack:
    @pytest.mark.parametrize("chart_type", [68, 71])
    def test_the_other_slice_of_a_pie_of_pie_is_left_out(self, charts, chart_type):
        """COM adds the "Other" slice as a last point with no label (seen on
        PowerPoint 16), which is not part of the data written."""
        chart = chart_of(chart_type, Series("S", [3, 5, 2, 4], ["X", "Y", "Z", ""]))
        categories, series = charts._read_chart_data(chart)
        assert categories == ["X", "Y", "Z"]
        assert series == [{"name": "S", "values": [3, 5, 2]}]
        assert charts._compare_chart_data(
            ["X", "Y", "Z"], [{"name": "S", "values": [3, 5, 2]}], categories, series) == (None, None)

    def test_a_plain_pie_keeps_every_point(self, charts):
        chart = chart_of(5, Series("S", [3, 5, 2], ["X", "Y", "Z"]))
        assert charts._read_chart_data(chart) == (
            ["X", "Y", "Z"], [{"name": "S", "values": [3, 5, 2]}])


class TestTheChartsPartInAGroupsCopy:
    def two_charts(self):
        """A copied group of two charts: the drawing refers to each by r:id."""
        from gvml import charts as gvml_charts
        from gvml import package

        raw = package.read(gvml_charts.chart_package("A", 0, 0, 100, 100, gvml_charts.chart_xml(51)))
        drawing = raw.drawing_part()
        rels = drawing.rsplit("/", 1)[0] + "/_rels/" + drawing.rsplit("/", 1)[1] + ".rels"
        first = next(r for r in raw.relationships(drawing) if r.target.endswith("chart1.xml"))
        raw.parts["clipboard/charts/chart2.xml"] = gvml_charts.chart_xml(5).encode()
        raw.parts[rels] = raw.parts[rels].replace(
            b"</Relationships>",
            b'<Relationship Id="rIdTwo" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            b'relationships/chart" Target="../charts/chart2.xml"/></Relationships>')
        xml = raw.parts[drawing].decode()
        ref = f'r:id="{first.id}"'
        at = xml.index(ref) + len(ref)
        end = xml.index("/>", at) + 2
        tag_start = xml.rindex("<", 0, at)
        second = xml[tag_start:end].replace(ref, 'r:id="rIdTwo"')
        raw.parts[drawing] = (xml[:end] + second + xml[end:]).encode()
        return raw

    def test_each_chart_by_its_place(self, charts):
        raw = self.two_charts()
        assert charts._chart_part_of(raw, 0).endswith("chart1.xml")
        assert charts._chart_part_of(raw, 1).endswith("chart2.xml")

    def test_a_place_past_the_charts_is_not_carried(self, charts):
        with pytest.raises(charts._NotCarried, match="holds 2 charts"):
            charts._chart_part_of(self.two_charts(), 2)


class TestWhatAConnectorInAGroupIsGluedTo:
    """PowerPoint does not name the shape outside a group that a connector
    in the group is glued to; a copy of the group does, as the drawing
    PowerPoint copied it (2026-12-07)."""

    DRAWING = (
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:grpSp><a:sp><a:nvSpPr><a:cNvPr id="2" name="Box"/><a:cNvSpPr/></a:nvSpPr></a:sp>'
        '<a:cxnSp><a:nvCxnSpPr><a:cNvPr id="4" name="Link"/><a:cNvCxnSpPr>'
        '<a:stCxn id="2" idx="2"/><a:endCxn id="3" idx="0"/></a:cNvCxnSpPr></a:nvCxnSpPr></a:cxnSp>'
        '<a:cxnSp><a:nvCxnSpPr><a:cNvPr id="6" name="Loose"/><a:cNvCxnSpPr/></a:nvCxnSpPr></a:cxnSp>'
        '</a:grpSp></a:graphic>')

    def package(self):
        drawing = "clipboard/drawings/drawing1.xml"
        return SimpleNamespace(parts={drawing: self.DRAWING.encode()}, drawing_part=lambda: drawing)

    def test_each_end_by_the_slide_s_id_and_a_site_counted_from_1(self, charts):
        glue = charts._package_glue(self.package())
        assert glue == {4: {"Begin": (2, 3), "End": (3, 1)}, 6: {}}

    def test_an_end_powerpoint_names_is_read_from_it(self, charts, monkeypatch):
        box, out = SimpleNamespace(Id=2), SimpleNamespace(Id=3)
        ends = SimpleNamespace(BeginConnected=-1, BeginConnectedShape=box,
                               EndConnected=-1, EndConnectedShape=out)
        connector = SimpleNamespace(Id=4, ConnectorFormat=ends)
        monkeypatch.setattr(charts, "_glue_in_copy", lambda slide, c: pytest.fail("copied"))
        assert charts._glued_ids(None, connector) == (2, 3)

    def test_an_end_powerpoint_does_not_name_is_read_off_a_copy(self, charts, monkeypatch):
        class Ends:
            BeginConnected, EndConnected = -1, -1
            BeginConnectedShape = SimpleNamespace(Id=2)

            @property
            def EndConnectedShape(self):
                raise RuntimeError("Exception occurred.")

        connector = SimpleNamespace(Id=4, ConnectorFormat=Ends())
        monkeypatch.setattr(charts, "_glue_in_copy",
                            lambda slide, c: charts._package_glue(self.package()))
        assert charts._glued_ids(None, connector) == (2, 3)


class TestWhatACommentIsAnchoredTo:
    """Modern comments as PowerPoint 16 saves them (2026-12-07)."""

    PC = 'xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"'
    AC = 'xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command"'

    def deck(self, tmp_path, *comments):
        import zipfile

        body = "".join(
            f'<p188:cm id="{{{i}}}" authorId="{{A}}">{marks}<p188:pos x="0" y="0"/></p188:cm>'
            for i, marks in enumerate(comments))
        xml = ('<p188:cmLst xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main">'
               f"{body}</p188:cmLst>")
        path = tmp_path / "deck.pptx"
        with zipfile.ZipFile(path, "w") as z:
            z.writestr("ppt/comments/modernComment_100_1.xml", xml)
        return str(path)

    def on_slide(self, slide_id):
        return f'<pc:sldMkLst {self.PC}><pc:docMk/><pc:sldMk cId="1" sldId="{slide_id}"/></pc:sldMkLst>'

    def on_shape(self, slide_id, kind, shape_id):
        return (f'<ac:deMkLst {self.AC}><pc:docMk {self.PC}/><pc:sldMk {self.PC} cId="1" sldId="{slide_id}"/>'
                f'<ac:{kind} id="{shape_id}" creationId="{{C}}"/></ac:deMkLst>')

    def test_a_comment_on_the_slide_is_on_no_shape(self, charts, tmp_path):
        assert charts.comment_anchor_ids(self.deck(tmp_path, self.on_slide(256)), 256) == set()

    def test_comments_on_shapes_by_their_ids(self, charts, tmp_path):
        path = self.deck(tmp_path, self.on_shape(256, "graphicFrameMk", 2),
                         self.on_shape(256, "spMk", 5), self.on_slide(256))
        assert charts.comment_anchor_ids(path, 256) == {2, 5}

    def test_only_the_slide_asked_about(self, charts, tmp_path):
        path = self.deck(tmp_path, self.on_shape(257, "graphicFrameMk", 2))
        assert charts.comment_anchor_ids(path, 256) == set()


class TestAPlaceholderChartInADeckBehind:
    """The placeholder is selected to paste into, and PowerPoint selects only
    in the window in front: the deck's is brought there, then the user's
    put back."""

    def setup(self, charts, monkeypatch, selects, inner):
        events = []
        window = SimpleNamespace(Activate=lambda: events.append("deck in front"))
        previous = SimpleNamespace(Activate=lambda: events.append("user's back"))
        app = SimpleNamespace(ActiveWindow=previous)
        monkeypatch.setattr(charts.ppt, "_get_target_window_impl", lambda: window)
        monkeypatch.setattr(charts.ppt, "_get_app_impl", lambda: app)
        monkeypatch.setattr(charts, "_replace_placeholder_chart_in", inner(events))
        answers = iter(selects)

        def select():
            if not next(answers):
                raise RuntimeError("To select a shape, its view must be active.")
        shape = chart_shape(Type=14)
        shape.Select = select
        return shape, events

    def test_in_front_already_nothing_moves(self, charts, monkeypatch):
        shape, events = self.setup(charts, monkeypatch, [True], lambda events: (
            lambda *a: events.append("swapped") or ("new", [])))
        assert charts._replace_placeholder_chart(None, shape, CATS, SERIES) == ("new", [])
        assert events == ["swapped"]

    def test_behind_it_is_brought_in_front_and_the_user_s_put_back(self, charts, monkeypatch):
        shape, events = self.setup(charts, monkeypatch, [False], lambda events: (
            lambda *a: events.append("swapped") or ("new", [])))
        charts._replace_placeholder_chart(None, shape, CATS, SERIES)
        assert events == ["deck in front", "swapped", "user's back"]

    def test_the_user_s_window_comes_back_when_the_swap_fails(self, charts, monkeypatch):
        def inner(events):
            def fail(*a):
                events.append("swap failed")
                raise charts._NotCarried("forced")
            return fail
        shape, events = self.setup(charts, monkeypatch, [False], inner)
        with pytest.raises(charts._NotCarried, match="forced"):
            charts._replace_placeholder_chart(None, shape, CATS, SERIES)
        assert events == ["deck in front", "swap failed", "user's back"]

    def test_an_error_in_front_is_not_taken_for_a_window_behind(self, charts, monkeypatch):
        """A swap that failed halfway is never run a second time."""
        def inner(events):
            def fail(*a):
                events.append("swap failed")
                raise RuntimeError("the original could not be put back")
            return fail
        shape, events = self.setup(charts, monkeypatch, [True, True], inner)
        with pytest.raises(RuntimeError, match="could not be put back"):
            charts._replace_placeholder_chart(None, shape, CATS, SERIES)
        assert events == ["swap failed"]


class TestAGroupsGlueIsCopiedOnce:
    """Each connector asked about copied its whole group, and a chart in a
    group asks about every connector for every item (review of #414)."""

    def setup(self, charts, monkeypatch):
        import contextlib

        copies = []
        groups = {1: SimpleNamespace(Id=50), 2: SimpleNamespace(Id=50), 3: SimpleNamespace(Id=60)}

        @contextlib.contextmanager
        def kept():
            yield []

        monkeypatch.setattr(charts, "kept_clipboard", kept)
        monkeypatch.setattr(charts, "_outermost_group", lambda slide, c: groups[c.Id])
        monkeypatch.setattr(charts, "_copied_package", lambda group: copies.append(group.Id) or group)
        monkeypatch.setattr(charts, "_package_glue", lambda package: {"of": package.Id})
        return copies

    def test_while_reading_each_group_is_copied_once(self, charts, monkeypatch):
        copies = self.setup(charts, monkeypatch)
        with charts._glue_read_once():
            seen = [charts._glue_in_copy(None, SimpleNamespace(Id=i)) for i in (1, 2, 3, 1)]
        assert copies == [50, 60]
        assert seen == [{"of": 50}, {"of": 50}, {"of": 60}, {"of": 50}]

    def test_outside_it_each_read_is_fresh(self, charts, monkeypatch):
        """A connector glued again is read again, to check it was moved."""
        copies = self.setup(charts, monkeypatch)
        with charts._glue_read_once():
            charts._glue_in_copy(None, SimpleNamespace(Id=1))
        charts._glue_in_copy(None, SimpleNamespace(Id=1))
        charts._glue_in_copy(None, SimpleNamespace(Id=2))
        assert copies == [50, 50, 50]


class TestAPlaceholderChartsCopyThatFails:
    """A copy that cannot be made goes to Excel with nothing changed, as it
    does for a chart outside a placeholder (review of #415)."""

    def run(self, charts, monkeypatch, copy=None, new_bytes=None):
        import contextlib

        @contextlib.contextmanager
        def kept():
            yield []

        events = []
        shape = SimpleNamespace(
            Id=5, Name="Chart 1", ZOrderPosition=2,
            Chart=SimpleNamespace(ChartType=51),
            PlaceholderFormat=SimpleNamespace(Type=7),
            Select=lambda: events.append("select"),
            Delete=lambda: events.append("delete"),
            Duplicate=lambda: events.append("duplicate"))
        slide = SimpleNamespace(Shapes=SimpleNamespace(Count=0))
        package = SimpleNamespace(to_bytes=lambda: b"", chart_part=lambda: "chart1.xml",
                                  chart=lambda: b"<c/>", parts={})
        monkeypatch.setattr(charts, "kept_clipboard", kept)
        monkeypatch.setattr(charts, "_shape_state", lambda s: {})
        monkeypatch.setattr(charts, "_series_colours", lambda chart, lines=True: [])
        monkeypatch.setattr(charts.animation_carry, "animated", lambda slide, i: False)
        monkeypatch.setattr(charts, "_connectors", lambda shapes: [])
        monkeypatch.setattr(charts, "_copied_package", copy or (lambda s: package))
        monkeypatch.setattr(charts, "_new_chart_bytes", new_bytes or (lambda *a: b"<c/>"))
        with pytest.raises(charts._NotCarried, match="its copy could not be made") as caught:
            charts._replace_placeholder_chart_in(slide, shape, CATS, SERIES, None)
        assert events == ["select"]
        return caught.value

    def test_no_package_on_the_clipboard(self, charts, monkeypatch):
        def copy(shape):
            raise RuntimeError("Copying the chart put no Art::GVML ClipFormat on the clipboard")

        error = self.run(charts, monkeypatch, copy=copy)
        assert "no Art::GVML ClipFormat" in str(error)

    def test_new_data_that_cannot_be_written(self, charts, monkeypatch):
        def new_bytes(*a):
            raise RuntimeError("bad chart part")

        self.run(charts, monkeypatch, new_bytes=new_bytes)


class TestTheEndsOfAConnectorInAGroup:
    """A connector in a group came back unglued at its end on the chart when
    its other end was glued outside the group (2026-12-11)."""

    class Ends:
        def __init__(self, begin=None, end=None, sites=(4, 2)):
            self.glued = {"Begin": begin, "End": end}
            self.BeginConnectionSite, self.EndConnectionSite = sites
            self.calls = []

        def BeginConnect(self, shape, site):
            self.calls.append(("Begin", shape.Id, site))
            self.glued["Begin"] = shape.Id

        def EndConnect(self, shape, site):
            self.calls.append(("End", shape.Id, site))
            self.glued["End"] = shape.Id

    def items(self, ends, chart_id=2, link_id=4):
        chart = SimpleNamespace(Id=chart_id, Connector=0)
        link = SimpleNamespace(Id=link_id, Connector=-1, ConnectorFormat=ends)
        return [chart, link]

    def test_an_end_on_the_chart_is_read_by_its_place_in_the_group(self, charts, monkeypatch):
        outside = SimpleNamespace(Id=3)
        monkeypatch.setattr(charts, "_glued_ids", lambda slide, c: (2, 3))
        monkeypatch.setattr(charts, "_shape_by_id", lambda slide, i: outside)
        ends = charts._ends_in_group(None, self.items(self.Ends()))
        assert ends == [(1, "Begin", 0, 4), (1, "End", outside, 2)]

    def test_both_ends_are_glued_again_in_the_copy(self, charts, monkeypatch):
        outside = SimpleNamespace(Id=3)
        new_ends = self.Ends()
        new_items = self.items(new_ends, chart_id=12, link_id=14)
        monkeypatch.setattr(charts, "_glued_ids", lambda slide, c: (
            c.ConnectorFormat.glued["Begin"], c.ConnectorFormat.glued["End"]))
        charts._glue_again(None, [(1, "Begin", 0, 4), (1, "End", outside, 2)], new_items)
        assert new_ends.calls == [("Begin", 12, 4), ("End", 3, 2)]

    def test_an_end_that_does_not_take_is_not_carried(self, charts, monkeypatch):
        new_items = self.items(self.Ends(), chart_id=12, link_id=14)
        monkeypatch.setattr(charts, "_glued_ids", lambda slide, c: (None, None))
        with pytest.raises(charts._NotCarried, match="could not be glued again"):
            charts._glue_again(None, [(1, "Begin", 0, 4)], new_items)
