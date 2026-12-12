"""ppt_run_steps checks the shapes its steps touched once, after them.

Each write checked what it touched as it landed, a read of the slide that on
the Mac cost two or three times the write itself: a slide built in fourteen
steps took 8.4 s, and 4.3 s with one check at the end (2026-12-11). The
findings are in the batch's own layout_issues. The waiting checks run first
before a step that could move what they point at (a slide added or moved,
another deck) or hide it (a group, inside which the check does not look); a
ppt_check_layout step has checked its slide already; a shape given by
position is checked at once, since a later step can put another shape there.
"""

import json

import anyio
import pytest
from pydantic import BaseModel, ConfigDict

from ppt_com import layout_check


class _Write(BaseModel):
    model_config = ConfigDict(extra="forbid")
    slide_index: int = 1
    name: object = "Shape 1"


@pytest.fixture
def batch(monkeypatch):
    """ppt_run_steps over stand-in writes, with the check recorded."""
    import server

    srv = server._PowerPointServer("probes")
    checked = []

    def issues_for(slide_index, shapes, aspects=None, pixels=None):
        checked.append((slide_index, sorted(shapes, key=str), aspects))
        return [{"slide_index": slide_index, "type": "overflow", "shapes": [s]}
                for s in shapes if str(s).startswith("Long")]

    monkeypatch.setattr(layout_check, "CHECK_EACH_WRITE", True)
    monkeypatch.setattr(layout_check, "_issues_for", issues_for)

    @srv.tool(name="ppt_write")
    async def write(params: _Write) -> str:
        """Write a shape, checking it as the write tools do."""
        result = {"success": True, "shape_name": params.name}
        return json.dumps(layout_check.report_layout(result, params.slide_index, [params.name]))

    @srv.tool(name="ppt_picture")
    async def picture(params: _Write) -> str:
        """Add a picture whose proportions the write knows."""
        result = {"success": True, "shape_name": params.name, "_natural_aspect": 1.5}
        return json.dumps(layout_check.report_layout(result, params.slide_index, [params.name]))

    @srv.tool(name="ppt_add_slide")
    async def add_slide(params: _Write) -> str:
        """Add a slide."""
        return json.dumps({"success": True, "slide_index": params.slide_index})

    @srv.tool(name="ppt_group_shapes")
    async def group(params: _Write) -> str:
        """Group shapes."""
        return json.dumps({"success": True})

    @srv.tool(name="ppt_check_layout")
    async def check(params: _Write) -> str:
        """Check a slide."""
        return json.dumps({"issues": []})

    @srv.tool(name="ppt_fail")
    async def fail(params: _Write) -> str:
        """Fail."""
        raise RuntimeError("the shape is gone")

    # The deck a call is on: the one it names, else the active one. Faked
    # under server._deck_name, so its own code runs.
    from backend import ppt
    from utils.com_wrapper import call_presentation

    active = ["Active.pptx"]

    def pres():
        full = call_presentation.get() or active[0]
        return type("Pres", (), {"FullName": full, "full_name": lambda self: full})()

    @srv.tool(name="ppt_activate_presentation")
    async def activate(params: _Write) -> str:
        """Make another deck the active one."""
        active[0] = params.name
        return json.dumps({"success": True})

    server._inline_schema_defs(srv)
    monkeypatch.setattr(server, "mcp", srv)
    monkeypatch.setattr(ppt, "_get_pres_impl", pres, raising=False)
    monkeypatch.setattr(ppt, "execute", lambda impl, *a, **k: impl(*a, **k), raising=False)

    def run(steps, **kwargs):
        out = anyio.run(lambda: server.ppt_run_steps(steps, **kwargs))
        return json.loads(out if isinstance(out, str) else out[0])

    run.checked = checked
    return run


def W(name, slide=1, tool="ppt_write"):
    return {"tool": tool, "params": {"slide_index": slide, "name": name}}


def test_the_steps_shapes_are_checked_once_after_them(batch):
    report = batch([W("Title"), W("Long body"), W("Title")])
    assert batch.checked == [(1, ["Long body", "Title"], None)]
    assert report["layout_issues"] == [
        {"slide_index": 1, "type": "overflow", "shapes": ["Long body"]}]
    assert all("layout_issues" not in s["result"] for s in report["steps"])


def test_each_slide_is_checked_with_its_own_shapes(batch):
    batch([W("A", 2), W("B", 1), W("C", 2)])
    assert batch.checked == [(1, ["B"], None), (2, ["A", "C"], None)]


def test_a_pictures_proportions_reach_the_check_of_its_own_slide(batch):
    batch([W("Picture 3", 1, "ppt_picture"), W("Picture 3", 2)])
    assert batch.checked == [(1, ["Picture 3"], {"Picture 3": 1.5}), (2, ["Picture 3"], None)]


@pytest.mark.parametrize("tool", ["ppt_add_slide", "ppt_group_shapes"])
def test_a_step_that_moves_or_groups_shapes_has_them_checked_first(batch, tool):
    report = batch([W("Long one"), {"tool": tool, "params": {}}, W("After")])
    assert batch.checked == [(1, ["Long one"], None), (1, ["After"], None)]
    assert [f["shapes"] for f in report["layout_issues"]] == [["Long one"]]


def test_a_step_on_another_deck_has_them_checked_first(batch):
    batch([W("A"), {**W("B"), "presentation": "Other"}, {**W("C"), "presentation": "Other"}])
    assert batch.checked == [(1, ["A"], None), (1, ["B", "C"], None)]


def test_with_steps_on_two_decks_each_issue_names_its_deck(batch):
    """#425: "slide 1, Long A, overflow" could be about either deck."""
    report = batch([W("Long A"), {**W("Long B"), "presentation": "Other.pptx"}, W("Long C")])
    assert [(f["shapes"], f["presentation"]) for f in report["layout_issues"]] == [
        (["Long A"], "Active.pptx"), (["Long B"], "Other.pptx"), (["Long C"], "Active.pptx")]


def test_a_deck_a_step_activated_is_named_too(batch):
    """Every step on the active deck, which a step changes: the issues on
    each deck still say which."""
    report = batch([W("Long A"), {"tool": "ppt_activate_presentation",
                                  "params": {"name": "Other.pptx"}}, W("Long B")])
    assert [(f["shapes"], f["presentation"]) for f in report["layout_issues"]] == [
        (["Long A"], "Active.pptx"), (["Long B"], "Other.pptx")]


def test_one_deck_named_two_ways_is_one_deck(batch):
    report = batch([W("Long A"), {**W("Long B"), "presentation": "Active.pptx"}])
    assert all("presentation" not in f for f in report["layout_issues"])


def test_a_deck_that_cannot_be_named_is_said(batch, monkeypatch):
    from backend import ppt

    def execute(impl, *a, **k):
        from utils.com_wrapper import call_presentation

        if call_presentation.get() is None:
            raise RuntimeError("PowerPoint is busy")
        return impl(*a, **k)

    monkeypatch.setattr(ppt, "execute", execute, raising=False)
    report = batch([W("Long A"), {**W("Long B"), "presentation": "Other.pptx"}])
    assert [(f["shapes"], f["presentation"]) for f in report["layout_issues"]] == [
        (["Long A"], None), (["Long B"], "Other.pptx")]
    assert "could not be named: PowerPoint is busy" in report["presentation_unknown"]


def test_a_deck_the_steps_named_stands_in_when_powerpoint_cannot_name_it(batch, monkeypatch):
    from backend import ppt

    def execute(impl, *a, **k):
        raise RuntimeError("PowerPoint is busy")

    monkeypatch.setattr(ppt, "execute", execute, raising=False)
    report = batch([{**W("Long A"), "presentation": "Mine.pptx"},
                    {**W("Long B"), "presentation": "Other.pptx"}])
    assert [f["presentation"] for f in report["layout_issues"]] == ["Mine.pptx", "Other.pptx"]
    assert "presentation_unknown" not in report


def test_with_steps_on_one_deck_the_issues_name_none(batch):
    report = batch([W("Long A"), W("Long B")], presentation="Mine.pptx")
    assert all("presentation" not in f for f in report["layout_issues"])


def test_a_slide_ppt_check_layout_checked_is_not_checked_again(batch):
    report = batch([W("Long one", 1), W("Long two", 2),
                    {"tool": "ppt_check_layout", "params": {"slide_index": 1}}])
    assert batch.checked == [(2, ["Long two"], None)]
    assert [f["shapes"] for f in report["layout_issues"]] == [["Long two"]]


def test_a_shape_given_by_position_is_checked_at_once(batch):
    report = batch([W(3), W("B")])
    assert batch.checked == [(1, [3], None), (1, ["B"], None)]
    assert "layout_issues" not in report["steps"][1]["result"]


def test_the_shapes_before_a_failed_step_are_still_checked(batch):
    report = batch([W("Long one"), {"tool": "ppt_fail", "params": {}}, W("Never")])
    assert batch.checked == [(1, ["Long one"], None)]
    assert report["resume_from"] == 2
    assert [f["shapes"] for f in report["layout_issues"]] == [["Long one"]]


def test_a_check_that_fails_says_so_in_the_answer(batch, monkeypatch):
    def broken(*a, **k):
        raise RuntimeError("PowerPoint is busy")

    monkeypatch.setattr(layout_check, "_issues_for", broken)
    report = batch([W("A")])
    assert report["layout_check_failed"] == "PowerPoint is busy"
    assert "error" not in report


def test_a_write_outside_a_batch_is_checked_at_once(batch):
    batch([W("A")])
    result = layout_check.report_layout({"shape_name": "Long C"}, 1, ["Long C"])
    assert result["layout_issues"] == [{"slide_index": 1, "type": "overflow", "shapes": ["Long C"]}]
    assert batch.checked[-1] == (1, ["Long C"], None)


def test_the_check_reads_the_deck_its_steps_named_off_the_event_loop(batch, monkeypatch):
    # It runs outside the steps' own tool calls, so nothing else binds their
    # deck: without this, the reads went to the activated or front deck. And
    # it takes seconds on the Mac, so it must not hold the event loop.
    import threading

    from utils.com_wrapper import call_presentation

    seen = []
    loop_thread = threading.get_ident()

    def issues_for(slide_index, shapes, aspects=None, pixels=None):
        seen.append((call_presentation.get(), threading.get_ident() != loop_thread))
        return []

    monkeypatch.setattr(layout_check, "_issues_for", issues_for)
    batch([W("A"), {**W("B"), "presentation": "Other.pptx"}], presentation="Mine.pptx")
    assert seen == [("Mine.pptx", True), ("Other.pptx", True)]


@pytest.mark.parametrize("tool", ["ppt_undo", "ppt_redo", "ppt_execute_mso"])
def test_undo_redo_and_ribbon_commands_have_the_waiting_checks_run_first(tool):
    # Each can add or remove a slide, and the waiting names would then point
    # at another one.
    import server

    assert tool in server._CHECK_FIRST


def test_the_deck_is_named_as_presentation_takes_it(monkeypatch):
    import sys

    import server
    from backend import ppt

    pres = type("Pres", (), {"FullName": "C:\\decks\\A.pptx",
                             "full_name": lambda self: "/decks/A.pptx"})()
    monkeypatch.setattr(ppt, "_get_pres_impl", lambda: pres, raising=False)
    want = "C:\\decks\\A.pptx" if sys.platform == "win32" else "/decks/A.pptx"
    assert server._deck_name_impl() == want
