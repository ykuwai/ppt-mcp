"""PowerPoint for Mac opens a slide show file for editing, through VBA.

Handed over by Launch Services (#429) or AppleScript's open, a .ppsx started
its slide show full screen, with no window to edit through, and ending the
show closed the deck (16.115.3, 2026-12-12). VBA's Presentations.Open opens it
in a window of its own, as COM does on Windows.
"""

import subprocess
import sys

import pytest

pytestmark = pytest.mark.skipif(sys.platform != "darwin", reason="the macOS open path")


@pytest.fixture
def opened(monkeypatch):
    from backend import mac_ae, vba

    calls = []
    monkeypatch.setattr(mac_ae.subprocess, "run", lambda argv, **kw: (
        calls.append(("open", argv)) or subprocess.CompletedProcess(argv, 0, "", "")))
    monkeypatch.setattr(mac_ae, "osascript", lambda script, *a, **kw: calls.append(
        ("osascript", script)))
    monkeypatch.setattr(vba, "ENABLED", True)
    monkeypatch.setattr(vba, "run", lambda impl, *args: calls.append(("vba", impl, args)))
    return calls


@pytest.mark.parametrize("name", ["show.ppsx", "macros.PPSM", "old.pps"])
def test_a_slide_show_file_is_opened_through_vba(opened, tmp_path, name):
    from backend import mac_ae

    path = str(tmp_path / name)
    mac_ae.ppt.open_presentation(path)
    assert opened == [("vba", mac_ae._open_for_editing, (path,))]


def test_vba_opens_it_with_a_window_and_for_editing(monkeypatch):
    from backend import mac_ae, vba

    asked = []

    class Presentations:
        def Open(self, *args):
            asked.append(args)

    call = type("Call", (), {"app": type("App", (), {"Presentations": Presentations()})()})()
    monkeypatch.setattr(vba, "current", lambda: call)
    mac_ae._open_for_editing("/d/show.ppsx")
    # FileName, ReadOnly false, Untitled false, WithWindow true.
    assert asked == [("/d/show.ppsx", 0, 0, -1)]


def test_with_the_bridge_off_it_is_refused_and_says_why(opened, monkeypatch, tmp_path):
    from backend import mac_ae, vba

    monkeypatch.setattr(vba, "ENABLED", False)
    with pytest.raises(RuntimeError, match="slide show file.*PPT_MAC_VBA=off.*as .pptx"):
        mac_ae.ppt.open_presentation(str(tmp_path / "show.ppsx"))
    assert opened == []


def test_a_bridge_that_cannot_load_is_said(opened, monkeypatch, tmp_path):
    from backend import mac_ae, vba

    def unavailable(*a):
        raise vba.VbaUnavailable("no add-in")

    monkeypatch.setattr(vba, "run", unavailable)
    with pytest.raises(RuntimeError, match="could not be loaded \\(no add-in\\)"):
        mac_ae.ppt.open_presentation(str(tmp_path / "show.ppsx"))


def test_a_deck_still_goes_through_launch_services(opened, tmp_path):
    from backend import mac_ae

    mac_ae.ppt.open_presentation(str(tmp_path / "deck.pptx"))
    assert [c[0] for c in opened] == ["open"]


# The copy in PowerPoint's container. Opened through VBA, a slide show file
# outside the container made macOS ask the user for access once per new file
# (2026-12-12); a file in the container asks nothing.

class _App:
    presentations = None


class _Deck:
    def __init__(self, full):
        self.full = full

    def name(self):
        import os

        return os.path.basename(self.full)


@pytest.fixture
def staging(monkeypatch, tmp_path):
    """_open_show_file_copy over a fake container and a fake PowerPoint."""
    from ppt_mac import presentation

    container = tmp_path / "Data" / "Documents"
    container.mkdir(parents=True)
    state = {"open": [], "handed": []}

    def open_and_find(app, path):
        state["handed"].append(path)
        deck = _Deck(path)
        state["open"].append(deck)
        return deck

    monkeypatch.setattr(presentation, "EXPORT_STAGING_DIR", str(container))
    monkeypatch.setattr(presentation, "_COPIES_FILE", str(container / "copies.json"))
    monkeypatch.setattr(presentation, "_EXTERNAL_COPIES", {})
    monkeypatch.setattr(presentation, "elements", lambda ref: list(state["open"]))
    monkeypatch.setattr(presentation, "_full_names", lambda app: [d.full for d in state["open"]])
    monkeypatch.setattr(presentation, "_open_and_find", open_and_find)
    monkeypatch.setattr(presentation, "show_file_refusal", lambda path: None)
    mine = tmp_path / "talks"
    mine.mkdir()
    show = mine / "keynote.ppsx"
    show.write_bytes(b"slides")
    return presentation, state, container, show


def test_a_slide_show_file_outside_the_container_is_opened_from_a_copy(staging):
    presentation, state, container, show = staging
    assert presentation._opened_from_a_copy(str(show))
    deck, staged = presentation._open_show_file_copy(_App(), str(show))
    assert staged == str(container / "keynote.ppsx") and state["handed"] == [staged]
    assert (container / "keynote.ppsx").read_bytes() == b"slides"
    # A save writes the copy back over the caller's own file.
    assert presentation._copy_of(staged) == str(show)


def test_opening_it_again_answers_the_open_copy(staging):
    presentation, state, container, show = staging
    first, staged = presentation._open_show_file_copy(_App(), str(show))
    again, staged_again = presentation._open_show_file_copy(_App(), str(show))
    assert again is first and staged_again == staged and state["handed"] == [staged]


def test_a_copy_that_does_not_open_is_taken_away(staging, monkeypatch):
    presentation, state, container, show = staging

    def refuse(app, path):
        raise RuntimeError("the add-in could not be loaded")

    monkeypatch.setattr(presentation, "_open_and_find", refuse)
    with pytest.raises(RuntimeError, match="add-in"):
        presentation._open_show_file_copy(_App(), str(show))
    assert not (container / "keynote.ppsx").exists()
    assert presentation._copy_of(str(container / "keynote.ppsx")) is None


@pytest.mark.parametrize("where, copied", [("deck.pptx", False), ("in_container", False),
                                           ("show.ppsx", True)])
def test_only_slide_show_files_outside_the_container_are_copied(staging, tmp_path, where, copied):
    presentation, state, container, show = staging
    path = str(container / "show.ppsx") if where == "in_container" else str(tmp_path / where)
    assert presentation._opened_from_a_copy(path) is copied


def test_the_file_itself_already_open_is_answered_not_copied(staging):
    # A second deck from a copy would be saved over the user's own file with
    # only the copy's contents.
    presentation, state, container, show = staging
    own = _Deck(str(show))
    state["open"].append(own)
    deck, staged = presentation._open_show_file_copy(_App(), str(show))
    assert deck is own and staged is None and state["handed"] == []
    assert not (container / "keynote.ppsx").exists()


@pytest.mark.parametrize("late", ["not_open_yet", "bridge_timeout"])
def test_a_copy_powerpoint_may_still_open_is_kept(staging, monkeypatch, late):
    # PowerPoint held on a dialog (a repair, macros) may open the copy later:
    # its file and what it is a copy of stay, for the next open and a save.
    from backend import vba

    presentation, state, container, show = staging
    error = (presentation.NotOpenYet("not among the open presentations")
             if late == "not_open_yet" else vba.BridgeTimeout("no answer in 30 s"))

    def held(app, path):
        raise error

    monkeypatch.setattr(presentation, "_open_and_find", held)
    with pytest.raises(RuntimeError, match="is kept at .*keynote.ppsx.*answers it"):
        presentation._open_show_file_copy(_App(), str(show))
    staged = str(container / "keynote.ppsx")
    assert (container / "keynote.ppsx").exists()
    assert presentation._copy_of(staged) == str(show)

    # Once PowerPoint has opened it, the next open answers that deck.
    state["open"].append(_Deck(staged))
    deck, again = presentation._open_show_file_copy(_App(), str(show))
    assert deck.full == staged and again == staged


def test_a_copy_open_by_the_time_the_wait_ran_out_is_answered(staging, monkeypatch):
    presentation, state, container, show = staging
    staged = str(container / "keynote.ppsx")

    def late(app, path):
        state["open"].append(_Deck(path))
        raise presentation.NotOpenYet("not among the open presentations")

    monkeypatch.setattr(presentation, "_open_and_find", late)
    deck, got = presentation._open_show_file_copy(_App(), str(show))
    assert deck.full == staged and got == staged


class _OpenDeck(_Deck):
    slides = ()

    def read_only(self):
        return False

    def full_name(self):
        return self.full


def _open_impl(staging, monkeypatch, path):
    presentation, state, container, show = staging
    monkeypatch.setattr(presentation.ppt, "_get_app_impl", lambda **kw: _App())
    monkeypatch.setattr(presentation, "_index_of", lambda app, full: 1)
    monkeypatch.setattr(presentation, "count", lambda ref: 3)

    def open_and_find(app, p):
        state["handed"].append(p)
        deck = _OpenDeck(p)
        state["open"].append(deck)
        return deck

    monkeypatch.setattr(presentation, "_open_and_find", open_and_find)
    return presentation._open_presentation_impl(path, False, True, False)


def test_opening_a_slide_show_file_answers_the_copy_and_says_so(staging, monkeypatch):
    presentation, state, container, show = staging
    result = _open_impl(staging, monkeypatch, str(show))
    staged = str(container / "keynote.ppsx")
    assert state["handed"] == [staged]
    assert result["full_name"] == staged and result["success"]
    assert str(show) in result["warning"] and staged in result["warning"]


def test_opening_one_already_open_answers_it_with_no_copy_warning(staging, monkeypatch):
    presentation, state, container, show = staging
    state["open"].append(_OpenDeck(str(show)))
    result = _open_impl(staging, monkeypatch, str(show))
    assert result["full_name"] == str(show) and state["handed"] == []
    assert "warning" not in result


def test_a_deck_is_not_copied(staging, monkeypatch, tmp_path):
    presentation, state, container, show = staging
    deck = tmp_path / "talks" / "deck.pptx"
    deck.write_bytes(b"slides")
    result = _open_impl(staging, monkeypatch, str(deck))
    assert state["handed"] == [str(deck)] and "warning" not in result


@pytest.mark.parametrize("bridge", ["off", "cannot_load"])
def test_a_refusal_names_the_callers_file_and_makes_no_copy(staging, monkeypatch, bridge):
    from backend import mac_ae, vba

    presentation, state, container, show = staging
    monkeypatch.setattr(presentation, "show_file_refusal", mac_ae.show_file_refusal)
    monkeypatch.setattr(vba, "ENABLED", bridge != "off")
    monkeypatch.setattr(vba, "unavailable_reason", lambda: "no add-in")
    with pytest.raises(RuntimeError) as refused:
        _open_impl(staging, monkeypatch, str(show))
    message = str(refused.value)
    assert message.startswith(f"{show} is a slide show file")
    assert ("PPT_MAC_VBA=off" if bridge == "off" else "could not be loaded (no add-in)") in message
    assert str(container) not in message
    assert state["handed"] == [] and not (container / "keynote.ppsx").exists()
