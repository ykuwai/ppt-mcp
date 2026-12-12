"""PowerPoint for Mac opens a deck the way Finder does, so its sandbox asks nothing.

Told to open a file over Apple Events, a sandboxed Office app stops on a dialog
asking the user to grant access to every file it has not been let into before.
Handed over through Launch Services (`open -b`), the file comes with that access
(measured in Word for Mac 16.114, ms-word-mcp#60). PowerPoint then opens it after
the hand-over returns, so the deck is waited for. Files in PowerPoint's own
container, and templates, keep AppleScript's `open`: Launch Services would make
an untitled deck from a template, which cannot be saved over Apple Events.
"""

import os
import subprocess
import sys

import pytest

pytestmark = pytest.mark.skipif(sys.platform != "darwin", reason="the macOS open path")


@pytest.fixture
def handed(monkeypatch):
    from backend import mac_ae

    calls = []
    monkeypatch.setattr(mac_ae.subprocess, "run", lambda argv, **kw: (
        calls.append(("open", argv)) or subprocess.CompletedProcess(argv, 0, "", "")))
    monkeypatch.setattr(mac_ae, "osascript", lambda script, *a, **kw: calls.append(
        ("osascript", script)))
    return calls


def test_a_deck_is_handed_to_powerpoint_as_finder_does(handed, tmp_path):
    from backend.mac_ae import ppt

    path = str(tmp_path / "deck.pptx")
    ppt.open_presentation(path)
    # -g: PowerPoint opens it behind the app the user is in.
    assert handed == [("open", ["open", "-g", "-b", "com.microsoft.Powerpoint", path])]


def test_a_hand_over_that_hangs_is_said(monkeypatch, tmp_path):
    from backend import mac_ae

    def hang(argv, **kw):
        raise subprocess.TimeoutExpired(argv, kw.get("timeout"))

    monkeypatch.setattr(mac_ae.subprocess, "run", hang)
    with pytest.raises(RuntimeError, match="did not hand .* to PowerPoint within 15 s"):
        mac_ae.ppt.open_presentation(str(tmp_path / "deck.pptx"))


def test_a_refusal_from_macos_is_said(monkeypatch, tmp_path):
    from backend import mac_ae

    monkeypatch.setattr(mac_ae.subprocess, "run", lambda argv, **kw: subprocess.CompletedProcess(
        argv, 1, "", "LSOpenURLsWithRole() failed"))
    with pytest.raises(RuntimeError, match="could not hand .* to PowerPoint: LSOpenURLs"):
        mac_ae.ppt.open_presentation(str(tmp_path / "deck.pptx"))


@pytest.mark.parametrize("where", ["container", "template"])
def test_container_files_and_templates_keep_applescripts_open(handed, tmp_path, where):
    from backend.mac_ae import EXPORT_STAGING_DIR, ppt

    path = (os.path.join(EXPORT_STAGING_DIR, "staged.potx") if where == "container"
            else str(tmp_path / "brand.potx"))
    ppt.open_presentation(path)
    assert [kind for kind, _ in handed] == ["osascript"]
    assert path in handed[0][1]


class _App:
    presentations = None


class _Deck:
    def __init__(self, full_name):
        self.full = full_name

    def name(self):
        return os.path.basename(self.full)


@pytest.fixture
def opening(monkeypatch):
    """_open_and_find over a fake PowerPoint whose decks appear on a later look."""
    from ppt_mac import presentation

    state = {"open": [], "pending": [], "handed": []}

    def open_presentation(path):
        state["handed"].append(path)
        state["pending"].append(path)

    def sleep(seconds):
        state["open"] += [_Deck(p) for p in state["pending"]]
        state["pending"].clear()

    monkeypatch.setattr(presentation, "elements", lambda ref: list(state["open"]))
    monkeypatch.setattr(presentation, "_full_names",
                        lambda app: [d.full for d in state["open"]])
    monkeypatch.setattr(presentation.ppt, "open_presentation", open_presentation)
    monkeypatch.setattr(presentation.time, "sleep", sleep)
    return presentation, state


def test_a_deck_powerpoint_opens_later_is_waited_for(opening, tmp_path):
    presentation, state = opening
    path = str(tmp_path / "deck.pptx")
    deck = presentation._open_and_find(_App(), path)
    assert deck.full == path and state["handed"] == [path]


def test_an_open_deck_is_answered_without_handing_it_over(opening, tmp_path):
    presentation, state = opening
    path = str(tmp_path / "deck.pptx")
    state["open"].append(_Deck(path))
    assert presentation._open_and_find(_App(), path).full == path
    assert state["handed"] == []


def test_a_deck_that_never_opens_is_an_error_that_says_why(opening, monkeypatch, tmp_path):
    presentation, state = opening
    monkeypatch.setattr(presentation.ppt, "open_presentation", lambda path: None)
    monkeypatch.setattr(presentation, "OPEN_WAIT", 0.0)
    with pytest.raises(RuntimeError, match="not among the open presentations.*dialog"):
        presentation._open_and_find(_App(), str(tmp_path / "deck.pptx"))


def test_a_deck_seen_in_one_answer_only_is_looked_at_again(opening, monkeypatch, tmp_path):
    """As PowerPoint starts, the deck can be among the names but not yet among the
    presentations asked for a moment before: seen live as an IndexError."""
    presentation, state = opening
    path = str(tmp_path / "deck.pptx")
    looks = {"n": 0}

    def names(app):
        looks["n"] += 1
        return [d.full for d in state["open"]] + ([path] if looks["n"] == 2 else [])

    monkeypatch.setattr(presentation, "_full_names", names)
    assert presentation._open_and_find(_App(), path).full == path


def test_an_open_deck_under_another_spelling_is_answered_at_once(opening, tmp_path):
    # PowerPoint can name it through a symlink or the /System/Volumes/Data
    # prefix; it was handed over again and waited for until the deadline.
    presentation, state = opening
    real = tmp_path / "deck.pptx"
    real.write_bytes(b"")
    (tmp_path / "link").symlink_to(tmp_path)
    state["open"].append(_Deck(str(tmp_path / "link" / "deck.pptx")))
    assert presentation._open_and_find(_App(), str(real)).full.endswith("link/deck.pptx")
    assert state["handed"] == []


def test_a_name_in_another_unicode_form_is_the_same_file(tmp_path):
    from ppt_mac import presentation
    import unicodedata

    name = "データ.pptx"
    composed = str(tmp_path / unicodedata.normalize("NFC", name))
    decomposed = str(tmp_path / unicodedata.normalize("NFD", name))
    assert presentation._same_file(decomposed, composed)


def test_the_deck_asked_for_is_answered_among_decks_powerpoint_reopened(opening, monkeypatch,
                                                                        tmp_path):
    presentation, state = opening
    path = str(tmp_path / "deck.pptx")

    def open_presentation(asked):
        state["handed"].append(asked)
        state["pending"] += [asked, str(tmp_path / "yesterday.pptx")]

    monkeypatch.setattr(presentation.ppt, "open_presentation", open_presentation)
    assert presentation._open_and_find(_App(), path).full == path


def test_the_wait_ends_before_the_worker_gives_up_on_the_call():
    from backend.mac_ae import _CALL_BUDGET
    from ppt_mac import presentation

    # 15 s for the hand-over and the wait together, inside the call's budget.
    assert presentation.OPEN_WAIT + 15 < _CALL_BUDGET
