"""A Japanese file name is found in either Unicode form.

PowerPoint for Mac answers the name of a saved deck decomposed ("デ" as "テ"
and a separate mark). A caller types it composed, so ppt_save_presentation_as
wrote the file and then answered -1728, a later save did not refresh the
caller's copy, and `presentation="確認用デッキ.pptx"` was "not open"
(16.97.2, 2026-12-28).
"""

import os
import sys
import unicodedata

import pytest

sys.path.insert(0, "src")

from utils.com_wrapper import full_name_key, pick_presentation  # noqa: E402

macos_only = pytest.mark.skipif(sys.platform != "darwin", reason="the Apple Event implementation")

NAME = unicodedata.normalize("NFC", "確認用デッキ.pptx")
APART = unicodedata.normalize("NFD", NAME)


def test_the_two_forms_are_not_equal_as_strings():
    assert NAME != APART


@pytest.mark.parametrize("wanted", [NAME, "/d/" + NAME, NAME[:-5], APART, "/d/" + APART])
@pytest.mark.parametrize("answered", [NAME, APART])
def test_a_call_names_the_deck_in_either_form(answered, wanted):
    decks = [("/d/Other.pptx", "Other.pptx", "other"), ("/d/" + answered, answered, "deck")]
    assert pick_presentation(decks, wanted) == "deck"


def test_a_full_name_is_compared_in_one_form():
    assert full_name_key("/d/" + NAME) == full_name_key("/d/" + APART)


class Deck:
    """A saved deck, renamed by a save and answering its name decomposed."""

    def __init__(self, app, full):
        self.app, self.full = app, unicodedata.normalize("NFD", full)

    def full_name(self):
        return self.full

    def name(self):
        return os.path.basename(self.full)


class SavedDeck(Deck):
    """The reference held before the save: it is addressed by the old name."""

    stale = False

    def save(self, in_, as_):
        with open(in_.path, "wb") as f:
            f.write(b"deck")
        self.stale = True
        self.app.presentations = [None, Deck(self.app, in_.path)]

    def full_name(self):
        if self.stale:
            raise RuntimeError("-1728")
        return self.full


@pytest.fixture
def mac(monkeypatch, tmp_path):
    from ppt_mac import presentation

    container = tmp_path / "container"
    container.mkdir()
    app = type("App", (), {})()
    app.presentations = [None, SavedDeck(app, "Presentation1")]
    monkeypatch.setattr(presentation, "EXPORT_STAGING_DIR", str(container))
    monkeypatch.setattr(presentation, "_COPIES_FILE", str(container / "copies.json"))
    monkeypatch.setattr(presentation, "_EXTERNAL_COPIES", {})
    monkeypatch.setattr(presentation, "staging_dir", lambda d: d)
    monkeypatch.setattr(presentation, "count", lambda ref: len(ref) - 1)
    monkeypatch.setattr(presentation, "_full_names",
                        lambda app: [d.full for d in app.presentations[1:]])
    monkeypatch.setattr(presentation.ppt, "_get_app_impl", lambda **kw: app)
    monkeypatch.setattr(presentation, "_resolve_presentation",
                        lambda app, **kw: app.presentations[1])
    return presentation, app, container, tmp_path


@macos_only
def test_save_as_finds_the_deck_it_renamed(mac):
    presentation, app, _, tmp_path = mac
    result = presentation._save_presentation_as_impl(str(tmp_path / NAME), None, None, None)
    assert result["success"]
    assert unicodedata.normalize("NFC", result["name"]) == NAME


@macos_only
@pytest.mark.parametrize("restarted", [False, True])
def test_a_later_save_refreshes_the_callers_copy(mac, monkeypatch, restarted):
    presentation, app, _, tmp_path = mac
    target = str(tmp_path / NAME)
    presentation._save_presentation_as_impl(target, None, None, None)
    if restarted:
        monkeypatch.setattr(presentation, "_EXTERNAL_COPIES", {})
    held = app.presentations[1].full
    with open(held, "wb") as f:
        f.write(b"edited")
    assert presentation._refresh_external_copy(held) == target
    with open(target, "rb") as f:
        assert f.read() == b"edited"


@macos_only
def test_another_deck_of_that_name_is_not_written_over(mac):
    presentation, app, container, tmp_path = mac
    app.presentations = [None, Deck(app, str(container / NAME))]
    staged = presentation._free_staged_path(app, str(tmp_path / NAME))
    assert os.path.basename(staged) == NAME[:-5] + "-2.pptx"


@macos_only
def test_a_deck_is_resolved_and_activated_by_a_typed_name(monkeypatch):
    from backend import mac_ae

    deck = Deck(None, "/d/" + NAME)
    monkeypatch.setattr(mac_ae, "elements", lambda ref: [deck])
    app = type("App", (), {"presentations": None})()
    assert mac_ae.resolve_presentation(app, presentation_name=NAME) is deck

    wrapper = mac_ae.ppt
    # On the class: undone on the shared instance, the attribute would stay on
    # it and hide what a later test sets on the class.
    monkeypatch.setattr(type(wrapper), "_get_app_impl", lambda self, **kw: app)
    monkeypatch.setattr(type(wrapper), "_presentations", lambda self, app: [deck])
    monkeypatch.setattr(wrapper, "_target_pres_full_name", None)
    monkeypatch.setattr(mac_ae, "target_window", lambda p: type(
        "Window", (), {"activate": lambda self: None})())
    monkeypatch.setattr(mac_ae, "autosave_of", lambda name: {})
    assert wrapper._set_target_pres_impl(NAME)["index"] == 1
