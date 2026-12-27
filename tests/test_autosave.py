"""A deck with AutoSave on answers `autosave: true` instead of `saved`, so that
nobody is told that a deck PowerPoint saves by itself is unsaved."""

import sys
from types import SimpleNamespace
from unittest.mock import MagicMock

import pytest

from backend import mac_autosave
from utils.autosave import autosave_field, save_state

windows_only = pytest.mark.skipif(
    sys.platform != "win32", reason="drives a COM implementation")
mac_only = pytest.mark.skipif(sys.platform != "darwin", reason="the Apple Event impl")

URL = "https://d.docs.live.net/1/Deck.pptx"
LOCAL = "/Users/a/Deck.pptx"


class _NoAutoSave:
    Saved = 0

    @property
    def AutoSaveOn(self):
        raise AttributeError("AutoSaveOn")


@pytest.mark.parametrize("on", [True, -1])
def test_autosave_takes_the_place_of_saved(on):
    assert save_state(SimpleNamespace(AutoSaveOn=on, Saved=0)) == {"autosave": True}


@pytest.mark.parametrize("deck", [SimpleNamespace(AutoSaveOn=False, Saved=0), _NoAutoSave()])
def test_a_deck_the_user_saves_answers_saved(deck):
    assert save_state(deck) == {"saved": False}
    assert autosave_field(deck) == {}


def _com_deck(name, on):
    deck = MagicMock(FullName=name, Path="", ReadOnly=0, Saved=0, AutoSaveOn=on)
    deck.Name = name.rsplit("/", 1)[-1]
    deck.Coauthoring.PendingUpdates = False
    return deck


@windows_only
def test_the_windows_list_says_which_decks_autosave(monkeypatch):
    from ppt_com import app as mod

    decks = [_com_deck(URL, True), _com_deck("C:/Deck2.pptx", False)]
    presentations = MagicMock(side_effect=lambda i: decks[i - 1], Count=2)
    monkeypatch.setattr(mod.ppt, "_get_app_impl", lambda: SimpleNamespace(
        Presentations=presentations, ProtectedViewWindows=MagicMock(Count=0)))
    first, second = mod._list_presentations_impl()["presentations"]
    assert first["autosave"] is True and "saved" not in first
    assert second["saved"] is False and "autosave" not in second


@pytest.fixture
def bridge(monkeypatch):
    """The add-in, with URL on AutoSave; answers how often it was asked."""
    calls = []

    def run(impl):
        calls.append(impl)
        return impl()

    decks = [_com_deck(URL, True), _com_deck(LOCAL, False)]
    app = SimpleNamespace(Presentations=MagicMock(side_effect=lambda i: decks[i - 1], Count=2))
    monkeypatch.setattr(mac_autosave.vba, "ENABLED", True)
    monkeypatch.setattr(mac_autosave.vba, "current", lambda: SimpleNamespace(app=app))
    monkeypatch.setattr(mac_autosave.vba, "run", run)
    return calls


def test_the_mac_asks_the_add_in(bridge):
    assert mac_autosave.autosaved([URL, LOCAL]) == {URL}
    assert mac_autosave.autosave_of(URL) == {"autosave": True}


def test_the_add_in_is_not_asked_about_a_local_deck(bridge):
    assert mac_autosave.autosave_of(LOCAL) == {}
    assert bridge == []


def test_without_the_add_in_it_is_answered_like_off(bridge, monkeypatch):
    def refuse(impl):
        raise mac_autosave.vba.VbaUnavailable("no add-in")
    monkeypatch.setattr(mac_autosave.vba, "run", refuse)
    assert mac_autosave.autosave_of(URL) == {}
    monkeypatch.setattr(mac_autosave.vba, "ENABLED", False)
    assert mac_autosave.autosaved([URL]) == set()


@mac_only
def test_the_mac_list_says_which_decks_autosave(bridge, monkeypatch):
    from ppt_mac import app as mod

    def deck(name):
        return SimpleNamespace(
            name=lambda: "Deck.pptx", full_name=lambda: name, path=lambda: "x",
            slides=None, read_only=lambda: False, saved=lambda: False)
    monkeypatch.setattr(mod.ppt, "_get_app_impl", lambda: SimpleNamespace(presentations=None))
    monkeypatch.setattr(mod, "elements", lambda _: [deck(URL), deck(LOCAL)])
    monkeypatch.setattr(mod, "count", lambda _: 1)
    first, second = mod._list_presentations_impl()["presentations"]
    assert first["autosave"] is True and "saved" not in first
    assert second["saved"] is False and "autosave" not in second
    assert len(bridge) == 1


@windows_only
@pytest.mark.parametrize("on, expected", [(True, {"autosave": True}), (False, {"saved": False})])
def test_the_windows_info_says_it(monkeypatch, on, expected):
    from ppt_com import presentation as mod

    deck = _com_deck(URL, on)
    deck.PageSetup.SlideWidth, deck.PageSetup.SlideHeight = 960, 540
    monkeypatch.setattr(mod.ppt, "_get_app_impl", MagicMock())
    monkeypatch.setattr(mod, "_resolve_presentation", lambda app, **which: deck)
    monkeypatch.setattr(mod, "resolve_local_path", lambda name: None)
    info = mod._get_presentation_info_impl(None, None)
    assert {k: info[k] for k in ("autosave", "saved") if k in info} == expected


@windows_only
def test_activating_a_deck_on_windows_says_it():
    from utils.com_wrapper import PowerPointCOMWrapper

    wrapper = PowerPointCOMWrapper()
    deck = _com_deck(URL, True)
    wrapper._get_app_impl = lambda: SimpleNamespace(
        Presentations=MagicMock(side_effect=lambda i: deck, Count=1))
    assert wrapper._set_target_pres_impl(1)["autosave"] is True


@mac_only
@pytest.mark.parametrize("name, expected", [(URL, {"autosave": True}), (LOCAL, {"saved": False})])
def test_the_mac_info_says_it(bridge, monkeypatch, name, expected):
    from ppt_mac import presentation as mod

    deck = MagicMock()
    deck.full_name.return_value = name
    deck.saved.return_value = False
    deck.page_setup.slide_width.return_value = 960
    deck.slide_master.height.return_value = 540
    monkeypatch.setattr(mod.ppt, "_get_app_impl", MagicMock())
    monkeypatch.setattr(mod, "_resolve_presentation", lambda app, **which: deck)
    monkeypatch.setattr(mod, "resolve_local_path", lambda name: None)
    monkeypatch.setattr(mod, "count", lambda _: 1)
    info = mod._get_presentation_info_impl(None, None)
    assert {k: info[k] for k in ("autosave", "saved") if k in info} == expected
