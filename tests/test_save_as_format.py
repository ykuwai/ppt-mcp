"""ppt_save_presentation_as writes the format the file's extension names.

PowerPoint for Mac wrote a .pptx under a .ppsx name when no format was given,
and PowerPoint then refused to open it ("the file's extension has been
changed", 16.115.3, 2026-12-13).
"""

import sys

import pytest
from pydantic import ValidationError

from ppt_com.constants import (
    ppSaveAsOpenXMLPresentation,
    ppSaveAsOpenXMLShow,
    ppSaveAsPDF,
)
from ppt_com.save_formats import save_format_key


@pytest.mark.parametrize("path, fmt, want", [
    ("deck.ppsx", None, "ppsx"),
    ("DECK.PPSX", None, "ppsx"),
    ("deck.pptm", None, "pptm"),
    ("deck.potx", None, "potx"),
    ("deck.pdf", None, "pdf"),
    ("deck.jpeg", None, "jpg"),
    ("deck", None, None),
    ("deck.ppsx", "PPSX", "ppsx"),
    ("deck.ppsx", "default", "default"),
    ("deck.data", "pptx", "pptx"),
])
def test_the_extension_names_the_format(path, fmt, want):
    assert save_format_key(path, fmt) == want


def test_a_format_the_extension_contradicts_is_refused():
    with pytest.raises(ValueError, match="disagree.*\\.ppsx file holds the ppsx format"):
        save_format_key("/d/show.ppsx", "pptx")


def test_an_extension_no_format_holds_is_refused():
    with pytest.raises(ValueError, match="No format is known for the extension .txt"):
        save_format_key("/d/deck.txt", None)


def test_an_unknown_format_is_refused():
    with pytest.raises(ValueError, match="Unknown format 'key'"):
        save_format_key("/d/deck", "key")


def test_the_input_model_refuses_before_powerpoint_is_touched():
    from ppt_com.presentation import SavePresentationAsInput

    with pytest.raises(ValidationError, match="disagree"):
        SavePresentationAsInput(file_path="/d/show.ppsx", format="pptx")
    assert SavePresentationAsInput(file_path="/d/show.ppsx").format is None


@pytest.mark.skipif(sys.platform != "win32", reason="drives the COM implementation")
@pytest.mark.parametrize("path, fmt, want", [
    ("C:\\d\\show.ppsx", None, ppSaveAsOpenXMLShow),
    ("C:\\d\\deck.pptx", None, ppSaveAsOpenXMLPresentation),
    ("C:\\d\\deck.pdf", None, ppSaveAsPDF),
    ("C:\\d\\deck", None, None),
])
def test_windows_names_the_format_to_saveas(monkeypatch, path, fmt, want):
    from ppt_com import presentation

    saved = []

    class Pres:
        Name = "deck"
        FullName = path

        def SaveAs(self, **kwargs):
            saved.append(kwargs)

    monkeypatch.setattr(presentation.ppt, "_get_app_impl", lambda: object())
    monkeypatch.setattr(presentation, "_resolve_presentation", lambda app, **kw: Pres())
    presentation._save_presentation_as_impl(path, fmt, None, None)
    assert saved[0].get("FileFormat") == want


@pytest.mark.skipif(sys.platform != "darwin", reason="the Apple Event implementation")
class TestMac:
    @pytest.fixture
    def mac(self, monkeypatch, tmp_path):
        from appscript import k

        from ppt_mac import presentation

        container = tmp_path / "container"
        container.mkdir()
        asked = []

        class Pres:
            def __init__(self):
                self.full = "Presentation1"

            def save(self, in_, as_):
                asked.append(as_)
                staged = in_.path
                with open(staged, "wb") as f:
                    f.write(b"deck")
                self.full = staged

            def full_name(self):
                return self.full

            def name(self):
                import os

                return os.path.basename(self.full)

        pres = Pres()
        monkeypatch.setattr(presentation.ppt, "_get_app_impl", lambda **kw: object())
        monkeypatch.setattr(presentation, "_resolve_presentation", lambda app, **kw: pres)
        monkeypatch.setattr(presentation, "staging_dir", lambda d: d)
        monkeypatch.setattr(presentation, "_free_staged_path",
                            lambda app, target: str(container / target.rsplit("/", 1)[-1]))
        monkeypatch.setattr(presentation, "_presentation_at", lambda app, path: pres)
        monkeypatch.setattr(presentation, "_remember_copy", lambda staged, target: None)
        return presentation, asked, k, tmp_path

    def test_a_slide_show_file_is_saved_as_one(self, mac):
        presentation, asked, k, tmp_path = mac
        result = presentation._save_presentation_as_impl(
            str(tmp_path / "show.ppsx"), None, None, None)
        assert result["success"] and asked == [k.save_as_Open_XML_show]

    def test_a_deck_is_still_saved_as_pptx(self, mac):
        presentation, asked, k, tmp_path = mac
        presentation._save_presentation_as_impl(str(tmp_path / "deck.pptx"), None, None, None)
        assert asked == [k.save_as_Open_XML_presentation]

    def test_a_format_the_mac_cannot_write_is_refused_before_saving(self, mac):
        presentation, asked, k, tmp_path = mac
        result = presentation._save_presentation_as_impl(
            str(tmp_path / "show.ppsm"), None, None, None)
        assert result["error"] == "Saving as ppsm is not available on macOS"
        assert asked == []
