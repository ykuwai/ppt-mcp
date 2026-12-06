"""The theme's own fonts for Japanese, Chinese and Korean.

PowerPoint draws Japanese in the theme's "Jpan" font, not its East Asian one,
wherever no font is set by name. Measured on Windows and on the Mac
(2026-12-06): with the East Asian slot set to Hiragino Sans or BIZ UDPゴシック
and the Jpan font left at 游ゴシック, a title read 游ゴシック Light, a text box
and every chart 游ゴシック. Rewriting the Jpan font through the scheme's own
file (ThemeFontScheme.Save, then Load) put all of them in the font asked for.
"""

import sys

import pytest

sys.path.insert(0, "src")

from ppt_com.advanced_ops import (  # noqa: E402
    read_script_fonts, rewrite_script_fonts, set_script_fonts,
)

macos_only = pytest.mark.skipif(
    sys.platform != "darwin", reason="the Apple Event backend needs appscript"
)

SCHEME = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<a:fontScheme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="x">'
    '<a:majorFont><a:latin typeface="Hiragino Sans"/><a:ea typeface="Hiragino Sans"/>'
    '<a:cs typeface=""/><a:font script="Jpan" typeface="游ゴシック Light"/>'
    '<a:font script="Hang" typeface="맑은 고딕"/><a:font script="Hans" typeface="等线 Light"/>'
    '<a:font script="Hant" typeface="新細明體"/><a:font script="Arab" typeface="Times New Roman"/>'
    '</a:majorFont><a:minorFont><a:latin typeface="Hiragino Sans"/>'
    '<a:ea typeface="Hiragino Sans"/><a:cs typeface=""/>'
    '<a:font script="Jpan" typeface="游ゴシック"/><a:font script="Hang" typeface="맑은 고딕"/>'
    '<a:font script="Hans" typeface="等线"/><a:font script="Hant" typeface="新細明體"/>'
    '<a:font script="Arab" typeface="Arial"/></a:minorFont></a:fontScheme>'
)


class TestRewrite:
    def test_the_east_asian_scripts_take_the_font_in_both_families(self):
        text, scripts = rewrite_script_fonts(SCHEME, "Hiragino Sans")

        assert scripts == ["Jpan", "Hans", "Hant", "Hang"]
        assert read_script_fonts(text) == {
            s: ["Hiragino Sans", "Hiragino Sans"] for s in ("Jpan", "Hang", "Hans", "Hant")}

    def test_every_other_script_and_the_rest_of_the_file_are_kept(self):
        text, _ = rewrite_script_fonts(SCHEME, "Hiragino Sans")

        assert '<a:font script="Arab" typeface="Times New Roman"/>' in text
        assert '<a:font script="Arab" typeface="Arial"/>' in text
        assert text.startswith('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n')
        assert text.replace("Hiragino Sans", "") == rewrite_script_fonts(
            SCHEME, "")[0].replace("Hiragino Sans", "")

    def test_a_name_with_markup_characters_is_escaped(self):
        text, _ = rewrite_script_fonts(SCHEME, 'A&B "C"')

        assert 'typeface="A&amp;B &quot;C&quot;"' in text

    def test_a_scheme_without_script_fonts_is_left_alone(self):
        plain = '<a:fontScheme><a:majorFont><a:ea typeface="X"/></a:majorFont></a:fontScheme>'

        assert rewrite_script_fonts(plain, "Hiragino Sans") == (plain, [])


class _Scheme:
    """A ThemeFontScheme whose Save writes its XML and Load reads it back."""

    def __init__(self, xml=SCHEME, loads=True):
        self.xml, self.loads, self.loaded = xml, loads, 0

    def Save(self, path):  # noqa: N802 - the COM member's name
        with open(path, "w", encoding="utf-8") as handle:
            handle.write(self.xml)

    def Load(self, path):  # noqa: N802 - the COM member's name
        self.loaded += 1
        if self.loads:
            with open(path, encoding="utf-8") as handle:
                self.xml = handle.read()


class TestSetScriptFonts:
    def test_the_scheme_is_loaded_back_with_the_font(self):
        scheme = _Scheme()

        assert set_script_fonts(scheme, "BIZ UDPゴシック") is None
        assert scheme.loaded == 1
        assert read_script_fonts(scheme.xml)["Jpan"] == ["BIZ UDPゴシック", "BIZ UDPゴシック"]

    def test_the_deck_is_marked_as_changed_so_a_save_writes_the_fonts(self):
        """Live on the Mac the deck stayed marked as saved after Load, and
        ppt_save_presentation then left the file with the old fonts."""
        class Deck:
            Saved = -1

        deck = Deck()
        set_script_fonts(_Scheme(), "BIZ UDPゴシック", deck)

        assert deck.Saved == 0

    def test_a_load_that_does_not_take_is_reported(self):
        warning = set_script_fonts(_Scheme(loads=False), "BIZ UDPゴシック")

        assert "Jpan (游ゴシック Light, 游ゴシック)" in warning
        assert "charts included" in warning

    def test_a_scheme_that_cannot_be_saved_is_reported_not_raised(self):
        class Broken(_Scheme):
            def Save(self, path):  # noqa: N802
                raise OSError("denied")

        warning = set_script_fonts(Broken(), "BIZ UDPゴシック")

        assert "denied" in warning
        assert "could not be set" in warning

    def test_nothing_is_loaded_when_there_is_nothing_to_rewrite(self):
        scheme = _Scheme(xml='<a:fontScheme><a:majorFont/></a:fontScheme>')

        assert set_script_fonts(scheme, "BIZ UDPゴシック") is None
        assert scheme.loaded == 0


@macos_only
class TestOnTheMac:
    def test_without_the_add_in_the_script_fonts_left_are_named(self, monkeypatch):
        from ppt_mac import advanced_ops
        from tests.test_mac_advanced import _fake_deck

        monkeypatch.setattr(advanced_ops.vba, "unavailable_reason", lambda: "turned off")
        with _fake_deck([]):
            result = advanced_ops._set_default_fonts_impl(None, "Hiragino Sans", False)

        assert result["theme_updated"] is True
        assert any("only the VBA add-in can set it" in w and "turned off" in w
                   for w in result["warnings"])

    def test_with_the_add_in_the_scheme_is_rewritten_through_it(self, monkeypatch):
        from ppt_mac import advanced_ops
        from tests.test_mac_advanced import _fake_deck

        scheme = _Scheme()
        ran = []

        def run(impl, *args):
            ran.append(impl)
            return set_script_fonts(scheme, *args)

        monkeypatch.setattr(advanced_ops.vba, "unavailable_reason", lambda: None)
        monkeypatch.setattr(advanced_ops.vba, "run", run)
        with _fake_deck([]):
            result = advanced_ops._set_default_fonts_impl(None, "Hiragino Sans", False)

        assert ran == [advanced_ops._set_script_fonts_com]
        assert "warnings" not in result
        assert read_script_fonts(scheme.xml)["Jpan"] == ["Hiragino Sans", "Hiragino Sans"]

    def test_a_latin_font_alone_leaves_the_script_fonts_and_the_add_in_alone(self, monkeypatch):
        from ppt_mac import advanced_ops
        from tests.test_mac_advanced import _fake_deck

        def run(*args):
            raise AssertionError("the add-in was used for a Latin font")

        monkeypatch.setattr(advanced_ops.vba, "unavailable_reason", lambda: None)
        monkeypatch.setattr(advanced_ops.vba, "run", run)
        with _fake_deck([]):
            result = advanced_ops._set_default_fonts_impl("Inter", None, False)

        assert "warnings" not in result
