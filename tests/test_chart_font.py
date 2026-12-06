"""A chart whose Japanese is drawn in another font than the slide's text.

Round 10's deck set all its text in Hiragino Sans by name and its theme's East
Asian font to Hiragino Sans, and its charts still showed 游ゴシック: a chart
names no font and draws Japanese in the theme's own font for Japanese
(``<a:font script="Jpan">``), which was left at 游ゴシック. PowerPoint said so on
the Mac and on Windows (2026-12-06), and it is read here from the saved file.
"""

import sys
import zipfile

sys.path.insert(0, "src")

from ppt_com import layout_check  # noqa: E402
from ppt_com.constants import msoChart, msoTextBox  # noqa: E402
from utils.package import package_facts  # noqa: E402

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
NS = f'xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"'


def rels(*entries):
    return ('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(f'<Relationship Id="{i}" Target="{t}" Type="x/{k}"/>' for i, t, k in entries)
            + "</Relationships>")


def theme(jpan="游ゴシック", ea="Hiragino Sans", heading_jpan="游ゴシック Light"):
    def family(tag, script):
        jp = f'<a:font script="Jpan" typeface="{script}"/>' if script is not None else ""
        return (f'<a:{tag}><a:latin typeface="Hiragino Sans"/><a:ea typeface="{ea}"/>'
                f'<a:cs typeface=""/>{jp}<a:font script="Hang" typeface="맑은 고딕"/></a:{tag}>')
    return (f'<a:theme xmlns:a="{A}"><a:themeElements><a:fontScheme name="x">'
            f'{family("majorFont", heading_jpan)}{family("minorFont", jpan)}'
            '</a:fontScheme></a:themeElements></a:theme>')


def text_box(name, words, ea=None, shape_id=3, title=False):
    holder = '<p:nvPr><p:ph type="title"/></p:nvPr>' if title else "<p:nvPr/>"
    font = f'<a:ea typeface="{ea}"/>' if ea else ""
    return (f'<p:sp><p:nvSpPr><p:cNvPr id="{shape_id}" name="{name}"/><p:cNvSpPr/>{holder}</p:nvSpPr>'
            f'<p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="ja-JP">{font}</a:rPr>'
            f'<a:t>{words}</a:t></a:r></a:p></p:txBody></p:sp>')


CHART_FRAME = (
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="グラフ"/><p:cNvGraphicFramePr/>'
    '<p:nvPr/></p:nvGraphicFramePr><p:xfrm/><a:graphic><a:graphicData uri="http://schemas.'
    f'openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="{C}" r:id="rId9"/>'
    '</a:graphicData></a:graphic></p:graphicFrame>')


def chart(category="ドライバー連絡", ea=None):
    font = f'<a:ea typeface="{ea}"/>' if ea else ""
    return (f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:barChart><c:ser>'
            '<c:tx><c:strRef><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>時間</c:v></c:pt>'
            '</c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:strCache><c:ptCount val="1"/>'
            f'<c:pt idx="0"><c:v>{category}</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val>'
            '<c:numRef><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>3</c:v></c:pt></c:numCache>'
            '</c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart>'
            f'<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400">{font}</a:defRPr>'
            '</a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr></c:chartSpace>')


def deck(tmp_path, shapes, chart_xml, the_theme=None):
    path = tmp_path / "deck.pptx"
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("ppt/presentation.xml",
                         f'<p:presentation {NS}><p:sldIdLst><p:sldId id="256" r:id="rId2"/>'
                         '</p:sldIdLst></p:presentation>')
        archive.writestr("ppt/_rels/presentation.xml.rels", rels(("rId2", "slides/slide1.xml", "slide")))
        archive.writestr("ppt/slides/slide1.xml",
                         f'<p:sld {NS}><p:cSld><p:spTree>{"".join(shapes)}{CHART_FRAME}'
                         '</p:spTree></p:cSld></p:sld>')
        archive.writestr("ppt/slides/_rels/slide1.xml.rels", rels(
            ("rId1", "../slideLayouts/slideLayout1.xml", "slideLayout"),
            ("rId9", "../charts/chart1.xml", "chart")))
        archive.writestr("ppt/slideLayouts/slideLayout1.xml",
                         f'<p:sldLayout {NS}><p:cSld><p:spTree/></p:cSld></p:sldLayout>')
        archive.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", rels(
            ("rId1", "../slideMasters/slideMaster1.xml", "slideMaster")))
        archive.writestr("ppt/slideMasters/slideMaster1.xml",
                         f'<p:sldMaster {NS}><p:cSld><p:spTree/></p:cSld></p:sldMaster>')
        archive.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", rels(
            ("rId1", "../theme/theme1.xml", "theme")))
        archive.writestr("ppt/theme/theme1.xml", the_theme or theme())
        archive.writestr("ppt/charts/chart1.xml", chart_xml)
    return package_facts(path, [1])


class TestReadFromTheFile:
    def test_a_chart_that_names_no_font_takes_the_themes_japanese_one(self, tmp_path):
        facts = deck(tmp_path, [text_box("本文", "配車の見直し", ea="Hiragino Sans")], chart())

        assert facts["charts"][1]["グラフ"]["japanese_font"] == {"font": "游ゴシック", "by_name": False}
        assert facts["japanese_text"] == {1: "Hiragino Sans"}

    def test_a_theme_reference_is_the_themes_japanese_font_too(self, tmp_path):
        """Set to "+mn-ea" on the Mac, the chart still read 游ゴシック."""
        facts = deck(tmp_path, [], chart(ea="+mn-ea"))

        assert facts["charts"][1]["グラフ"]["japanese_font"]["font"] == "游ゴシック"

    def test_a_chart_that_names_its_font_is_drawn_in_it(self, tmp_path):
        facts = deck(tmp_path, [], chart(ea="Hiragino Sans"))

        assert facts["charts"][1]["グラフ"]["japanese_font"] == {
            "font": "Hiragino Sans", "by_name": True}

    def test_a_theme_with_no_japanese_font_falls_back_to_its_east_asian_one(self, tmp_path):
        facts = deck(tmp_path, [text_box("本文", "配車")], chart(),
                     theme(jpan=None, heading_jpan=None, ea="BIZ UDPゴシック"))

        assert facts["charts"][1]["グラフ"]["japanese_font"]["font"] == "BIZ UDPゴシック"
        assert facts["japanese_text"] == {1: "BIZ UDPゴシック"}

    def test_a_chart_without_japanese_is_not_judged(self, tmp_path):
        facts = deck(tmp_path, [], chart(category="Calls").replace("時間", "Hours"))

        assert "japanese_font" not in facts["charts"][1]["グラフ"]

    def test_text_is_counted_by_character(self, tmp_path):
        facts = deck(tmp_path, [
            text_box("本文", "配車業務の見直しのご提案", shape_id=3),
            text_box("注記", "連絡", ea="Hiragino Sans", shape_id=4)], chart())

        assert facts["japanese_text"] == {1: "游ゴシック"}

    def test_the_title_is_not_what_a_chart_is_matched_with(self, tmp_path):
        """A long title in a heading weight would otherwise outvote a short
        body, and the fix would put the whole deck in Hiragino Sans W6."""
        facts = deck(tmp_path, [
            text_box("タイトル", "時間外労働の上限に近いドライバーが9名います",
                     ea="Hiragino Sans W6", title=True),
            text_box("本文", "連絡", ea="Hiragino Sans", shape_id=4)], chart(ea="Hiragino Sans"))

        assert facts["japanese_text"] == {1: "Hiragino Sans"}
        shape = chart_shape(facts["charts"][1]["グラフ"]["japanese_font"])
        assert layout_check._chart_fonts(1, [shape], facts["japanese_text"][1]) == []

    def test_a_slide_with_only_a_title_is_not_judged(self, tmp_path):
        facts = deck(tmp_path, [text_box("タイトル", "配車業務の見直し", title=True)], chart())

        assert facts["japanese_text"] == {1: None}


def chart_shape(font):
    return {"name": "グラフ", "type": msoChart, "left": 36, "top": 168, "width": 600,
            "height": 300, "visible": True,
            "chart": {"categories": ["ドライバー連絡"], "series": [], "japanese_font": font}}


class TestTheFinding:
    def test_a_chart_in_the_themes_yu_gothic_beside_hiragino_text_is_reported(self):
        [finding] = layout_check._chart_fonts(
            4, [chart_shape({"font": "游ゴシック", "by_name": False})], "Hiragino Sans")

        assert finding["type"] == "chart_font" and finding["shapes"] == ["グラフ"]
        assert "'游ゴシック'" in finding["message"] and "'Hiragino Sans'" in finding["message"]
        assert ("ppt_set_default_fonts east_asian='Hiragino Sans' apply_to_existing=false"
                in finding["fix"])

    def test_a_chart_set_in_another_font_by_name_says_where_to_change_it(self):
        [finding] = layout_check._chart_fonts(
            4, [chart_shape({"font": "游ゴシック", "by_name": True})], "Hiragino Sans")

        assert "Home tab" in finding["fix"]
        assert "ppt_set_default_fonts" not in finding["fix"]

    def test_a_chart_in_the_texts_font_is_not_reported(self):
        assert layout_check._chart_fonts(
            4, [chart_shape({"font": "hiragino sans", "by_name": False})], "Hiragino Sans") == []

    def test_without_the_texts_font_nothing_is_judged(self):
        assert layout_check._chart_fonts(
            4, [chart_shape({"font": "游ゴシック", "by_name": False})], None) == []

    def test_the_slide_check_reports_it_once_the_file_is_read(self):
        text = {"name": "本文", "type": msoTextBox, "left": 660, "top": 168, "width": 240,
                "height": 60, "visible": True, "text": {}}
        slide = {"slide_index": 4, "shapes": [chart_shape(None), text]}
        layout_check._with_package([slide], {
            "charts": {4: {"グラフ": {"categories": ["連絡"], "series": [],
                                     "japanese_font": {"font": "游ゴシック", "by_name": False}}}},
            "japanese_text": {4: "Hiragino Sans"}})

        found = layout_check.slide_findings(slide, 960, 540)
        assert [f["type"] for f in found if f["type"] == "chart_font"] == ["chart_font"]
