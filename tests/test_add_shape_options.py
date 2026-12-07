"""ppt_add_textbox's auto_size and ppt_add_shape's rotation, on COM.

A text box lined up with a card came back 19 pt tall instead of 28, because a
text box fits its text; and every arrow triangle needed a second call to turn
it. Both are set as the shape is made, and the rotation is read back.
"""

import sys
from types import SimpleNamespace
from unittest.mock import patch

sys.path.insert(0, "src")

import pytest

# Drives the COM implementation through fakes. On macOS the Apple Event one of
# the same name takes its place, so the fakes are never reached.
windows_only = pytest.mark.skipif(
    sys.platform != "win32",
    reason="on macOS the Apple Event impl takes the place of the COM one",
)


class _Shape:
    def __init__(self, height, keeps_rotation=True):
        self.Name = "Shape 1"
        self.Height = height
        self.ZOrderPosition = 1
        self._keeps = keeps_rotation
        self._rotation = 0.0
        self.TextFrame = SimpleNamespace(
            AutoSize=1, VerticalAnchor=1,
            TextRange=SimpleNamespace(Text="", Font=SimpleNamespace(),
                                      ParagraphFormat=SimpleNamespace()),
        )
        self.Fill = SimpleNamespace()
        self.Line = SimpleNamespace()

    @property
    def Rotation(self):  # noqa: N802 - COM's name
        return self._rotation

    @Rotation.setter
    def Rotation(self, value):  # noqa: N802 - COM's name
        if self._keeps:
            self._rotation = value


def _run(impl_name, *args, keeps_rotation=True, height=28):
    import ppt_com.shapes as shapes

    made = _Shape(height, keeps_rotation)
    slide = SimpleNamespace(Shapes=SimpleNamespace(
        AddTextbox=lambda **kw: made, AddShape=lambda **kw: made))
    pres = SimpleNamespace(Slides=lambda i: slide)
    with patch.object(shapes.ppt, "_get_app_impl", return_value=object()), \
            patch.object(shapes.ppt, "_get_pres_impl", return_value=pres), \
            patch.object(shapes, "goto_slide"), \
            patch.object(shapes, "place_in_zorder", return_value={}), \
            patch.object(shapes, "_apply_shape_attrs",
                         return_value={"success": True, "shape_name": "Shape 1"}):
        result = getattr(shapes, impl_name)(*args)
    return made, result


@windows_only
def test_a_text_box_told_to_keep_its_height_keeps_it():
    from ppt_com.constants import ppAutoSizeNone

    box, _ = _run("_add_textbox_impl", 1, 10, 10, 300, 28, "Hello",
                  None, None, None, None, None, None, None, "front", "none")
    assert box.TextFrame.AutoSize == ppAutoSizeNone
    assert box.Height == 28


@windows_only
def test_a_shape_is_rotated_as_it_is_made():
    arrow, result = _run("_add_shape_impl", 1, 7, 10, 10, 28, 20, None,
                         None, None, None, None, None, None,
                         None, None, None, None, None,
                         None, None, None, None, None, "front", 90)
    assert arrow.Rotation == 90
    assert "warnings" not in result


@windows_only
def test_a_rotation_that_does_not_take_is_reported():
    _, result = _run("_add_shape_impl", 1, 7, 10, 10, 28, 20, None,
                     None, None, None, None, None, None,
                     None, None, None, None, None,
                     None, None, None, None, None, "front", 90,
                     keeps_rotation=False)
    assert any("rotation 90" in w for w in result["warnings"])


def test_the_rotation_check_allows_a_full_turn():
    from ppt_com.shapes import _rotation_warning

    assert _rotation_warning(-90, 270.0) is None
    assert _rotation_warning(90, 90.0) is None
    assert _rotation_warning(90, 0.0)
    assert _rotation_warning(90, None)


# ---------------------------------------------------------------------------
# ppt_set_chart_series data_label_font_size on COM
# ---------------------------------------------------------------------------
class _StuckFont:
    """A font that keeps its size whatever is written to it."""

    @property
    def Size(self):  # noqa: N802 - COM's name
        return 10.0

    @Size.setter
    def Size(self, value):  # noqa: N802 - COM's name
        pass


class _StuckColour:
    """A colour that stays black whatever is written to it."""

    @property
    def RGB(self):  # noqa: N802 - COM's name
        return 0

    @RGB.setter
    def RGB(self, value):  # noqa: N802 - COM's name
        pass


class _Fill:
    def __init__(self, keeps=True):
        self.ForeColor = SimpleNamespace() if keeps else _StuckColour()
        self.solid = False

    def Solid(self):  # noqa: N802 - COM's name
        self.solid = True


class _Point:
    def __init__(self, keeps=True):
        self.Format = SimpleNamespace(Fill=_Fill(keeps),
                                      Line=SimpleNamespace(ForeColor=SimpleNamespace()))


class _Series:
    def __init__(self, labels, keeps=True, chart_type=5, points=4, points_keep=True):
        self.HasDataLabels = labels
        self.ChartType = chart_type
        self._font = SimpleNamespace(Size=10.0) if keeps else _StuckFont()
        self._keeps = keeps
        self.Format = SimpleNamespace(Fill=SimpleNamespace(ForeColor=SimpleNamespace()),
                                      Line=SimpleNamespace())
        self.points = [_Point(points_keep) for _ in range(points)]
        self.labels = SimpleNamespace(ShowValue=True, ShowPercentage=False,
                                      ShowCategoryName=False, ShowSeriesName=False,
                                      ShowLegendKey=False, ShowBubbleSize=False,
                                      Position=5, Font=self._font)

    def DataLabels(self):  # noqa: N802 - COM's name
        return self.labels

    def Points(self, index=None):  # noqa: N802 - COM's name
        if index is None:
            return SimpleNamespace(Count=len(self.points))
        return self.points[index - 1]


def _series_call(series, *args):
    import ppt_com.charts as charts

    shape = SimpleNamespace(Name="Sales", Chart=SimpleNamespace(SeriesCollection=lambda i: series))
    with patch.object(charts.ppt, "_get_app_impl", return_value=object()), \
            patch.object(charts.ppt, "_get_pres_impl",
                         return_value=SimpleNamespace(Slides=lambda i: object())), \
            patch.object(charts, "goto_slide"), \
            patch.object(charts, "_get_chart_shape", return_value=shape):
        return charts._set_chart_series_impl(1, "Sales", 1, *args)


@windows_only
def test_com_sets_the_label_size():
    series = _Series(labels=False)
    result = _series_call(series, None, True, None, 16)
    assert series.HasDataLabels is True and series._font.Size == 16
    assert "warnings" not in result


class _ResettingSeries(_Series):
    """Writing HasDataLabels rebuilds the labels, as PowerPoint does."""

    @property
    def HasDataLabels(self):  # noqa: N802 - COM's name
        return self._has

    @HasDataLabels.setter
    def HasDataLabels(self, value):  # noqa: N802 - COM's name
        self._has = value
        if value and hasattr(self, "labels"):
            self.labels.ShowValue, self.labels.ShowPercentage = True, False


@windows_only
def test_com_leaves_labels_that_already_show_alone():
    # Round 5: show_data_labels=true on a pie showing shares put the values back.
    series = _ResettingSeries(labels=True, chart_type=5)
    series.labels.ShowValue, series.labels.ShowPercentage = False, True
    _series_call(series, None, True, None, 16)
    assert series.labels.ShowPercentage is True and series.labels.ShowValue is False


@windows_only
def test_com_refuses_a_size_for_labels_that_do_not_show():
    series = _Series(labels=False)
    result = _series_call(series, "#FF0000", None, None, 16)
    assert "show_data_labels=true" in result["error"]
    assert not hasattr(series.Format.Fill.ForeColor, "RGB")


@windows_only
def test_com_reports_a_size_that_does_not_take():
    result = _series_call(_Series(labels=True, keeps=False), None, None, None, 16)
    assert any("data_label_font_size 16" in w for w in result["warnings"])


def test_the_label_size_is_checked_before_anything_is_written():
    from pydantic import ValidationError

    from ppt_com.charts import SetChartSeriesInput

    assert SetChartSeriesInput(slide_index=1, shape_name_or_index="S", series_index=1,
                               data_label_font_size=16).data_label_font_size == 16
    with pytest.raises(ValidationError):
        SetChartSeriesInput(slide_index=1, shape_name_or_index="S", series_index=1,
                            data_label_font_size=0)


# ---------------------------------------------------------------------------
# ppt_set_chart_series points and label styles on COM
# ---------------------------------------------------------------------------
GREY, ACCENT, WHITE = "#D9D9D9", "#1A8FE8", "#FFFFFF"


def _rgb(hex_value):
    from utils.color import hex_to_int

    return hex_to_int(hex_value)


@windows_only
def test_com_styles_a_pie_the_way_designers_do():
    series = _Series(labels=False, points=5)
    result = _series_call(series, None, True, None, 20, [GREY, GREY, GREY, ACCENT, None],
                          WHITE, WHITE, "inside_end", True, ["percentage"])
    assert "warnings" not in result and result["success"] is True
    assert [p.Format.Fill.ForeColor.__dict__.get("RGB") for p in series.points] == [
        _rgb(GREY), _rgb(GREY), _rgb(GREY), _rgb(ACCENT), None]
    assert all(p.Format.Fill.solid for p in series.points[:4])
    assert all(p.Format.Line.Visible == -1 and p.Format.Line.ForeColor.RGB == _rgb(WHITE)
               for p in series.points)
    labels = series.labels
    assert (labels.ShowValue, labels.ShowPercentage, labels.ShowCategoryName) == (False, True, False)
    assert labels.Position == 3  # xlLabelPositionInsideEnd
    assert (labels.Font.Color, labels.Font.Bold, labels.Font.Size) == (_rgb(WHITE), True, 20)


@windows_only
def test_com_refuses_more_colours_than_points_before_writing():
    series = _Series(labels=True, points=5)
    result = _series_call(series, "#FF0000", None, None, None, [GREY] * 6)
    assert "point_colors has 6 entries" in result["error"]
    assert not hasattr(series.Format.Fill.ForeColor, "RGB")


@windows_only
def test_com_refuses_a_position_the_chart_cannot_take_before_writing():
    series = _Series(labels=True, chart_type=52)  # xlColumnStacked
    result = _series_call(series, "#FF0000", None, None, None, None, None, None, "outside_end")
    assert "cannot put its labels at 'outside_end'" in result["error"]
    assert not hasattr(series.Format.Fill.ForeColor, "RGB")


@windows_only
def test_com_refuses_label_styles_for_labels_that_do_not_show():
    series = _Series(labels=False)
    result = _series_call(series, None, None, None, None, None, None, WHITE)
    assert "show_data_labels=true with data_label_color" in result["error"]
    assert not hasattr(series.labels.Font, "Color")


@windows_only
def test_com_reports_a_point_colour_that_does_not_take():
    series = _Series(labels=True, points_keep=False)
    result = _series_call(series, None, None, None, None, [ACCENT])
    assert any(w.startswith("point_colors[0] #1A8FE8 did not take") for w in result["warnings"])


@windows_only
def test_com_contents_turn_off_what_they_do_not_name():
    series = _Series(labels=True)
    series.labels.ShowSeriesName = series.labels.ShowLegendKey = True
    series.labels.ShowBubbleSize = False
    result = _series_call(series, None, None, None, None, None, None, None, None, None,
                          ["value"])
    assert (series.labels.ShowSeriesName, series.labels.ShowLegendKey) == (False, False)
    assert series.labels.ShowValue is True and "warnings" not in result


def test_point_and_label_styles_are_checked_before_anything_is_written():
    from pydantic import ValidationError

    from ppt_com.charts import SetChartSeriesInput

    def make(**kwargs):
        return SetChartSeriesInput(slide_index=1, shape_name_or_index="S", series_index=1, **kwargs)

    got = make(point_colors=["#d9d9d9", None, "#1a8fe8"], point_line_color="#fff",
               data_label_color="#FFFFFF", data_label_contents=["category_name", "percentage"],
               data_label_position="best_fit", data_label_bold=True)
    assert got.point_colors == [GREY, None, ACCENT]
    assert got.point_line_color == WHITE
    for bad in (dict(point_colors=[]), dict(point_colors=["accent1"]),
                dict(point_line_color="none"), dict(data_label_color="#12"),
                dict(data_label_position="above"), dict(data_label_contents=["value", "value"]),
                dict(data_label_contents=["series_name"]),
                dict(show_data_labels=False, data_label_bold=True)):
        with pytest.raises(ValidationError):
            make(**bad)


def test_has_title_is_checked_before_anything_is_written():
    from pydantic import ValidationError

    from ppt_com.charts import FormatChartInput

    base = dict(slide_index=1, shape_name_or_index="Pie")
    assert FormatChartInput(**base, has_title=False).has_title is False
    with pytest.raises(ValidationError, match="pass title"):
        FormatChartInput(**base, has_title=True)
    with pytest.raises(ValidationError, match="title_top"):
        FormatChartInput(**base, has_title=False, title_top=4)


@windows_only
def test_com_removes_the_title():
    import ppt_com.charts as charts

    chart = SimpleNamespace(HasTitle=True, HasLegend=False)
    shape = SimpleNamespace(Name="Pie", Chart=chart)
    with patch.object(charts.ppt, "_get_app_impl", return_value=object()), \
            patch.object(charts.ppt, "_get_pres_impl",
                         return_value=SimpleNamespace(Slides=lambda i: object())), \
            patch.object(charts, "goto_slide"), \
            patch.object(charts, "_get_chart_shape", return_value=shape):
        result = charts._format_chart_impl(1, "Pie", *([None] * 10), False)
    assert chart.HasTitle is False and result["has_title"] is False
