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


class _Series:
    def __init__(self, labels, keeps=True):
        self.HasDataLabels = labels
        self._font = SimpleNamespace(Size=10.0) if keeps else _StuckFont()
        self._keeps = keeps
        self.Format = SimpleNamespace(Fill=SimpleNamespace(ForeColor=SimpleNamespace()),
                                      Line=SimpleNamespace())

    def DataLabels(self):  # noqa: N802 - COM's name
        outer = self

        class _Labels:
            @property
            def Font(self):  # noqa: N802 - COM's name
                return outer._font
        return _Labels()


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
