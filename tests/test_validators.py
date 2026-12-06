"""Tests for Pydantic model validators in ppt_com modules.

Covers all model_validator decorated methods in:
- freeform.py: NodeSpec, BuildFreeformInput, InsertNodeInput
- tables.py: MergeTableCellsInput, SetTableBordersInput, SetTableDataInput
- advanced_ops.py: SetDefaultShapeStyleInput, CropPictureInput
- shapes.py: AddShapeInput
- layout.py: SetSlideBackgroundInput
- text.py: GetAllTextInput, SetBulletInput, SetParagraphFormatInput, CheckTypographyInput
- connectors.py: AddConnectorInput, FormatConnectorInput

These are pure Python tests — no COM or PowerPoint required.
"""

import sys
from unittest.mock import patch, MagicMock

sys.path.insert(0, "src")

import pytest
from pydantic import ValidationError

from ppt_com.freeform import (
    NodeSpec,
    BuildFreeformInput,
    InsertNodeInput,
)
from ppt_com.tables import (
    MergeTableCellsInput,
    SetTableBordersInput,
    SetTableDataInput,
)
from ppt_com.advanced_ops import SetDefaultShapeStyleInput, CropPictureInput, SetPictureFormatInput
from ppt_com.shapes import AddShapeInput, UpdateShapeInput
from ppt_com.animation import AddAnimationInput, RemoveAnimationInput, UpdateAnimationInput
from ppt_com.connectors import AddConnectorInput, FormatConnectorInput
from ppt_com.layout import SetSlideBackgroundInput
from ppt_com.presentation import CreatePresentationInput, OpenPresentationInput
from ppt_com.slides import (
    SetSlideNotesInput,
    DeleteSlideInput,
    DuplicateSlideInput,
    MoveSlideInput,
    CopySlideInput,
    _compute_final_order,
)
from ppt_com.text import (
    GetAllTextInput, SetBulletInput, SetParagraphFormatInput,
    CheckTypographyInput, FindReplaceTextInput,
    _is_latin, _char_type, _find_best_vbreak, _build_context,
)
from ppt_com.themes import (
    SetThemeColorsInput, PRESET_PALETTES,
    generate_palette_from_primary, _contrast_ratio,
)
from utils.validation import font_size_warning


# ============================================================================
# freeform.py — NodeSpec
# ============================================================================

class TestNodeSpec:
    """Tests for NodeSpec model validator."""

    def test_line_segment_valid(self):
        """Line segment with x1/y1 is accepted."""
        node = NodeSpec(segment_type="line", x1=100, y1=200)
        assert node.segment_type == "line"

    def test_line_forces_editing_type_to_auto(self):
        """Line segment forces editing_type to 'auto' regardless of input."""
        node = NodeSpec(segment_type="line", editing_type="corner", x1=10, y1=20)
        assert node.editing_type == "auto"

    def test_curve_auto_valid(self):
        """Curve with editing_type='auto' and x1/y1 is accepted."""
        node = NodeSpec(segment_type="curve", editing_type="auto", x1=50, y1=60)
        assert node.segment_type == "curve"
        assert node.editing_type == "auto"

    def test_curve_corner_valid(self):
        """Curve with editing_type='corner' and all 6 coordinates is accepted."""
        node = NodeSpec(
            segment_type="curve", editing_type="corner",
            x1=10, y1=20, x2=30, y2=40, x3=50, y3=60,
        )
        assert node.editing_type == "corner"

    def test_curve_corner_missing_x2(self):
        """Curve corner missing x2 raises ValidationError."""
        with pytest.raises(ValidationError, match="Missing.*x2"):
            NodeSpec(
                segment_type="curve", editing_type="corner",
                x1=10, y1=20, y2=40, x3=50, y3=60,
            )

    def test_curve_corner_missing_y2(self):
        """Curve corner missing y2 raises ValidationError."""
        with pytest.raises(ValidationError, match="Missing.*y2"):
            NodeSpec(
                segment_type="curve", editing_type="corner",
                x1=10, y1=20, x2=30, x3=50, y3=60,
            )

    def test_curve_corner_missing_x3(self):
        """Curve corner missing x3 raises ValidationError."""
        with pytest.raises(ValidationError, match="Missing.*x3"):
            NodeSpec(
                segment_type="curve", editing_type="corner",
                x1=10, y1=20, x2=30, y2=40, y3=60,
            )

    def test_curve_corner_missing_y3(self):
        """Curve corner missing y3 raises ValidationError."""
        with pytest.raises(ValidationError, match="Missing.*y3"):
            NodeSpec(
                segment_type="curve", editing_type="corner",
                x1=10, y1=20, x2=30, y2=40, x3=50,
            )

    def test_curve_corner_missing_all_extra(self):
        """Curve corner with no extra coordinates lists all missing fields."""
        with pytest.raises(ValidationError, match="Missing"):
            NodeSpec(
                segment_type="curve", editing_type="corner",
                x1=10, y1=20,
            )

    def test_curve_smooth_rejected(self):
        """Curve with editing_type='smooth' is rejected for new freeforms."""
        with pytest.raises(ValidationError, match="must be 'auto' or 'corner'"):
            NodeSpec(segment_type="curve", editing_type="smooth", x1=10, y1=20)

    def test_curve_symmetric_rejected(self):
        """Curve with editing_type='symmetric' is rejected for new freeforms."""
        with pytest.raises(ValidationError, match="must be 'auto' or 'corner'"):
            NodeSpec(segment_type="curve", editing_type="symmetric", x1=10, y1=20)

    def test_invalid_segment_type(self):
        """Invalid segment_type raises ValidationError."""
        with pytest.raises(ValidationError, match="must be 'line' or 'curve'"):
            NodeSpec(segment_type="arc", x1=10, y1=20)

    def test_segment_type_case_insensitive(self):
        """segment_type is case-insensitive."""
        node = NodeSpec(segment_type="LINE", x1=100, y1=200)
        assert node.segment_type == "LINE"

    def test_editing_type_case_insensitive(self):
        """editing_type is case-insensitive (lowered internally)."""
        node = NodeSpec(segment_type="curve", editing_type="AUTO", x1=50, y1=60)
        assert node.editing_type == "AUTO"

    def test_whitespace_stripped(self):
        """Leading/trailing whitespace is stripped from string fields."""
        node = NodeSpec(segment_type="  line  ", x1=10, y1=20)
        assert node.segment_type == "line"

    def test_line_auto_default_editing_type(self):
        """Line segment defaults editing_type to 'auto'."""
        node = NodeSpec(segment_type="line", x1=10, y1=20)
        assert node.editing_type == "auto"

    def test_curve_auto_ignores_extra_coords(self):
        """Curve auto does not reject extra x2/y2/x3/y3 (they are just unused)."""
        node = NodeSpec(
            segment_type="curve", editing_type="auto",
            x1=10, y1=20, x2=30, y2=40, x3=50, y3=60,
        )
        assert node.x2 == 30


# ============================================================================
# freeform.py — BuildFreeformInput
# ============================================================================

class TestBuildFreeformInput:
    """Tests for BuildFreeformInput model validator."""

    def _make_node(self, **overrides):
        """Helper to create a minimal valid node dict."""
        base = {"segment_type": "line", "x1": 100, "y1": 200}
        base.update(overrides)
        return base

    def test_valid_minimal(self):
        """Minimal valid input with one line node is accepted."""
        inp = BuildFreeformInput(
            slide_index=1, start_x=0, start_y=0,
            nodes=[self._make_node()],
        )
        assert inp.start_editing_type == "corner"

    def test_start_editing_type_auto(self):
        """start_editing_type='auto' is accepted."""
        inp = BuildFreeformInput(
            slide_index=1, start_x=0, start_y=0,
            start_editing_type="auto",
            nodes=[self._make_node()],
        )
        assert inp.start_editing_type == "auto"

    def test_start_editing_type_corner(self):
        """start_editing_type='corner' is accepted."""
        inp = BuildFreeformInput(
            slide_index=1, start_x=0, start_y=0,
            start_editing_type="corner",
            nodes=[self._make_node()],
        )
        assert inp.start_editing_type == "corner"

    def test_start_editing_type_smooth_rejected(self):
        """start_editing_type='smooth' is rejected."""
        with pytest.raises(ValidationError, match="must be 'auto' or 'corner'"):
            BuildFreeformInput(
                slide_index=1, start_x=0, start_y=0,
                start_editing_type="smooth",
                nodes=[self._make_node()],
            )

    def test_start_editing_type_symmetric_rejected(self):
        """start_editing_type='symmetric' is rejected."""
        with pytest.raises(ValidationError, match="must be 'auto' or 'corner'"):
            BuildFreeformInput(
                slide_index=1, start_x=0, start_y=0,
                start_editing_type="symmetric",
                nodes=[self._make_node()],
            )

    def test_start_editing_type_invalid_value_rejected(self):
        """start_editing_type with arbitrary invalid value is rejected."""
        with pytest.raises(ValidationError, match="must be 'auto' or 'corner'"):
            BuildFreeformInput(
                slide_index=1, start_x=0, start_y=0,
                start_editing_type="bogus",
                nodes=[self._make_node()],
            )

    def test_start_editing_type_case_insensitive(self):
        """start_editing_type is case-insensitive."""
        inp = BuildFreeformInput(
            slide_index=1, start_x=0, start_y=0,
            start_editing_type="AUTO",
            nodes=[self._make_node()],
        )
        assert inp.start_editing_type == "auto"

    def test_empty_nodes_rejected(self):
        """Empty nodes list is rejected (min_length=1)."""
        with pytest.raises(ValidationError):
            BuildFreeformInput(
                slide_index=1, start_x=0, start_y=0,
                nodes=[],
            )

    def test_slide_index_zero_rejected(self):
        """slide_index=0 is rejected (ge=1)."""
        with pytest.raises(ValidationError):
            BuildFreeformInput(
                slide_index=0, start_x=0, start_y=0,
                nodes=[self._make_node()],
            )

    def test_multiple_nodes(self):
        """Multiple valid nodes are accepted."""
        inp = BuildFreeformInput(
            slide_index=1, start_x=0, start_y=0,
            nodes=[
                self._make_node(),
                {"segment_type": "curve", "editing_type": "auto", "x1": 50, "y1": 60},
            ],
        )
        assert len(inp.nodes) == 2

    def test_nested_node_validation_propagates(self):
        """Invalid node in nodes list raises ValidationError."""
        with pytest.raises(ValidationError, match="must be 'line' or 'curve'"):
            BuildFreeformInput(
                slide_index=1, start_x=0, start_y=0,
                nodes=[{"segment_type": "invalid", "x1": 10, "y1": 20}],
            )


# ============================================================================
# freeform.py — InsertNodeInput
# ============================================================================

class TestInsertNodeInput:
    """Tests for InsertNodeInput model validator."""

    def test_line_valid(self):
        """Line segment insert is accepted."""
        inp = InsertNodeInput(
            slide_index=1, shape_name="s1", after_index=1,
            segment_type="line", x1=100, y1=200,
        )
        assert inp.segment_type == "line"

    def test_line_forces_editing_type_to_auto(self):
        """Line insert forces editing_type to 'auto' regardless of input."""
        inp = InsertNodeInput(
            slide_index=1, shape_name="s1", after_index=1,
            segment_type="line", editing_type="corner", x1=10, y1=20,
        )
        assert inp.editing_type == "auto"

    def test_curve_auto_valid(self):
        """Curve auto insert is accepted."""
        inp = InsertNodeInput(
            slide_index=1, shape_name="s1", after_index=1,
            segment_type="curve", editing_type="auto", x1=50, y1=60,
        )
        assert inp.editing_type == "auto"

    def test_curve_corner_valid(self):
        """Curve corner with all coordinates is accepted."""
        inp = InsertNodeInput(
            slide_index=1, shape_name="s1", after_index=1,
            segment_type="curve", editing_type="corner",
            x1=10, y1=20, x2=30, y2=40, x3=50, y3=60,
        )
        assert inp.editing_type == "corner"

    def test_curve_corner_missing_coords(self):
        """Curve corner insert missing coordinates raises ValidationError."""
        with pytest.raises(ValidationError, match="Missing"):
            InsertNodeInput(
                slide_index=1, shape_name="s1", after_index=1,
                segment_type="curve", editing_type="corner",
                x1=10, y1=20,
            )

    def test_curve_smooth_rejected(self):
        """Curve with editing_type='smooth' is rejected for insert."""
        with pytest.raises(ValidationError, match="must be 'auto' or 'corner'"):
            InsertNodeInput(
                slide_index=1, shape_name="s1", after_index=1,
                segment_type="curve", editing_type="smooth", x1=10, y1=20,
            )

    def test_curve_symmetric_rejected(self):
        """Curve with editing_type='symmetric' is rejected for insert."""
        with pytest.raises(ValidationError, match="must be 'auto' or 'corner'"):
            InsertNodeInput(
                slide_index=1, shape_name="s1", after_index=1,
                segment_type="curve", editing_type="symmetric", x1=10, y1=20,
            )

    def test_invalid_segment_type(self):
        """Invalid segment_type raises ValidationError."""
        with pytest.raises(ValidationError, match="must be 'line' or 'curve'"):
            InsertNodeInput(
                slide_index=1, shape_name="s1", after_index=1,
                segment_type="spline", x1=10, y1=20,
            )

    def test_after_index_zero_rejected(self):
        """after_index=0 is rejected (ge=1)."""
        with pytest.raises(ValidationError):
            InsertNodeInput(
                slide_index=1, shape_name="s1", after_index=0,
                segment_type="line", x1=10, y1=20,
            )

    def test_slide_index_zero_rejected(self):
        """slide_index=0 is rejected (ge=1)."""
        with pytest.raises(ValidationError):
            InsertNodeInput(
                slide_index=0, shape_name="s1", after_index=1,
                segment_type="line", x1=10, y1=20,
            )


# ============================================================================
# tables.py — SetTableDataInput
# ============================================================================

class TestSetTableDataInput:
    """Tests for SetTableDataInput validators."""

    def test_valid_basic(self):
        """Basic 2D data array is accepted."""
        inp = SetTableDataInput(
            slide_index=1, shape_name_or_index="Table1",
            data=[["A", "B"], ["C", "D"]],
        )
        assert inp.data == [["A", "B"], ["C", "D"]]
        assert inp.start_row == 1
        assert inp.start_col == 1
        assert inp.bold_first_row is False

    def test_custom_start_position(self):
        """Custom start_row and start_col are accepted."""
        inp = SetTableDataInput(
            slide_index=1, shape_name_or_index="Table1",
            data=[["X"]], start_row=3, start_col=2,
        )
        assert inp.start_row == 3
        assert inp.start_col == 2

    def test_bold_first_row(self):
        """bold_first_row=True is accepted."""
        inp = SetTableDataInput(
            slide_index=1, shape_name_or_index="Table1",
            data=[["Header1", "Header2"], ["Data1", "Data2"]],
            bold_first_row=True,
        )
        assert inp.bold_first_row is True

    def test_empty_data_rejected(self):
        """Empty data list raises ValidationError."""
        with pytest.raises(ValidationError, match="data must contain at least one row"):
            SetTableDataInput(
                slide_index=1, shape_name_or_index="Table1",
                data=[],
            )

    def test_empty_first_row_rejected(self):
        """Data with empty first row raises ValidationError."""
        with pytest.raises(ValidationError, match="data rows must contain at least one value"):
            SetTableDataInput(
                slide_index=1, shape_name_or_index="Table1",
                data=[[]],
            )

    def test_zero_start_row_rejected(self):
        """start_row=0 is rejected (ge=1)."""
        with pytest.raises(ValidationError):
            SetTableDataInput(
                slide_index=1, shape_name_or_index="Table1",
                data=[["A"]], start_row=0,
            )

    def test_zero_start_col_rejected(self):
        """start_col=0 is rejected (ge=1)."""
        with pytest.raises(ValidationError):
            SetTableDataInput(
                slide_index=1, shape_name_or_index="Table1",
                data=[["A"]], start_col=0,
            )

    def test_shape_name_or_index_accepts_int(self):
        """shape_name_or_index accepts an integer."""
        inp = SetTableDataInput(
            slide_index=1, shape_name_or_index=5,
            data=[["A"]],
        )
        assert inp.shape_name_or_index == 5

    def test_single_row_data(self):
        """Single row data is accepted."""
        inp = SetTableDataInput(
            slide_index=1, shape_name_or_index="T",
            data=[["Q1", "$1.2M", "+12%"]],
        )
        assert len(inp.data) == 1
        assert len(inp.data[0]) == 3


# ============================================================================
# tables.py — MergeTableCellsInput
# ============================================================================

class TestMergeTableCellsInput:
    """Tests for MergeTableCellsInput range order validator."""

    def test_valid_single_cell(self):
        """start == end (single cell merge) is accepted."""
        inp = MergeTableCellsInput(
            slide_index=1, shape_name_or_index="Table1",
            start_row=2, start_col=3, end_row=2, end_col=3,
        )
        assert inp.start_row == 2

    def test_valid_range(self):
        """Normal range where end >= start is accepted."""
        inp = MergeTableCellsInput(
            slide_index=1, shape_name_or_index="Table1",
            start_row=1, start_col=1, end_row=3, end_col=4,
        )
        assert inp.end_row == 3

    def test_end_row_less_than_start_row(self):
        """end_row < start_row raises ValidationError."""
        with pytest.raises(ValidationError, match="end_row.*must be >= start_row"):
            MergeTableCellsInput(
                slide_index=1, shape_name_or_index="Table1",
                start_row=5, start_col=1, end_row=2, end_col=3,
            )

    def test_end_col_less_than_start_col(self):
        """end_col < start_col raises ValidationError."""
        with pytest.raises(ValidationError, match="end_col.*must be >= start_col"):
            MergeTableCellsInput(
                slide_index=1, shape_name_or_index="Table1",
                start_row=1, start_col=5, end_row=3, end_col=2,
            )

    def test_both_end_less_than_start(self):
        """Both end_row and end_col less than start raises ValidationError."""
        with pytest.raises(ValidationError):
            MergeTableCellsInput(
                slide_index=1, shape_name_or_index="Table1",
                start_row=5, start_col=5, end_row=1, end_col=1,
            )

    def test_shape_name_or_index_accepts_int(self):
        """shape_name_or_index accepts an integer index."""
        inp = MergeTableCellsInput(
            slide_index=1, shape_name_or_index=3,
            start_row=1, start_col=1, end_row=2, end_col=2,
        )
        assert inp.shape_name_or_index == 3

    def test_zero_row_rejected(self):
        """start_row=0 is rejected (ge=1)."""
        with pytest.raises(ValidationError):
            MergeTableCellsInput(
                slide_index=1, shape_name_or_index="T",
                start_row=0, start_col=1, end_row=1, end_col=1,
            )


# ============================================================================
# tables.py — SetTableBordersInput
# ============================================================================

class TestSetTableBordersInput:
    """Tests for SetTableBordersInput validators."""

    def _base(self, **overrides):
        """Helper to create a minimal valid input dict."""
        base = {
            "slide_index": 1,
            "shape_name_or_index": "Table1",
            "sides": ["top"],
            "visible": True,
        }
        base.update(overrides)
        return base

    def test_valid_minimal(self):
        """Minimal valid input is accepted."""
        inp = SetTableBordersInput(**self._base())
        assert inp.visible is True

    def test_valid_with_all_properties(self):
        """All optional properties provided at once is accepted."""
        inp = SetTableBordersInput(**self._base(
            color="#FF0000", weight=1.5, dash_style="solid",
        ))
        assert inp.color == "#FF0000"

    def test_no_property_rejected(self):
        """Providing no border property raises ValidationError."""
        with pytest.raises(ValidationError, match="At least one of"):
            SetTableBordersInput(
                slide_index=1, shape_name_or_index="Table1",
                sides=["top"],
            )

    def test_only_color_accepted(self):
        """Providing only color (no visible/weight/dash_style) is accepted."""
        inp = SetTableBordersInput(
            slide_index=1, shape_name_or_index="Table1",
            sides=["bottom"], color="#00FF00",
        )
        assert inp.color == "#00FF00"
        assert inp.visible is None

    def test_only_weight_accepted(self):
        """Providing only weight is accepted."""
        inp = SetTableBordersInput(
            slide_index=1, shape_name_or_index="Table1",
            sides=["left"], weight=2.0,
        )
        assert inp.weight == 2.0

    def test_only_dash_style_accepted(self):
        """Providing only dash_style is accepted."""
        inp = SetTableBordersInput(
            slide_index=1, shape_name_or_index="Table1",
            sides=["right"], dash_style="dash",
        )
        assert inp.dash_style == "dash"

    def test_end_row_less_than_start_row(self):
        """end_row < start_row raises ValidationError."""
        with pytest.raises(ValidationError, match="end_row.*must be >= start_row"):
            SetTableBordersInput(**self._base(start_row=5, end_row=2))

    def test_end_col_less_than_start_col(self):
        """end_col < start_col raises ValidationError."""
        with pytest.raises(ValidationError, match="end_col.*must be >= start_col"):
            SetTableBordersInput(**self._base(start_col=5, end_col=2))

    def test_end_row_none_skips_check(self):
        """end_row=None (default) skips the range-order check."""
        inp = SetTableBordersInput(**self._base(start_row=5))
        assert inp.end_row is None

    def test_end_col_none_skips_check(self):
        """end_col=None (default) skips the range-order check."""
        inp = SetTableBordersInput(**self._base(start_col=5))
        assert inp.end_col is None

    def test_end_row_equal_to_start_row(self):
        """end_row == start_row is accepted."""
        inp = SetTableBordersInput(**self._base(start_row=3, end_row=3))
        assert inp.end_row == 3

    def test_empty_sides_rejected(self):
        """Empty sides list is rejected (min_length=1)."""
        with pytest.raises(ValidationError):
            SetTableBordersInput(
                slide_index=1, shape_name_or_index="Table1",
                sides=[], visible=True,
            )

    def test_multiple_sides_accepted(self):
        """Multiple sides in list are accepted."""
        inp = SetTableBordersInput(**self._base(
            sides=["top", "bottom", "left", "right"],
        ))
        assert len(inp.sides) == 4

    def test_diagonal_sides_accepted(self):
        """Diagonal sides are accepted as valid values."""
        inp = SetTableBordersInput(**self._base(
            sides=["diagonal_down", "diagonal_up"],
        ))
        assert "diagonal_down" in inp.sides


# ============================================================================
# advanced_ops.py — SetDefaultShapeStyleInput
# ============================================================================

class TestSetDefaultShapeStyleInput:
    """Tests for the validate_mode cross-field validator."""

    def test_shape_based_both_fields_valid(self):
        """Shape-based mode with both fields is valid."""
        inp = SetDefaultShapeStyleInput(slide_index=1, shape_name_or_index="Rect 1")
        assert inp.slide_index == 1
        assert inp.shape_name_or_index == "Rect 1"

    def test_shape_based_int_index_valid(self):
        """shape_name_or_index accepts an integer."""
        inp = SetDefaultShapeStyleInput(slide_index=2, shape_name_or_index=3)
        assert inp.shape_name_or_index == 3

    def test_shape_based_only_slide_index_raises(self):
        """slide_index without shape_name_or_index raises ValidationError."""
        with pytest.raises(ValidationError):
            SetDefaultShapeStyleInput(slide_index=1)

    def test_shape_based_only_shape_name_raises(self):
        """shape_name_or_index without slide_index raises ValidationError."""
        with pytest.raises(ValidationError):
            SetDefaultShapeStyleInput(shape_name_or_index="Rect 1")

    def test_mixed_mode_raises(self):
        """Combining shape-based and property-based params raises ValidationError."""
        with pytest.raises(ValidationError):
            SetDefaultShapeStyleInput(
                slide_index=1, shape_name_or_index="Rect 1",
                fill_type="solid", fill_color="#FF0000",
            )

    def test_property_based_valid(self):
        """Property-based mode with valid fields is accepted."""
        inp = SetDefaultShapeStyleInput(
            fill_type="solid", fill_color="#FF0000",
            line_visible=False, font_bold=True,
        )
        assert inp.fill_type == "solid"
        assert inp.fill_color == "#FF0000"

    def test_fill_type_none_valid(self):
        """fill_type='none' without fill_color is valid."""
        inp = SetDefaultShapeStyleInput(fill_type="none")
        assert inp.fill_type == "none"

    def test_fill_type_solid_without_color_raises(self):
        """fill_type='solid' without fill_color raises ValidationError."""
        with pytest.raises(ValidationError):
            SetDefaultShapeStyleInput(fill_type="solid")

    def test_fill_type_invalid_raises(self):
        """Unknown fill_type value raises ValidationError."""
        with pytest.raises(ValidationError):
            SetDefaultShapeStyleInput(fill_type="gradient")

    def test_all_none_valid(self):
        """All-None input (no-op) is valid."""
        inp = SetDefaultShapeStyleInput()
        assert inp.fill_type is None
        assert inp.slide_index is None


# ============================================================================
# shapes.py — AddShapeInput corner_radius validation
# ============================================================================


class TestAddShapeCornerRadius:
    """Tests for AddShapeInput.corner_radius Pydantic field validation."""

    def test_corner_radius_valid_zero(self):
        """corner_radius=0.0 (square corners) is accepted."""
        inp = AddShapeInput(
            slide_index=1, shape_type="rounded_rectangle",
            left=0, top=0, width=100, height=50, corner_radius=0.0,
        )
        assert inp.corner_radius == 0.0

    def test_corner_radius_valid_one(self):
        """corner_radius=1.0 (maximum rounding) is accepted."""
        inp = AddShapeInput(
            slide_index=1, shape_type="rounded_rectangle",
            left=0, top=0, width=100, height=50, corner_radius=1.0,
        )
        assert inp.corner_radius == 1.0

    def test_corner_radius_valid_mid(self):
        """corner_radius=0.5 is accepted."""
        inp = AddShapeInput(
            slide_index=1, shape_type="rounded_rectangle",
            left=0, top=0, width=100, height=50, corner_radius=0.5,
        )
        assert inp.corner_radius == 0.5

    def test_corner_radius_none_by_default(self):
        """corner_radius defaults to None."""
        inp = AddShapeInput(
            slide_index=1, shape_type="rectangle",
            left=0, top=0, width=100, height=50,
        )
        assert inp.corner_radius is None

    def test_corner_radius_too_high(self):
        """corner_radius > 1.0 is rejected."""
        with pytest.raises(ValidationError):
            AddShapeInput(
                slide_index=1, shape_type="rounded_rectangle",
                left=0, top=0, width=100, height=50, corner_radius=1.1,
            )

    def test_corner_radius_negative(self):
        """corner_radius < 0.0 is rejected."""
        with pytest.raises(ValidationError):
            AddShapeInput(
                slide_index=1, shape_type="rounded_rectangle",
                left=0, top=0, width=100, height=50, corner_radius=-0.1,
            )

    def test_corner_radius_pt_valid(self):
        """corner_radius_pt with a positive value is accepted."""
        inp = AddShapeInput(
            slide_index=1, shape_type="rounded_rectangle",
            left=0, top=0, width=200, height=100, corner_radius_pt=10,
        )
        assert inp.corner_radius_pt == 10
        assert inp.corner_radius is None

    def test_corner_radius_pt_zero_rejected(self):
        """corner_radius_pt=0 is rejected (gt=0.0)."""
        with pytest.raises(ValidationError):
            AddShapeInput(
                slide_index=1, shape_type="rounded_rectangle",
                left=0, top=0, width=200, height=100, corner_radius_pt=0,
            )

    def test_corner_radius_pt_negative_rejected(self):
        """corner_radius_pt < 0 is rejected."""
        with pytest.raises(ValidationError):
            AddShapeInput(
                slide_index=1, shape_type="rounded_rectangle",
                left=0, top=0, width=200, height=100, corner_radius_pt=-5,
            )

    def test_both_corner_radius_and_pt_rejected(self):
        """Setting both corner_radius and corner_radius_pt raises."""
        with pytest.raises(ValidationError, match="mutually exclusive"):
            AddShapeInput(
                slide_index=1, shape_type="rounded_rectangle",
                left=0, top=0, width=200, height=100,
                corner_radius=0.5, corner_radius_pt=10,
            )

    def test_neither_corner_radius_valid(self):
        """Neither corner_radius nor corner_radius_pt is fine (both default None)."""
        inp = AddShapeInput(
            slide_index=1, shape_type="rounded_rectangle",
            left=0, top=0, width=200, height=100,
        )
        assert inp.corner_radius is None
        assert inp.corner_radius_pt is None


# ============================================================================
# layout.py — SetSlideBackgroundInput
# ============================================================================

class TestSetSlideBackgroundInput:
    """Tests for SetSlideBackgroundInput validate_slide_target validator."""

    def test_slide_index_only_valid(self):
        """slide_index alone is accepted."""
        inp = SetSlideBackgroundInput(
            slide_index=1, fill_type="solid", color="#FF0000",
        )
        assert inp.slide_index == 1
        assert inp.slide_indices is None

    def test_slide_indices_only_valid(self):
        """slide_indices alone is accepted."""
        inp = SetSlideBackgroundInput(
            slide_indices=[1, 2, 3], fill_type="solid", color="#FF0000",
        )
        assert inp.slide_indices == [1, 2, 3]
        assert inp.slide_index is None

    def test_both_slide_index_and_slide_indices_valid(self):
        """Both slide_index and slide_indices provided is accepted (slide_indices wins)."""
        inp = SetSlideBackgroundInput(
            slide_index=1, slide_indices=[2, 3],
            fill_type="solid", color="#FF0000",
        )
        assert inp.slide_index == 1
        assert inp.slide_indices == [2, 3]

    def test_neither_provided_raises(self):
        """Neither slide_index nor slide_indices raises ValidationError."""
        with pytest.raises(ValidationError, match="Either slide_index or slide_indices"):
            SetSlideBackgroundInput(fill_type="solid", color="#FF0000")

    def test_empty_slide_indices_raises(self):
        """Empty slide_indices list raises ValidationError."""
        with pytest.raises(ValidationError, match="slide_indices must not be empty"):
            SetSlideBackgroundInput(
                slide_indices=[], fill_type="solid", color="#FF0000",
            )

    def test_empty_slide_indices_with_slide_index_raises(self):
        """Empty slide_indices=[] with valid slide_index still raises."""
        with pytest.raises(ValidationError, match="slide_indices must not be empty"):
            SetSlideBackgroundInput(
                slide_index=1, slide_indices=[], fill_type="solid", color="#FF0000",
            )

    def test_slide_indices_with_zero_raises(self):
        """slide_indices containing 0 raises ValidationError."""
        with pytest.raises(ValidationError, match="must be >= 1"):
            SetSlideBackgroundInput(
                slide_indices=[1, 0, 3], fill_type="solid", color="#FF0000",
            )

    def test_slide_indices_with_negative_raises(self):
        """slide_indices containing negative value raises ValidationError."""
        with pytest.raises(ValidationError, match="must be >= 1"):
            SetSlideBackgroundInput(
                slide_indices=[-1, 2], fill_type="solid", color="#FF0000",
            )

    def test_slide_index_zero_raises(self):
        """slide_index=0 is rejected by ge=1."""
        with pytest.raises(ValidationError):
            SetSlideBackgroundInput(
                slide_index=0, fill_type="solid", color="#FF0000",
            )

    def test_single_slide_indices_valid(self):
        """Single-element slide_indices list is accepted."""
        inp = SetSlideBackgroundInput(
            slide_indices=[5], fill_type="none",
        )
        assert inp.slide_indices == [5]


# ============================================================================
# text.py — GetAllTextInput
# ============================================================================
class TestGetAllTextInput:
    """Tests for GetAllTextInput model validation."""

    def test_no_params_valid(self):
        """No parameters → extract all slides."""
        inp = GetAllTextInput()
        assert inp.slide_indices is None

    def test_slide_indices_valid(self):
        """Valid slide_indices list is accepted."""
        inp = GetAllTextInput(slide_indices=[1, 3, 5])
        assert inp.slide_indices == [1, 3, 5]

    def test_single_slide_index_valid(self):
        """Single-element list is accepted."""
        inp = GetAllTextInput(slide_indices=[1])
        assert inp.slide_indices == [1]

    def test_empty_slide_indices_raises(self):
        """Empty slide_indices list is rejected."""
        with pytest.raises(ValidationError, match="slide_indices must not be empty"):
            GetAllTextInput(slide_indices=[])

    def test_zero_slide_index_raises(self):
        """slide_indices with 0 is rejected."""
        with pytest.raises(ValidationError, match="must be >= 1"):
            GetAllTextInput(slide_indices=[0])

    def test_negative_slide_index_raises(self):
        """slide_indices with negative value is rejected."""
        with pytest.raises(ValidationError, match="must be >= 1"):
            GetAllTextInput(slide_indices=[-1])

    def test_mixed_valid_invalid_raises(self):
        """Mixed valid and invalid indices → rejected."""
        with pytest.raises(ValidationError, match="must be >= 1"):
            GetAllTextInput(slide_indices=[1, 0, 3])

    def test_output_path_default_none(self):
        """output_path defaults to None."""
        inp = GetAllTextInput()
        assert inp.output_path is None

    def test_output_path_valid_string(self):
        """String output_path is accepted."""
        inp = GetAllTextInput(output_path="slides.md")
        assert inp.output_path == "slides.md"

    def test_output_path_with_slide_indices(self):
        """output_path and slide_indices can be used together."""
        inp = GetAllTextInput(slide_indices=[1, 2], output_path="/tmp/out.md")
        assert inp.slide_indices == [1, 2]
        assert inp.output_path == "/tmp/out.md"


# ============================================================================
# utils/validation.py — font_size_warning
# ============================================================================
class TestFontSizeWarning:
    """Tests for font_size_warning helper."""

    def test_none_returns_none(self):
        assert font_size_warning(None) is None

    def test_large_size_returns_none(self):
        assert font_size_warning(20) is None

    def test_notes_at_12_to_14_are_not_warned_about(self):
        # A note beside a diagram is set at 12 to 14 pt in professional work;
        # warning at 16 pushed every label to body size.
        assert font_size_warning(12) is None
        assert font_size_warning(14) is None

    def test_just_below_12_returns_warning(self):
        result = font_size_warning(11.9)
        assert result is not None
        assert "11.9pt" in result
        # Worded as an instruction. A caller that reads this as a preference
        # answers it by saying the size was deliberate, which is the whole
        # reason the soft wording was dropped.
        assert "You should" in result
        assert "16pt" in result

    def test_small_size_returns_warning(self):
        result = font_size_warning(8)
        assert result is not None
        assert "8pt" in result


# ============================================================================
# advanced_ops.py — CropPictureInput
# ============================================================================
class TestCropPictureInput:
    """Tests for CropPictureInput validators."""

    def test_crop_fit_alone_valid(self):
        m = CropPictureInput(slide_index=1, shape_name_or_index="pic", crop_fit="square")
        assert m.crop_fit == "square"
        assert m.crop_anchor == 0.5  # default

    def test_crop_fit_with_shape_and_anchor(self):
        m = CropPictureInput(
            slide_index=1, shape_name_or_index="pic",
            crop_fit="1:1", crop_shape="oval", crop_anchor=0.3,
        )
        assert m.crop_fit == "1:1"
        assert m.crop_anchor == 0.3

    def test_crop_fit_with_crop_left_raises(self):
        with pytest.raises(ValidationError, match="crop_fit cannot be combined"):
            CropPictureInput(
                slide_index=1, shape_name_or_index="pic",
                crop_fit="square", crop_left=10,
            )

    def test_crop_fit_with_crop_bottom_raises(self):
        with pytest.raises(ValidationError, match="crop_fit cannot be combined"):
            CropPictureInput(
                slide_index=1, shape_name_or_index="pic",
                crop_fit="square", crop_bottom=5,
            )

    def test_manual_crop_without_fit_valid(self):
        m = CropPictureInput(
            slide_index=1, shape_name_or_index="pic",
            crop_left=50, crop_right=50, crop_shape="oval",
        )
        assert m.crop_left == 50
        assert m.crop_fit is None

    def test_crop_anchor_bounds(self):
        with pytest.raises(ValidationError):
            CropPictureInput(
                slide_index=1, shape_name_or_index="pic",
                crop_fit="square", crop_anchor=1.5,
            )
        with pytest.raises(ValidationError):
            CropPictureInput(
                slide_index=1, shape_name_or_index="pic",
                crop_fit="square", crop_anchor=-0.1,
            )

    def test_corner_radius_pt_valid(self):
        m = CropPictureInput(
            slide_index=1, shape_name_or_index="pic",
            crop_shape="rounded_rectangle", corner_radius_pt=10,
        )
        assert m.corner_radius_pt == 10


# ============================================================================
# shapes.py — UpdateShapeInput
# ============================================================================
class TestUpdateShapeInput:
    """Tests for UpdateShapeInput with adjustments field."""

    def test_adjustments_dict_valid(self):
        m = UpdateShapeInput(
            slide_index=1, shape_name="Triangle 1",
            adjustments={1: 0.25},
        )
        assert m.adjustments == {1: 0.25}

    def test_adjustments_multiple_keys(self):
        m = UpdateShapeInput(
            slide_index=1, shape_name="Arrow 1",
            adjustments={1: 0.4, 2: 0.6},
        )
        assert m.adjustments[1] == 0.4
        assert m.adjustments[2] == 0.6

    def test_adjustments_none_by_default(self):
        m = UpdateShapeInput(slide_index=1, shape_name="Box")
        assert m.adjustments is None

    def test_adjustments_with_other_fields(self):
        m = UpdateShapeInput(
            slide_index=1, shape_name="Star 1",
            rotation=45, adjustments={1: 0.3},
        )
        assert m.rotation == 45
        assert m.adjustments == {1: 0.3}

    def test_adjustments_key_zero_rejected(self):
        """Adjustment index 0 is rejected (must be >= 1)."""
        with pytest.raises(ValidationError, match="must be >= 1"):
            UpdateShapeInput(
                slide_index=1, shape_name="Rect",
                adjustments={0: 0.5},
            )

    def test_adjustments_key_negative_rejected(self):
        """Negative adjustment index is rejected."""
        with pytest.raises(ValidationError, match="must be >= 1"):
            UpdateShapeInput(
                slide_index=1, shape_name="Rect",
                adjustments={-1: 0.5},
            )

    def test_adjustments_empty_dict_valid(self):
        """Empty adjustments dict is a valid no-op."""
        m = UpdateShapeInput(
            slide_index=1, shape_name="Box",
            adjustments={},
        )
        assert m.adjustments == {}


# ============================================================================
# connectors.py — AddConnectorInput friendly site names
# ============================================================================
class TestAddConnectorInput:
    """Tests for AddConnectorInput connection site friendly names."""

    def test_int_site_accepted(self):
        """Integer begin_site / end_site work as before."""
        m = AddConnectorInput(
            slide_index=1, begin_shape="Rect 1", end_shape="Rect 2",
            begin_site=2, end_site=4,
        )
        assert m.begin_site == 2
        assert m.end_site == 4

    def test_string_site_accepted(self):
        """Direction names are accepted for begin_site / end_site."""
        m = AddConnectorInput(
            slide_index=1, begin_shape="Rect 1", end_shape="Rect 2",
            begin_site="right", end_site="left",
        )
        assert m.begin_site == "right"
        assert m.end_site == "left"

    def test_all_direction_names(self):
        """All four direction names are valid."""
        for name in ("top", "bottom", "left", "right"):
            m = AddConnectorInput(
                slide_index=1, begin_shape="A", end_shape="B",
                begin_site=name, end_site=name,
            )
            assert m.begin_site == name

    def test_invalid_site_name_rejected(self):
        """An unrecognised site name raises ValidationError."""
        with pytest.raises(ValidationError):
            AddConnectorInput(
                slide_index=1, begin_shape="A", end_shape="B",
                begin_site="middle",
            )

    def test_invalid_end_site_name_rejected(self):
        """An unrecognised end_site name raises ValidationError."""
        with pytest.raises(ValidationError):
            AddConnectorInput(
                slide_index=1, begin_shape="A", end_shape="B",
                end_site="center",
            )

    def test_zero_int_site_rejected(self):
        """begin_site=0 (int) raises ValidationError."""
        with pytest.raises(ValidationError):
            AddConnectorInput(
                slide_index=1, begin_shape="A", end_shape="B",
                begin_site=0,
            )

    def test_negative_int_site_rejected(self):
        """Negative int site raises ValidationError."""
        with pytest.raises(ValidationError):
            AddConnectorInput(
                slide_index=1, begin_shape="A", end_shape="B",
                end_site=-1,
            )

    def test_mixed_int_and_string(self):
        """begin_site as int and end_site as string is valid."""
        m = AddConnectorInput(
            slide_index=1, begin_shape="A", end_shape="B",
            begin_site=3, end_site="top",
        )
        assert m.begin_site == 3
        assert m.end_site == "top"

    def test_default_sites(self):
        """Sites default to 1 when omitted."""
        m = AddConnectorInput(
            slide_index=1, begin_shape="A", end_shape="B",
        )
        assert m.begin_site == 1
        assert m.end_site == 1

    def test_case_insensitive_site_name(self):
        """Site names with different casing are accepted and normalized to lowercase."""
        m = AddConnectorInput(
            slide_index=1, begin_shape="A", end_shape="B",
            begin_site="Top", end_site="RIGHT",
        )
        assert m.begin_site == "top"
        assert m.end_site == "right"


# ============================================================================
# connectors.py — FormatConnectorInput arrowhead size fields
# ============================================================================
class TestFormatConnectorInput:
    """Tests for FormatConnectorInput arrowhead size and site name parameters."""

    def test_all_defaults_valid(self):
        """Minimal input with only required fields is accepted."""
        m = FormatConnectorInput(slide_index=1, shape_name_or_index="Line 1")
        assert m.begin_arrow_length is None
        assert m.end_arrow_width is None

    def test_arrow_length_values(self):
        """All valid begin_arrow_length values are accepted."""
        for val in ("short", "medium", "long"):
            m = FormatConnectorInput(
                slide_index=1, shape_name_or_index="c1",
                begin_arrow_length=val,
            )
            assert m.begin_arrow_length == val

    def test_arrow_width_values(self):
        """All valid begin_arrow_width values are accepted."""
        for val in ("narrow", "medium", "wide"):
            m = FormatConnectorInput(
                slide_index=1, shape_name_or_index="c1",
                begin_arrow_width=val,
            )
            assert m.begin_arrow_width == val

    def test_end_arrow_length_and_width(self):
        """end_arrow_length and end_arrow_width are accepted together."""
        m = FormatConnectorInput(
            slide_index=1, shape_name_or_index="c1",
            end_arrow_length="long", end_arrow_width="wide",
        )
        assert m.end_arrow_length == "long"
        assert m.end_arrow_width == "wide"

    def test_all_arrow_params_together(self):
        """All arrowhead params can be set in a single call."""
        m = FormatConnectorInput(
            slide_index=1, shape_name_or_index="c1",
            begin_arrow="triangle", begin_arrow_length="short", begin_arrow_width="narrow",
            end_arrow="stealth", end_arrow_length="long", end_arrow_width="wide",
            color="#FF0000", weight=2.0,
        )
        assert m.begin_arrow == "triangle"
        assert m.end_arrow_length == "long"
        assert m.weight == 2.0

    def test_shape_name_or_index_accepts_int(self):
        """shape_name_or_index accepts an integer index."""
        m = FormatConnectorInput(slide_index=1, shape_name_or_index=3)
        assert m.shape_name_or_index == 3

    def test_reconnect_begin_shape(self):
        """begin_shape and begin_site are accepted."""
        m = FormatConnectorInput(
            slide_index=1, shape_name_or_index="Connector 1",
            begin_shape="Rectangle 2", begin_site=3,
        )
        assert m.begin_shape == "Rectangle 2"
        assert m.begin_site == 3

    def test_reconnect_end_shape(self):
        """end_shape and end_site are accepted."""
        m = FormatConnectorInput(
            slide_index=1, shape_name_or_index="Connector 1",
            end_shape="Oval 1", end_site=2,
        )
        assert m.end_shape == "Oval 1"
        assert m.end_site == 2

    def test_reconnect_both_ends(self):
        """Both begin and end reconnection params together."""
        m = FormatConnectorInput(
            slide_index=1, shape_name_or_index="Connector 1",
            begin_shape="Rect 1", begin_site=1,
            end_shape="Rect 2", end_site=4,
        )
        assert m.begin_shape == "Rect 1"
        assert m.end_shape == "Rect 2"

    def test_reconnect_defaults_none(self):
        """Reconnection params default to None."""
        m = FormatConnectorInput(slide_index=1, shape_name_or_index="c1")
        assert m.begin_shape is None
        assert m.begin_site is None
        assert m.end_shape is None
        assert m.end_site is None

    def test_reconnect_site_must_be_positive(self):
        """begin_site and end_site must be >= 1."""
        with pytest.raises(ValidationError):
            FormatConnectorInput(
                slide_index=1, shape_name_or_index="c1",
                begin_shape="Rect 1", begin_site=0,
            )

    def test_reconnect_with_formatting(self):
        """Reconnection and formatting params can be combined."""
        m = FormatConnectorInput(
            slide_index=1, shape_name_or_index="Connector 1",
            begin_shape="Rect 3", begin_site=2,
            color="#0000FF", weight=3.0, end_arrow="triangle",
        )
        assert m.begin_shape == "Rect 3"
        assert m.color == "#0000FF"
        assert m.end_arrow == "triangle"

    def test_reconnect_end_site_must_be_positive(self):
        """end_site must be >= 1."""
        with pytest.raises(ValidationError):
            FormatConnectorInput(
                slide_index=1, shape_name_or_index="c1",
                end_shape="Rect 2", end_site=0,
            )

    def test_begin_site_without_begin_shape_rejected(self):
        """begin_site without begin_shape raises ValidationError."""
        with pytest.raises(ValidationError):
            FormatConnectorInput(
                slide_index=1, shape_name_or_index="c1",
                begin_site=2,
            )

    def test_end_site_without_end_shape_rejected(self):
        """end_site without end_shape raises ValidationError."""
        with pytest.raises(ValidationError):
            FormatConnectorInput(
                slide_index=1, shape_name_or_index="c1",
                end_site=3,
            )

    def test_string_site_accepted(self):
        """Direction names are accepted for begin_site / end_site."""
        m = FormatConnectorInput(
            slide_index=1, shape_name_or_index="c1",
            begin_shape="Rect 1", begin_site="left",
            end_shape="Rect 2", end_site="right",
        )
        assert m.begin_site == "left"
        assert m.end_site == "right"

    def test_invalid_site_name_rejected(self):
        """Invalid direction name raises ValidationError."""
        with pytest.raises(ValidationError):
            FormatConnectorInput(
                slide_index=1, shape_name_or_index="c1",
                begin_shape="Rect 1", begin_site="middle",
            )

    def test_string_end_site_without_shape_rejected(self):
        """String end_site still requires end_shape."""
        with pytest.raises(ValidationError):
            FormatConnectorInput(
                slide_index=1, shape_name_or_index="c1",
                end_site="top",
            )


# ============================================================================
# advanced_ops.py — SetPictureFormatInput
# ============================================================================
class TestSetPictureFormatInput:
    """Tests for SetPictureFormatInput validators."""

    def test_brightness_valid_zero(self):
        """brightness=0.0 is accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic", brightness=0.0,
        )
        assert inp.brightness == 0.0

    def test_brightness_valid_half(self):
        """brightness=0.5 is accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic", brightness=0.5,
        )
        assert inp.brightness == 0.5

    def test_brightness_valid_one(self):
        """brightness=1.0 is accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic", brightness=1.0,
        )
        assert inp.brightness == 1.0

    def test_brightness_too_low(self):
        """brightness=-0.1 is rejected."""
        with pytest.raises(ValidationError):
            SetPictureFormatInput(
                slide_index=1, shape_name_or_index="pic", brightness=-0.1,
            )

    def test_brightness_too_high(self):
        """brightness=1.1 is rejected."""
        with pytest.raises(ValidationError):
            SetPictureFormatInput(
                slide_index=1, shape_name_or_index="pic", brightness=1.1,
            )

    def test_contrast_valid_zero(self):
        """contrast=0.0 is accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic", contrast=0.0,
        )
        assert inp.contrast == 0.0

    def test_contrast_valid_one(self):
        """contrast=1.0 is accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic", contrast=1.0,
        )
        assert inp.contrast == 1.0

    def test_contrast_too_low(self):
        """contrast=-0.1 is rejected."""
        with pytest.raises(ValidationError):
            SetPictureFormatInput(
                slide_index=1, shape_name_or_index="pic", contrast=-0.1,
            )

    def test_contrast_too_high(self):
        """contrast=1.1 is rejected."""
        with pytest.raises(ValidationError):
            SetPictureFormatInput(
                slide_index=1, shape_name_or_index="pic", contrast=1.1,
            )

    def test_color_type_automatic(self):
        """color_type='automatic' is accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic", color_type="automatic",
        )
        assert inp.color_type == "automatic"

    def test_color_type_grayscale(self):
        """color_type='grayscale' is accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic", color_type="grayscale",
        )
        assert inp.color_type == "grayscale"

    def test_color_type_black_and_white(self):
        """color_type='black_and_white' is accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic", color_type="black_and_white",
        )
        assert inp.color_type == "black_and_white"

    def test_color_type_watermark(self):
        """color_type='watermark' is accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic", color_type="watermark",
        )
        assert inp.color_type == "watermark"

    def test_color_type_invalid(self):
        """Invalid color_type is rejected."""
        with pytest.raises(ValidationError, match="Unknown color_type"):
            SetPictureFormatInput(
                slide_index=1, shape_name_or_index="pic", color_type="sepia",
            )

    def test_transparent_color_valid(self):
        """Valid hex color for transparent_color is accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic",
            transparent_color="#FF0000",
        )
        assert inp.transparent_color == "#FF0000"

    def test_transparent_color_invalid_no_hash(self):
        """Hex color without '#' prefix is rejected."""
        with pytest.raises(ValidationError):
            SetPictureFormatInput(
                slide_index=1, shape_name_or_index="pic",
                transparent_color="FF0000",
            )

    def test_transparent_color_invalid_hex_chars(self):
        """Hex color with invalid characters is rejected."""
        with pytest.raises(ValidationError):
            SetPictureFormatInput(
                slide_index=1, shape_name_or_index="pic",
                transparent_color="#GG0000",
            )

    def test_transparent_color_invalid_format(self):
        """Non-hex string is rejected."""
        with pytest.raises(ValidationError):
            SetPictureFormatInput(
                slide_index=1, shape_name_or_index="pic",
                transparent_color="notahex",
            )

    def test_transparent_background_true(self):
        """transparent_background=True is accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic",
            transparent_background=True,
        )
        assert inp.transparent_background is True

    def test_transparent_background_false(self):
        """transparent_background=False is accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic",
            transparent_background=False,
        )
        assert inp.transparent_background is False

    def test_no_params_rejected(self):
        """No adjustment parameters raises ValidationError."""
        with pytest.raises(ValidationError, match="At least one adjustment"):
            SetPictureFormatInput(
                slide_index=1, shape_name_or_index="pic",
            )

    def test_multiple_params_valid(self):
        """Multiple parameters together are accepted."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index="pic",
            brightness=0.7, contrast=0.5, color_type="grayscale",
        )
        assert inp.brightness == 0.7
        assert inp.contrast == 0.5
        assert inp.color_type == "grayscale"

    def test_shape_name_or_index_accepts_int(self):
        """shape_name_or_index accepts an integer index."""
        inp = SetPictureFormatInput(
            slide_index=1, shape_name_or_index=3, brightness=0.5,
        )
        assert inp.shape_name_or_index == 3


# ============================================================================
# animation.py — UpdateAnimationInput
# ============================================================================
class TestUpdateAnimationInput:
    """Tests for UpdateAnimationInput model validator."""

    def test_valid_all_params(self):
        """All optional params provided is accepted."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=2,
            effect="fade", trigger="with_previous",
            duration=1.5, delay=0.5, move_to=3,
        )
        assert inp.effect == "fade"
        assert inp.trigger == "with_previous"
        assert inp.duration == 1.5
        assert inp.delay == 0.5
        assert inp.move_to == 3

    def test_valid_effect_only(self):
        """Just effect change is accepted."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1, effect="zoom",
        )
        assert inp.effect == "zoom"
        assert inp.trigger is None

    def test_valid_move_to_only(self):
        """Just reorder is accepted."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1, move_to=5,
        )
        assert inp.move_to == 5

    def test_valid_duration_only(self):
        """Just duration change is accepted."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1, duration=2.0,
        )
        assert inp.duration == 2.0

    def test_no_params_raises(self):
        """No optional params raises ValidationError."""
        with pytest.raises(ValidationError, match="At least one optional parameter"):
            UpdateAnimationInput(slide_index=1, animation_index=1)

    def test_invalid_trigger(self):
        """Unknown trigger raises ValidationError."""
        with pytest.raises(ValidationError, match="Unknown trigger"):
            UpdateAnimationInput(
                slide_index=1, animation_index=1, trigger="invalid_trigger",
            )

    def test_invalid_effect_string(self):
        """Unknown effect name raises ValidationError."""
        with pytest.raises(ValidationError, match="Unknown effect"):
            UpdateAnimationInput(
                slide_index=1, animation_index=1, effect="nonexistent_effect",
            )

    def test_valid_effect_integer(self):
        """Effect as integer is accepted."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1, effect=42,
        )
        assert inp.effect == 42

    def test_move_to_zero_raises(self):
        """move_to=0 raises ValidationError."""
        with pytest.raises(ValidationError):
            UpdateAnimationInput(
                slide_index=1, animation_index=1, move_to=0,
            )

    def test_exit_only(self):
        """exit=True alone is a valid update."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1, exit=True,
        )
        assert inp.exit is True

    def test_direction_only(self):
        """direction alone is a valid update."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1, direction="left",
        )
        assert inp.direction == "left"

    def test_repeat_count_only(self):
        """repeat_count alone is a valid update."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1, repeat_count=5,
        )
        assert inp.repeat_count == 5


# ============================================================================
# animation.py — AddAnimationInput
# ============================================================================
class TestAddAnimationInput:
    """Tests for AddAnimationInput model."""

    def test_exit_default_false(self):
        """exit defaults to False."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
        )
        assert inp.exit is False

    def test_exit_true(self):
        """exit=True is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            effect="fade", exit=True,
        )
        assert inp.exit is True

    def test_exit_with_emphasis_raises(self):
        """exit=True with emphasis effect is rejected."""
        with pytest.raises(ValidationError):
            AddAnimationInput(
                slide_index=1, shape_name_or_index="Shape 1",
                effect="teeter", exit=True,
            )

    def test_exit_with_motion_path_raises(self):
        """exit=True with motion path effect is rejected."""
        with pytest.raises(ValidationError):
            AddAnimationInput(
                slide_index=1, shape_name_or_index="Shape 1",
                effect="path_circle", exit=True,
            )

    def test_emphasis_effect_accepted(self):
        """Emphasis effect name is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index=1,
            effect="teeter",
        )
        assert inp.effect == "teeter"

    def test_motion_path_effect_accepted(self):
        """Motion path effect name is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            effect="path_circle",
        )
        assert inp.effect == "path_circle"

    def test_direction_string(self):
        """Direction as friendly name string is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            effect="fly", direction="left",
        )
        assert inp.direction == "left"

    def test_direction_invalid_string(self):
        """Invalid direction string is rejected."""
        with pytest.raises(ValidationError):
            AddAnimationInput(
                slide_index=1, shape_name_or_index="Shape 1",
                effect="fly", direction="diagonal",
            )

    def test_direction_integer(self):
        """Direction as MsoAnimDirection integer is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            effect="fly", direction=4,
        )
        assert inp.direction == 4

    def test_repeat_count_valid(self):
        """repeat_count with valid value is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            repeat_count=3,
        )
        assert inp.repeat_count == 3

    def test_repeat_count_negative_raises(self):
        """repeat_count with negative value is rejected."""
        with pytest.raises(ValidationError):
            AddAnimationInput(
                slide_index=1, shape_name_or_index="Shape 1",
                repeat_count=-1,
            )

    def test_auto_reverse_true(self):
        """auto_reverse=True is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            auto_reverse=True,
        )
        assert inp.auto_reverse is True

    def test_smooth_start_end(self):
        """smooth_start and smooth_end are accepted together."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            smooth_start=True, smooth_end=True,
        )
        assert inp.smooth_start is True
        assert inp.smooth_end is True

    def test_trigger_shape_with_on_shape_click(self):
        """trigger='on_shape_click' with trigger_shape is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            trigger="on_shape_click", trigger_shape="Button 1",
        )
        assert inp.trigger == "on_shape_click"
        assert inp.trigger_shape == "Button 1"

    def test_trigger_shape_without_on_shape_click_raises(self):
        """trigger_shape without trigger='on_shape_click' is rejected."""
        with pytest.raises(ValidationError):
            AddAnimationInput(
                slide_index=1, shape_name_or_index="Shape 1",
                trigger="on_click", trigger_shape="Button 1",
            )

    def test_on_shape_click_without_trigger_shape_raises(self):
        """trigger='on_shape_click' without trigger_shape is rejected."""
        with pytest.raises(ValidationError):
            AddAnimationInput(
                slide_index=1, shape_name_or_index="Shape 1",
                trigger="on_shape_click",
            )

    def test_after_effect_valid(self):
        """after_effect='hide' is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            after_effect="hide",
        )
        assert inp.after_effect == "hide"

    def test_after_effect_none(self):
        """after_effect='none' is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            after_effect="none",
        )
        assert inp.after_effect == "none"

    def test_after_effect_hide_on_next_click(self):
        """after_effect='hide_on_next_click' is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            after_effect="hide_on_next_click",
        )
        assert inp.after_effect == "hide_on_next_click"

    def test_after_effect_dim_with_color(self):
        """after_effect='dim' with dim_color is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            after_effect="dim", dim_color="#808080",
        )
        assert inp.after_effect == "dim"
        assert inp.dim_color == "#808080"

    def test_after_effect_dim_without_color(self):
        """after_effect='dim' without dim_color is accepted (dim_color is optional)."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            after_effect="dim",
        )
        assert inp.after_effect == "dim"
        assert inp.dim_color is None

    def test_after_effect_invalid(self):
        """Invalid after_effect raises ValidationError."""
        with pytest.raises(ValidationError, match="Unknown after_effect"):
            AddAnimationInput(
                slide_index=1, shape_name_or_index="Shape 1",
                after_effect="invalid",
            )

    def test_dim_color_without_dim(self):
        """dim_color without after_effect='dim' raises ValidationError."""
        with pytest.raises(ValidationError, match="dim_color can only be used"):
            AddAnimationInput(
                slide_index=1, shape_name_or_index="Shape 1",
                after_effect="hide", dim_color="#808080",
            )

    def test_dim_color_invalid_format(self):
        """dim_color with invalid format raises ValidationError."""
        with pytest.raises(ValidationError):
            AddAnimationInput(
                slide_index=1, shape_name_or_index="Shape 1",
                after_effect="dim", dim_color="red",
            )

    def test_build_level_valid(self):
        """build_level='first_level' is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            build_level="first_level",
        )
        assert inp.build_level == "first_level"

    def test_build_level_invalid(self):
        """Invalid build_level raises ValidationError."""
        with pytest.raises(ValidationError, match="Unknown build_level"):
            AddAnimationInput(
                slide_index=1, shape_name_or_index="Shape 1",
                build_level="invalid",
            )

    def test_text_unit_effect_valid(self):
        """text_unit_effect='by_word' is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            text_unit_effect="by_word",
        )
        assert inp.text_unit_effect == "by_word"

    def test_text_unit_effect_invalid(self):
        """Invalid text_unit_effect raises ValidationError."""
        with pytest.raises(ValidationError, match="Unknown text_unit_effect"):
            AddAnimationInput(
                slide_index=1, shape_name_or_index="Shape 1",
                text_unit_effect="invalid",
            )

    def test_animate_in_reverse(self):
        """animate_in_reverse=True is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            animate_in_reverse=True,
        )
        assert inp.animate_in_reverse is True

    def test_animate_background(self):
        """animate_background=False is accepted."""
        inp = AddAnimationInput(
            slide_index=1, shape_name_or_index="Shape 1",
            animate_background=False,
        )
        assert inp.animate_background is False


# ============================================================================
# animation.py — UpdateAnimationInput (after_effect)
# ============================================================================
class TestUpdateAnimationInputAfterEffect:
    """Tests for UpdateAnimationInput after_effect fields."""

    def test_after_effect_valid(self):
        """after_effect='hide' is accepted."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1,
            after_effect="hide",
        )
        assert inp.after_effect == "hide"

    def test_after_effect_none(self):
        """after_effect='none' is accepted."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1,
            after_effect="none",
        )
        assert inp.after_effect == "none"

    def test_after_effect_hide_on_next_click(self):
        """after_effect='hide_on_next_click' is accepted."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1,
            after_effect="hide_on_next_click",
        )
        assert inp.after_effect == "hide_on_next_click"

    def test_after_effect_dim_with_color(self):
        """after_effect='dim' with dim_color is accepted."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1,
            after_effect="dim", dim_color="#808080",
        )
        assert inp.after_effect == "dim"
        assert inp.dim_color == "#808080"

    def test_after_effect_dim_without_color(self):
        """after_effect='dim' without dim_color is accepted."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1,
            after_effect="dim",
        )
        assert inp.after_effect == "dim"
        assert inp.dim_color is None

    def test_after_effect_invalid(self):
        """Invalid after_effect raises ValidationError."""
        with pytest.raises(ValidationError, match="Unknown after_effect"):
            UpdateAnimationInput(
                slide_index=1, animation_index=1,
                after_effect="invalid",
            )

    def test_dim_color_without_dim(self):
        """dim_color without after_effect='dim' raises ValidationError."""
        with pytest.raises(ValidationError, match="dim_color can only be used"):
            UpdateAnimationInput(
                slide_index=1, animation_index=1,
                after_effect="hide", dim_color="#808080",
            )

    def test_dim_color_invalid_format(self):
        """dim_color with invalid format raises ValidationError."""
        with pytest.raises(ValidationError):
            UpdateAnimationInput(
                slide_index=1, animation_index=1,
                after_effect="dim", dim_color="red",
            )

    def test_build_level_valid(self):
        """build_level='first_level' is accepted as sole update param."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1,
            build_level="first_level",
        )
        assert inp.build_level == "first_level"

    def test_build_level_invalid(self):
        """Invalid build_level raises ValidationError."""
        with pytest.raises(ValidationError, match="Unknown build_level"):
            UpdateAnimationInput(
                slide_index=1, animation_index=1,
                build_level="invalid",
            )

    def test_text_unit_effect_valid(self):
        """text_unit_effect='by_character' is accepted as sole update param."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1,
            text_unit_effect="by_character",
        )
        assert inp.text_unit_effect == "by_character"

    def test_text_unit_effect_invalid(self):
        """Invalid text_unit_effect raises ValidationError."""
        with pytest.raises(ValidationError, match="Unknown text_unit_effect"):
            UpdateAnimationInput(
                slide_index=1, animation_index=1,
                text_unit_effect="invalid",
            )

    def test_animate_in_reverse_valid(self):
        """animate_in_reverse=True is accepted as sole update param."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1,
            animate_in_reverse=True,
        )
        assert inp.animate_in_reverse is True

    def test_animate_background_valid(self):
        """animate_background=True is accepted as sole update param."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1,
            animate_background=True,
        )
        assert inp.animate_background is True


# ============================================================================
# animation.py — RemoveAnimationInput (sequence_index)
# ============================================================================
class TestRemoveAnimationInputSequenceIndex:
    """Tests for RemoveAnimationInput sequence_index field."""

    def test_sequence_index_valid(self):
        """sequence_index=1 is accepted."""
        inp = RemoveAnimationInput(
            slide_index=1, animation_index=1, sequence_index=1,
        )
        assert inp.sequence_index == 1

    def test_sequence_index_zero(self):
        """sequence_index=0 raises ValidationError (ge=1)."""
        with pytest.raises(ValidationError):
            RemoveAnimationInput(
                slide_index=1, animation_index=1, sequence_index=0,
            )

    def test_sequence_index_default_none(self):
        """Omitting sequence_index defaults to None (main sequence)."""
        inp = RemoveAnimationInput(slide_index=1, animation_index=1)
        assert inp.sequence_index is None


# ============================================================================
# animation.py — UpdateAnimationInput (sequence_index)
# ============================================================================
class TestUpdateAnimationInputSequenceIndex:
    """Tests for UpdateAnimationInput sequence_index field."""

    def test_sequence_index_valid(self):
        """sequence_index=1 with a change param is accepted."""
        inp = UpdateAnimationInput(
            slide_index=1, animation_index=1,
            sequence_index=1, duration=1.0,
        )
        assert inp.sequence_index == 1
        assert inp.duration == 1.0

    def test_sequence_index_alone_raises(self):
        """sequence_index alone (no change param) raises ValidationError."""
        with pytest.raises(ValidationError, match="At least one optional parameter"):
            UpdateAnimationInput(
                slide_index=1, animation_index=1, sequence_index=1,
            )


# ============================================================================
# OneDrive URL resolver
# ============================================================================
from utils.onedrive import resolve_local_path


@pytest.mark.skipif(
    sys.platform != "win32",
    reason="OneDrive URL resolution reads the Windows registry (#185)",
)
class TestOneDriveResolver:
    """Tests for OneDrive URL to local path resolution."""

    def test_local_path_passthrough(self):
        """A regular local path is returned unchanged."""
        path = r"C:\Users\test\Documents\presentation.pptx"
        assert resolve_local_path(path) == path

    def test_local_path_unc_passthrough(self):
        """A UNC path is returned unchanged."""
        path = r"\\server\share\file.pptx"
        assert resolve_local_path(path) == path

    def test_none_on_unknown_url(self):
        """An unknown URL returns None when registry is empty and env vars unset."""
        from utils import onedrive
        with patch.object(onedrive.winreg, "OpenKey", side_effect=FileNotFoundError):
            with patch.dict("os.environ", {}, clear=True):
                result = resolve_local_path("https://unknown.example.com/file.pptx")
                assert result is None

    def test_url_decoding_spaces(self):
        """URL-encoded spaces (%20) are decoded correctly."""
        with patch("utils.onedrive._resolve_via_registry") as mock_reg:
            mock_reg.return_value = None
            with patch.dict(
                "os.environ",
                {"OneDriveConsumer": r"C:\Users\test\OneDrive"},
                clear=True,
            ):
                with patch("os.path.isdir", return_value=True):
                    result = resolve_local_path(
                        "https://d.docs.live.net/ABC123/My%20Documents/file.pptx"
                    )
                    assert result is not None
                    assert "My Documents" in result
                    assert "%20" not in result

    def test_url_decoding_japanese(self):
        """URL-encoded Japanese characters are decoded correctly."""
        with patch("utils.onedrive._resolve_via_registry") as mock_reg:
            mock_reg.return_value = None
            with patch.dict(
                "os.environ",
                {"OneDriveConsumer": r"C:\Users\test\OneDrive"},
                clear=True,
            ):
                with patch("os.path.isdir", return_value=True):
                    # Japanese "ドキュメント" URL-encoded
                    encoded = "%E3%83%89%E3%82%AD%E3%83%A5%E3%83%A1%E3%83%B3%E3%83%88"
                    result = resolve_local_path(
                        f"https://d.docs.live.net/ABC123/{encoded}/file.pptx"
                    )
                    assert result is not None
                    assert "ドキュメント" in result

    def test_registry_resolution(self):
        """Registry-based resolution replaces URL prefix with mount point."""
        from utils import onedrive

        mock_providers_key = MagicMock()
        mock_subkey = MagicMock()

        with patch.object(
            onedrive.winreg, "OpenKey",
            side_effect=[mock_providers_key, mock_subkey],
        ), patch.object(
            onedrive.winreg, "EnumKey",
            side_effect=["Personal", OSError],
        ), patch.object(
            onedrive.winreg, "QueryValueEx",
            side_effect=[
                ("https://d.docs.live.net/ABC123", None),  # UrlNamespace
                (r"C:\Users\test\OneDrive", None),  # MountPoint
            ],
        ), patch.object(
            onedrive.winreg, "CloseKey",
        ):
            result = onedrive._resolve_via_registry(
                "https://d.docs.live.net/ABC123/Documents/test.pptx"
            )
            assert result == r"C:\Users\test\OneDrive\Documents\test.pptx"

    def test_registry_resolution_without_cid(self):
        """Registry UrlNamespace without CID still resolves correctly."""
        from utils import onedrive

        mock_providers_key = MagicMock()
        mock_subkey = MagicMock()

        # UrlNamespace lacks the CID — just "https://d.docs.live.net"
        with patch.object(
            onedrive.winreg, "OpenKey",
            side_effect=[mock_providers_key, mock_subkey],
        ), patch.object(
            onedrive.winreg, "EnumKey",
            side_effect=["Personal", OSError],
        ), patch.object(
            onedrive.winreg, "QueryValueEx",
            side_effect=[
                ("https://d.docs.live.net", None),  # UrlNamespace (no CID)
                (r"C:\Users\test\OneDrive", None),  # MountPoint
            ],
        ), patch.object(
            onedrive.winreg, "CloseKey",
        ):
            result = onedrive._resolve_via_registry(
                "https://d.docs.live.net/45333604723378ea/Udemy%E8%AC%9B%E5%BA%A7/file.pptx"
            )
            # CID should be stripped, Japanese should be decoded
            assert result == r"C:\Users\test\OneDrive\Udemy講座\file.pptx"

    def test_empty_string_passthrough(self):
        """Empty string is returned as-is (not a URL)."""
        assert resolve_local_path("") == ""

    def test_exception_returns_none(self):
        """If an unexpected exception occurs, None is returned."""
        with patch("utils.onedrive._resolve_via_registry", side_effect=Exception("boom")):
            with patch("utils.onedrive._resolve_via_env", side_effect=Exception("boom")):
                # The outer try/except in resolve_local_path catches this
                result = resolve_local_path("https://d.docs.live.net/ABC/file.pptx")
                assert result is None


# ============================================================================
# export.py — ExportImagesInput (file_name)
# ============================================================================
from ppt_com.export import ExportImagesInput


class TestExportImagesInputFileName:
    """Tests for ExportImagesInput file_name field."""

    def test_file_name_default_none(self):
        """file_name defaults to None."""
        inp = ExportImagesInput(output_dir="C:/tmp")
        assert inp.file_name is None

    def test_file_name_with_slide_index(self):
        """file_name is accepted alongside slide_index."""
        inp = ExportImagesInput(
            output_dir="C:/tmp", slide_index=1, file_name="cover.png",
        )
        assert inp.file_name == "cover.png"
        assert inp.slide_index == 1

    def test_file_name_without_extension(self):
        """file_name without extension is accepted (extension added at runtime)."""
        inp = ExportImagesInput(
            output_dir="C:/tmp", slide_index=1, file_name="cover",
        )
        assert inp.file_name == "cover"

    def test_file_name_without_slide_index_raises(self):
        """file_name without slide_index raises ValidationError."""
        with pytest.raises(ValidationError, match="file_name requires slide_index"):
            ExportImagesInput(
                output_dir="C:/tmp", file_name="cover.png",
            )

    def test_file_name_with_slide_indices_raises(self):
        """file_name is not allowed with a multi-slide selection."""
        with pytest.raises(ValidationError, match="file_name requires slide_index"):
            ExportImagesInput(
                output_dir="C:/tmp", slide_indices=[1, 2], file_name="cover.png",
            )

    def test_file_name_with_range_raises(self):
        """file_name is not allowed with a range selection."""
        with pytest.raises(ValidationError, match="file_name requires slide_index"):
            ExportImagesInput(
                output_dir="C:/tmp", from_index=1, to_index=3, file_name="cover.png",
            )


class TestExportImagesInputSelection:
    """Tests for ExportImagesInput slide selection modes."""

    def test_no_selection_defaults_none(self):
        """Omitting all selection fields exports every slide (all None)."""
        inp = ExportImagesInput(output_dir="C:/tmp")
        assert inp.slide_index is None
        assert inp.slide_indices is None
        assert inp.from_index is None
        assert inp.to_index is None

    def test_slide_indices_accepted(self):
        """An explicit list of slides is accepted."""
        inp = ExportImagesInput(output_dir="C:/tmp", slide_indices=[1, 3, 5])
        assert inp.slide_indices == [1, 3, 5]

    def test_slide_indices_empty_raises(self):
        """An empty slide_indices list is rejected."""
        with pytest.raises(ValidationError, match="must not be empty"):
            ExportImagesInput(output_dir="C:/tmp", slide_indices=[])

    def test_slide_indices_below_one_raises(self):
        """slide_indices below 1 are rejected."""
        with pytest.raises(ValidationError, match="must all be >= 1"):
            ExportImagesInput(output_dir="C:/tmp", slide_indices=[1, 0])

    def test_slide_indices_duplicates_raises(self):
        """Duplicate slide_indices are rejected (would overwrite files)."""
        with pytest.raises(ValidationError, match="must not contain duplicate"):
            ExportImagesInput(output_dir="C:/tmp", slide_indices=[1, 1, 3])

    def test_range_accepted(self):
        """A from_index + to_index range is accepted."""
        inp = ExportImagesInput(output_dir="C:/tmp", from_index=2, to_index=5)
        assert inp.from_index == 2
        assert inp.to_index == 5

    def test_range_requires_both_bounds(self):
        """from_index without to_index is rejected."""
        with pytest.raises(ValidationError, match="Both from_index and to_index"):
            ExportImagesInput(output_dir="C:/tmp", from_index=2)

    def test_range_requires_both_bounds_to_only(self):
        """to_index without from_index is rejected."""
        with pytest.raises(ValidationError, match="Both from_index and to_index"):
            ExportImagesInput(output_dir="C:/tmp", to_index=3)

    def test_range_from_below_one(self):
        """from_index below 1 is rejected."""
        with pytest.raises(ValidationError, match="from_index must be >= 1"):
            ExportImagesInput(output_dir="C:/tmp", from_index=0, to_index=3)

    def test_range_to_below_one(self):
        """to_index below 1 is rejected with a clear message."""
        with pytest.raises(ValidationError, match="to_index must be >= 1"):
            ExportImagesInput(output_dir="C:/tmp", from_index=1, to_index=0)

    def test_range_inverted_raises(self):
        """from_index greater than to_index is rejected."""
        with pytest.raises(ValidationError, match="must be <= to_index"):
            ExportImagesInput(output_dir="C:/tmp", from_index=5, to_index=2)

    def test_combination_rejected(self):
        """Combining selection modes is rejected."""
        with pytest.raises(ValidationError, match="only one of"):
            ExportImagesInput(
                output_dir="C:/tmp", slide_index=1, slide_indices=[2, 3],
            )

    def test_single_and_range_rejected(self):
        """slide_index combined with a range is rejected."""
        with pytest.raises(ValidationError, match="only one of"):
            ExportImagesInput(
                output_dir="C:/tmp", slide_index=1, from_index=2, to_index=4,
            )

    def test_height_only_raises(self):
        """height without width is rejected (cannot be supplied to COM alone)."""
        with pytest.raises(ValidationError, match="height requires width"):
            ExportImagesInput(output_dir="C:/tmp", slide_index=1, height=720)

    def test_width_only_accepted(self):
        """width without height is accepted (PowerPoint scales proportionally)."""
        inp = ExportImagesInput(output_dir="C:/tmp", slide_index=1, width=1280)
        assert inp.width == 1280
        assert inp.height is None

    def test_width_and_height_accepted(self):
        """Both width and height together are accepted."""
        inp = ExportImagesInput(
            output_dir="C:/tmp", slide_index=1, width=1280, height=720,
        )
        assert inp.width == 1280
        assert inp.height == 720


# ============================================================================
# text.py — FormatTextInput / FormatTextRangeInput (highlight_color)
# ============================================================================
from ppt_com.text import FormatTextInput, FormatTextRangeInput


class TestFormatTextHighlightColor:
    """Tests for highlight_color field on FormatTextInput."""

    def test_highlight_color_default_none(self):
        """highlight_color defaults to None."""
        inp = FormatTextInput(slide_index=1, shape_name_or_index=1, bold=True)
        assert inp.highlight_color is None

    def test_highlight_color_valid(self):
        """highlight_color accepts hex string."""
        inp = FormatTextInput(
            slide_index=1, shape_name_or_index=1,
            highlight_color="#FFFF00",
        )
        assert inp.highlight_color == "#FFFF00"

    def test_highlight_color_clear(self):
        """highlight_color accepts 'clear' to remove highlight."""
        inp = FormatTextInput(
            slide_index=1, shape_name_or_index=1,
            highlight_color="clear",
        )
        assert inp.highlight_color == "clear"

    def test_highlight_color_invalid_rejected(self):
        """Invalid highlight_color string raises ValidationError."""
        with pytest.raises(ValidationError, match="highlight_color must be"):
            FormatTextInput(
                slide_index=1, shape_name_or_index=1,
                highlight_color="not-a-color",
            )

    def test_highlight_color_missing_hash_rejected(self):
        """Hex without '#' prefix is rejected."""
        with pytest.raises(ValidationError, match="highlight_color must be"):
            FormatTextInput(
                slide_index=1, shape_name_or_index=1,
                highlight_color="FFFF00",
            )


class TestFormatTextRangeHighlightColor:
    """Tests for highlight_color field on FormatTextRangeInput."""

    def test_highlight_color_default_none(self):
        """highlight_color defaults to None."""
        inp = FormatTextRangeInput(
            slide_index=1, shape_name_or_index=1,
            start=1, length=5, bold=True,
        )
        assert inp.highlight_color is None

    def test_highlight_color_valid(self):
        """highlight_color accepts hex string."""
        inp = FormatTextRangeInput(
            slide_index=1, shape_name_or_index=1,
            start=1, length=5, highlight_color="#00FF00",
        )
        assert inp.highlight_color == "#00FF00"

    def test_highlight_color_clear(self):
        """highlight_color accepts 'clear' for range."""
        inp = FormatTextRangeInput(
            slide_index=1, shape_name_or_index=1,
            start=1, length=5, highlight_color="clear",
        )
        assert inp.highlight_color == "clear"

    def test_highlight_color_invalid_rejected(self):
        """Invalid highlight_color string raises ValidationError."""
        with pytest.raises(ValidationError, match="highlight_color must be"):
            FormatTextRangeInput(
                slide_index=1, shape_name_or_index=1,
                start=1, length=5, highlight_color="bad",
            )


# ============================================================================
# text.py — FormatTextRangeInput (search_text / occurrence)
# ============================================================================
class TestFormatTextRangeSearchText:
    """Tests for search_text / occurrence on FormatTextRangeInput."""

    def test_search_text_only(self):
        """search_text alone is valid (start/length not required)."""
        inp = FormatTextRangeInput(
            slide_index=1, shape_name_or_index=1,
            search_text="hello", bold=True,
        )
        assert inp.search_text == "hello"
        assert inp.start is None
        assert inp.length is None

    def test_search_text_with_occurrence(self):
        """search_text + occurrence is valid."""
        inp = FormatTextRangeInput(
            slide_index=1, shape_name_or_index=1,
            search_text="world", occurrence=3, italic=True,
        )
        assert inp.search_text == "world"
        assert inp.occurrence == 3

    def test_search_text_with_start_rejected(self):
        """search_text + start raises ValidationError."""
        with pytest.raises(ValidationError, match="mutually exclusive"):
            FormatTextRangeInput(
                slide_index=1, shape_name_or_index=1,
                search_text="hello", start=1, bold=True,
            )

    def test_search_text_with_length_rejected(self):
        """search_text + length raises ValidationError."""
        with pytest.raises(ValidationError, match="mutually exclusive"):
            FormatTextRangeInput(
                slide_index=1, shape_name_or_index=1,
                search_text="hello", length=5, bold=True,
            )

    def test_search_text_with_start_and_length_rejected(self):
        """search_text + start + length raises ValidationError."""
        with pytest.raises(ValidationError, match="mutually exclusive"):
            FormatTextRangeInput(
                slide_index=1, shape_name_or_index=1,
                search_text="hello", start=1, length=5, bold=True,
            )

    def test_no_search_text_no_start_length_rejected(self):
        """Neither search_text nor start/length raises ValidationError."""
        with pytest.raises(ValidationError, match="search_text or both start and length"):
            FormatTextRangeInput(
                slide_index=1, shape_name_or_index=1,
                bold=True,
            )

    def test_start_without_length_rejected(self):
        """start without length raises ValidationError."""
        with pytest.raises(ValidationError, match="search_text or both start and length"):
            FormatTextRangeInput(
                slide_index=1, shape_name_or_index=1,
                start=1, bold=True,
            )

    def test_length_without_start_rejected(self):
        """length without start raises ValidationError."""
        with pytest.raises(ValidationError, match="search_text or both start and length"):
            FormatTextRangeInput(
                slide_index=1, shape_name_or_index=1,
                length=5, bold=True,
            )

    def test_occurrence_default(self):
        """occurrence defaults to 1."""
        inp = FormatTextRangeInput(
            slide_index=1, shape_name_or_index=1,
            search_text="test",
        )
        assert inp.occurrence == 1

    def test_occurrence_zero_rejected(self):
        """occurrence < 1 raises ValidationError."""
        with pytest.raises(ValidationError):
            FormatTextRangeInput(
                slide_index=1, shape_name_or_index=1,
                search_text="test", occurrence=0,
            )

    def test_start_length_still_works(self):
        """Traditional start/length mode still works."""
        inp = FormatTextRangeInput(
            slide_index=1, shape_name_or_index=1,
            start=3, length=5, bold=True,
        )
        assert inp.start == 3
        assert inp.length == 5

    def test_empty_search_text_rejected(self):
        """Empty search_text raises ValidationError."""
        with pytest.raises(ValidationError, match="search_text must not be empty"):
            FormatTextRangeInput(
                slide_index=1, shape_name_or_index=1,
                search_text="", bold=True,
            )

    def test_occurrence_with_start_length_rejected(self):
        """occurrence != 1 with start/length raises ValidationError."""
        with pytest.raises(ValidationError, match="occurrence is only valid with search_text"):
            FormatTextRangeInput(
                slide_index=1, shape_name_or_index=1,
                start=1, length=5, occurrence=2, bold=True,
            )


# ============================================================================
# smartart.py — English alias mapping and _resolve_layout
# ============================================================================
from ppt_com.smartart import (
    SMARTART_ENGLISH_ALIASES,
    _ENGLISH_NAME_TO_ID,
    _resolve_layout,
)


class TestSmartArtEnglishAliases:
    """Tests for the SMARTART_ENGLISH_ALIASES mapping and reverse mapping."""

    def test_alias_dict_not_empty(self):
        """The alias mapping should have a substantial number of entries."""
        assert len(SMARTART_ENGLISH_ALIASES) >= 80

    def test_reverse_mapping_same_size(self):
        """The reverse mapping should have the same number of entries (no duplicate English names)."""
        assert len(_ENGLISH_NAME_TO_ID) == len(SMARTART_ENGLISH_ALIASES)

    def test_reverse_mapping_lowercase_keys(self):
        """All keys in the reverse mapping should be lowercase."""
        for key in _ENGLISH_NAME_TO_ID:
            assert key == key.lower(), f"Key '{key}' is not lowercase"

    def test_known_aliases(self):
        """Spot-check some well-known layout aliases."""
        assert SMARTART_ENGLISH_ALIASES["urn:microsoft.com/office/officeart/2005/8/layout/process1"] == "Basic Process"
        assert SMARTART_ENGLISH_ALIASES["urn:microsoft.com/office/officeart/2005/8/layout/orgChart1"] == "Organization Chart"
        assert SMARTART_ENGLISH_ALIASES["urn:microsoft.com/office/officeart/2005/8/layout/venn1"] == "Basic Venn"
        assert SMARTART_ENGLISH_ALIASES["urn:microsoft.com/office/officeart/2005/8/layout/matrix3"] == "Basic Matrix"
        assert SMARTART_ENGLISH_ALIASES["urn:microsoft.com/office/officeart/2005/8/layout/pyramid1"] == "Basic Pyramid"
        assert SMARTART_ENGLISH_ALIASES["urn:microsoft.com/office/officeart/2005/8/layout/cycle2"] == "Basic Cycle"
        assert SMARTART_ENGLISH_ALIASES["urn:microsoft.com/office/officeart/2005/8/layout/hierarchy1"] == "Hierarchy"

    def test_ids_name_the_layout_windows_names(self):
        """Ids the table once gave another layout's name, as PowerPoint for
        Windows names them (Application.SmartArtLayouts, 16.0.20326)."""
        base = "urn:microsoft.com/office/officeart/2005/8/layout/"
        assert SMARTART_ENGLISH_ALIASES[base + "default"] == "Basic Block List"
        assert SMARTART_ENGLISH_ALIASES[base + "vList2"] == "Vertical Bullet List"
        assert SMARTART_ENGLISH_ALIASES[base + "cycle1"] == "Text Cycle"
        assert SMARTART_ENGLISH_ALIASES[base + "chevron1"] == "Basic Chevron Process"
        assert SMARTART_ENGLISH_ALIASES[base + "process2"] == "Vertical Process"
        assert SMARTART_ENGLISH_ALIASES[base + "matrix1"] == "Titled Matrix"
        assert _ENGLISH_NAME_TO_ID["basic cycle"] == base + "cycle2"
        assert _ENGLISH_NAME_TO_ID["basic block list"] == base + "default"

    def test_reverse_lookup(self):
        """Reverse mapping should return the correct Id for English names."""
        assert _ENGLISH_NAME_TO_ID["basic process"] == "urn:microsoft.com/office/officeart/2005/8/layout/process1"
        assert _ENGLISH_NAME_TO_ID["organization chart"] == "urn:microsoft.com/office/officeart/2005/8/layout/orgChart1"

    def test_alias_lookup_known(self):
        """SMARTART_ENGLISH_ALIASES.get returns the English name for a known Id."""
        assert SMARTART_ENGLISH_ALIASES.get("urn:microsoft.com/office/officeart/2005/8/layout/process1") == "Basic Process"

    def test_alias_lookup_unknown(self):
        """SMARTART_ENGLISH_ALIASES.get returns None for an unknown Id."""
        assert SMARTART_ENGLISH_ALIASES.get("urn:unknown/layout") is None

    def test_all_ids_are_urns(self):
        """All layout Ids are URNs; three of Windows' own are urn:diagrams.loki3.com."""
        for layout_id in SMARTART_ENGLISH_ALIASES:
            assert layout_id.startswith(("urn:microsoft.com/", "urn:diagrams.loki3.com/")), \
                f"Invalid URN: {layout_id}"

    def test_all_english_names_non_empty(self):
        """All English names should be non-empty strings."""
        for layout_id, name in SMARTART_ENGLISH_ALIASES.items():
            assert isinstance(name, str) and len(name) > 0, f"Empty name for {layout_id}"


class TestResolveLayout:
    """Tests for _resolve_layout with mock COM objects."""

    def _make_mock_app(self, layouts):
        """Create a mock app with SmartArtLayouts collection.

        layouts: list of (Name, Id) tuples
        """
        app = MagicMock()
        app.SmartArtLayouts.Count = len(layouts)

        def layout_getter(idx):
            mock_layout = MagicMock()
            mock_layout.Name = layouts[idx - 1][0]
            mock_layout.Id = layouts[idx - 1][1]
            return mock_layout

        app.SmartArtLayouts.side_effect = layout_getter
        return app

    def test_locale_name_match(self):
        """Should match by locale-specific name first."""
        app = self._make_mock_app([
            ("基本プロセス", "urn:microsoft.com/office/officeart/2005/8/layout/process1"),
        ])
        result = _resolve_layout(app, "基本プロセス")
        assert result.Name == "基本プロセス"

    def test_locale_name_partial_match(self):
        """Should match partial locale name (contains)."""
        app = self._make_mock_app([
            ("基本プロセス", "urn:microsoft.com/office/officeart/2005/8/layout/process1"),
        ])
        result = _resolve_layout(app, "プロセス")
        assert result.Name == "基本プロセス"

    def test_english_alias_exact_match(self):
        """Should match English alias when locale name doesn't match."""
        app = self._make_mock_app([
            ("基本プロセス", "urn:microsoft.com/office/officeart/2005/8/layout/process1"),
        ])
        result = _resolve_layout(app, "Basic Process")
        assert result.Name == "基本プロセス"

    def test_english_alias_partial_match(self):
        """Should match partial English alias (contains)."""
        app = self._make_mock_app([
            ("組織図", "urn:microsoft.com/office/officeart/2005/8/layout/orgChart1"),
            ("基本プロセス", "urn:microsoft.com/office/officeart/2005/8/layout/process1"),
        ])
        result = _resolve_layout(app, "Organization")
        assert result.Id == "urn:microsoft.com/office/officeart/2005/8/layout/orgChart1"

    def test_english_alias_case_insensitive(self):
        """English alias matching should be case-insensitive."""
        app = self._make_mock_app([
            ("基本プロセス", "urn:microsoft.com/office/officeart/2005/8/layout/process1"),
        ])
        result = _resolve_layout(app, "basic process")
        assert result.Name == "基本プロセス"

    def test_not_found_raises_error(self):
        """Should raise ValueError when no layout matches."""
        app = self._make_mock_app([
            ("基本プロセス", "urn:microsoft.com/office/officeart/2005/8/layout/process1"),
        ])
        with pytest.raises(ValueError, match="not found"):
            _resolve_layout(app, "NonexistentLayout")

    def test_locale_name_takes_priority(self):
        """Locale name match should take priority over English alias."""
        app = self._make_mock_app([
            ("Basic Process", "urn:microsoft.com/office/officeart/2005/8/layout/process1"),
        ])
        result = _resolve_layout(app, "Basic Process")
        assert result.Name == "Basic Process"

    def test_english_alias_with_unmapped_layout_id(self):
        """Layout with unmapped Id should not match English alias search."""
        app = self._make_mock_app([
            ("カスタムレイアウト", "urn:custom/unknown-layout"),
        ])
        with pytest.raises(ValueError, match="not found"):
            _resolve_layout(app, "Basic Process")


# ============================================================================
# text.py — SetBulletInput
# ============================================================================

class TestSetBulletInput:
    """Tests for SetBulletInput indent_level validator."""

    def test_indent_level_valid_min(self):
        """indent_level=1 is accepted."""
        inp = SetBulletInput(
            slide_index=1, shape_name_or_index="Shape1",
            bullet_type="unnumbered", indent_level=1,
        )
        assert inp.indent_level == 1

    def test_indent_level_valid_max(self):
        """indent_level=9 is accepted."""
        inp = SetBulletInput(
            slide_index=1, shape_name_or_index="Shape1",
            bullet_type="unnumbered", indent_level=9,
        )
        assert inp.indent_level == 9

    def test_indent_level_none_accepted(self):
        """indent_level=None (omitted) is accepted."""
        inp = SetBulletInput(
            slide_index=1, shape_name_or_index="Shape1",
            bullet_type="unnumbered",
        )
        assert inp.indent_level is None

    def test_indent_level_zero_rejected(self):
        """indent_level=0 is rejected."""
        with pytest.raises(ValidationError, match="indent_level"):
            SetBulletInput(
                slide_index=1, shape_name_or_index="Shape1",
                bullet_type="unnumbered", indent_level=0,
            )

    def test_indent_level_ten_rejected(self):
        """indent_level=10 is rejected."""
        with pytest.raises(ValidationError, match="indent_level"):
            SetBulletInput(
                slide_index=1, shape_name_or_index="Shape1",
                bullet_type="unnumbered", indent_level=10,
            )

    def test_indent_level_negative_rejected(self):
        """indent_level=-1 is rejected."""
        with pytest.raises(ValidationError, match="indent_level"):
            SetBulletInput(
                slide_index=1, shape_name_or_index="Shape1",
                bullet_type="unnumbered", indent_level=-1,
            )


class TestSetBulletAppearance:
    """Tests for the appearance fields added in issue #154."""

    def _ok(self, **overrides):
        kwargs = dict(slide_index=1, shape_name_or_index="Shape1", bullet_type="unnumbered")
        kwargs.update(overrides)
        return SetBulletInput(**kwargs)

    def test_defaults_are_none(self):
        inp = self._ok()
        assert inp.color is None
        assert inp.size is None
        assert inp.font_name is None
        assert inp.numbered_style is None
        assert inp.use_text_color is None
        assert inp.use_text_font is None

    def test_bullet_type_invalid_rejected(self):
        with pytest.raises(ValidationError, match="Invalid bullet_type"):
            self._ok(bullet_type="bogus")

    def test_color_hex_with_hash(self):
        inp = self._ok(color="#FF0080")
        assert inp.color == "#FF0080"

    def test_color_hex_without_hash(self):
        inp = self._ok(color="FF0080")
        assert inp.color == "FF0080"

    def test_color_invalid_length_rejected(self):
        with pytest.raises(ValidationError, match="6-digit hex"):
            self._ok(color="#FFF")

    def test_color_invalid_chars_rejected(self):
        with pytest.raises(ValidationError, match="not valid hex"):
            self._ok(color="#ZZZZZZ")

    def test_size_in_range(self):
        assert self._ok(size=0.25).size == 0.25
        assert self._ok(size=4.0).size == 4.0
        assert self._ok(size=1.5).size == 1.5

    def test_size_out_of_range_rejected(self):
        with pytest.raises(ValidationError):
            self._ok(size=0.1)
        with pytest.raises(ValidationError):
            self._ok(size=4.5)

    def test_font_name_min_length(self):
        with pytest.raises(ValidationError):
            self._ok(font_name="")

    def test_numbered_style_valid(self):
        inp = self._ok(numbered_style="arabic_period")
        assert inp.numbered_style == "arabic_period"

    def test_numbered_style_invalid_rejected(self):
        with pytest.raises(ValidationError, match="Invalid numbered_style"):
            self._ok(numbered_style="not_a_style")

    def test_numbered_style_alias_coverage(self):
        """Spot-check that the 4 most useful aliases are accepted."""
        for alias in ("arabic_period", "alpha_uc_period", "roman_lc_period", "kanji_korean_period"):
            assert self._ok(numbered_style=alias).numbered_style == alias

    def test_use_text_color_bool(self):
        assert self._ok(use_text_color=True).use_text_color is True
        assert self._ok(use_text_color=False).use_text_color is False

    def test_use_text_font_bool(self):
        assert self._ok(use_text_font=True).use_text_font is True
        assert self._ok(use_text_font=False).use_text_font is False

    def test_unknown_field_rejected(self):
        with pytest.raises(ValidationError):
            self._ok(definitely_not_a_field=True)

    def test_bullet_char_empty_rejected(self):
        """bullet_char has min_length=1 — empty string must be rejected."""
        with pytest.raises(ValidationError):
            self._ok(bullet_char="")

    def test_numbered_style_coerces_bullet_type_to_numbered(self):
        """numbered_style is meaningless without numbered type — coerce at
        the Pydantic layer so the response reflects the actual effect."""
        inp = self._ok(bullet_type="none", numbered_style="arabic_period")
        assert inp.bullet_type == "numbered"
        assert inp.numbered_style == "arabic_period"

    def test_numbered_style_leaves_explicit_numbered_alone(self):
        inp = self._ok(bullet_type="numbered", numbered_style="roman_lc_period")
        assert inp.bullet_type == "numbered"
        assert inp.numbered_style == "roman_lc_period"


class TestDeleteSlideInput:
    """Tests for bulk delete forms added in issue #169."""

    def test_single_index(self):
        inp = DeleteSlideInput(slide_index=3)
        assert inp.slide_index == 3
        assert inp.slide_indices is None

    def test_list_form(self):
        inp = DeleteSlideInput(slide_indices=[1, 3, 5])
        assert inp.slide_indices == [1, 3, 5]

    def test_range_form(self):
        inp = DeleteSlideInput(from_index=2, to_index=5)
        assert inp.from_index == 2 and inp.to_index == 5

    def test_no_form_rejected(self):
        with pytest.raises(ValidationError, match="Provide one of"):
            DeleteSlideInput()

    def test_multiple_forms_rejected(self):
        with pytest.raises(ValidationError, match="only one of"):
            DeleteSlideInput(slide_index=1, slide_indices=[2, 3])

    def test_index_and_range_rejected(self):
        with pytest.raises(ValidationError, match="only one of"):
            DeleteSlideInput(slide_index=1, from_index=2, to_index=3)

    def test_empty_list_rejected(self):
        with pytest.raises(ValidationError, match="must not be empty"):
            DeleteSlideInput(slide_indices=[])

    def test_range_missing_end_rejected(self):
        with pytest.raises(ValidationError, match="Both from_index and to_index"):
            DeleteSlideInput(from_index=2)

    def test_range_missing_start_rejected(self):
        with pytest.raises(ValidationError, match="Both from_index and to_index"):
            DeleteSlideInput(to_index=5)

    def test_range_reversed_rejected(self):
        with pytest.raises(ValidationError, match="must be <="):
            DeleteSlideInput(from_index=5, to_index=2)

    def test_list_with_zero_rejected(self):
        with pytest.raises(ValidationError, match=">= 1"):
            DeleteSlideInput(slide_indices=[1, 0, 3])

    def test_range_from_zero_rejected(self):
        with pytest.raises(ValidationError, match="from_index must be >= 1"):
            DeleteSlideInput(from_index=0, to_index=3)


class TestDuplicateSlideInput:
    """Tests for positional/multi duplicate added in issue #169."""

    def test_defaults(self):
        inp = DuplicateSlideInput(slide_index=2)
        assert inp.insert_at is None
        assert inp.count == 1

    def test_insert_at_and_count(self):
        inp = DuplicateSlideInput(slide_index=2, insert_at=-1, count=3)
        assert inp.insert_at == -1
        assert inp.count == 3

    def test_count_zero_rejected(self):
        with pytest.raises(ValidationError):
            DuplicateSlideInput(slide_index=2, count=0)

    def test_insert_at_minus_one_allowed(self):
        assert DuplicateSlideInput(slide_index=2, insert_at=-1).insert_at == -1

    def test_insert_at_zero_rejected(self):
        with pytest.raises(ValidationError, match="positive 1-based position or -1"):
            DuplicateSlideInput(slide_index=2, insert_at=0)


class TestMoveSlideInput:
    """Tests for bulk move added in issue #169."""

    def test_single(self):
        inp = MoveSlideInput(slide_index=4, new_position=1)
        assert inp.slide_index == 4 and inp.new_position == 1

    def test_block(self):
        inp = MoveSlideInput(slide_indices=[4, 5], new_position=1)
        assert inp.slide_indices == [4, 5]

    def test_both_forms_rejected(self):
        with pytest.raises(ValidationError, match="exactly one"):
            MoveSlideInput(slide_index=1, slide_indices=[2, 3], new_position=1)

    def test_neither_form_rejected(self):
        with pytest.raises(ValidationError, match="exactly one"):
            MoveSlideInput(new_position=1)

    def test_empty_list_rejected(self):
        with pytest.raises(ValidationError, match="must not be empty"):
            MoveSlideInput(slide_indices=[], new_position=1)

    def test_list_with_zero_rejected(self):
        with pytest.raises(ValidationError, match=">= 1"):
            MoveSlideInput(slide_indices=[1, 0], new_position=1)

    def test_new_position_zero_rejected(self):
        with pytest.raises(ValidationError, match="new_position must be >= 1"):
            MoveSlideInput(slide_index=2, new_position=0)

    def test_new_position_required(self):
        with pytest.raises(ValidationError):
            MoveSlideInput(slide_index=2)


class TestComputeFinalOrder:
    """Regression tests for the bulk-move order computation (issue #169).

    Uses 1-based position indices as stand-in slide IDs so the pure ordering
    logic is exercised without COM. ``sources`` must be passed in original
    (sorted) order, matching how _move_slide_impl derives src_ids.
    """

    @staticmethod
    def _order(sources, total, new_position):
        all_ids = list(range(1, total + 1))
        src_ids = [all_ids[i - 1] for i in sources]
        return _compute_final_order(all_ids, src_ids, new_position)

    def test_noncontiguous_straddling_target(self):
        # The Codex-reported bug: [1,4,5] -> 2 must yield [B,A,D,E,C] = 2,1,4,5,3.
        assert self._order([1, 4, 5], 5, 2) == [2, 1, 4, 5, 3]

    def test_contiguous_block_to_front(self):
        # [D,E] -> front of a fresh 5-slide deck gives [D,E,A,B,C] = [4,5,1,2,3].
        assert self._order([4, 5], 5, 1) == [4, 5, 1, 2, 3]

    def test_single_to_front(self):
        assert self._order([5], 5, 1) == [5, 1, 2, 3, 4]

    def test_forward_move(self):
        # Move slide 1 to position 4 in a 5-slide deck.
        assert self._order([1], 5, 4) == [2, 3, 4, 1, 5]

    def test_noop_position(self):
        # Moving a contiguous block to where it already is leaves order intact.
        assert self._order([2, 3], 5, 2) == [1, 2, 3, 4, 5]

    def test_move_to_end(self):
        assert self._order([1, 2], 5, 4) == [3, 4, 5, 1, 2]

    def test_result_is_permutation(self):
        result = self._order([1, 3, 5], 6, 2)
        assert sorted(result) == [1, 2, 3, 4, 5, 6]
        # Selected slides land contiguously at positions 2,3,4 in original order.
        assert result[1:4] == [1, 3, 5]


class TestCopySlideInput:
    """Tests for cross-presentation copy added in issue #169."""

    def test_single_source(self):
        inp = CopySlideInput(slide_index=1)
        assert inp.slide_index == 1

    def test_list_source_with_target(self):
        inp = CopySlideInput(
            slide_indices=[1, 2], to_presentation_name="Deck.pptx", insert_at=3
        )
        assert inp.slide_indices == [1, 2]
        assert inp.to_presentation_name == "Deck.pptx"
        assert inp.insert_at == 3

    def test_both_source_forms_rejected(self):
        with pytest.raises(ValidationError, match="exactly one"):
            CopySlideInput(slide_index=1, slide_indices=[2, 3])

    def test_no_source_rejected(self):
        with pytest.raises(ValidationError, match="exactly one"):
            CopySlideInput()

    def test_empty_list_rejected(self):
        with pytest.raises(ValidationError, match="must not be empty"):
            CopySlideInput(slide_indices=[])

    def test_list_with_zero_rejected(self):
        with pytest.raises(ValidationError, match=">= 1"):
            CopySlideInput(slide_indices=[1, 0])

    def test_insert_at_zero_rejected(self):
        with pytest.raises(ValidationError, match="positive 1-based position or -1"):
            CopySlideInput(slide_index=1, insert_at=0)

    def test_insert_at_minus_one_allowed(self):
        assert CopySlideInput(slide_index=1, insert_at=-1).insert_at == -1

    def test_source_index_and_name_rejected(self):
        with pytest.raises(ValidationError, match="source_presentation"):
            CopySlideInput(
                slide_index=1,
                source_presentation_index=1,
                source_presentation_name="A.pptx",
            )

    def test_target_index_and_name_rejected(self):
        with pytest.raises(ValidationError, match="to_presentation"):
            CopySlideInput(
                slide_index=1,
                to_presentation_index=1,
                to_presentation_name="A.pptx",
            )


# ============================================================================
# text.py — SetParagraphFormatInput
# ============================================================================

class TestSetParagraphFormatInput:
    """Tests for SetParagraphFormatInput indent_level validator."""

    def test_indent_level_valid(self):
        """indent_level=5 is accepted."""
        inp = SetParagraphFormatInput(
            slide_index=1, shape_name_or_index="Shape1",
            indent_level=5,
        )
        assert inp.indent_level == 5

    def test_indent_level_none_accepted(self):
        """indent_level=None (omitted) is accepted."""
        inp = SetParagraphFormatInput(
            slide_index=1, shape_name_or_index="Shape1",
        )
        assert inp.indent_level is None

    def test_indent_level_zero_rejected(self):
        """indent_level=0 is rejected."""
        with pytest.raises(ValidationError, match="indent_level"):
            SetParagraphFormatInput(
                slide_index=1, shape_name_or_index="Shape1",
                indent_level=0,
            )

    def test_indent_level_ten_rejected(self):
        """indent_level=10 is rejected."""
        with pytest.raises(ValidationError, match="indent_level"):
            SetParagraphFormatInput(
                slide_index=1, shape_name_or_index="Shape1",
                indent_level=10,
            )


# ============================================================================
# text.py — CheckTypographyInput
# ============================================================================

class TestCheckTypographyInput:
    """Tests for CheckTypographyInput validators."""

    def test_defaults(self):
        """Default values are accepted."""
        inp = CheckTypographyInput()
        assert inp.slide_index is None
        assert inp.max_chars == 3
        assert inp.max_words == 2
        assert inp.fix is False
        assert inp.max_expand_pt == 20.0

    def test_slide_index_valid(self):
        inp = CheckTypographyInput(slide_index=5)
        assert inp.slide_index == 5

    def test_slide_index_zero_rejected(self):
        with pytest.raises(ValidationError, match="slide_index"):
            CheckTypographyInput(slide_index=0)

    def test_max_chars_range(self):
        inp = CheckTypographyInput(max_chars=1)
        assert inp.max_chars == 1
        inp = CheckTypographyInput(max_chars=10)
        assert inp.max_chars == 10

    def test_max_chars_out_of_range(self):
        with pytest.raises(ValidationError):
            CheckTypographyInput(max_chars=0)
        with pytest.raises(ValidationError):
            CheckTypographyInput(max_chars=11)

    def test_max_words_range(self):
        inp = CheckTypographyInput(max_words=1)
        assert inp.max_words == 1
        inp = CheckTypographyInput(max_words=5)
        assert inp.max_words == 5

    def test_max_expand_pt_range(self):
        inp = CheckTypographyInput(fix=True, max_expand_pt=50)
        assert inp.max_expand_pt == 50.0

    def test_max_expand_pt_out_of_range(self):
        with pytest.raises(ValidationError):
            CheckTypographyInput(max_expand_pt=0)
        with pytest.raises(ValidationError):
            CheckTypographyInput(max_expand_pt=51)


# ============================================================================
# text.py — _is_latin helper
# ============================================================================

class TestIsLatin:
    """Tests for _is_latin: returns True when >50% of chars are ASCII alpha."""

    @pytest.mark.parametrize("text", ["hello", "abc def", "Test"])
    def test_all_latin(self, text):
        assert _is_latin(text) is True

    @pytest.mark.parametrize("text", [
        "\u30b5\u30fc\u30d0\u30fc",       # katakana
        "\u64cd\u4f5c\u7d50\u679c",       # kanji
        "\u3042\u3044\u3046\u3048\u304a",  # hiragana
    ])
    def test_all_japanese(self, text):
        assert _is_latin(text) is False

    def test_empty(self):
        assert _is_latin("") is False

    def test_digits_only(self):
        assert _is_latin("12345") is False

    def test_majority_latin(self):
        # 5 latin + 1 non-alpha => >50%
        assert _is_latin("Hello!") is True

    def test_minority_latin(self):
        # 1 latin + 3 kanji => <50%
        assert _is_latin("A\u64cd\u4f5c\u7d50") is False

    @pytest.mark.parametrize("text", ["Node.js\u3092\u5c0e\u5165", "Slack\u3067\u805e\u304f"])
    def test_mostly_latin_with_japanese_is_not_latin(self, text):
        # 「Node.jsを導入」「Slackで聞く」 are measured in characters, not words.
        assert _is_latin(text) is False


# ============================================================================
# text.py — _char_type helper
# ============================================================================

class TestCharType:
    """Tests for _char_type character classification."""

    @pytest.mark.parametrize("ch,expected", [
        ("\u3042", "hiragana"),   # あ
        ("\u3093", "hiragana"),   # ん
        ("\u30a2", "katakana"),   # ア
        ("\u30fc", "katakana"),   # ー
        ("\u4e00", "kanji"),      # 一 (CJK)
        ("\u9f8d", "kanji"),      # 龍
        ("A", "latin"),
        ("z", "latin"),
        ("5", "digit"),
        ("\u300d", "punct_close"),  # 」
        ("\u3002", "punct_close"),  # 。
        ("\u300c", "punct_open"),   # 「
        ("\uff08", "punct_open"),   # （
    ])
    def test_classification(self, ch, expected):
        assert _char_type(ch) == expected


# ============================================================================
# text.py — _find_best_vbreak helper
# ============================================================================

class TestFindBestVbreak:
    """Tests for _find_best_vbreak word-boundary detection.

    Uses synthetic patterns of character types (hiragana=h, katakana=K,
    kanji=J, latin=L, punct=P) to test boundary scoring without
    depending on specific content.
    """

    def test_break_at_hiragana_katakana_boundary(self):
        """Hiragana-to-katakana transition should be a preferred break."""
        # Pattern: ...hiragana + katakana_start | katakana_rest + widow
        prev = "\u3042\u3044\u3046\u3048\u304a\u304b\u304d\u304f\u3051\u3053\u30a2\u30a4"  # hira(10)+kata(2)
        widow = "\u30a6"  # kata(1)
        result = _find_best_vbreak(prev, widow)
        assert result is not None
        pos, before, after = result
        # Should break before the katakana block
        assert before.endswith("\u3053")  # last hiragana
        assert after.startswith("\u30a2")  # first katakana

    def test_break_at_hiragana_kanji_boundary(self):
        """Hiragana-to-kanji transition should be a break point."""
        prev = "\u3042\u3044\u3046\u3048\u304a\u304b\u304d\u304f\u4e00\u4e8c"  # hira(8)+kanji(2)
        widow = "\u4e09"  # kanji(1)
        result = _find_best_vbreak(prev, widow)
        assert result is not None
        pos, before, after = result
        assert "\u4e00\u4e8c\u4e09" in after  # kanji block reunited

    def test_break_after_closing_punct_highest_score(self):
        """Closing punctuation should produce the highest-scored break."""
        # Pattern: text + 、 + more_text | widow
        prev = "ABCDE\u3001FGHIJ"  # latin + 、 + latin
        widow = "K"
        result = _find_best_vbreak(prev, widow)
        assert result is not None
        pos, before, after = result
        assert before.endswith("\u3001")  # break right after 、

    def test_break_at_latin_to_cjk(self):
        """Latin-to-CJK transition should be a break point."""
        prev = "\u3042\u3044\u3046ABC\u4e00\u4e8c"  # hira+latin+kanji
        widow = "\u4e09"
        result = _find_best_vbreak(prev, widow)
        assert result is not None
        _, _, after = result
        # Kanji block should be in after
        assert "\u4e00" in after or "C" in after  # break at some type boundary

    def test_no_break_same_char_type(self):
        """Return None when all characters are the same type."""
        result = _find_best_vbreak("\u3042\u3044", "\u3046")  # all hiragana
        assert result is None

    def test_break_prefers_second_half(self):
        """Break position should be in the second half of prev_line."""
        # Put a transition early (pos 2) and late (pos 8)
        prev = "\u3042\u30a2\u3044\u3046\u3048\u304a\u304b\u304d\u30a4\u30a6"
        widow = "\u30a8"
        result = _find_best_vbreak(prev, widow)
        assert result is not None
        pos, _, _ = result
        # Should pick the later break (pos 8) over early (pos 2)
        assert pos >= len(prev) // 2

    def test_widow_text_appended_to_after(self):
        """The widow text should always appear at the end of 'after'."""
        prev = "\u3042\u3044\u3046\u3048\u304a\u30ab\u30ad"
        widow = "\u30af"
        result = _find_best_vbreak(prev, widow)
        assert result is not None
        _, _, after = result
        assert after.endswith(widow)


# ============================================================================
# themes.py — SetThemeColorsInput + PRESET_PALETTES
# ============================================================================
class TestSetThemeColorsInput:
    """Tests for SetThemeColorsInput model and preset palette data."""

    def test_no_params_valid(self):
        """No parameters → empty input (error handled in set_theme_colors)."""
        inp = SetThemeColorsInput()
        assert inp.preset is None
        assert inp.accent1 is None

    def test_individual_colors_valid(self):
        """Individual color fields are accepted."""
        inp = SetThemeColorsInput(accent1="#FF0000", accent2="#00FF00")
        assert inp.accent1 == "#FF0000"
        assert inp.accent2 == "#00FF00"

    def test_preset_valid(self):
        """Preset name is accepted."""
        inp = SetThemeColorsInput(preset="tailwind")
        assert inp.preset == "tailwind"

    def test_preset_with_override(self):
        """Preset + individual override are both accepted."""
        inp = SetThemeColorsInput(preset="corporate_blue", accent1="#CUSTOM1")
        assert inp.preset == "corporate_blue"
        assert inp.accent1 == "#CUSTOM1"

    def test_all_presets_have_10_colors(self):
        """Every preset must define at least dark1, light1, dark2, light2, accent1-6."""
        required = {"dark1", "light1", "dark2", "light2",
                    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"}
        for name, palette in PRESET_PALETTES.items():
            missing = required - set(palette.keys())
            assert not missing, f"Preset '{name}' missing: {missing}"

    def test_all_presets_have_valid_hex(self):
        """Every color in every preset must be a valid #RRGGBB hex."""
        import re
        hex_re = re.compile(r"^#[0-9A-Fa-f]{6}$")
        for name, palette in PRESET_PALETTES.items():
            for slot, color in palette.items():
                assert hex_re.match(color), (
                    f"Preset '{name}' slot '{slot}' has invalid hex: {color}"
                )

    def test_preset_count(self):
        """There should be at least 17 presets."""
        assert len(PRESET_PALETTES) >= 17

    # --- primary field tests ---

    def test_primary_field_accepted(self):
        """primary field is accepted by the model."""
        inp = SetThemeColorsInput(primary="#2B579A")
        assert inp.primary == "#2B579A"

    def test_generate_palette_returns_10_keys(self):
        """generate_palette_from_primary returns all 10 required keys."""
        required = {"dark1", "light1", "dark2", "light2",
                    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"}
        result = generate_palette_from_primary("#2B579A")
        assert set(result.keys()) == required

    @pytest.mark.parametrize("color", [
        "#FF0000",  # red
        "#0000FF",  # blue
        "#00FF00",  # green
        "#FFFF00",  # yellow
        "#333333",  # dark
        "#CCCCCC",  # light
    ])
    def test_generated_accents_wcag_contrast(self, color):
        """All generated accent colors must have 3:1+ contrast against white."""
        palette = generate_palette_from_primary(color)
        for i in range(1, 7):
            accent_key = f"accent{i}"
            accent_hex = palette[accent_key]
            ratio = _contrast_ratio(accent_hex, "#FFFFFF")
            assert ratio >= 3.0, (
                f"primary={color} → {accent_key}={accent_hex} "
                f"has contrast {ratio:.2f} < 3.0 against white"
            )

    def test_individual_overrides_primary(self):
        """Individual accent fields override primary-generated values."""
        inp = SetThemeColorsInput(primary="#2B579A", accent1="#FF0000")
        palette = generate_palette_from_primary(inp.primary)
        # Primary generates a different accent1 than our override
        assert palette["accent1"] != "#FF0000"
        # But the model stores our explicit override
        assert inp.accent1 == "#FF0000"


# ============================================================================
# SetSlideNotesInput
# ============================================================================

class TestSetSlideNotesInput:
    """Tests for SetSlideNotesInput formatting parameters."""

    def test_text_only(self):
        """Text-only usage (original behavior)."""
        inp = SetSlideNotesInput(slide_index=1, notes_text="Hello")
        assert inp.notes_text == "Hello"
        assert inp.font_name is None
        assert inp.font_size is None

    def test_formatting_only(self):
        """Formatting without text (notes_text omitted)."""
        inp = SetSlideNotesInput(slide_index=1, font_size=14.0, bold=True)
        assert inp.notes_text is None
        assert inp.font_size == 14.0
        assert inp.bold is True

    def test_text_with_formatting(self):
        """Text plus formatting together."""
        inp = SetSlideNotesInput(
            slide_index=1,
            notes_text="Notes",
            font_name="Arial",
            font_name_fareast="BIZ UDPゴシック",
            font_size=12.0,
            bold=False,
            italic=True,
            color="#FF0000",
        )
        assert inp.notes_text == "Notes"
        assert inp.font_name == "Arial"
        assert inp.font_name_fareast == "BIZ UDPゴシック"
        assert inp.font_size == 12.0
        assert inp.bold is False
        assert inp.italic is True
        assert inp.color == "#FF0000"

    def test_all_defaults(self):
        """Only slide_index is required."""
        inp = SetSlideNotesInput(slide_index=3)
        assert inp.slide_index == 3
        assert inp.notes_text is None
        assert inp.font_name is None
        assert inp.font_name_fareast is None
        assert inp.font_size is None
        assert inp.bold is None
        assert inp.italic is None
        assert inp.color is None


# ============================================================================
# FindReplaceTextInput
# ============================================================================

class TestFindReplaceTextInput:
    """Tests for the enhanced ppt_find_replace_text input (issue #151)."""

    def test_defaults(self):
        inp = FindReplaceTextInput(find_text="hello")
        assert inp.find_text == "hello"
        assert inp.replace_text is None
        assert inp.dry_run is False
        assert inp.match_case is False
        assert inp.whole_words is False
        assert inp.slide_indices is None
        assert inp.shape_name is None
        assert inp.context_chars == 0

    def test_find_text_required_and_nonempty(self):
        with pytest.raises(ValidationError):
            FindReplaceTextInput()
        with pytest.raises(ValidationError):
            FindReplaceTextInput(find_text="")

    def test_replace_text_optional(self):
        inp = FindReplaceTextInput(find_text="x", replace_text="y")
        assert inp.replace_text == "y"
        inp = FindReplaceTextInput(find_text="x", replace_text="")
        assert inp.replace_text == ""

    def test_dry_run_with_replace_text(self):
        """dry_run can coexist with replace_text; impl treats it as find-only."""
        inp = FindReplaceTextInput(find_text="x", replace_text="y", dry_run=True)
        assert inp.dry_run is True
        assert inp.replace_text == "y"

    def test_match_flags(self):
        inp = FindReplaceTextInput(find_text="x", match_case=True, whole_words=True)
        assert inp.match_case is True
        assert inp.whole_words is True

    def test_slide_indices_valid(self):
        inp = FindReplaceTextInput(find_text="x", slide_indices=[1, 3, 5])
        assert inp.slide_indices == [1, 3, 5]

    def test_slide_indices_empty_rejected(self):
        with pytest.raises(ValidationError, match="empty"):
            FindReplaceTextInput(find_text="x", slide_indices=[])

    def test_slide_indices_zero_rejected(self):
        with pytest.raises(ValidationError, match=">= 1"):
            FindReplaceTextInput(find_text="x", slide_indices=[1, 0, 2])

    def test_slide_indices_negative_rejected(self):
        with pytest.raises(ValidationError, match=">= 1"):
            FindReplaceTextInput(find_text="x", slide_indices=[-1])

    def test_shape_name(self):
        inp = FindReplaceTextInput(find_text="x", shape_name="Title 1")
        assert inp.shape_name == "Title 1"

    def test_context_chars_range(self):
        inp = FindReplaceTextInput(find_text="x", context_chars=20)
        assert inp.context_chars == 20
        inp = FindReplaceTextInput(find_text="x", context_chars=500)
        assert inp.context_chars == 500

    def test_context_chars_out_of_range(self):
        with pytest.raises(ValidationError):
            FindReplaceTextInput(find_text="x", context_chars=-1)
        with pytest.raises(ValidationError):
            FindReplaceTextInput(find_text="x", context_chars=501)

    def test_slide_index_old_field_rejected(self):
        """The legacy singular `slide_index` must be rejected loudly.

        Silently ignoring it would let a caller intend to limit the search
        to one slide and instead get a presentation-wide replace.
        """
        with pytest.raises(ValidationError, match="slide_index"):
            FindReplaceTextInput(find_text="x", slide_index=5)

    def test_unknown_field_rejected(self):
        with pytest.raises(ValidationError):
            FindReplaceTextInput(find_text="x", foobar=True)


class TestBuildContext:
    """Tests for the _build_context helper used in match results."""

    def test_basic_context(self):
        # full_text = "abcdEFGhij", match "EFG" at 1-based start=5, length=3
        ctx = _build_context("abcdEFGhij", start=5, length=3, n=2)
        assert ctx == "cd[EFG]hi"

    def test_clamps_to_start(self):
        ctx = _build_context("hello world", start=1, length=5, n=10)
        assert ctx == "[hello] world"

    def test_clamps_to_end(self):
        ctx = _build_context("hello world", start=7, length=5, n=10)
        assert ctx == "hello [world]"

    def test_zero_context_just_brackets(self):
        ctx = _build_context("hello world", start=7, length=5, n=0)
        assert ctx == "[world]"


class TestFindReplaceTextShapeNameEmpty:
    def test_shape_name_empty_rejected(self):
        with pytest.raises(ValidationError):
            FindReplaceTextInput(find_text="x", shape_name="")


@pytest.mark.skipif(
    sys.platform != "win32",
    reason=(
        "drives a COM mock through TextRange.Replace, which only exists on "
        "Windows. macOS has no Find and no Replace in its dictionary, so "
        "_find_replace_text_impl walks the text in Python there instead"
    ),
)
class TestFindReplaceReplaceLoopCursor:
    """Regression: Replace loop must advance the After cursor (issue #151 review).

    With the previous code that always passed After=0, a call such as
    find_text='foo' + replace_text='foobar' would re-find 'foo' inside the
    newly inserted 'foobar' on every iteration and loop forever.
    """

    def _build_mock_pres(self, replace_returns, text="foobar"):
        """Build a mock pres.Slides(i).Shapes(j) chain with a single shape."""
        replace_calls = []

        def fake_replace(find_what, replace_what, after, match_case, whole_words):
            idx = len(replace_calls)
            replace_calls.append(after)
            if idx < len(replace_returns):
                spec = replace_returns[idx]
                if spec is None:
                    return None
                m = MagicMock()
                m.Start = spec["Start"]
                m.Length = spec["Length"]
                return m
            return None

        tr = MagicMock()
        tr.Replace = fake_replace
        tr.Text = text

        shape = MagicMock()
        shape.HasTextFrame = True
        shape.Name = "TB"
        shape.TextFrame.TextRange = tr

        slide = MagicMock()
        slide.SlideIndex = 1
        slide.Shapes.Count = 1
        slide.Shapes.return_value = shape

        pres = MagicMock()
        pres.Slides.Count = 1
        pres.Slides.return_value = slide
        return pres, replace_calls

    def test_after_cursor_advances_between_iterations(self):
        from ppt_com import text as text_mod

        pres, replace_calls = self._build_mock_pres(
            replace_returns=[
                {"Start": 1, "Length": 6},   # first hit replaced
                {"Start": 10, "Length": 6},  # second hit replaced
                None,                         # no more matches
            ]
        )

        with patch.object(text_mod.ppt, "_get_pres_impl", return_value=pres):
            result = text_mod._find_replace_text_impl(
                find_text="foo", replace_text="foobar",
                dry_run=False, match_case=False, whole_words=False,
                slide_indices=None, shape_name=None, context_chars=0,
                include_groups=False,
            )

        assert result["match_count"] == 2
        assert len(replace_calls) == 3
        assert replace_calls[0] == 0, "First call must start from After=0"
        assert replace_calls[1] == 6, "Second call must advance to past first match"
        assert replace_calls[2] == 15, "Third call must advance to past second match"

    def test_deletion_makes_forward_progress(self):
        """When replace_text is empty, match.Length=0 — the cursor must still advance."""
        from ppt_com import text as text_mod

        pres, replace_calls = self._build_mock_pres(
            replace_returns=[
                {"Start": 1, "Length": 0},  # deletion at start
                None,
            ]
        )
        with patch.object(text_mod.ppt, "_get_pres_impl", return_value=pres):
            result = text_mod._find_replace_text_impl(
                find_text="foo", replace_text="",
                dry_run=False, match_case=False, whole_words=False,
                slide_indices=None, shape_name=None, context_chars=0,
                include_groups=False,
            )

        assert result["match_count"] == 1
        assert replace_calls[0] == 0
        assert replace_calls[1] >= 1, (
            "After deletion (Length=0), cursor must still advance past Start"
        )


# ============================================================================
# presentation.py — CreatePresentationInput / OpenPresentationInput (issue #155)
# ============================================================================

class TestCreatePresentationInputActivate:
    def test_activate_default_true(self):
        inp = CreatePresentationInput()
        assert inp.activate is True

    def test_activate_explicit_false(self):
        inp = CreatePresentationInput(activate=False)
        assert inp.activate is False

    def test_unknown_field_rejected(self):
        with pytest.raises(ValidationError):
            CreatePresentationInput(activte=True)  # typo


class TestOpenPresentationInputActivate:
    def test_activate_default_true(self):
        inp = OpenPresentationInput(file_path="C:/x.pptx")
        assert inp.activate is True

    def test_activate_explicit_false(self):
        inp = OpenPresentationInput(file_path="C:/x.pptx", activate=False)
        assert inp.activate is False

    def test_unknown_field_rejected(self):
        with pytest.raises(ValidationError):
            OpenPresentationInput(file_path="C:/x.pptx", activte=True)  # typo


class TestAThemeNameWhereAHexBelongs:
    """`Invalid hex color: #accent1` sent nobody anywhere.

    The server's own instructions tell callers to use the deck's accent
    colours rather than hardcoded RGB. An agent building a deck wrote the
    same hex twenty-five times for want of knowing where the number lived.
    The arguments that still take only hex say which tools take a name.
    """

    def test_a_theme_name_is_told_where_its_hex_lives(self):
        from utils.color import hex_to_rgb

        with pytest.raises(ValueError) as caught:
            hex_to_rgb("accent1")
        said = str(caught.value)
        assert "theme colour name" in said
        assert "ppt_get_presentation_info" in said
        assert "ppt_add_shape" in said

    def test_a_real_hex_is_untouched(self):
        from utils.color import hex_to_rgb

        assert hex_to_rgb("#156082") == (21, 96, 130)

    def test_nonsense_is_still_nonsense(self):
        from utils.color import hex_to_rgb

        with pytest.raises(ValueError, match="Invalid hex color"):
            hex_to_rgb("nonsense")


class TestColoursCheckedBeforeAShapeIsMade:
    """`line_color='none'` left a plain shape on the slide.

    ppt_add_shape, ppt_add_textbox and ppt_add_smartart make the shape, then
    style it, so a colour found wrong while styling answered an error and
    left the unstyled shape behind; a caller that retried got a second one.
    The colours are checked with the arguments now, before anything is made.
    """

    BOX = dict(slide_index=1, shape_type="rectangle", left=0, top=0, width=100, height=50)

    @pytest.mark.parametrize("field", ["line_color", "fill_color", "fill_color2", "font_color"])
    def test_a_word_where_a_colour_belongs_is_refused(self, field):
        with pytest.raises(ValidationError, match="'none' is not a colour"):
            AddShapeInput(**self.BOX, **{field: "none"})

    def test_no_colour_says_what_to_pass_instead(self):
        with pytest.raises(ValidationError, match="line_visible=false"):
            AddShapeInput(**self.BOX, line_color="none")
        with pytest.raises(ValidationError, match="fill_type='none'"):
            AddShapeInput(**self.BOX, fill_color="transparent")

    def test_a_theme_name_is_taken(self):
        # Set as the theme colour itself, so the shape follows the theme.
        inp = AddShapeInput(**self.BOX, fill_color="Accent 1", line_color="dark2")
        assert (inp.fill_color, inp.line_color) == ("accent1", "dark2")

    def test_nonsense_names_the_argument(self):
        with pytest.raises(ValidationError, match="Invalid hex color"):
            AddShapeInput(**self.BOX, line_color="#12345")

    def test_real_colours_pass_untouched(self):
        inp = AddShapeInput(**self.BOX, line_color="#1F2937", fill_color="FFF",
                            fill_color2="#abcdef", font_color=None)
        assert (inp.line_color, inp.fill_color, inp.fill_color2, inp.font_color) == (
            "#1F2937", "FFF", "#abcdef", None)

    def test_a_text_box_checks_its_colour_too(self):
        from ppt_com.shapes import AddTextboxInput

        with pytest.raises(ValidationError, match="'none' is not a colour"):
            AddTextboxInput(slide_index=1, text="x", left=0, top=0, width=100,
                            height=50, font_color="none")

    @pytest.mark.parametrize("field, value", [
        ("align", "middle"), ("fill_type", "pattern"), ("fill_gradient_style", "radial")])
    def test_a_choice_that_is_not_one_is_refused_too(self, field, value):
        # The #256 follow-up: these were checked only once the shape existed,
        # and an unknown gradient direction quietly became horizontal.
        with pytest.raises(ValidationError, match="Input should be"):
            AddShapeInput(**self.BOX, **{field: value})

    def test_a_choice_in_any_case_is_taken(self):
        inp = AddShapeInput(**self.BOX, align="Center", fill_type="GRADIENT",
                            fill_gradient_style="From_Corner")
        assert (inp.align, inp.fill_type, inp.fill_gradient_style) == (
            "center", "gradient", "from_corner")

    def test_smartart_checks_its_colour_too(self):
        from ppt_com.smartart import AddSmartArtInput

        with pytest.raises(ValidationError, match="Invalid hex color"):
            AddSmartArtInput(slide_index=1, layout="basic_block_list", left=0, top=0,
                             width=400, height=300, font_color="white")

    def test_the_call_is_refused_before_powerpoint_is_reached(self):
        import anyio
        import server
        from backend import ppt

        with patch.object(type(ppt), "execute") as execute, \
                pytest.raises(server.ToolError, match="line_visible=false"):
            anyio.run(server.mcp.call_tool, "ppt_add_shape",
                      {"params": {**self.BOX, "line_color": "none"}})
        execute.assert_not_called()


# ============================================================================
# shapes.py — ADJUSTMENT_LABELS
# ============================================================================
def test_a_callout_names_its_first_handle_x():
    # Read back on PowerPoint for Mac 16.114: a rectangular callout made with
    # its tip left of centre and below the shape answered {1: -0.2083,
    # 2: 0.625}, so the first handle moves the tip across and the second down.
    # The labels said the opposite, and a pointer aimed up went sideways.
    from ppt_com.shapes import ADJUSTMENT_LABELS

    for callout in (105, 106, 107, 108):
        assert ADJUSTMENT_LABELS[callout][1] == "pointer_x"
        assert ADJUSTMENT_LABELS[callout][2] == "pointer_y"


def test_a_text_box_takes_only_the_auto_sizes_it_can_keep():
    from pydantic import ValidationError

    from ppt_com.shapes import AddTextboxInput

    base = dict(slide_index=1, left=0, top=0, width=100, height=28)
    assert AddTextboxInput(**base, auto_size="None").auto_size == "none"
    with pytest.raises(ValidationError):
        AddTextboxInput(**base, auto_size="shrink_to_fit")


def test_a_shape_rotation_is_checked_before_the_shape_exists():
    from pydantic import ValidationError

    from ppt_com.shapes import AddShapeInput

    base = dict(slide_index=1, shape_type="triangle", left=0, top=0, width=28, height=20)
    assert AddShapeInput(**base, rotation=90).rotation == 90
    with pytest.raises(ValidationError):
        AddShapeInput(**base, rotation=400)


def test_a_table_cell_margin_is_checked_before_the_cell_is_touched():
    from pydantic import ValidationError

    from ppt_com.tables import SetTableCellInput

    base = dict(slide_index=1, shape_name_or_index="Table", row=1, col=2)
    assert SetTableCellInput(**base, margin_left=20).margin_left == 20
    with pytest.raises(ValidationError):
        SetTableCellInput(**base, margin_left=-1)


def test_cell_margins_that_do_not_take_are_reported():
    from ppt_com.tables import _margin_warnings

    read = {"left": 20.0, "right": 7.2}.get
    notes = _margin_warnings({"left": 20, "right": 20, "top": None, "bottom": None}, read)
    assert notes == ["margin_right 20 was asked for and the cell reads back 7.2."]


def test_a_hidden_border_with_a_colour_is_refused():
    with pytest.raises(ValidationError, match="line_visible false hides the border"):
        AddShapeInput(slide_index=1, shape_type="rectangle", left=0, top=0, width=10,
                      height=10, line_visible=False, line_color="accent1")
    AddShapeInput(slide_index=1, shape_type="rectangle", left=0, top=0, width=10,
                  height=10, line_visible=False)
