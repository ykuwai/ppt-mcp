"""Fill, line, and shadow effect tools for PowerPoint COM automation."""

import logging
from typing import Literal, Optional, Union

from pydantic import BaseModel, Field, ConfigDict, field_validator, model_validator
from utils.answers import to_json
from ppt_com.layout_target import (
    check_target, design_index_field, layout_name_field,
    reaches_layout, slide_index_field, target_of,
)

from utils.offload import run_offloaded
from backend import ppt
from ppt_com.layout_check import report_layout, touched_names
from utils.navigation import goto_slide
from utils.color import COLOR_OR_THEME, check_color, int_to_hex, set_com_color
from ppt_com.constants import (
    msoTrue, msoFalse,
    msoFillSolid, msoFillGradient,
    msoGradientHorizontal, msoGradientVertical,
    msoGradientDiagonalUp, msoGradientDiagonalDown,
    msoGradientFromCorner, msoGradientFromCenter,
    DASH_STYLE_DESCRIPTION,
    check_dash_style, dash_style_value,
)
from ppt_com.shape_lookup import resolve_shape as _get_shape
from ppt_com.effects import (
    TARGET_FIELD_DESCRIPTION, effect_of, nothing_drawn_warning,
    will_not_draw,
)

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Constant maps
# ---------------------------------------------------------------------------
GRADIENT_STYLE_MAP = {
    "horizontal": msoGradientHorizontal,
    "vertical": msoGradientVertical,
    "diagonal_up": msoGradientDiagonalUp,
    "diagonal_down": msoGradientDiagonalDown,
    "from_corner": msoGradientFromCorner,
    "from_center": msoGradientFromCenter,
}

# DASH_STYLE_MAP lives in ppt_com.constants and is shared by every line tool.


# ---------------------------------------------------------------------------
# Pydantic input models
# ---------------------------------------------------------------------------
class SetFillInput(BaseModel):
    """Input for setting shape fill."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: Optional[int] = slide_index_field()
    shape_name_or_index: Union[str, int] = Field(
        ..., description="Shape name (str) or 1-based index (int). Prefer name — indices shift when shapes are added/removed"
    )
    fill_type: Optional[str] = Field(
        default=None,
        description="'solid', 'gradient', or 'none'. Defaults to 'solid' when color is "
        "given, and to 'gradient' when gradient colors are, as in ppt_add_shape.",
    )
    color: Optional[str] = Field(
        default=None, description="Fill color for a solid fill: " + COLOR_OR_THEME + "."
    )
    gradient_color1: Optional[str] = Field(
        default=None, description="Gradient start color: " + COLOR_OR_THEME + "."
    )
    gradient_color2: Optional[str] = Field(
        default=None, description="Gradient end color: " + COLOR_OR_THEME + "."
    )
    gradient_style: Optional[str] = Field(
        default=None,
        description="'horizontal', 'vertical', 'diagonal_up', 'diagonal_down', 'from_corner', or 'from_center'"
    )
    transparency: Optional[float] = Field(
        default=None, description="Transparency 0.0 (opaque) to 1.0 (fully transparent)"
    )

    @field_validator("color", "gradient_color1", "gradient_color2")
    @classmethod
    def validate_colours(cls, value):
        return check_color(value)

    @model_validator(mode="after")
    def infer_fill_type(self):
        """Take fill_type from the colours when it is left out, as ppt_add_shape does.

        The batch is reached for after the single shape tool, where a colour
        alone means a solid fill, so requiring fill_type here was a surprise.
        """
        if self.fill_type is None:
            if self.gradient_color1 is not None or self.gradient_color2 is not None:
                self.fill_type = "gradient"
            elif self.color is not None:
                self.fill_type = "solid"
            else:
                raise ValueError(
                    "Pass fill_type ('solid', 'gradient' or 'none'), or a color "
                    "for a solid fill, or gradient_color1 and gradient_color2."
                )
        return self

    layout_name: Optional[str] = layout_name_field()
    design_index: Optional[int] = design_index_field()

    @model_validator(mode="after")
    def check_slide_or_layout(self):
        check_target(self.slide_index, self.layout_name, self.design_index)
        return self


class SetLineInput(BaseModel):
    """Input for setting shape border/line."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: Optional[int] = slide_index_field()
    shape_name_or_index: Union[str, int] = Field(
        ..., description="Shape name (str) or 1-based index (int). Prefer name — indices shift when shapes are added/removed"
    )
    color: Optional[str] = Field(default=None, description="Line color: " + COLOR_OR_THEME + ".")
    weight: Optional[float] = Field(default=None, description="Line weight in points")
    dash_style: Optional[str] = Field(
        default=None, description=DASH_STYLE_DESCRIPTION
    )
    visible: Optional[bool] = Field(default=None, description="Line visible on/off")
    transparency: Optional[float] = Field(
        default=None, description="Transparency 0.0 (opaque) to 1.0 (fully transparent)"
    )

    @field_validator("dash_style")
    @classmethod
    def _dash_style_known(cls, v):
        return check_dash_style(v)

    @field_validator("color")
    @classmethod
    def validate_colours(cls, value):
        return check_color(value)

    layout_name: Optional[str] = layout_name_field()
    design_index: Optional[int] = design_index_field()

    @model_validator(mode="after")
    def check_slide_or_layout(self):
        check_target(self.slide_index, self.layout_name, self.design_index)
        return self


class SetShadowInput(BaseModel):
    """Input for setting shadow effect."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., description="1-based slide index")
    shape_name_or_index: Union[str, int] = Field(
        ..., description="Shape name (str) or 1-based index (int). Prefer name — indices shift when shapes are added/removed"
    )
    visible: bool = Field(..., description="Shadow visible on/off")
    blur: Optional[float] = Field(default=None, description="Shadow blur radius in points")
    offset_x: Optional[float] = Field(default=None, description="Shadow horizontal offset in points")
    offset_y: Optional[float] = Field(default=None, description="Shadow vertical offset in points")
    color: Optional[str] = Field(default=None, description="Shadow color: " + COLOR_OR_THEME + ".")
    transparency: Optional[float] = Field(
        default=None, description="Transparency 0.0 (opaque) to 1.0 (fully transparent)"
    )
    target: Literal["shape", "text"] = Field(
        default="shape", description=TARGET_FIELD_DESCRIPTION
    )

    @field_validator("color")
    @classmethod
    def validate_colours(cls, value):
        return check_color(value)


# ---------------------------------------------------------------------------
# COM implementation functions
# ---------------------------------------------------------------------------
@reaches_layout
def _set_fill_impl(slide_index, shape_name_or_index, fill_type,
                    color, gradient_color1, gradient_color2, gradient_style,
                    transparency, layout_name=None, design_index=None) -> dict:
    app = ppt._get_app_impl()
    pres = ppt._get_pres_impl()
    if layout_name is None:
        goto_slide(app, slide_index)
    slide = target_of(pres, slide_index, layout_name, design_index)
    shape = _get_shape(slide, shape_name_or_index)

    fill = shape.Fill

    if fill_type == "none":
        fill.Visible = msoFalse
    elif fill_type == "solid":
        fill.Solid()
        if color is not None:
            set_com_color(fill.ForeColor, color)
    elif fill_type == "gradient":
        style_val = GRADIENT_STYLE_MAP.get(gradient_style, msoGradientHorizontal)
        fill.TwoColorGradient(Style=style_val, Variant=1)
        if gradient_color1 is not None:
            set_com_color(fill.ForeColor, gradient_color1)
        if gradient_color2 is not None:
            set_com_color(fill.BackColor, gradient_color2)
    else:
        raise ValueError(
            f"Invalid fill_type '{fill_type}'. Valid values: 'solid', 'gradient', 'none'"
        )

    if transparency is not None and fill_type != "none":
        fill.Transparency = transparency

    return {
        "status": "success",
        "shape_name": shape.Name,
        "fill_type": fill_type,
    }


@reaches_layout
def _set_line_impl(slide_index, shape_name_or_index,
                    color, weight, dash_style, visible, transparency,
                    layout_name=None, design_index=None) -> dict:
    # Resolved before the view moves or anything is written, so an unknown
    # name changes nothing.
    dash_val = dash_style_value(dash_style) if dash_style is not None else None

    app = ppt._get_app_impl()
    pres = ppt._get_pres_impl()
    if layout_name is None:
        goto_slide(app, slide_index)
    slide = target_of(pres, slide_index, layout_name, design_index)
    shape = _get_shape(slide, shape_name_or_index)

    line = shape.Line

    if visible is not None:
        line.Visible = msoTrue if visible else msoFalse
    elif color is not None or weight is not None:
        # A colour or weight asks for a border to see. A picture has none
        # until it is shown: a colour alone left it hidden, and a weight
        # with it brought PowerPoint's black (2026-12-06).
        line.Visible = msoTrue

    if weight is not None:
        line.Weight = weight

    if color is not None:
        set_com_color(line.ForeColor, color)

    if dash_val is not None:
        line.DashStyle = dash_val

    if transparency is not None:
        line.Transparency = transparency

    result = {
        "status": "success",
        "shape_name": shape.Name,
    }
    if color is not None and color.startswith("#"):
        measured = int_to_hex(line.ForeColor.RGB)
        result["color_hex"] = measured
        if measured.upper() != color.upper():
            result["warnings"] = [
                f"The border colour reads back as {measured}, not {color}: "
                "PowerPoint did not take it. Call ppt_set_line again with color "
                "alone."]
    return result


def _set_shadow_impl(slide_index, shape_name_or_index,
                      visible, blur, offset_x, offset_y, color, transparency,
                      target="shape") -> dict:
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, shape_name_or_index)

    shadow = effect_of(shape, target, "Shadow")

    shadow.Visible = msoTrue if visible else msoFalse

    if visible:
        if blur is not None:
            shadow.Blur = blur
        if offset_x is not None:
            shadow.OffsetX = offset_x
        if offset_y is not None:
            shadow.OffsetY = offset_y
        if color is not None:
            set_com_color(shadow.ForeColor, color)
        if transparency is not None:
            shadow.Transparency = transparency

    result = {
        "status": "success",
        "shape_name": shape.Name,
        "target": target,
        "shadow_visible": visible,
    }
    if target == "shape" and visible and will_not_draw(shape):
        result["warnings"] = [nothing_drawn_warning(shape, "shadow")]
    return result


# ---------------------------------------------------------------------------
# MCP tool functions
# ---------------------------------------------------------------------------
def set_fill(params: SetFillInput) -> str:
    """Set shape fill (solid, gradient, or none)."""
    try:
        result = ppt.execute(
            _set_fill_impl,
            params.slide_index, params.shape_name_or_index, params.fill_type,
            params.color, params.gradient_color1, params.gradient_color2,
            params.gradient_style, params.transparency,
            params.layout_name, params.design_index,
        )
        if params.layout_name is None:
            report_layout(result, params.slide_index,
                          touched_names(result) or [params.shape_name_or_index])
        return to_json(result)
    except Exception as e:
        return to_json({"error": str(e)})


def set_line(params: SetLineInput) -> str:
    """Set shape border/line properties."""
    try:
        result = ppt.execute(
            _set_line_impl,
            params.slide_index, params.shape_name_or_index,
            params.color, params.weight, params.dash_style,
            params.visible, params.transparency,
            params.layout_name, params.design_index,
        )
        return to_json(result)
    except Exception as e:
        return to_json({"error": str(e)})


def set_shadow(params: SetShadowInput) -> str:
    """Set shadow effect on a shape."""
    try:
        result = ppt.execute(
            _set_shadow_impl,
            params.slide_index, params.shape_name_or_index,
            params.visible, params.blur, params.offset_x, params.offset_y,
            params.color, params.transparency, params.target,
        )
        return to_json(result)
    except Exception as e:
        return to_json({"error": str(e)})


# ---------------------------------------------------------------------------
# Tool registration
# ---------------------------------------------------------------------------
def register_tools(mcp):
    """Register all formatting tools with the MCP server."""

    @mcp.tool(
        name="ppt_set_fill",
        annotations={
            "title": "Set Shape Fill",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_set_fill(params: SetFillInput) -> str:
        """Set the fill of a shape.

        Supports solid color, two-color gradient, or no fill.
        For solid fills, provide a color hex. For gradients, provide
        gradient_color1, gradient_color2, and gradient_style.
        """
        return await run_offloaded(set_fill, params)

    @mcp.tool(
        name="ppt_set_line",
        annotations={
            "title": "Set Shape Line/Border",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_set_line(params: SetLineInput) -> str:
        """Set the border/line of a shape.

        Configure color, weight, dash style, visibility, and transparency.
        Line cap (round, flat or square ends) is not in the PowerPoint object
        model and cannot be set here. To match a line that has one, use
        ppt_copy_formatting from that line.
        """
        return await run_offloaded(set_line, params)

    @mcp.tool(
        name="ppt_set_shadow",
        annotations={
            "title": "Set Shape Shadow",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_set_shadow(params: SetShadowInput) -> str:
        """Set a shadow on a shape, or on its text.

        Configure blur, offset, color and transparency. visible=false
        removes it.

        target='text' shadows the glyphs rather than the shape. A shape
        shadow on a text box with no fill and no line draws nothing, and the
        call says so in a warning rather than reporting a plain success.
        """
        return await run_offloaded(set_shadow, params)


# ---------------------------------------------------------------------------
# macOS
# ---------------------------------------------------------------------------
# The implementations above walk COM. Their Apple Event counterparts have the
# same names and signatures, so on macOS they simply take their place; nothing
# else in this module changes.
from backend import IS_MACOS, use_mac_impls  # noqa: E402

if IS_MACOS:  # pragma: no cover - platform specific
    from ppt_mac import formatting as _mac_formatting

    use_mac_impls(globals(), _mac_formatting)
