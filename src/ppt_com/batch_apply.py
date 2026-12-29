"""Batch formatting operations for multiple shapes at once."""

import logging
from typing import List, Literal, Union, get_args

from pydantic import BaseModel, Field, ConfigDict

from utils.answers import to_json
from utils.offload import run_offloaded
from backend import ppt
from ppt_com.layout_check import report_layout

# The input models are imported by name because they are platform neutral. The
# impl functions are reached through their module instead, and looked up at call
# time, because on macOS they are swapped for their Apple Event counterparts
# after this module has already been imported. Binding the names here would
# quietly keep the COM versions.
from ppt_com import effects as _effects
from ppt_com import formatting as _formatting
from ppt_com import text as _text
from ppt_com.effects import SetGlowInput, SetReflectionInput, SetSoftEdgeInput
from ppt_com.formatting import SetFillInput, SetLineInput, SetShadowInput
from ppt_com.text import FormatTextInput
from ppt_com.shape_lookup import resolve_shape as _get_shape
from utils.arguments import suggest

logger = logging.getLogger(__name__)


OperationName = Literal[
    "set_fill", "set_line", "set_shadow",
    "set_glow", "set_reflection", "set_soft_edge",
    "format_text",
]

SUPPORTED_OPERATIONS = list(get_args(OperationName))


# ---------------------------------------------------------------------------
# Input models
# ---------------------------------------------------------------------------

class BatchOperation(BaseModel):
    """A single formatting operation to apply."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    tool: OperationName = Field(
        ...,
        description="Formatting operation to apply.",
    )
    params: dict = Field(
        default_factory=dict,
        description="Operation-specific parameters (without slide_index or shape_name_or_index)",
    )


class BatchApplyFormattingInput(BaseModel):
    """Apply one or more formatting operations to multiple shapes in a single call.

    Use this to bulk-style shapes efficiently — e.g., set fill + remove borders on
    4 shapes with 1 call instead of 8 separate ppt_set_fill / ppt_set_line calls.
    Supported operations: set_fill, set_line, set_shadow, set_glow, set_reflection,
    set_soft_edge, format_text.
    """
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., ge=1, description="1-based slide index")
    shapes: List[Union[str, int]] = Field(
        ...,
        min_length=1,
        description="List of shape names (str) or 1-based indices (int)",
    )
    operations: List[BatchOperation] = Field(
        ...,
        min_length=1,
        description="List of formatting operations to apply to each shape",
    )


# ---------------------------------------------------------------------------
# Dispatch
# ---------------------------------------------------------------------------

def _checked(model_cls, tool_name, params, **fixed):
    """Build an operation's input model, refusing arguments it does not have.

    Pydantic drops unknown keys by default, so a batch operation carrying a
    misspelled or borrowed argument used to apply nothing and report success.
    That happened for real: `format_text` was given `font_color`, which is what
    `ppt_add_shape` and `ppt_add_textbox` call it, while this tool's own name
    for it is `color`. The text stayed the colour it was and the result said
    `"status": "success"`, and the only way to notice was to look at the slide.

    The operation models now forbid unknown keys themselves; this check stays
    so the refusal names the operation and lists what it takes, instead of
    pydantic's report on a model the caller never named.
    """
    known = set(model_cls.model_fields)
    unknown = [key for key in params if key not in known]
    if unknown:
        parts = []
        for key in unknown:
            suggestion = suggest(key, known)
            parts.append(
                f"{key!r}" + (f" (did you mean {suggestion!r}?)" if suggestion else "")
            )
        # The batch works on one slide; a layout is edited with the tools.
        accepted = ", ".join(sorted(known - set(fixed) - {"layout_name", "design_index"}))
        raise ValueError(
            f"{tool_name} does not take " + ", ".join(parts)
            + f". Nothing was applied. It takes: {accepted}."
        )
    return model_cls(**fixed, **params)


def _dispatch_op(slide_index, shape_name_or_index, tool_name, params):
    """Validate params and call the appropriate impl function."""
    if tool_name == "set_fill":
        m = _checked(
            SetFillInput, tool_name, params,
            slide_index=slide_index,
            shape_name_or_index=shape_name_or_index,
        )
        return _formatting._set_fill_impl(
            slide_index, shape_name_or_index,
            m.fill_type, m.color, m.gradient_color1, m.gradient_color2,
            m.gradient_style, m.transparency,
            m.layout_name, m.design_index,
        )

    elif tool_name == "set_line":
        m = _checked(
            SetLineInput, tool_name, params,
            slide_index=slide_index,
            shape_name_or_index=shape_name_or_index,
        )
        return _formatting._set_line_impl(
            slide_index, shape_name_or_index,
            m.color, m.weight, m.dash_style, m.visible, m.transparency,
            m.layout_name, m.design_index,
        )

    elif tool_name == "set_shadow":
        m = _checked(
            SetShadowInput, tool_name, params,
            slide_index=slide_index,
            shape_name_or_index=shape_name_or_index,
        )
        return _formatting._set_shadow_impl(
            slide_index, shape_name_or_index,
            m.visible, m.blur, m.offset_x, m.offset_y, m.color,
            m.transparency, m.target,
        )

    elif tool_name == "set_glow":
        m = _checked(
            SetGlowInput, tool_name, params,
            slide_index=slide_index,
            shape_name_or_index=shape_name_or_index,
        )
        return _effects._set_glow_impl(
            slide_index, shape_name_or_index,
            m.radius, m.color, m.transparency, m.target,
        )

    elif tool_name == "set_reflection":
        m = _checked(
            SetReflectionInput, tool_name, params,
            slide_index=slide_index,
            shape_name_or_index=shape_name_or_index,
        )
        return _effects._set_reflection_impl(
            slide_index, shape_name_or_index,
            m.reflection_type, m.blur, m.offset, m.size, m.transparency,
            m.target,
        )

    elif tool_name == "set_soft_edge":
        m = _checked(
            SetSoftEdgeInput, tool_name, params,
            slide_index=slide_index,
            shape_name_or_index=shape_name_or_index,
        )
        return _effects._set_soft_edge_impl(
            slide_index, shape_name_or_index,
            m.radius,
        )

    elif tool_name == "format_text":
        m = _checked(
            FormatTextInput, tool_name, params,
            slide_index=slide_index,
            shape_name_or_index=shape_name_or_index,
        )
        return _text._format_text_impl(
            slide_index, shape_name_or_index,
            m.font_name, m.font_name_fareast,
            m.font_size, m.bold, m.italic, m.underline,
            m.color, m.font_color_theme, m.highlight_color, m.char_spacing,
            m.layout_name, m.design_index,
        )

    else:
        supported = ", ".join(SUPPORTED_OPERATIONS)
        raise ValueError(
            f"Unsupported operation: '{tool_name}'. Supported: {supported}"
        )


# ---------------------------------------------------------------------------
# Batch implementation (runs on STA thread)
# ---------------------------------------------------------------------------

def _batch_apply_impl(slide_index, shapes, operations):
    """Apply multiple formatting operations to multiple shapes."""
    app = ppt._get_app_impl()
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)

    results = []
    for shape_id in shapes:
        # Verify shape exists first
        try:
            _get_shape(slide, shape_id)
        except Exception as e:
            results.append({
                "shape": str(shape_id),
                "error": str(e),
                "operations": [],
            })
            continue

        shape_results = []
        for op in operations:
            try:
                _dispatch_op(slide_index, shape_id, op["tool"], op.get("params", {}))
                shape_results.append({"tool": op["tool"], "status": "success"})
            except Exception as e:
                shape_results.append({
                    "tool": op["tool"],
                    "status": "error",
                    "error": str(e),
                })

        results.append({"shape": str(shape_id), "operations": shape_results})

    return {"results": results}


# ---------------------------------------------------------------------------
# Tool function
# ---------------------------------------------------------------------------

def batch_apply_formatting(params: BatchApplyFormattingInput) -> str:
    """Apply formatting operations to multiple shapes at once.

    Applies one or more formatting operations (set_fill, set_line,
    set_shadow, set_glow, set_reflection, set_soft_edge, format_text)
    to multiple shapes in a single call.

    Each operation's params should NOT include slide_index or
    shape_name_or_index — these are provided at the top level.

    If a shape is not found or an operation fails, the error is recorded
    and processing continues with the remaining shapes/operations.

    Args:
        params: Slide index, list of shape identifiers, and operations.

    Returns:
        JSON with per-shape, per-operation results.
    """
    try:
        # Serialize operations to dicts for COM thread
        ops = [{"tool": op.tool, "params": op.params} for op in params.operations]
        result = ppt.execute(
            _batch_apply_impl,
            params.slide_index,
            list(params.shapes),
            ops,
        )
        report_layout(result, params.slide_index, list(params.shapes))
        return to_json(result)
    except Exception as e:
        return to_json({"error": f"Batch apply failed: {str(e)}"})


# ---------------------------------------------------------------------------
# Registration
# ---------------------------------------------------------------------------

def register_tools(mcp):
    @mcp.tool(
        name="ppt_batch_apply_formatting",
        annotations={
            "title": "Batch Apply Formatting",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_batch_apply_formatting(params: BatchApplyFormattingInput) -> str:
        """Apply the same formatting operations to several shapes in one call.

        Each operation is {"tool": name, "params": {...}}, where name is one of
        set_fill, set_line, set_shadow, set_glow, set_reflection, set_soft_edge
        or format_text, and params are that tool's arguments without
        slide_index and shape_name_or_index. Every operation is applied to every
        shape in `shapes`, in order: for example, set_fill plus set_line with
        visible=false on four cards is 1 call instead of 8.

        Arguments are checked as the single tools check them, so a misspelled
        one fails that operation instead of being ignored. The result lists,
        for each shape, each operation's status and any error; a shape that is
        not found is reported and the rest still run.
        """
        return await run_offloaded(batch_apply_formatting, params)


# ---------------------------------------------------------------------------
# macOS
# ---------------------------------------------------------------------------
# The implementation above walks COM. Its Apple Event counterpart has the same
# name and signature, so on macOS it simply takes its place; nothing else in
# this module changes, and `_dispatch_op` above is already reaching the Apple
# Event versions of the tools it calls.
from backend import IS_MACOS, use_mac_impls  # noqa: E402

if IS_MACOS:  # pragma: no cover - platform specific
    from ppt_mac import batch_apply as _mac_batch_apply

    use_mac_impls(globals(), _mac_batch_apply)
