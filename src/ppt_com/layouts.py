"""Custom slide layouts on the slide master.

``ppt_add_layout`` puts a deck's page frame (the title where every page has
it, a rule, a band, a border) on a layout of the slide master, so every slide
made on that layout has it without a shape of its own, a person adding a
page in PowerPoint gets it from New Slide, and changing the layout changes
every page on it.
"""

import json
import logging
from typing import Literal, Optional

from pydantic import BaseModel, ConfigDict, Field, field_validator, model_validator  # noqa: F401

from backend import ppt
from utils.color import COLOR_OR_THEME, check_color, int_to_hex, set_com_color
from utils.offload import run_offloaded
from ppt_com.constants import (
    msoTrue, msoFalse,
    msoAnchorTop, msoAnchorMiddle, msoAnchorBottom,
    ppAlignLeft, ppAlignCenter, ppAlignRight,
    ppPlaceholderTitle, ppPlaceholderBody,
)

logger = logging.getLogger(__name__)

# Shapes this tool draws on a layout carry this prefix, so a rebuild
# (replace=true) takes away its own shapes and leaves anything else.
FRAME_PREFIX = "Frame "
LEAD_NAME = "Lead"

_FOOTER_TYPES = (13, 15, 16)  # slide number, footer, date
_ANCHORS = {"top": msoAnchorTop, "middle": msoAnchorMiddle, "bottom": msoAnchorBottom}
_ANCHOR_NAMES = {v: k for k, v in _ANCHORS.items()}
_ALIGNS = {"left": ppAlignLeft, "center": ppAlignCenter, "right": ppAlignRight}
_ALIGN_NAMES = {v: k for k, v in _ALIGNS.items()}
_BASES = {"title_only": [ppPlaceholderTitle], "blank": []}


# ---------------------------------------------------------------------------
# Input models
# ---------------------------------------------------------------------------
class LayoutTextBox(BaseModel):
    """Where a placeholder of the layout sits and how its text looks."""
    model_config = ConfigDict(extra="forbid")

    left: float = Field(..., description="Left edge in points")
    top: float = Field(..., description="Top edge in points")
    width: float = Field(..., gt=0, description="Width in points")
    height: float = Field(..., gt=0, description="Height in points")
    font_size: Optional[float] = Field(default=None, gt=0, le=400, description="Font size in points")
    bold: Optional[bool] = Field(default=None, description="Bold")
    color: Optional[str] = Field(default=None, description="Text colour: " + COLOR_OR_THEME + ".")
    font_name: Optional[str] = Field(default=None, description="Latin font (also set for East Asian text unless font_name_fareast is given)")
    font_name_fareast: Optional[str] = Field(default=None, description="East Asian (Japanese, Chinese, Korean) font")
    char_spacing: Optional[float] = Field(default=None, ge=-20, le=100, description="Space added between characters, in points")
    alignment: Optional[Literal["left", "center", "right"]] = Field(default=None, description="Horizontal alignment")
    line_spacing_pt: Optional[float] = Field(default=None, gt=0, le=400, description=(
        "An exact line height in points (a lead at 20 pt takes 30), so the text "
        "sits in the same place whether or not a number in it is enlarged"))
    vertical_anchor: Optional[Literal["top", "middle", "bottom"]] = Field(default=None, description="Where the text sits in the box")
    margin_left: Optional[float] = Field(default=None, ge=0, description="Inner margin in points")
    margin_right: Optional[float] = Field(default=None, ge=0, description="Inner margin in points")
    margin_top: Optional[float] = Field(default=None, ge=0, description="Inner margin in points")
    margin_bottom: Optional[float] = Field(default=None, ge=0, description="Inner margin in points")

    @field_validator("color")
    @classmethod
    def _color(cls, value):
        return None if value is None else check_color(value)


class LayoutLine(BaseModel):
    """A straight line drawn on the layout, such as the rule under the title."""
    model_config = ConfigDict(extra="forbid")

    begin_x: float
    begin_y: float
    end_x: float
    end_y: float
    color: str = Field(..., description="Line colour: " + COLOR_OR_THEME + ".")
    weight: float = Field(default=1.0, gt=0, le=100, description="Line weight in points")
    transparency: Optional[float] = Field(default=None, ge=0, le=1, description="0 opaque to 1 invisible")

    @field_validator("color")
    @classmethod
    def _color(cls, value):
        return check_color(value)


class LayoutRectangle(BaseModel):
    """A rectangle drawn on the layout: a band, a panel, a page border."""
    model_config = ConfigDict(extra="forbid")

    left: float
    top: float
    width: float = Field(..., gt=0)
    height: float = Field(..., gt=0)
    fill_color: Optional[str] = Field(default=None, description="Fill: " + COLOR_OR_THEME + ". Omit for no fill (a border).")
    fill_transparency: Optional[float] = Field(default=None, ge=0, le=1)
    line_color: Optional[str] = Field(default=None, description="Outline: " + COLOR_OR_THEME + ". Omit for no outline.")
    line_weight: Optional[float] = Field(default=None, gt=0, le=100, description="Outline weight in points; needs line_color")

    @field_validator("fill_color", "line_color")
    @classmethod
    def _color(cls, value):
        return None if value is None else check_color(value)

    @model_validator(mode="after")
    def _visible(self):
        if self.fill_color is None and self.line_color is None:
            raise ValueError(
                "A rectangle needs fill_color, line_color or both; with neither "
                "it would draw nothing.")
        if self.line_weight is not None and self.line_color is None:
            raise ValueError("line_weight needs line_color.")
        if self.fill_transparency is not None and self.fill_color is None:
            raise ValueError("fill_transparency needs fill_color.")
        return self


class AddLayoutInput(BaseModel):
    """Add a custom layout to the slide master, or rebuild one."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    name: str = Field(..., min_length=1, max_length=255, description=(
        "The new layout's name, as ppt_add_slide and ppt_set_slide_layout take "
        "it in layout_name and PowerPoint's New Slide menu shows it"))
    based_on: str = Field(default="title_only", min_length=1, description=(
        "The layout copied to start from: 'title_only' (the default: a title and "
        "the footer placeholders), 'blank', or the exact name of a layout in the "
        "design, such as one made earlier with this tool (its title, lead and "
        "shapes come along)"))
    design_index: int = Field(default=1, ge=1, description="Which slide master (design) gets the layout, 1-based")
    title: Optional[LayoutTextBox] = Field(default=None, description=(
        "Move and style the layout's title placeholder. Slides on the layout "
        "take this place and look; their own formatting still wins."))
    lead: Optional[LayoutTextBox] = Field(default=None, description=(
        "Add a body placeholder for a lead sentence here (no bullet, one level), "
        "named 'Lead'. Fill it on a slide with ppt_set_placeholder_text "
        "placeholder_type 'body'; a slide that leaves it empty shows nothing in "
        "the show but reports empty_placeholder, so make a layout without a lead "
        "for pages that have none."))
    slide_number: Optional[LayoutTextBox] = Field(default=None, description=(
        "Move and style the layout's slide-number placeholder. Give its width "
        "too: the copied box is wide and right-aligned, and run past the "
        "slide's edge it shows nothing. Slides show the number only once "
        "ppt_set_headers_footers turns it on."))
    lines: Optional[list[LayoutLine]] = Field(default=None, max_length=20, description=(
        "Lines drawn on the layout, behind every slide's content: a rule under "
        "the title, a divider"))
    rectangles: Optional[list[LayoutRectangle]] = Field(default=None, max_length=20, description=(
        "Rectangles drawn on the layout, behind every slide's content: a band "
        "at the top or the left edge, a page border (line_color, no fill)"))
    background_color: Optional[str] = Field(default=None, description=(
        "A solid background for this layout: " + COLOR_OR_THEME + ". Omit to "
        "keep the one it was copied with."))
    replace: bool = Field(default=False, description=(
        "When a layout with this name exists: false refuses; true rebuilds it in "
        "place, taking away the lines and rectangles this tool drew on it before, "
        "and every slide on it follows."))

    @field_validator("background_color")
    @classmethod
    def _color(cls, value):
        return None if value is None else check_color(value)


# ---------------------------------------------------------------------------
# Implementation
# ---------------------------------------------------------------------------
def _layout_named(master, name):
    layouts = master.CustomLayouts
    for i in range(1, layouts.Count + 1):
        if layouts(i).Name == name:
            return layouts(i), i
    return None, None


def _content_types(custom_layout):
    """The placeholder types of a layout, footers left out."""
    types = []
    placeholders = custom_layout.Shapes.Placeholders
    for i in range(1, placeholders.Count + 1):
        t = placeholders(i).PlaceholderFormat.Type
        if t not in _FOOTER_TYPES:
            types.append(t)
    return types


def _base_layout(master, based_on):
    key = based_on.lower().strip().replace(" ", "_")
    if key in _BASES:
        wanted = _BASES[key]
        layouts = master.CustomLayouts
        for i in range(1, layouts.Count + 1):
            if _content_types(layouts(i)) == wanted:
                return layouts(i)
        raise ValueError(
            f"This design has no '{key}' layout to copy. Pass based_on with the "
            f"name of one of its layouts: {_names(master)}.")
    found, _ = _layout_named(master, based_on)
    if found is None:
        raise ValueError(
            f"No layout named '{based_on}' in this design. Its layouts: "
            f"{_names(master)}; or pass 'title_only' or 'blank'.")
    return found


def _names(master):
    layouts = master.CustomLayouts
    return [layouts(i).Name for i in range(1, layouts.Count + 1)]


def _placeholder(custom_layout, kind=None, name=None):
    placeholders = custom_layout.Shapes.Placeholders
    for i in range(1, placeholders.Count + 1):
        ph = placeholders(i)
        if name is not None and ph.Name == name:
            return ph
        if kind is not None and ph.PlaceholderFormat.Type == kind:
            return ph
    return None


def _style_box(shape, spec: LayoutTextBox, body=False):
    shape.Left = spec.left
    shape.Top = spec.top
    shape.Width = spec.width
    shape.Height = spec.height
    tf = shape.TextFrame
    for side in ("left", "right", "top", "bottom"):
        value = getattr(spec, f"margin_{side}")
        if value is not None:
            setattr(tf, f"Margin{side.capitalize()}", value)
    if spec.vertical_anchor is not None:
        tf.VerticalAnchor = _ANCHORS[spec.vertical_anchor]
    tr = tf.TextRange
    font = tr.Font
    if spec.font_name is not None:
        font.Name = spec.font_name
        font.NameFarEast = spec.font_name
    if spec.font_name_fareast is not None:
        font.NameFarEast = spec.font_name_fareast
    if spec.font_size is not None:
        font.Size = spec.font_size
    if spec.bold is not None:
        font.Bold = msoTrue if spec.bold else msoFalse
    if spec.color is not None:
        set_com_color(font.Color, spec.color)
    if spec.alignment is not None:
        tr.ParagraphFormat.Alignment = _ALIGNS[spec.alignment]
    if spec.line_spacing_pt is not None:
        tr.ParagraphFormat.LineRuleWithin = msoFalse
        tr.ParagraphFormat.SpaceWithin = spec.line_spacing_pt
    if body:
        tr.ParagraphFormat.Bullet.Visible = msoFalse
        tr.IndentLevel = 1
        level = tf.Ruler.Levels(1)
        level.FirstMargin = 0
        level.LeftMargin = 0
    if spec.char_spacing is not None:
        try:
            shape.TextFrame2.TextRange.Font.Spacing = spec.char_spacing
        except Exception as e:  # read back below, and named in warnings
            logger.debug("Spacing not set on %s: %s", shape.Name, e)


def _read_box(shape, spec: Optional[LayoutTextBox]):
    """What the placeholder reads back, and a warning per value that did not take."""
    tf = shape.TextFrame
    font = tf.TextRange.Font
    got = {
        "name": shape.Name,
        "left": round(shape.Left, 2), "top": round(shape.Top, 2),
        "width": round(shape.Width, 2), "height": round(shape.Height, 2),
        "font_size": font.Size, "bold": bool(font.Bold),
        "color": int_to_hex(font.Color.RGB),
        "font_name": font.Name, "font_name_fareast": font.NameFarEast,
        "alignment": _ALIGN_NAMES.get(tf.TextRange.ParagraphFormat.Alignment),
        "line_spacing_pt": (tf.TextRange.ParagraphFormat.SpaceWithin
                            if tf.TextRange.ParagraphFormat.LineRuleWithin == msoFalse else None),
        "vertical_anchor": _ANCHOR_NAMES.get(tf.VerticalAnchor),
        "margins": [round(tf.MarginLeft, 2), round(tf.MarginRight, 2),
                    round(tf.MarginTop, 2), round(tf.MarginBottom, 2)],
    }
    try:
        got["char_spacing"] = round(shape.TextFrame2.TextRange.Font.Spacing, 2)
    except Exception:
        got["char_spacing"] = None
    missed = []
    if spec is not None:
        for key in ("left", "top", "width", "height", "font_size", "char_spacing", "line_spacing_pt"):
            want = getattr(spec, key)
            if want is not None and (got[key] is None or abs(got[key] - want) > 0.1):
                missed.append(f"{key} {want} reads back {got[key]}")
        for key in ("bold", "font_name", "font_name_fareast", "alignment", "vertical_anchor"):
            want = getattr(spec, key)
            if want is not None and got[key] != want:
                missed.append(f"{key} {want!r} reads back {got[key]!r}")
        if spec.color is not None and spec.color.startswith("#") and got["color"] != spec.color.upper():
            missed.append(f"color {spec.color} reads back {got['color']}")
    return got, missed


def _clear_frame(custom_layout):
    shapes = custom_layout.Shapes
    for i in range(shapes.Count, 0, -1):
        if shapes(i).Name.startswith(FRAME_PREFIX):
            shapes(i).Delete()


def _other_framed_layouts(master, name):
    """The other layouts that carry shapes this tool drew."""
    layouts = master.CustomLayouts
    found = []
    for i in range(1, layouts.Count + 1):
        layout = layouts(i)
        if layout.Name == name:
            continue
        shapes = layout.Shapes
        if any(shapes(j).Name.startswith(FRAME_PREFIX) for j in range(1, shapes.Count + 1)):
            found.append(layout.Name)
    return found


def _next_frame_name(custom_layout, kind):
    taken = {custom_layout.Shapes(i).Name for i in range(1, custom_layout.Shapes.Count + 1)}
    n = 1
    while f"{FRAME_PREFIX}{kind} {n}" in taken:
        n += 1
    return f"{FRAME_PREFIX}{kind} {n}"


def _add_layout_impl(name, based_on, design_index, title, lead, slide_number,
                     lines, rectangles, background_color, replace) -> dict:
    pres = ppt._get_pres_impl()
    if design_index > pres.Designs.Count:
        raise ValueError(
            f"design_index {design_index} is out of range: the presentation has "
            f"{pres.Designs.Count} design(s).")
    master = pres.Designs(design_index).SlideMaster

    existing, existing_index = _layout_named(master, name)
    if existing is not None and not replace:
        return {"error": (
            f"A layout named '{name}' already exists (index {existing_index}). "
            "Pass replace true to rebuild it in place (every slide on it follows), "
            "or choose another name.")}

    # Everything that can refuse the call is asked before the layout is
    # copied or its frame taken away, so a refused call leaves the deck as it was.
    source = existing if existing is not None else _base_layout(master, based_on)
    if title is not None and _placeholder(source, kind=ppPlaceholderTitle) is None:
        return {"error": (
            f"The layout '{source.Name}' has no title placeholder to place, and "
            "nothing was changed. Base it on 'title_only', or leave title out.")}

    if existing is not None:
        custom_layout = existing
        _clear_frame(custom_layout)
        created = False
    else:
        base = source
        custom_layout = base.Duplicate()
        custom_layout.Name = name
        created = True

    warnings = []
    read = {}

    if title is not None:
        ph = _placeholder(custom_layout, kind=ppPlaceholderTitle)
        _style_box(ph, title)
        read["title"], missed = _read_box(ph, title)
        warnings += [f"title: {m}" for m in missed]

    if lead is not None:
        ph = _placeholder(custom_layout, name=LEAD_NAME)
        if ph is None:
            ph = custom_layout.Shapes.AddPlaceholder(
                ppPlaceholderBody, lead.left, lead.top, lead.width, lead.height)
            ph.Name = LEAD_NAME
        _style_box(ph, lead, body=True)
        read["lead"], missed = _read_box(ph, lead)
        warnings += [f"lead: {m}" for m in missed]

    if slide_number is not None:
        ph = _placeholder(custom_layout, kind=13)
        if ph is None:
            warnings.append(
                "slide_number: this layout has no slide-number placeholder, so "
                "nothing was moved.")
        else:
            _style_box(ph, slide_number)
            read["slide_number"], missed = _read_box(ph, slide_number)
            warnings += [f"slide_number: {m}" for m in missed]

    drawn = []
    for spec in lines or []:
        shape = custom_layout.Shapes.AddLine(spec.begin_x, spec.begin_y, spec.end_x, spec.end_y)
        shape.Name = _next_frame_name(custom_layout, "Line")
        set_com_color(shape.Line.ForeColor, spec.color)
        shape.Line.Weight = spec.weight
        if spec.transparency is not None:
            shape.Line.Transparency = spec.transparency
        drawn.append({"name": shape.Name, "left": round(shape.Left, 2), "top": round(shape.Top, 2),
                      "width": round(shape.Width, 2), "height": round(shape.Height, 2),
                      "weight": shape.Line.Weight})
        if abs(shape.Line.Weight - spec.weight) > 0.05:
            warnings.append(f"{shape.Name}: weight {spec.weight} reads back {shape.Line.Weight}")

    for spec in rectangles or []:
        shape = custom_layout.Shapes.AddShape(1, spec.left, spec.top, spec.width, spec.height)
        shape.Name = _next_frame_name(custom_layout, "Rectangle")
        if spec.fill_color is None:
            shape.Fill.Visible = msoFalse
        else:
            shape.Fill.Visible = msoTrue
            shape.Fill.Solid()
            set_com_color(shape.Fill.ForeColor, spec.fill_color)
            if spec.fill_transparency is not None:
                shape.Fill.Transparency = spec.fill_transparency
        if spec.line_color is None:
            shape.Line.Visible = msoFalse
        else:
            shape.Line.Visible = msoTrue
            set_com_color(shape.Line.ForeColor, spec.line_color)
            if spec.line_weight is not None:
                shape.Line.Weight = spec.line_weight
        try:
            shape.TextFrame.TextRange.Text = ""
        except Exception:
            pass
        drawn.append({"name": shape.Name, "left": round(shape.Left, 2), "top": round(shape.Top, 2),
                      "width": round(shape.Width, 2), "height": round(shape.Height, 2)})

    if background_color is not None:
        custom_layout.FollowMasterBackground = msoFalse
        fill = custom_layout.Background.Fill
        fill.Solid()
        set_com_color(fill.ForeColor, background_color)
        read["background_color"] = int_to_hex(fill.ForeColor.RGB)
        if background_color.startswith("#") and read["background_color"] != background_color.upper():
            warnings.append(f"background_color {background_color} reads back {read['background_color']}")

    layouts = master.CustomLayouts
    index = next(i for i in range(1, layouts.Count + 1) if layouts(i).Name == custom_layout.Name)
    result = {
        "success": True,
        "layout_name": custom_layout.Name,
        "layout_index": index,
        "design_index": design_index,
        "created": created,
        "placeholders": read,
        "shapes": drawn,
        "next": (
            f"Add slides on it with ppt_add_slide layout_name '{custom_layout.Name}' "
            f"(design_index {design_index} if the deck has several designs), or move "
            f"slides onto it with ppt_set_slide_layout."),
    }
    if custom_layout.Name != name:
        warnings.append(f"name '{name}' reads back '{custom_layout.Name}'")
    if not created:
        others = _other_framed_layouts(master, custom_layout.Name)
        if others:
            warnings.append(
                f"Layouts copied from this one with based_on are copies and keep "
                f"what they had: {', '.join(others)}. Rebuild each with "
                f"replace true and the same change if the whole deck should follow.")
    if warnings:
        result["warnings"] = warnings
    return result


# ---------------------------------------------------------------------------
# MCP tool function
# ---------------------------------------------------------------------------
def add_layout(params: AddLayoutInput) -> str:
    try:
        result = ppt.execute(
            _add_layout_impl, params.name, params.based_on, params.design_index,
            params.title, params.lead, params.slide_number, params.lines,
            params.rectangles, params.background_color, params.replace)
        return json.dumps(result, ensure_ascii=False)
    except Exception as e:
        return json.dumps({"error": f"Failed to add the layout: {e}"}, ensure_ascii=False)


def register_tools(mcp):
    @mcp.tool(
        name="ppt_add_layout",
        annotations={
            "title": "Add Slide Layout",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_add_layout(params: AddLayoutInput) -> str:
        """Add a custom layout to the slide master: the deck's page frame, once.

        Copies a layout (title_only by default) under a new name, moves and
        styles its title placeholder (title), adds a body placeholder for a
        lead sentence (lead), moves the slide number (slide_number), draws
        lines and rectangles on it (a rule under the title, a band, a page
        border), and can give it its own background. Every slide made on it
        with ppt_add_slide layout_name '<name>' has the frame with no shapes
        of its own, PowerPoint's New Slide menu offers it, and changing it
        (replace true) changes every slide on it. For a variant (a key page
        with a border), base a second layout on the first (based_on '<name>').
        Values that did not take are named under warnings.
        """
        return await run_offloaded(add_layout, params)


# ---------------------------------------------------------------------------
# macOS
# ---------------------------------------------------------------------------
from backend import IS_MACOS, use_mac_impls  # noqa: E402

if IS_MACOS:  # pragma: no cover - platform specific
    from ppt_mac import layouts as _mac_layouts

    use_mac_impls(globals(), _mac_layouts)
