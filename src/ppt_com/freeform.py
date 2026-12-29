"""Freeform shape creation and node editing for PowerPoint COM automation.

Provides tools for building freeform (path) shapes using FreeformBuilder
and editing their nodes via the ShapeNodes COM API.
"""

import logging
from typing import Optional

from pydantic import BaseModel, Field, ConfigDict, model_validator

from utils.answers import to_json
from utils.offload import run_offloaded
from backend import ppt
from utils.navigation import goto_slide
from ppt_com.constants import (
    msoFreeform,
    msoSegmentLine, msoEditingAuto,
    EDITING_TYPE_MAP, EDITING_TYPE_NAMES,
    SEGMENT_TYPE_MAP, SEGMENT_TYPE_NAMES,
)
from ppt_com.shapes import _get_shape

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# Input models
# ---------------------------------------------------------------------------

class NodeSpec(BaseModel):
    """A single path segment node for freeform building."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    segment_type: str = Field(
        ...,
        description="Segment type: 'line' or 'curve'.",
    )
    editing_type: str = Field(
        default="auto",
        description=(
            "Node editing type: 'auto', 'corner', 'smooth', or 'symmetric'. "
            "For line segments, always forced to 'auto'. "
            "For curve with 'auto': provide x1, y1 (endpoint). "
            "For curve with 'corner': provide x1, y1 (control point 1), "
            "x2, y2 (control point 2), x3, y3 (endpoint)."
        ),
    )
    x1: float = Field(..., description="X coordinate in points (endpoint for line/auto, first control point for corner curve).")
    y1: float = Field(..., description="Y coordinate in points.")
    x2: Optional[float] = Field(default=None, description="Second control point X (corner curve only).")
    y2: Optional[float] = Field(default=None, description="Second control point Y (corner curve only).")
    x3: Optional[float] = Field(default=None, description="Endpoint X (corner curve only).")
    y3: Optional[float] = Field(default=None, description="Endpoint Y (corner curve only).")

    @model_validator(mode="after")
    def validate_node(self):
        seg = self.segment_type.lower()
        et = self.editing_type.lower()
        if seg not in SEGMENT_TYPE_MAP:
            raise ValueError(f"segment_type must be 'line' or 'curve', got '{seg}'")
        # Line segments must use auto
        if seg == "line":
            self.editing_type = "auto"
            return self
        # Curve: FreeformBuilder.AddNodes only supports 'auto' and 'corner'
        # ('smooth'/'symmetric' are for editing existing nodes via SetEditingType)
        if et not in ("auto", "corner"):
            raise ValueError(
                f"curve editing_type for new freeforms must be 'auto' or 'corner', got '{et}'. "
                "Use ppt_set_node_editing_type to apply 'smooth' or 'symmetric' after creation."
            )
        # Corner curve requires all 6 extra coordinates
        if et == "corner":
            missing = [n for n, v in [("x2", self.x2), ("y2", self.y2), ("x3", self.x3), ("y3", self.y3)] if v is None]
            if missing:
                raise ValueError(
                    f"curve with editing_type='corner' requires x2, y2, x3, y3. Missing: {missing}"
                )
        return self


class BuildFreeformInput(BaseModel):
    """Input for creating a new freeform shape from path segments."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., ge=1, description="1-based slide index.")
    start_x: float = Field(..., description="X position of the first node in points.")
    start_y: float = Field(..., description="Y position of the first node in points.")
    start_editing_type: str = Field(
        default="corner",
        description=(
            "Editing type of the first node: 'auto' or 'corner'. "
            "('smooth'/'symmetric' are not supported by BuildFreeform; use "
            "ppt_set_node_editing_type after creation.)"
        ),
    )

    @model_validator(mode="after")
    def validate_start_editing_type(self):
        et = self.start_editing_type.lower()
        if et not in ("auto", "corner"):
            raise ValueError(
                f"start_editing_type must be 'auto' or 'corner', got '{et}'. "
                "Use ppt_set_node_editing_type to apply 'smooth' or 'symmetric' after creation."
            )
        self.start_editing_type = et
        return self
    nodes: list[NodeSpec] = Field(
        ...,
        min_length=1,
        description="List of path segments. At least one node is required.",
    )
    close_path: bool = Field(
        default=False,
        description="If true, automatically adds a straight line back to the start point to close the path.",
    )
    shape_name: Optional[str] = Field(default=None, description="Optional name for the created shape.")


# What every node index means, said once. Measured the same through COM on
# Windows and through VBA on the Mac (MACOS_PORT 6.3).
NODE_INDEX_HELP = (
    "1-based, in path order, counting a curve's two control points as nodes "
    "of their own. Indexes after a change move when it adds or removes "
    "control points: a segment made a curve gains two, one made a line loses "
    "them, and smoothing a node turns its segments into curves. "
    "ppt_set_segment_type and ppt_set_node_editing_type answer the nodes as "
    "they are afterwards; otherwise read ppt_get_shape_nodes before using an "
    "index again."
)


class ShapeNodeInput(BaseModel):
    """Common input for tools that identify a shape and a node index."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., ge=1, description="1-based slide index.")
    shape_name: Optional[str] = Field(default=None, description="Shape name (preferred).")
    shape_index: Optional[int] = Field(default=None, ge=1, description="1-based shape index.")
    node_index: int = Field(..., ge=1, description=f"Node index: {NODE_INDEX_HELP}")


class GetShapeNodesInput(BaseModel):
    """Input for reading nodes of an existing freeform shape."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., ge=1, description="1-based slide index.")
    shape_name: Optional[str] = Field(default=None, description="Shape name (preferred).")
    shape_index: Optional[int] = Field(default=None, ge=1, description="1-based shape index.")


class SetNodePositionInput(BaseModel):
    """Input for moving a freeform node to new coordinates."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., ge=1, description="1-based slide index.")
    shape_name: Optional[str] = Field(default=None, description="Shape name (preferred).")
    shape_index: Optional[int] = Field(default=None, ge=1, description="1-based shape index.")
    node_index: int = Field(..., ge=1, description=f"Node index: {NODE_INDEX_HELP}")
    x: float = Field(..., description="New X position in points (relative to slide upper-left).")
    y: float = Field(..., description="New Y position in points (relative to slide upper-left).")


class InsertNodeInput(BaseModel):
    """Input for inserting a new node after an existing node."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., ge=1, description="1-based slide index.")
    shape_name: Optional[str] = Field(default=None, description="Shape name (preferred).")
    shape_index: Optional[int] = Field(default=None, ge=1, description="1-based shape index.")
    after_index: int = Field(..., ge=1, description=f"Insert the new node after this one. Node index: {NODE_INDEX_HELP}")
    segment_type: str = Field(default="line", description="Segment type: 'line' or 'curve'.")
    editing_type: str = Field(
        default="auto",
        description=(
            "Node editing type: 'auto' or 'corner'. "
            "For line segments, always forced to 'auto'."
        ),
    )
    x1: float = Field(..., description="X coordinate in points (endpoint for line/auto, first control point for corner).")
    y1: float = Field(..., description="Y coordinate in points.")
    x2: Optional[float] = Field(default=None, description="Second control point X (corner curve only).")
    y2: Optional[float] = Field(default=None, description="Second control point Y (corner curve only).")
    x3: Optional[float] = Field(default=None, description="Endpoint X (corner curve only).")
    y3: Optional[float] = Field(default=None, description="Endpoint Y (corner curve only).")

    @model_validator(mode="after")
    def validate_insert_node(self):
        seg = self.segment_type.lower()
        et = self.editing_type.lower()
        if seg not in SEGMENT_TYPE_MAP:
            raise ValueError(f"segment_type must be 'line' or 'curve', got '{seg}'")
        if seg == "line":
            self.editing_type = "auto"
            return self
        # Curve: ShapeNodes.Insert only supports 'auto' and 'corner'
        if et not in ("auto", "corner"):
            raise ValueError(
                f"curve editing_type must be 'auto' or 'corner', got '{et}'. "
                "Use ppt_set_node_editing_type to apply 'smooth' or 'symmetric' after insertion."
            )
        if et == "corner":
            missing = [n for n, v in [("x2", self.x2), ("y2", self.y2), ("x3", self.x3), ("y3", self.y3)] if v is None]
            if missing:
                raise ValueError(
                    f"curve with editing_type='corner' requires x2, y2, x3, y3. Missing: {missing}"
                )
        return self


class DeleteNodeInput(BaseModel):
    """Input for deleting a node from a freeform shape."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., ge=1, description="1-based slide index.")
    shape_name: Optional[str] = Field(default=None, description="Shape name (preferred).")
    shape_index: Optional[int] = Field(default=None, ge=1, description="1-based shape index.")
    node_index: int = Field(..., ge=1, description=f"Node to delete: {NODE_INDEX_HELP}")


class SetNodeEditingTypeInput(BaseModel):
    """Input for changing a node's editing type."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., ge=1, description="1-based slide index.")
    shape_name: Optional[str] = Field(default=None, description="Shape name (preferred).")
    shape_index: Optional[int] = Field(default=None, ge=1, description="1-based shape index.")
    node_index: int = Field(..., ge=1, description=f"Node index: {NODE_INDEX_HELP}")
    editing_type: str = Field(
        ...,
        description="New editing type: 'auto', 'corner', 'smooth', or 'symmetric'.",
    )


class SetSegmentTypeInput(BaseModel):
    """Input for changing the segment type after a node."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., ge=1, description="1-based slide index.")
    shape_name: Optional[str] = Field(default=None, description="Shape name (preferred).")
    shape_index: Optional[int] = Field(default=None, ge=1, description="1-based shape index.")
    node_index: int = Field(..., ge=1, description=(
        "An anchor changes the segment that ends at it, node 1 the first segment, and a control "
        f"point its own curve. Node index: {NODE_INDEX_HELP}"
    ))
    segment_type: str = Field(
        ...,
        description="New segment type: 'line' or 'curve'.",
    )


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _check_freeform(shape):
    """Raise ValueError if shape is not a freeform."""
    if shape.Type != msoFreeform:
        raise ValueError(
            f"Shape '{shape.Name}' is not a freeform (type={shape.Type}). "
            "Only freeform shapes (type=5) support node operations."
        )


def _read_nodes(shape) -> list[dict]:
    """Read all nodes from a freeform shape into a list of dicts.

    Uses shape.Vertices for XY positions (node.Points is unreliable in pywin32)
    and shape.Nodes.Item(i) for editing/segment type metadata.

    Closing nodes (added when close_path=True) and Bézier control points
    created with msoEditingCorner have position data but inaccessible COM
    metadata; they are returned with segment_type/editing_type = "inaccessible".
    """
    nodes_com = shape.Nodes
    # shape.Vertices: 2D Variant array, 0-based in pywin32: verts[i][0]=X, verts[i][1]=Y
    vertices = shape.Vertices

    result = []
    for i in range(1, nodes_com.Count + 1):
        vx = round(float(vertices[i - 1][0]), 2)
        vy = round(float(vertices[i - 1][1]), 2)
        try:
            node = nodes_com.Item(i)
            et_int = node.EditingType
            seg_int = node.SegmentType
            result.append({
                "index": i,
                "x": vx,
                "y": vy,
                "editing_type": EDITING_TYPE_NAMES.get(et_int, str(et_int)),
                "segment_type": SEGMENT_TYPE_NAMES.get(seg_int, str(seg_int)),
            })
        except Exception:
            # Some nodes (closing nodes, Bézier control points created with
            # msoEditingCorner) have position data but inaccessible COM metadata.
            result.append({
                "index": i,
                "x": vx,
                "y": vy,
                "editing_type": "inaccessible",
                "segment_type": "inaccessible",
                "note": "Metadata not accessible via COM (control point or closing node).",
            })
    return result


# ---------------------------------------------------------------------------
# COM implementation functions (run on STA thread via ppt.execute)
# ---------------------------------------------------------------------------

def _build_freeform_impl(slide_index, start_et_int, start_x, start_y, nodes_data, close_path, shape_name):
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)

    builder = slide.Shapes.BuildFreeform(start_et_int, start_x, start_y)

    for nd in nodes_data:
        seg_int = nd["seg_int"]
        et_int = nd["et_int"]
        x1, y1 = nd["x1"], nd["y1"]

        if seg_int == msoSegmentLine:
            # Line segment: EditingType must be msoEditingAuto, 4-arg form
            builder.AddNodes(msoSegmentLine, msoEditingAuto, x1, y1)
        elif et_int == msoEditingAuto:
            # Curve + auto: 4-arg form
            builder.AddNodes(seg_int, msoEditingAuto, x1, y1)
        else:
            # Curve + corner: 8-arg form with 2 control points + endpoint
            builder.AddNodes(seg_int, et_int, x1, y1, nd["x2"], nd["y2"], nd["x3"], nd["y3"])

    if close_path:
        # Close the path with a straight line back to the start
        builder.AddNodes(msoSegmentLine, msoEditingAuto, start_x, start_y)

    shape = builder.ConvertToShape()
    if shape_name:
        shape.Name = shape_name

    return to_json({
        "success": True,
        "shape_name": shape.Name,
        "shape_index": shape.ZOrderPosition,
        "left": round(shape.Left, 2),
        "top": round(shape.Top, 2),
        "width": round(shape.Width, 2),
        "height": round(shape.Height, 2),
    })


NODES_MOVED_NOTE = (
    "The node count changed: control points were added or removed, so the "
    "indexes after them moved. 'nodes' lists them as they are now."
)


def _with_nodes(result: dict, shape, old_count: int) -> dict:
    """``result`` with the node counts and the nodes as they are now.

    A change that adds or removes control points renumbers every node after
    them, and a caller acting on an index it read before would edit the wrong
    point; the answer saves it the extra ppt_get_shape_nodes.
    """
    nodes = _read_nodes(shape)
    result.update(old_node_count=old_count, new_node_count=len(nodes), nodes=nodes)
    if old_count != len(nodes):
        result["note"] = NODES_MOVED_NOTE
    return result


def _get_shape_nodes_impl(slide_index, shape_name, shape_index):
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, None, shape_name=shape_name, shape_index=shape_index)
    _check_freeform(shape)

    nodes = _read_nodes(shape)

    return to_json({
        "shape_name": shape.Name,
        "node_count": len(nodes),
        "nodes": nodes,
    })


def _set_node_position_impl(slide_index, shape_name, shape_index, node_index, x, y):
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, None, shape_name=shape_name, shape_index=shape_index)
    _check_freeform(shape)

    nodes_com = shape.Nodes
    if node_index > nodes_com.Count:
        raise ValueError(f"node_index {node_index} out of range (shape has {nodes_com.Count} nodes).")

    nodes_com.SetPosition(node_index, x, y)

    # Re-read actual position via Vertices (node.Points is unreliable in pywin32)
    verts = shape.Vertices
    return to_json({
        "success": True,
        "shape_name": shape.Name,
        "node_index": node_index,
        "x": round(float(verts[node_index - 1][0]), 2),
        "y": round(float(verts[node_index - 1][1]), 2),
    })


def _insert_node_impl(slide_index, shape_name, shape_index, after_index, seg_int, et_int, x1, y1, x2, y2, x3, y3):
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, None, shape_name=shape_name, shape_index=shape_index)
    _check_freeform(shape)

    nodes_com = shape.Nodes
    if after_index > nodes_com.Count:
        raise ValueError(f"after_index {after_index} out of range (shape has {nodes_com.Count} nodes).")

    if seg_int == msoSegmentLine:
        # Line: force msoEditingAuto, 5-arg form
        nodes_com.Insert(after_index, msoSegmentLine, msoEditingAuto, x1, y1)
    elif et_int == msoEditingAuto:
        # Curve + auto: 5-arg form
        nodes_com.Insert(after_index, seg_int, msoEditingAuto, x1, y1)
    else:
        # Curve + corner: 8-arg form
        nodes_com.Insert(after_index, seg_int, et_int, x1, y1, x2, y2, x3, y3)

    return to_json({
        "success": True,
        "shape_name": shape.Name,
        "new_node_count": shape.Nodes.Count,
    })


def _delete_node_impl(slide_index, shape_name, shape_index, node_index):
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, None, shape_name=shape_name, shape_index=shape_index)
    _check_freeform(shape)

    nodes_com = shape.Nodes
    if node_index > nodes_com.Count:
        raise ValueError(f"node_index {node_index} out of range (shape has {nodes_com.Count} nodes).")

    nodes_com.Delete(node_index)
    return to_json({
        "success": True,
        "shape_name": shape.Name,
        "remaining_node_count": shape.Nodes.Count,
    })


CORNER_CRASH_ERROR = (
    "node_index 2 is a control point of the first segment, which is a curve, and making "
    "that point a corner makes PowerPoint quit (measured on Windows, 16.0.20326, and on "
    "the Mac, 16.114). To straighten the curve, call ppt_set_segment_type with "
    "node_index=1 and segment_type='line'; to make the start a corner, use node_index=1."
)


def _refuse_known_crash(nodes_com, node_index: int, et_int: int) -> None:
    """Refuse the one SetEditingType call known to crash PowerPoint.

    ``SetEditingType(2, corner)`` while node 2 is a control point, that is
    while the first segment is a curve, ends the PowerPoint process ("The
    remote procedure call failed" on Windows, Microsoft Error Reporting on the
    Mac), every time, however the curve was made. Corner on any other control
    point straightens its curve, and auto, smooth and symmetric on node 2 work.
    Node 1's ``SegmentType`` is the first segment's.
    """
    if node_index != 2 or et_int != EDITING_TYPE_MAP["corner"] or nodes_com.Count < 3:
        return
    if nodes_com.Item(1).SegmentType == SEGMENT_TYPE_MAP["curve"]:
        raise ValueError(CORNER_CRASH_ERROR)


def _set_node_editing_type_impl(slide_index, shape_name, shape_index, node_index, et_int):
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, None, shape_name=shape_name, shape_index=shape_index)
    _check_freeform(shape)

    nodes_com = shape.Nodes
    if node_index > nodes_com.Count:
        raise ValueError(f"node_index {node_index} out of range (shape has {nodes_com.Count} nodes).")

    old_count = nodes_com.Count
    _refuse_known_crash(nodes_com, node_index, et_int)
    nodes_com.SetEditingType(node_index, et_int)
    try:
        new_et = nodes_com.Item(node_index).EditingType
        editing_type_str = EDITING_TYPE_NAMES.get(new_et, str(new_et))
        result = {
            "success": True,
            "shape_name": shape.Name,
            "node_index": node_index,
            "editing_type": editing_type_str,
        }
    except Exception:
        # Control-point and closing nodes have inaccessible COM metadata,
        # consistent with _read_nodes. The SetEditingType call itself succeeded.
        result = {
            "success": True,
            "shape_name": shape.Name,
            "node_index": node_index,
            "editing_type": "inaccessible",
            "note": "Metadata not accessible via COM (control point or closing node).",
        }
    return to_json(_with_nodes(result, shape, old_count))


def _set_segment_type_impl(slide_index, shape_name, shape_index, node_index, seg_int):
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, None, shape_name=shape_name, shape_index=shape_index)
    _check_freeform(shape)

    nodes_com = shape.Nodes
    if node_index > nodes_com.Count:
        raise ValueError(f"node_index {node_index} out of range (shape has {nodes_com.Count} nodes).")

    old_count = nodes_com.Count
    nodes_com.SetSegmentType(node_index, seg_int)

    result = {
        "success": True,
        "shape_name": shape.Name,
        "node_index": node_index,
        "segment_type": SEGMENT_TYPE_NAMES.get(seg_int, str(seg_int)),
    }
    return to_json(_with_nodes(result, shape, old_count))


# ---------------------------------------------------------------------------
# Tool registration
# ---------------------------------------------------------------------------

def register_tools(mcp):

    @mcp.tool(
        name="ppt_build_freeform",
        annotations={
            "title": "Build Freeform Shape",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_build_freeform(params: BuildFreeformInput) -> str:
        """Create a new freeform (path) shape on a slide.

        Builds a shape from a start point and a sequence of segments.
        Each segment is either a straight line or a Bézier curve.

        Segment types:
        - 'line': Straight line. Provide x1, y1 as the endpoint.
          editing_type is always forced to 'auto'.
        - 'curve' with editing_type='auto': Smooth Bézier. Provide x1, y1 as
          the endpoint; PowerPoint computes the control points automatically.
        - 'curve' with editing_type='corner': Full Bézier control.
          Provide x1, y1 (first control point), x2, y2 (second control point),
          x3, y3 (endpoint).

        All coordinates are in points, relative to the slide's upper-left corner.
        Standard 16:9 slide is 960 × 540 pt.

        Set close_path=true to automatically close the path with a straight line
        back to the start point.

        Tip for closed shapes: With curve/auto, the start/end junction node
        gets a one-sided tangent, which can produce a visible kink. Place the
        start point at a visually unimportant location (e.g. the bottom inner
        valley of a star) so any kink appears where it is least noticeable.
        """
        start_et_int = EDITING_TYPE_MAP[params.start_editing_type.lower()]
        nodes_data = []
        for nd in params.nodes:
            nodes_data.append({
                "seg_int": SEGMENT_TYPE_MAP[nd.segment_type.lower()],
                "et_int": EDITING_TYPE_MAP[nd.editing_type.lower()],
                "x1": nd.x1, "y1": nd.y1,
                "x2": nd.x2, "y2": nd.y2,
                "x3": nd.x3, "y3": nd.y3,
            })
        return await run_offloaded(ppt.execute,
            _build_freeform_impl,
            params.slide_index,
            start_et_int,
            params.start_x,
            params.start_y,
            nodes_data,
            params.close_path,
            params.shape_name,
        )

    @mcp.tool(
        name="ppt_get_shape_nodes",
        annotations={
            "title": "Get Freeform Shape Nodes",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_get_shape_nodes(params: GetShapeNodesInput) -> str:
        """Read all nodes of a freeform shape.

        Returns a list of nodes with their positions, editing types, and segment
        types. Call this before editing nodes to check current indices.

        Note: Bézier curve segments include two control-point nodes between
        vertex nodes. These control points are included in the node list and
        count towards the total. Use segment_type to distinguish them.

        Only works on freeform shapes (type=5). Use ppt_get_shape_info to check
        the shape type first.
        """
        return await run_offloaded(ppt.execute,
            _get_shape_nodes_impl,
            params.slide_index,
            params.shape_name,
            params.shape_index,
        )

    @mcp.tool(
        name="ppt_set_node_position",
        annotations={
            "title": "Set Freeform Node Position",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_set_node_position(params: SetNodePositionInput) -> str:
        """Move a node of a freeform shape to new coordinates.

        Coordinates are in points, relative to the slide's upper-left corner.

        Note: Moving a smooth or symmetric node may also shift adjacent
        control-point nodes to preserve the curve's tangent. The returned
        position reflects the actual position after the move.
        """
        return await run_offloaded(ppt.execute,
            _set_node_position_impl,
            params.slide_index,
            params.shape_name,
            params.shape_index,
            params.node_index,
            params.x,
            params.y,
        )

    @mcp.tool(
        name="ppt_insert_node",
        annotations={
            "title": "Insert Freeform Node",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_insert_node(params: InsertNodeInput) -> str:
        """Insert a new node into a freeform shape after an existing node.

        The new node is inserted after after_index. Subsequent node indices
        shift up by one (or more for corner curves with control points).

        Call ppt_get_shape_nodes first to confirm the current node layout.
        """
        seg_int = SEGMENT_TYPE_MAP.get(params.segment_type.lower())
        if seg_int is None:
            raise ValueError(f"segment_type must be 'line' or 'curve', got '{params.segment_type}'")
        et_int = EDITING_TYPE_MAP.get(params.editing_type.lower())
        if et_int is None:
            raise ValueError(f"editing_type must be 'auto' or 'corner', got '{params.editing_type}'")
        return await run_offloaded(ppt.execute,
            _insert_node_impl,
            params.slide_index,
            params.shape_name,
            params.shape_index,
            params.after_index,
            seg_int,
            et_int,
            params.x1,
            params.y1,
            params.x2,
            params.y2,
            params.x3,
            params.y3,
        )

    @mcp.tool(
        name="ppt_delete_node",
        annotations={
            "title": "Delete Freeform Node",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_delete_node(params: DeleteNodeInput) -> str:
        """Delete a node from a freeform shape.

        WARNING: Deleting a node also removes the segment following it.
        If the node is a control point of a Bézier curve, the entire curve
        segment (including its other control point) is deleted.

        Call ppt_get_shape_nodes first to verify indices before deleting.
        """
        return await run_offloaded(ppt.execute,
            _delete_node_impl,
            params.slide_index,
            params.shape_name,
            params.shape_index,
            params.node_index,
        )

    @mcp.tool(
        name="ppt_set_node_editing_type",
        annotations={
            "title": "Set Freeform Node Editing Type",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_set_node_editing_type(params: SetNodeEditingTypeInput) -> str:
        """Change the editing type of a freeform node.

        Editing types:
        - 'auto': PowerPoint auto-selects the type.
        - 'corner': Sharp corner — control handles move independently.
        - 'smooth': Smooth curve — handles stay collinear but can differ in length.
        - 'symmetric': Symmetric curve — handles stay collinear and equal in length.

        Making a node smooth or symmetric turns the segments at it into curves
        and inserts their control points, so the node count grows and every
        index after the node moves. Aimed at a control point, the call acts on
        the curve that point belongs to: smoothing the first control point of a
        curve just made with ppt_set_segment_type turned it back into a line,
        on Windows and on the Mac alike. The answer carries the nodes as they
        are afterwards ('nodes', as ppt_get_shape_nodes reads them); use those
        indexes for the next call.

        'corner' on node 2 is refused while the first segment is a curve (node 2
        is then its control point): PowerPoint quits on that call.
        """
        et_int = EDITING_TYPE_MAP.get(params.editing_type.lower())
        if et_int is None:
            raise ValueError(f"editing_type must be 'auto', 'corner', 'smooth', or 'symmetric', got '{params.editing_type}'")
        return await run_offloaded(ppt.execute,
            _set_node_editing_type_impl,
            params.slide_index,
            params.shape_name,
            params.shape_index,
            params.node_index,
            et_int,
        )

    @mcp.tool(
        name="ppt_set_segment_type",
        annotations={
            "title": "Set Freeform Segment Type",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_ppt_set_segment_type(params: SetSegmentTypeInput) -> str:
        """Change a freeform segment between line and curve.

        node_index picks the segment the way PowerPoint does: an anchor
        stands for the segment that ends at it, node 1 for the first segment,
        and a curve's control point for that curve. This is the segment
        ppt_get_shape_nodes reports as the node's segment_type.

        Segment types:
        - 'line': Straight line between the two vertices.
        - 'curve': Bézier curve between the two vertices.

        Switching between 'line' and 'curve' changes the node count, because a
        Bézier curve's two control points are nodes of their own, and every
        index after them moves. The answer carries the nodes as they are
        afterwards ('nodes', as ppt_get_shape_nodes reads them); use those
        indexes for the next call.
        """
        seg_int = SEGMENT_TYPE_MAP.get(params.segment_type.lower())
        if seg_int is None:
            raise ValueError(f"segment_type must be 'line' or 'curve', got '{params.segment_type}'")
        return await run_offloaded(ppt.execute,
            _set_segment_type_impl,
            params.slide_index,
            params.shape_name,
            params.shape_index,
            params.node_index,
            seg_int,
        )


# ---------------------------------------------------------------------------
# macOS
# ---------------------------------------------------------------------------
# The implementations above walk COM. Their Apple Event counterparts have the
# same names and signatures, so on macOS they simply take their place; nothing
# else in this module changes.
from backend import IS_MACOS, use_mac_impls  # noqa: E402

if IS_MACOS:  # pragma: no cover - platform specific
    from ppt_mac import freeform as _mac_freeform

    use_mac_impls(globals(), _mac_freeform)
