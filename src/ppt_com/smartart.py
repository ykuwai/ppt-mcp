"""SmartArt operations for PowerPoint COM automation.

Handles creating SmartArt graphics, modifying nodes (set text, add, delete,
format), applying color schemes and quick styles, and listing available
SmartArt layouts, color schemes, and quick styles.
"""

import logging
from typing import Optional, Union

from pydantic import BaseModel, Field, ConfigDict, field_validator

from utils.answers import to_json
from utils.offload import run_offloaded
from backend import ppt
from utils.color import check_hex, hex_to_int
from utils.navigation import goto_slide
from utils.validation import font_size_warning
from ppt_com.constants import msoSmartArt, SHAPE_TYPE_NAMES, msoTrue, msoFalse
from ppt_com.layout_check import report_layout, touched_names
from ppt_com.shape_lookup import resolve_shape as _get_shape

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# English alias mapping: SmartArt layout Id (URN) -> English name
# ---------------------------------------------------------------------------
# SmartArt layout names depend on the OS locale (e.g. Japanese Windows shows
# "基本プロセス" instead of "Basic Process").  The layout Id is a stable URN
# that does not change across locales.  This dict maps each Id to its English
# name so that callers can use English names regardless of the Windows display
# language.
#
# It is every layout in Application.SmartArtLayouts on PowerPoint for Windows
# (16.0.20326, English UI), Id and Name as PowerPoint reports them, grouped
# by Category, in the order PowerPoint lists them within each.  Layouts an
# older or newer install has and this one does not still work by their
# locale-specific name or index.
SMARTART_ENGLISH_ALIASES: dict[str, str] = {
    # --- List ---
    "urn:microsoft.com/office/officeart/2005/8/layout/default": "Basic Block List",
    "urn:microsoft.com/office/officeart/2008/layout/AlternatingHexagons": "Alternating Hexagons",
    "urn:microsoft.com/office/officeart/2005/8/layout/pList1": "Picture Caption List",
    "urn:microsoft.com/office/officeart/2005/8/layout/vList2": "Vertical Bullet List",
    "urn:microsoft.com/office/officeart/2005/8/layout/list1": "Vertical Box List",
    "urn:diagrams.loki3.com/BracketList": "Vertical Bracket List",
    "urn:diagrams.loki3.com/VaryingWidthList": "Varying Width List",
    "urn:microsoft.com/office/officeart/2011/layout/TabList": "Tab List",
    "urn:microsoft.com/office/officeart/2005/8/layout/hList1": "Horizontal Bullet List",
    "urn:microsoft.com/office/officeart/2008/layout/SquareAccentList": "Square Accent List",
    "urn:microsoft.com/office/officeart/2005/8/layout/hList2": "Picture Accent List",
    "urn:microsoft.com/office/officeart/2005/8/layout/bList2": "Bending Picture Accent List",
    "urn:microsoft.com/office/officeart/2005/8/layout/hList9": "Stacked List",
    "urn:microsoft.com/office/officeart/2024/layout/VerticalActionList": "Vertical Action List",
    "urn:microsoft.com/office/officeart/2008/layout/IncreasingCircleProcess": "Increasing Circle Process",
    "urn:microsoft.com/office/officeart/2009/3/layout/PieProcess": "Pie Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/lProcess2": "Grouped List",
    "urn:microsoft.com/office/officeart/2005/8/layout/pList2": "Horizontal Picture List",
    "urn:microsoft.com/office/officeart/2005/8/layout/hList7": "Continuous Picture List",
    "urn:microsoft.com/office/officeart/2008/layout/PictureStrips": "Picture Strips",
    "urn:microsoft.com/office/officeart/2005/8/layout/vList4": "Vertical Picture List",
    "urn:microsoft.com/office/officeart/2005/8/layout/vList3": "Vertical Picture Accent List",
    "urn:microsoft.com/office/officeart/2005/8/layout/vList5": "Vertical Block List",
    "urn:microsoft.com/office/officeart/2008/layout/VerticalAccentList": "Vertical Accent List",
    "urn:microsoft.com/office/officeart/2005/8/layout/hList6": "Trapezoid List",
    "urn:microsoft.com/office/officeart/2009/3/layout/BlockDescendingList": "Descending Block List",
    "urn:microsoft.com/office/officeart/2024/layout/IconCircleLabelList": "Icon Circle Label List",
    "urn:microsoft.com/office/officeart/2005/8/layout/hList3": "Table List",
    "urn:microsoft.com/office/officeart/2008/layout/VerticalCurvedList": "Vertical Curved List",
    "urn:microsoft.com/office/officeart/2008/layout/VerticalCircleList": "Vertical Circle List",
    # --- Hierarchy ---
    "urn:microsoft.com/office/officeart/2008/layout/LinedList": "Lined List",
    "urn:microsoft.com/office/officeart/2005/8/layout/hierarchy3": "Hierarchy List",
    "urn:microsoft.com/office/officeart/2005/8/layout/hierarchy4": "Table Hierarchy",
    "urn:microsoft.com/office/officeart/2005/8/layout/architecture": "Architecture Layout",
    "urn:microsoft.com/office/officeart/2005/8/layout/orgChart1": "Organization Chart",
    "urn:microsoft.com/office/officeart/2005/8/layout/pictureOrgChart+Icon": "Picture Organization Chart",
    "urn:microsoft.com/office/officeart/2008/layout/NameandTitleOrganizationalChart": "Name and Title Organization Chart",
    "urn:microsoft.com/office/officeart/2008/layout/HalfCircleOrganizationChart": "Half Circle Organization Chart",
    "urn:microsoft.com/office/officeart/2009/layout/CirclePictureHierarchy": "Circle Picture Hierarchy",
    "urn:microsoft.com/office/officeart/2005/8/layout/hierarchy1": "Hierarchy",
    "urn:microsoft.com/office/officeart/2005/8/layout/hierarchy6": "Labeled Hierarchy",
    "urn:microsoft.com/office/officeart/2009/3/layout/HorizontalOrganizationChart": "Horizontal Organization Chart",
    "urn:microsoft.com/office/officeart/2008/layout/HorizontalMultiLevelHierarchy": "Horizontal Multi-Level Hierarchy",
    "urn:microsoft.com/office/officeart/2005/8/layout/hierarchy2": "Horizontal Hierarchy",
    "urn:microsoft.com/office/officeart/2005/8/layout/hierarchy5": "Horizontal Labeled Hierarchy",
    # --- Process ---
    "urn:microsoft.com/office/officeart/2005/8/layout/hProcess7": "Detailed Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/chevron2": "Vertical Chevron List",
    "urn:microsoft.com/office/officeart/2005/8/layout/vList6": "Vertical Arrow List",
    "urn:microsoft.com/office/officeart/2005/8/layout/process4": "Segmented Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/process1": "Basic Process",
    "urn:microsoft.com/office/officeart/2009/3/layout/StepUpProcess": "Step Up Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/StepDownProcess": "Step Down Process",
    "urn:microsoft.com/office/officeart/2024/layout/NumberedLinearArrowProcess": "Numbered Linear Arrow Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/process3": "Accent Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/hProcess10": "Picture Accent Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/hProcess4": "Alternating Flow",
    "urn:microsoft.com/office/officeart/2005/8/layout/hProcess9": "Continuous Block Process",
    "urn:microsoft.com/office/officeart/2009/3/layout/IncreasingArrowsProcess": "Increasing Arrows Process",
    "urn:microsoft.com/office/officeart/2011/layout/InterconnectedBlockProcess": "Interconnected Block Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/hProcess3": "Continuous Arrow Process",
    "urn:microsoft.com/office/officeart/2011/layout/ConvergingText": "Converging Text",
    "urn:microsoft.com/office/officeart/2005/8/layout/hProcess6": "Process Arrows",
    "urn:microsoft.com/office/officeart/2024/layout/BulletTimeline": "Bullet Timeline",
    "urn:microsoft.com/office/officeart/2024/layout/BulletTimelineInverted": "Bullet Timeline Inverted",
    "urn:microsoft.com/office/officeart/2008/layout/CircleAccentTimeline": "Circle Accent Timeline",
    "urn:microsoft.com/office/officeart/2005/8/layout/hProcess11": "Basic Timeline",
    "urn:microsoft.com/office/officeart/2011/layout/CircleProcess": "Circle Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/chevron1": "Basic Chevron Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/chevronAccent+Icon": "Chevron Accent Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/hChevron3": "Closed Chevron Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/lProcess3": "Chevron List",
    "urn:microsoft.com/office/officeart/2009/3/layout/SubStepProcess": "Sub-Step Process",
    "urn:microsoft.com/office/officeart/2009/3/layout/PhasedProcess": "Phased Process",
    "urn:microsoft.com/office/officeart/2009/3/layout/RandomtoResultProcess": "Random to Result Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/process2": "Vertical Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/vProcess5": "Staggered Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/lProcess1": "Process List",
    "urn:microsoft.com/office/officeart/2009/layout/CircleArrowProcess": "Circle Arrow Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/process5": "Basic Bending Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/bProcess3": "Repeating Bending Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/bProcess4": "Vertical Bending Process",
    "urn:microsoft.com/office/officeart/2008/layout/AscendingPictureAccentProcess": "Ascending Picture Accent Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/arrow2": "Upward Arrow",
    "urn:microsoft.com/office/officeart/2009/3/layout/DescendingProcess": "Descending Process",
    "urn:microsoft.com/office/officeart/2005/8/layout/bProcess2": "Circular Bending Process",
    # --- Picture ---
    "urn:microsoft.com/office/officeart/2008/layout/AlternatingPictureBlocks": "Alternating Picture Blocks",
    "urn:microsoft.com/office/officeart/2008/layout/PictureAccentList": "Titled Picture Accent List",
    "urn:microsoft.com/office/officeart/2008/layout/HexagonCluster": "Hexagon Cluster",
    "urn:microsoft.com/office/officeart/2008/layout/AccentedPicture": "Accented Picture",
    "urn:microsoft.com/office/officeart/2008/layout/CircularPictureCallout": "Circular Picture Callout",
    "urn:microsoft.com/office/officeart/2011/layout/RadialPictureList": "Radial Picture List",
    "urn:microsoft.com/office/officeart/2009/3/layout/SnapshotPictureList": "Snapshot Picture List",
    "urn:microsoft.com/office/officeart/2009/3/layout/SpiralPicture": "Spiral Picture",
    "urn:microsoft.com/office/officeart/2008/layout/CaptionedPictures": "Captioned Pictures",
    "urn:microsoft.com/office/officeart/2008/layout/BendingPictureCaption": "Bending Picture Caption",
    "urn:microsoft.com/office/officeart/2011/layout/Picture Frame": "Picture Frame",
    "urn:microsoft.com/office/officeart/2008/layout/BendingPictureSemiTransparentText": "Bending Picture Semi-Transparent Text",
    "urn:microsoft.com/office/officeart/2008/layout/BendingPictureBlocks": "Bending Picture Blocks",
    "urn:microsoft.com/office/officeart/2008/layout/BendingPictureCaptionList": "Bending Picture Caption List",
    "urn:microsoft.com/office/officeart/2008/layout/TitledPictureBlocks": "Titled Picture Blocks",
    "urn:microsoft.com/office/officeart/2008/layout/PictureGrid": "Picture Grid",
    "urn:microsoft.com/office/officeart/2008/layout/PictureAccentBlocks": "Picture Accent Blocks",
    "urn:microsoft.com/office/officeart/2011/layout/ThemePictureAccent": "Theme Picture Accent",
    "urn:microsoft.com/office/officeart/2011/layout/ThemePictureGrid": "Theme Picture Grid",
    "urn:microsoft.com/office/officeart/2011/layout/ThemePictureAlternatingAccent": "Theme Picture Alternating Accent",
    "urn:microsoft.com/office/officeart/2008/layout/AlternatingPictureCircles": "Alternating Picture Circles",
    "urn:microsoft.com/office/officeart/2008/layout/TitlePictureLineup": "Title Picture Lineup",
    "urn:microsoft.com/office/officeart/2008/layout/PictureLineup": "Picture Lineup",
    "urn:microsoft.com/office/officeart/2009/3/layout/FramedTextPicture": "Framed Text Picture",
    "urn:microsoft.com/office/officeart/2008/layout/BubblePictureList": "Bubble Picture List",
    # --- Pyramid ---
    "urn:microsoft.com/office/officeart/2005/8/layout/pyramid2": "Pyramid List",
    "urn:microsoft.com/office/officeart/2005/8/layout/pyramid4": "Segmented Pyramid",
    "urn:microsoft.com/office/officeart/2005/8/layout/pyramid1": "Basic Pyramid",
    "urn:microsoft.com/office/officeart/2005/8/layout/pyramid3": "Inverted Pyramid",
    # --- Relationship ---
    "urn:microsoft.com/office/officeart/2005/8/layout/target3": "Target List",
    "urn:microsoft.com/office/officeart/2005/8/layout/equation1": "Equation",
    "urn:microsoft.com/office/officeart/2005/8/layout/equation2": "Vertical Equation",
    "urn:microsoft.com/office/officeart/2005/8/layout/funnel1": "Funnel",
    "urn:microsoft.com/office/officeart/2005/8/layout/gear1": "Gear",
    "urn:microsoft.com/office/officeart/2005/8/layout/arrow6": "Arrow Ribbon",
    "urn:microsoft.com/office/officeart/2005/8/layout/arrow4": "Opposing Arrows",
    "urn:microsoft.com/office/officeart/2005/8/layout/arrow5": "Converging Arrows",
    "urn:microsoft.com/office/officeart/2005/8/layout/arrow1": "Diverging Arrows",
    "urn:microsoft.com/office/officeart/2005/8/layout/chart3": "Basic Pie",
    "urn:microsoft.com/office/officeart/2005/8/layout/radial1": "Basic Radial",
    "urn:microsoft.com/office/officeart/2005/8/layout/radial5": "Diverging Radial",
    "urn:microsoft.com/office/officeart/2005/8/layout/radial3": "Radial Venn",
    "urn:microsoft.com/office/officeart/2005/8/layout/cycle4": "Cycle Matrix",
    "urn:microsoft.com/office/officeart/2008/layout/RadialCluster": "Radial Cluster",
    "urn:microsoft.com/office/officeart/2005/8/layout/balance1": "Balance",
    "urn:microsoft.com/office/officeart/2009/3/layout/CircleRelationship": "Circle Relationship",
    "urn:microsoft.com/office/officeart/2009/3/layout/OpposingIdeas": "Opposing Ideas",
    "urn:microsoft.com/office/officeart/2009/3/layout/PlusandMinus": "Plus and Minus",
    "urn:microsoft.com/office/officeart/2009/layout/ReverseList": "Reverse List",
    "urn:microsoft.com/office/officeart/2005/8/layout/arrow3": "Counterbalance Arrows",
    "urn:microsoft.com/office/officeart/2005/8/layout/target2": "Nested Target",
    "urn:microsoft.com/office/officeart/2005/8/layout/radial4": "Converging Radial",
    "urn:microsoft.com/office/officeart/2005/8/layout/radial2": "Radial List",
    "urn:diagrams.loki3.com/TabbedArc+Icon": "Tabbed Arc",
    "urn:microsoft.com/office/officeart/2005/8/layout/target1": "Basic Target",
    "urn:microsoft.com/office/officeart/2005/8/layout/venn1": "Basic Venn",
    "urn:microsoft.com/office/officeart/2005/8/layout/venn3": "Linear Venn",
    "urn:microsoft.com/office/officeart/2005/8/layout/venn2": "Stacked Venn",
    "urn:microsoft.com/office/officeart/2005/8/layout/rings+Icon": "Interconnected Rings",
    # --- Cycle ---
    "urn:microsoft.com/office/officeart/2005/8/layout/cycle2": "Basic Cycle",
    "urn:microsoft.com/office/officeart/2005/8/layout/cycle1": "Text Cycle",
    "urn:microsoft.com/office/officeart/2005/8/layout/cycle5": "Block Cycle",
    "urn:microsoft.com/office/officeart/2005/8/layout/cycle6": "Nondirectional Cycle",
    "urn:microsoft.com/office/officeart/2005/8/layout/cycle3": "Continuous Cycle",
    "urn:microsoft.com/office/officeart/2005/8/layout/cycle7": "Multidirectional Cycle",
    "urn:microsoft.com/office/officeart/2005/8/layout/cycle8": "Segmented Cycle",
    "urn:microsoft.com/office/officeart/2011/layout/HexagonRadial": "Hexagon Radial",
    "urn:microsoft.com/office/officeart/2005/8/layout/radial6": "Radial Cycle",
    # --- Matrix ---
    "urn:microsoft.com/office/officeart/2005/8/layout/matrix3": "Basic Matrix",
    "urn:microsoft.com/office/officeart/2005/8/layout/matrix1": "Titled Matrix",
    "urn:microsoft.com/office/officeart/2005/8/layout/matrix2": "Grid Matrix",
    # --- Timeline ---
    "urn:microsoft.com/office/officeart/2024/layout/AlternatingCircleProcess": "Alternating Circle Process",
    "urn:microsoft.com/office/officeart/2026/layout/NumberedDotsHorizontal": "Numbered Dots Horizontal",
    "urn:microsoft.com/office/officeart/2026/layout/NumberedDotsVertical": "Numbered Dots Vertical",
    "urn:microsoft.com/office/officeart/2026/layout/SmallDotsHorizontal": "Small Dots Horizontal",
    "urn:microsoft.com/office/officeart/2026/layout/SmallDotsVertical": "Small Dots Vertical",
    # --- Meet the team ---
    "urn:microsoft.com/office/officeart/2024/layout/MeetTheTeam": "Meet The Team",
    "urn:microsoft.com/office/officeart/2024/layout/MeetTheTeamCard": "Meet The Team Card",
    "urn:microsoft.com/office/officeart/2024/layout/MeetTheTeamCardVertical": "Meet The Team Card Vertical",
    "urn:microsoft.com/office/officeart/2024/layout/MeetTheTeamOval": "Meet The Team Oval",
    # --- Text card ---
    "urn:microsoft.com/office/officeart/2026/layout/TextCardSideLineNumbered": "Text Card Side Line Numbered",
    "urn:microsoft.com/office/officeart/2026/layout/TextCardSideLineIcon": "Text Card Side Line Icon",
    "urn:microsoft.com/office/officeart/2026/layout/TextCardSideLineQuote": "Text Card Side Line Quote",
    "urn:microsoft.com/office/officeart/2026/layout/TextCardSideLineWideImage": "Text Card Side Line Wide Image",
    "urn:microsoft.com/office/officeart/2026/layout/TextCardShortLine": "Text Card Short Line",
    "urn:microsoft.com/office/officeart/2026/layout/TextCardShortLineNumber": "Text Card Short Line Number",
    "urn:microsoft.com/office/officeart/2026/layout/TextCardShortLineQuote": "Text Card Short Line Quote",
    "urn:microsoft.com/office/officeart/2026/layout/TextCardShortLineWide": "Text Card Short Line Wide",
    "urn:microsoft.com/office/officeart/2024/layout/HorizontalActionList": "Horizontal Action List",
    "urn:microsoft.com/office/officeart/2024/layout/NumberedTitleCardList": "Numbered Card List",
    "urn:microsoft.com/office/officeart/2024/layout/NumberedTitleList": "Numbered Title List",
}

# Build a reverse mapping: lowercase English name -> layout Id
_ENGLISH_NAME_TO_ID: dict[str, str] = {
    v.lower(): k for k, v in SMARTART_ENGLISH_ALIASES.items()
}


def _resolve_layout(app, layout_name: str):
    """Resolve a SmartArt layout by name with English alias support.

    Search order:
    1. Exact match on locale-specific Name (case-insensitive, contains)
    2. Match via English alias name -> layout Id lookup

    Returns the SmartArtLayout COM object, or raises ValueError if not found.
    """
    name_lower = layout_name.lower()
    layouts = app.SmartArtLayouts

    # 1) Try locale-specific name (contains match, case-insensitive)
    for j in range(1, layouts.Count + 1):
        if name_lower in layouts(j).Name.lower():
            return layouts(j)

    # 2) Try English alias: check if the search string matches any English name
    #    and resolve via layout Id
    matched_ids = set()
    for eng_name, layout_id in _ENGLISH_NAME_TO_ID.items():
        if name_lower in eng_name:
            matched_ids.add(layout_id)

    if matched_ids:
        found = []
        for j in range(1, layouts.Count + 1):
            try:
                lid = layouts(j).Id
            except Exception as e:
                logger.debug("Cannot read SmartArt layout Id at index %d: %s", j, e)
                continue
            if lid in matched_ids:
                found.append(layouts(j))
        if found:
            if len(found) > 1:
                names = [f.Name for f in found]
                logger.warning(
                    "Multiple SmartArt layouts matched '%s': %s — returning first",
                    layout_name, names,
                )
            return found[0]

    raise ValueError(
        f"SmartArt layout '{layout_name}' not found. "
        "Use ppt_list_smartart_layouts to see available layouts with English names."
    )




# ---------------------------------------------------------------------------
# Pydantic input models
# ---------------------------------------------------------------------------
class AddSmartArtInput(BaseModel):
    """Input for adding a SmartArt graphic to a slide."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., ge=1, description="1-based slide index")
    layout_name: Optional[str] = Field(
        default=None,
        description=(
            "Partial or full SmartArt layout name to search for (case-insensitive match). "
            "Accepts English names (e.g. 'Basic Process') regardless of OS locale."
        ),
    )
    layout_index: Optional[int] = Field(
        default=None, ge=1,
        description="1-based SmartArt layout index (used if layout_name is not provided, defaults to 1)",
    )
    left: float = Field(default=50.0, description="Left position in points")
    top: float = Field(default=50.0, description="Top position in points")
    width: float = Field(default=600.0, description="Width in points")
    height: float = Field(default=400.0, description="Height in points")
    node_texts: Optional[list[str]] = Field(
        default=None,
        description="List of text strings to populate SmartArt nodes in order",
    )
    color_index: Optional[int] = Field(
        default=None, ge=1,
        description="1-based color scheme index (from Application.SmartArtColors). Use ppt_list_smartart_layouts with list_type='colors' to find indices.",
    )
    style_index: Optional[int] = Field(
        default=None, ge=1,
        description="1-based quick style index (from Application.SmartArtQuickStyles). Use ppt_list_smartart_layouts with list_type='styles' to find indices. Applied before color_index.",
    )
    font_name: Optional[str] = Field(
        default=None,
        description="Font name to apply to all nodes (sets both Latin and East Asian font). E.g. 'BIZ UDPゴシック'.",
    )
    font_size: Optional[float] = Field(
        default=None, gt=0,
        description="Font size in points to apply to all nodes.",
    )
    bold: Optional[bool] = Field(
        default=None,
        description="Bold on/off for all nodes.",
    )
    font_color: Optional[str] = Field(
        default=None,
        description="Text color for all nodes as '#RRGGBB'. E.g. '#FFFFFF' for white.",
    )

    @field_validator("font_color")
    @classmethod
    def validate_colours(cls, value):
        return check_hex(value)


class ModifySmartArtInput(BaseModel):
    """Input for modifying a SmartArt node or the SmartArt as a whole."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(..., ge=1, description="1-based slide index")
    shape_name_or_index: Union[str, int] = Field(
        ..., description="SmartArt shape name (str) or 1-based index (int). Prefer name — indices shift when shapes are added/removed"
    )
    action: str = Field(
        ..., description=(
            "Action to perform: "
            "'set_text' (set node text), "
            "'add_node' (add a new node), "
            "'delete_node' (remove a node), "
            "'change_layout' (switch to a different SmartArt layout; requires layout_index or layout_name), "
            "'change_color' (apply color scheme; requires color_index), "
            "'change_style' (apply quick style; requires style_index; optionally also applies color_index), "
            "'format_node' (set fill/line/font on one node; requires node_index), "
            "'format_all_nodes' (apply fill/line/font to every node)"
        )
    )
    node_index: Optional[int] = Field(
        default=None, ge=1,
        description="1-based node index in AllNodes. Required for 'set_text', 'delete_node', and 'format_node'. For 'add_node', specifies the node to add after (omit to append).",
    )
    text: Optional[str] = Field(
        default=None,
        description="Text to set on the node. Required for 'set_text', optional for 'add_node'.",
    )
    # --- layout change fields ---
    layout_name: Optional[str] = Field(
        default=None,
        description=(
            "Partial/full layout name for 'change_layout' (case-insensitive). "
            "Accepts English names (e.g. 'Basic Process') regardless of OS locale. "
            "Use ppt_list_smartart_layouts to find names."
        ),
    )
    layout_index: Optional[int] = Field(
        default=None, ge=1,
        description="1-based layout index for 'change_layout'. Use ppt_list_smartart_layouts to find indices.",
    )
    # --- styling fields ---
    color_index: Optional[int] = Field(
        default=None, ge=1,
        description="1-based color scheme index. Required for 'change_color'. Also applied after style change when used with 'change_style'.",
    )
    style_index: Optional[int] = Field(
        default=None, ge=1,
        description="1-based quick style index. Required for 'change_style'.",
    )
    font_name: Optional[str] = Field(
        default=None,
        description="Font name (sets both Latin and East Asian). Used with 'format_node' and 'format_all_nodes'.",
    )
    font_size: Optional[float] = Field(
        default=None, gt=0,
        description="Font size in points. Used with 'format_node' and 'format_all_nodes'.",
    )
    bold: Optional[bool] = Field(
        default=None,
        description="Bold on/off. Used with 'format_node' and 'format_all_nodes'.",
    )
    fill_color: Optional[str] = Field(
        default=None,
        description="Node fill color as '#RRGGBB'. Used with 'format_node' and 'format_all_nodes'.",
    )
    line_color: Optional[str] = Field(
        default=None,
        description="Node border color as '#RRGGBB'. Used with 'format_node' and 'format_all_nodes'.",
    )
    line_width: Optional[float] = Field(
        default=None, gt=0,
        description="Node border width in points. Used with 'format_node' and 'format_all_nodes'.",
    )
    font_color: Optional[str] = Field(
        default=None,
        description="Text color as '#RRGGBB'. Used with 'format_node' and 'format_all_nodes'.",
    )


class ListSmartArtInput(BaseModel):
    """Input for listing SmartArt layouts, color schemes, or quick styles."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    list_type: str = Field(
        default="layouts",
        description=(
            "What to list: "
            "'layouts' (SmartArt diagram layouts), "
            "'colors' (color schemes), "
            "'styles' (quick style templates), "
            "'categories' (distinct layout category names — use these values with the category filter)."
        ),
    )
    category: Optional[str] = Field(
        default=None,
        description=(
            "Filter layouts by category (exact or partial match, case-insensitive). "
            "Only applies to list_type='layouts'. "
            "Use list_type='categories' first to discover available category names in the current locale."
        ),
    )
    keyword: Optional[str] = Field(
        default=None,
        description=(
            "Filter by keyword in name (partial match, case-insensitive). "
            "Also matches English alias names for layouts. Applies to all list_types."
        ),
    )
    include_description: bool = Field(
        default=False,
        description="Include the description field in each entry. Omitted by default to keep output compact.",
    )


# ---------------------------------------------------------------------------
# Helper: format one SmartArt node
# ---------------------------------------------------------------------------
def _apply_node_format(node, fill_color, line_color, line_width, font_name, font_size, bold, font_color):
    """Apply fill/line/font formatting to a single SmartArtNode."""
    if fill_color is not None or line_color is not None or line_width is not None:
        if node.Shapes.Count > 0:
            sh = node.Shapes(1)
            if fill_color is not None:
                sh.Fill.ForeColor.RGB = hex_to_int(fill_color)
            if line_color is not None:
                sh.Line.ForeColor.RGB = hex_to_int(line_color)
            if line_width is not None:
                sh.Line.Weight = line_width

    if font_name is not None or font_size is not None or bold is not None or font_color is not None:
        f = node.TextFrame2.TextRange.Font
        if font_size is not None:
            f.Size = font_size
        if font_name is not None:
            f.Name = font_name
            f.NameFarEast = font_name
        if bold is not None:
            f.Bold = msoTrue if bold else msoFalse
        if font_color is not None:
            f.Fill.ForeColor.RGB = hex_to_int(font_color)


# ---------------------------------------------------------------------------
# COM implementation functions (run on COM thread via ppt.execute)
# ---------------------------------------------------------------------------
def _add_smartart_impl(slide_index, layout_name, layout_index, left, top, width, height,
                       node_texts, color_index, style_index, font_name, font_size, bold, font_color):
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)

    # Resolve the SmartArt layout
    if layout_name:
        layout = _resolve_layout(app, layout_name)
    else:
        idx = layout_index if layout_index else 1
        layout = app.SmartArtLayouts(idx)

    resolved_layout_name = layout.Name
    shape = slide.Shapes.AddSmartArt(layout, left, top, width, height)

    # Set node texts if provided
    if node_texts:
        smart_art = shape.SmartArt
        for i, text in enumerate(node_texts):
            if i < smart_art.AllNodes.Count:
                smart_art.AllNodes(i + 1).TextFrame2.TextRange.Text = text
            else:
                try:
                    node = smart_art.AllNodes(smart_art.AllNodes.Count).AddNode()
                    node.TextFrame2.TextRange.Text = text
                except Exception:
                    break  # Some layouts have fixed node counts

    # Apply styling (QuickStyle must come before Color — setting QuickStyle resets Color)
    smart_art = shape.SmartArt
    if style_index is not None:
        smart_art.QuickStyle = app.SmartArtQuickStyles(style_index)
    if color_index is not None:
        smart_art.Color = app.SmartArtColors(color_index)

    # Apply font to all nodes
    if font_name is not None or font_size is not None or bold is not None or font_color is not None:
        for i in range(1, smart_art.AllNodes.Count + 1):
            _apply_node_format(
                smart_art.AllNodes(i),
                None, None, None,  # no fill/line at creation via these params
                font_name, font_size, bold, font_color,
            )

    return {
        "success": True,
        "shape_name": shape.Name,
        "node_count": smart_art.AllNodes.Count,
        "layout_name": resolved_layout_name,
    }


def _modify_smartart_impl(slide_index, shape_name_or_index, action,
                          node_index, text,
                          layout_name, layout_index,
                          color_index, style_index,
                          font_name, font_size, bold, font_color,
                          fill_color, line_color, line_width):
    app = ppt._get_app_impl()
    goto_slide(app, slide_index)
    pres = ppt._get_pres_impl()
    slide = pres.Slides(slide_index)
    shape = _get_shape(slide, shape_name_or_index)

    if shape.Type != msoSmartArt:
        raise ValueError(
            f"Shape '{shape.Name}' is not a SmartArt graphic "
            f"(type={SHAPE_TYPE_NAMES.get(shape.Type, shape.Type)})"
        )

    smart_art = shape.SmartArt

    if action == "set_text":
        if node_index is None:
            raise ValueError("node_index is required for 'set_text' action")
        if text is None:
            raise ValueError("text is required for 'set_text' action")
        smart_art.AllNodes(node_index).TextFrame2.TextRange.Text = text

    elif action == "add_node":
        if node_index and node_index <= smart_art.AllNodes.Count:
            new_node = smart_art.AllNodes(node_index).AddNode()
        else:
            new_node = smart_art.AllNodes(smart_art.AllNodes.Count).AddNode()
        if text:
            new_node.TextFrame2.TextRange.Text = text

    elif action == "delete_node":
        if node_index is None:
            raise ValueError("node_index is required for 'delete_node' action")
        smart_art.AllNodes(node_index).Delete()

    elif action == "change_layout":
        if layout_name:
            layout = _resolve_layout(app, layout_name)
        elif layout_index:
            layout = app.SmartArtLayouts(layout_index)
        else:
            raise ValueError("layout_name or layout_index is required for 'change_layout' action")
        smart_art.Layout = layout

    elif action == "change_color":
        if color_index is None:
            raise ValueError("color_index is required for 'change_color' action")
        smart_art.Color = app.SmartArtColors(color_index)

    elif action == "change_style":
        if style_index is None:
            raise ValueError("style_index is required for 'change_style' action")
        # QuickStyle must be set before Color — setting QuickStyle resets Color to theme default
        smart_art.QuickStyle = app.SmartArtQuickStyles(style_index)
        if color_index is not None:
            smart_art.Color = app.SmartArtColors(color_index)

    elif action == "format_node":
        if node_index is None:
            raise ValueError("node_index is required for 'format_node' action")
        node = smart_art.AllNodes(node_index)
        _apply_node_format(node, fill_color, line_color, line_width, font_name, font_size, bold, font_color)

    elif action == "format_all_nodes":
        for i in range(1, smart_art.AllNodes.Count + 1):
            _apply_node_format(
                smart_art.AllNodes(i),
                fill_color, line_color, line_width,
                font_name, font_size, bold, font_color,
            )

    else:
        raise ValueError(
            f"Unknown action '{action}'. Supported: "
            "'set_text', 'add_node', 'delete_node', "
            "'change_color', 'change_style', 'change_layout', "
            "'format_node', 'format_all_nodes'"
        )

    return {
        "success": True,
        "action": action,
        "total_nodes": smart_art.AllNodes.Count,
    }


def _list_smartart_options_impl(list_type, category, keyword, include_description):
    app = ppt._get_app_impl()

    # --- categories: return distinct category names from SmartArtLayouts ---
    if list_type == "categories":
        collection = app.SmartArtLayouts
        seen = {}
        for i in range(1, collection.Count + 1):
            try:
                cat = collection(i).Category or ""
            except Exception:
                cat = ""
            if cat and cat not in seen:
                seen[cat] = 0
            if cat:
                seen[cat] += 1
        categories = [{"category": k, "count": v} for k, v in seen.items()]
        return {
            "success": True,
            "list_type": "categories",
            "total_layouts": collection.Count,
            "categories": categories,
        }

    if list_type == "layouts":
        collection = app.SmartArtLayouts
        key = "layouts"
    elif list_type == "colors":
        collection = app.SmartArtColors
        key = "colors"
    elif list_type == "styles":
        collection = app.SmartArtQuickStyles
        key = "styles"
    else:
        raise ValueError(f"Unknown list_type '{list_type}'. Use: 'layouts', 'colors', 'styles', or 'categories'")

    total = collection.Count
    cat_lower = category.lower() if category else None
    kw_lower = keyword.lower() if keyword else None

    items = []
    for i in range(1, total + 1):
        item = collection(i)
        item_name = item.Name

        # For layouts, resolve the English alias name via layout Id
        english_name = None
        if list_type == "layouts":
            english_name = SMARTART_ENGLISH_ALIASES.get(item.Id)

        # Category filter (layouts only)
        if cat_lower and list_type == "layouts":
            try:
                item_cat = item.Category or ""
            except Exception:
                item_cat = ""
            if cat_lower not in item_cat.lower():
                continue

        # Keyword filter on name — also check English alias name for layouts
        if kw_lower:
            name_match = kw_lower in item_name.lower()
            eng_match = english_name and kw_lower in english_name.lower()
            if not name_match and not eng_match:
                continue

        entry = {"index": i, "name": item_name}
        if list_type == "layouts":
            entry["english_name"] = english_name
            try:
                entry["category"] = item.Category
            except Exception:
                pass
        if include_description:
            entry["description"] = item.Description

        items.append(entry)

    return {
        "success": True,
        "list_type": list_type,
        "total_count": total,
        "filtered_count": len(items),
        key: items,
    }


# ---------------------------------------------------------------------------
# MCP tool functions (sync wrappers that delegate to COM thread)
# ---------------------------------------------------------------------------
def add_smartart(params: AddSmartArtInput) -> str:
    try:
        result = ppt.execute(
            _add_smartart_impl,
            params.slide_index, params.layout_name, params.layout_index,
            params.left, params.top, params.width, params.height,
            params.node_texts,
            params.color_index, params.style_index,
            params.font_name, params.font_size, params.bold, params.font_color,
        )
        warn = font_size_warning(params.font_size)
        if warn:
            result["warning"] = warn
        report_layout(result, params.slide_index, touched_names(result))
        return to_json(result)
    except Exception as e:
        return to_json({"error": f"Failed to add SmartArt: {str(e)}"})


def modify_smartart(params: ModifySmartArtInput) -> str:
    try:
        result = ppt.execute(
            _modify_smartart_impl,
            params.slide_index, params.shape_name_or_index,
            params.action, params.node_index, params.text,
            params.layout_name, params.layout_index,
            params.color_index, params.style_index,
            params.font_name, params.font_size, params.bold, params.font_color,
            params.fill_color, params.line_color, params.line_width,
        )
        warn = font_size_warning(params.font_size)
        if warn:
            result["warning"] = warn
        return to_json(result)
    except Exception as e:
        return to_json({"error": f"Failed to modify SmartArt: {str(e)}"})


def list_smartart_options(params: ListSmartArtInput) -> str:
    try:
        result = ppt.execute(
            _list_smartart_options_impl,
            params.list_type, params.category, params.keyword, params.include_description,
        )
        return to_json(result)
    except Exception as e:
        return to_json({"error": f"Failed to list SmartArt options: {str(e)}"})


# ---------------------------------------------------------------------------
# Tool registration
# ---------------------------------------------------------------------------
def register_tools(mcp):
    """Register all SmartArt tools with the MCP server."""

    @mcp.tool(
        name="ppt_add_smartart",
        annotations={
            "title": "Add SmartArt",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_add_smartart(params: AddSmartArtInput) -> str:
        """Add a SmartArt graphic to a slide.

        Creates a SmartArt with the specified layout and optionally populates
        node text. Find layouts using ppt_list_smartart_layouts.

        layout_name accepts English names (e.g. 'Basic Process', 'Organization Chart')
        regardless of OS locale. On non-English Windows, the tool first tries the
        locale-specific name, then falls back to the English alias mapping.

        Styling at creation time:
        - color_index: apply a color scheme (use list_type='colors' to find indices)
        - style_index: apply a quick style template (use list_type='styles')
          NOTE: style is applied before color — set both to get both effects.
        - font_name, font_size, bold, font_color: apply to all nodes at once.

        All positions and sizes are in points (72 points = 1 inch).
        """
        return await run_offloaded(add_smartart, params)

    @mcp.tool(
        name="ppt_modify_smartart",
        annotations={
            "title": "Modify SmartArt",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_modify_smartart(params: ModifySmartArtInput) -> str:
        """Modify a SmartArt graphic.

        Actions:
        - 'set_text': update text of a node (requires node_index, text)
        - 'add_node': add a new node (optional node_index to insert after, optional text)
        - 'delete_node': remove a node (requires node_index)
        - 'change_layout': switch to a different SmartArt layout (requires layout_index or
          layout_name). Accepts English names regardless of OS locale.
          Use ppt_list_smartart_layouts to find layouts. Node texts and
          count are preserved where the new layout allows.
        - 'change_color': apply a color scheme (requires color_index)
        - 'change_style': apply a quick style (requires style_index; also applies
          color_index if provided — QuickStyle resets Color, so set both together)
        - 'format_node': set fill/line/font on one node (requires node_index;
          use fill_color, line_color, line_width, font_name, font_size, bold)
        - 'format_all_nodes': apply fill/line/font to every node (same fields as format_node)

        Colors: '#RRGGBB' hex strings. Use ppt_list_smartart_layouts with
        list_type='colors' or list_type='styles' to discover available indices.
        """
        return await run_offloaded(modify_smartart, params)

    @mcp.tool(
        name="ppt_list_smartart_layouts",
        annotations={
            "title": "List SmartArt Layouts / Colors / Styles",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_list_smartart_layouts(params: ListSmartArtInput) -> str:
        """List SmartArt layouts, color schemes, or quick styles.

        list_type:
        - 'layouts' (default): all diagram layout templates.
          Each layout includes an english_name field (when available) so you can
          identify layouts regardless of OS locale.
        - 'colors': color schemes — use color_index with ppt_add/modify_smartart
        - 'styles': quick style templates — use style_index with ppt_add/modify_smartart
        - 'categories': distinct category names for the current locale — use these
          values with the category filter to narrow 'layouts' results

        keyword: filter by keyword in name (partial match, case-insensitive).
          Also matches English alias names for layouts.

        category: filter layouts by category (partial match, case-insensitive).
        include_description: set True to add verbose description text (off by default).

        Output is compact by default (index + name + english_name + category).
        """
        return await run_offloaded(list_smartart_options, params)


# ---------------------------------------------------------------------------
# macOS
# ---------------------------------------------------------------------------
# The implementations above walk COM. Their Apple Event counterparts have the
# same names and signatures, so on macOS they simply take their place; nothing
# else in this module changes.
from backend import IS_MACOS, use_mac_impls  # noqa: E402

if IS_MACOS:  # pragma: no cover - platform specific
    from ppt_mac import smartart as _mac_smartart

    use_mac_impls(globals(), _mac_smartart)
