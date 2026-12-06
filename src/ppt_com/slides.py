"""Slide-level operations for PowerPoint COM automation.

Add, delete, duplicate, move, list, and query slides. Manage speaker notes.
"""

import json
import logging
import os
import shutil
import tempfile
import time
import zipfile
from typing import NamedTuple, Optional, Union

from pydantic import BaseModel, Field, ConfigDict, model_validator

from utils.offload import run_offloaded
from utils.color import hex_to_int
from backend import ppt, vba
from utils.navigation import goto_slide as nav_goto_slide
from ppt_com.constants import (
    ppLayoutBlank, msoTrue, msoFalse, msoPlaceholder,
    ppPlaceholderSlideNumber, ppPlaceholderFooter, ppPlaceholderDate,
)
from ppt_com.layout_check import report_slides
from ppt_com.text import _for_powerpoint, _from_powerpoint

logger = logging.getLogger(__name__)

# Friendly layout name -> PpSlideLayout constant
LAYOUT_NAME_MAP = {
    "title": 1,
    "text": 2,
    "two_column_text": 3,
    "table": 4,
    "title_only": 11,
    "blank": 12,
    "section_header": 33,
    "comparison": 34,
    "content_with_caption": 35,
    "picture_with_caption": 36,
}


# ---------------------------------------------------------------------------
# Pydantic input models
# ---------------------------------------------------------------------------
def _layout_names_in_layout(data):
    """Accept a layout name passed via `layout`.

    Callers routinely put a friendly name such as 'blank' into `layout`
    because the tool text mentions names and integer constants side by
    side. Rejecting that with an int-parsing error only costs a round
    trip, so a string is treated like layout_name instead: numeric
    strings become the integer constant, any other name moves to
    layout_name (unless layout_name is already set, which wins), and
    `layout` is cleared.

    An empty or blank string is rejected rather than treated as "no
    layout": it almost always means a template variable was never filled
    in, and silently producing a blank slide hides that from the caller.
    """
    if isinstance(data, dict) and isinstance(data.get("layout"), str):
        value = data["layout"].strip()
        if not value:
            raise ValueError(
                "layout is empty. Omit it to use the default layout, or "
                "pass a PpSlideLayout constant or a layout name."
            )
        if value.lstrip("+-").isdigit():
            data["layout"] = int(value)
        else:
            if not data.get("layout_name"):
                data["layout_name"] = value
            data["layout"] = None
    return data


class AddSlideInput(BaseModel):
    """Input for adding a new slide."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    position: Optional[int] = Field(
        default=None,
        description=(
            "1-based position for the new slide. "
            "If omitted, the slide is added at the end."
        ),
    )
    layout: Optional[Union[int, str]] = Field(
        default=None,
        description=(
            "PpSlideLayout constant (1=Title, 2=Text, 11=TitleOnly, 12=Blank, "
            "33=SectionHeader, 34=Comparison, 35=ContentWithCaption, "
            "36=PictureWithCaption) or a layout name; a name is treated "
            "exactly like layout_name. Ignored if layout_name is provided."
        ),
    )
    layout_name: Optional[str] = Field(
        default=None,
        description=(
            "Layout name to look up from the slide master's custom layouts. "
            "Alternatively use a friendly name: 'title', 'text', 'blank', "
            "'title_only', 'section_header', 'comparison', "
            "'content_with_caption', 'picture_with_caption'. "
            "Overrides the layout parameter. On macOS a custom layout is "
            "found in the deck's saved file, so save a new deck first."
        ),
    )
    design_index: Optional[int] = Field(
        default=None,
        description=(
            "1-based design (slide master) index to search for the layout_name. "
            "If omitted, searches the active presentation's default master first, "
            "then all designs. " +
            "With it, layout_name is a layout name in that design, as ppt_list_layouts gives it: a friendly name such as 'title_only' is not looked up by type there."
        ),
    )
    like_slide_index: Optional[int] = Field(
        default=None,
        description=(
            "1-based index of an existing slide to copy the design + layout from. "
            "Inherits that slide's exact CustomLayout (design/master AND layout), "
            "so the new slide looks like it without any layout-name ambiguity. "
            "This is the most reliable way to 'add a slide like this one'. "
            "Takes precedence over layout, layout_name, and design_index. "
            "Note: this inherits the look only — it does NOT copy the slide's "
            "content/shapes (use ppt_duplicate_slide for a full copy)."
        ),
    )
    count: int = Field(
        default=1,
        ge=1,
        description="Number of slides to add. All slides use the same layout. "
        "When count > 1, returns a list of created slide indices.",
    )

    @model_validator(mode="before")
    @classmethod
    def _accept_layout_names_in_layout(cls, data):
        return _layout_names_in_layout(data)


class SetSlideLayoutInput(BaseModel):
    """Input for changing the layout of slides that already exist."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: Optional[int] = Field(
        default=None,
        ge=1,
        description="1-based index of the slide to change. Give this or slide_indices.",
    )
    slide_indices: Optional[list[int]] = Field(
        default=None,
        min_length=1,
        description="1-based indices of several slides to put on the same layout.",
    )
    layout: Optional[Union[int, str]] = Field(
        default=None,
        description=(
            "PpSlideLayout constant (1=Title, 2=Text, 11=TitleOnly, 12=Blank, "
            "33=SectionHeader, 34=Comparison, 35=ContentWithCaption, "
            "36=PictureWithCaption) or a layout name; a name is treated "
            "exactly like layout_name."
        ),
    )
    layout_name: Optional[str] = Field(
        default=None,
        description=(
            "The layout to switch to: a layout name from the slide master, as "
            "ppt_list_layouts gives it (e.g. 'Title Only', 'タイトルのみ'), or a "
            "friendly name: 'title', 'text', 'two_column_text', 'title_only', "
            "'blank', 'section_header', 'comparison', 'content_with_caption', "
            "'picture_with_caption'."
        ),
    )
    design_index: Optional[int] = Field(
        default=None,
        ge=1,
        description=(
            "1-based design (slide master) to look layout_name up in. If "
            "omitted, the design of the first slide being changed is searched "
            "first, then the default master, then every design. " +
            "With it, layout_name is a layout name in that design, as ppt_list_layouts gives it: a friendly name such as 'title_only' is not looked up by type there."
        ),
    )
    like_slide_index: Optional[int] = Field(
        default=None,
        ge=1,
        description=(
            "1-based index of a slide whose layout (and design) to apply. The "
            "surest way to say 'make this slide look like that one'."
        ),
    )

    @model_validator(mode="before")
    @classmethod
    def _accept_layout_names_in_layout(cls, data):
        return _layout_names_in_layout(data)

    @model_validator(mode="after")
    def _one_target_and_one_layout(self):
        if (self.slide_index is None) == (self.slide_indices is None):
            raise ValueError("Give exactly one of slide_index or slide_indices.")
        chosen = [name for name in ("layout", "layout_name", "like_slide_index")
                  if getattr(self, name) is not None]
        if len(chosen) != 1:
            # No default: a slide quietly put on 'blank' because the layout
            # was left out looks like its content went missing.
            raise ValueError(
                "Give exactly one of layout, layout_name or like_slide_index "
                f"(got {', '.join(chosen) if chosen else 'none'}). "
                "ppt_list_layouts lists the layout names of the deck's masters."
            )
        if self.design_index is not None and self.layout_name is None:
            raise ValueError("design_index only applies to layout_name.")
        if self.slide_indices is not None and len(set(self.slide_indices)) != len(self.slide_indices):
            raise ValueError("slide_indices lists the same slide more than once.")
        if self.slide_indices is not None and any(i < 1 for i in self.slide_indices):
            raise ValueError("slide_indices are 1-based; every index must be 1 or more.")
        return self


class DeleteSlideInput(BaseModel):
    """Input for deleting one or more slides.

    Provide exactly ONE of:
      - slide_index (single slide), or
      - slide_indices (an explicit list), or
      - from_index + to_index (an inclusive range).
    """
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: Optional[int] = Field(
        default=None,
        description="1-based index of a single slide to delete.",
    )
    slide_indices: Optional[list[int]] = Field(
        default=None,
        description=(
            "List of 1-based slide indices to delete in one call. "
            "Deleted from highest index first internally, so the indices you "
            "pass all refer to the CURRENT numbering (no manual bookkeeping)."
        ),
    )
    from_index: Optional[int] = Field(
        default=None,
        description=(
            "Start of an inclusive 1-based range to delete (used with to_index)."
        ),
    )
    to_index: Optional[int] = Field(
        default=None,
        description=(
            "End of an inclusive 1-based range to delete (used with from_index)."
        ),
    )

    @model_validator(mode="after")
    def _check_exactly_one_form(self):
        single = self.slide_index is not None
        listed = self.slide_indices is not None
        ranged = self.from_index is not None or self.to_index is not None

        forms = [single, listed, ranged]
        if sum(forms) == 0:
            raise ValueError(
                "Provide one of: slide_index, slide_indices, or "
                "from_index+to_index"
            )
        if sum(forms) > 1:
            raise ValueError(
                "Provide only one of: slide_index, slide_indices, or "
                "from_index+to_index (not a combination)"
            )
        if listed:
            if len(self.slide_indices) == 0:
                raise ValueError("slide_indices must not be empty")
            if any(i < 1 for i in self.slide_indices):
                raise ValueError("slide_indices must all be >= 1")
        if single and self.slide_index < 1:
            raise ValueError("slide_index must be >= 1")
        if ranged:
            if self.from_index is None or self.to_index is None:
                raise ValueError(
                    "Both from_index and to_index are required for a range"
                )
            if self.from_index < 1:
                raise ValueError("from_index must be >= 1")
            if self.from_index > self.to_index:
                raise ValueError(
                    f"from_index ({self.from_index}) must be <= to_index "
                    f"({self.to_index})"
                )
        return self


class DuplicateSlideInput(BaseModel):
    """Input for duplicating a slide (optionally to a target position, N times)."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(
        ...,
        description="1-based index of the slide to duplicate.",
    )
    insert_at: Optional[int] = Field(
        default=None,
        description=(
            "1-based target position for the copies. "
            "If omitted, copies are inserted immediately after the source "
            "(the historical behavior). Use -1 to append at the end. "
            "Collapses the old duplicate+move dance into one call."
        ),
    )
    count: int = Field(
        default=1,
        ge=1,
        description=(
            "Number of copies to make. When > 1, copies are placed "
            "consecutively starting at the target position."
        ),
    )

    @model_validator(mode="after")
    def _check_insert_at(self):
        if self.insert_at is not None and self.insert_at != -1 and self.insert_at < 1:
            raise ValueError(
                "insert_at must be a positive 1-based position or -1 (end)"
            )
        return self


class MoveSlideInput(BaseModel):
    """Input for moving one or more slides.

    Provide exactly ONE of slide_index (single) or slide_indices (a block).
    """
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: Optional[int] = Field(
        default=None,
        description="Current 1-based index of a single slide to move.",
    )
    slide_indices: Optional[list[int]] = Field(
        default=None,
        description=(
            "List of current 1-based slide indices to move as a block. "
            "Their relative order is preserved; they end up contiguous "
            "starting at new_position. Indices refer to the CURRENT numbering."
        ),
    )
    new_position: int = Field(
        ...,
        description=(
            "Target 1-based position. For a single slide it is the destination "
            "index; for a block it is the index of the first moved slide."
        ),
    )

    @model_validator(mode="after")
    def _check_exactly_one_form(self):
        single = self.slide_index is not None
        listed = self.slide_indices is not None
        if single == listed:  # both set or both unset
            raise ValueError(
                "Provide exactly one of slide_index or slide_indices"
            )
        if listed:
            if len(self.slide_indices) == 0:
                raise ValueError("slide_indices must not be empty")
            if any(i < 1 for i in self.slide_indices):
                raise ValueError("slide_indices must all be >= 1")
        if single and self.slide_index < 1:
            raise ValueError("slide_index must be >= 1")
        if self.new_position < 1:
            raise ValueError("new_position must be >= 1")
        return self


class CopySlideInput(BaseModel):
    """Input for copying slides, optionally to another open presentation."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: Optional[int] = Field(
        default=None,
        description="1-based index of a single source slide to copy.",
    )
    slide_indices: Optional[list[int]] = Field(
        default=None,
        description=(
            "List of 1-based source slide indices to copy in one call. "
            "Copied in the given order."
        ),
    )
    source_presentation_index: Optional[int] = Field(
        default=None,
        description=(
            "1-based index of the source presentation. "
            "If omitted, uses the active presentation."
        ),
    )
    source_presentation_name: Optional[str] = Field(
        default=None,
        description=(
            "File name of the source presentation (e.g. 'Template.pptx'). "
            "Alternative to source_presentation_index."
        ),
    )
    to_presentation_index: Optional[int] = Field(
        default=None,
        description=(
            "1-based index of the destination presentation. "
            "If omitted, copies into the active presentation."
        ),
    )
    to_presentation_name: Optional[str] = Field(
        default=None,
        description=(
            "File name of the destination presentation (e.g. 'Deck.pptx'). "
            "Alternative to to_presentation_index."
        ),
    )
    insert_at: Optional[int] = Field(
        default=None,
        description=(
            "1-based position in the destination where the copies are inserted. "
            "If omitted or -1, copies are appended at the end."
        ),
    )

    @model_validator(mode="after")
    def _check_source(self):
        single = self.slide_index is not None
        listed = self.slide_indices is not None
        if single == listed:  # both set or both unset
            raise ValueError(
                "Provide exactly one of slide_index or slide_indices"
            )
        if listed:
            if len(self.slide_indices) == 0:
                raise ValueError("slide_indices must not be empty")
            if any(i < 1 for i in self.slide_indices):
                raise ValueError("slide_indices must all be >= 1")
        if single and self.slide_index < 1:
            raise ValueError("slide_index must be >= 1")
        if self.insert_at is not None and self.insert_at != -1 and self.insert_at < 1:
            raise ValueError(
                "insert_at must be a positive 1-based position or -1 (end)"
            )
        if (
            self.source_presentation_index is not None
            and self.source_presentation_name is not None
        ):
            raise ValueError(
                "Specify either source_presentation_index or "
                "source_presentation_name, not both"
            )
        if (
            self.to_presentation_index is not None
            and self.to_presentation_name is not None
        ):
            raise ValueError(
                "Specify either to_presentation_index or "
                "to_presentation_name, not both"
            )
        return self


class ListSlidesInput(BaseModel):
    """Input for listing slides (no required params)."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    presentation_index: Optional[int] = Field(
        default=None,
        description=(
            "1-based index of the presentation to list slides from. "
            "If omitted, uses the active presentation."
        ),
    )
    presentation_name: Optional[str] = Field(
        default=None,
        description=(
            "Name of the presentation (e.g. 'MySlides.pptx'). "
            "Alternative to presentation_index. If omitted, uses the active presentation."
        ),
    )


class GetSlideInfoInput(BaseModel):
    """Input for getting detailed slide info."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(
        ...,
        description="1-based index of the slide to query.",
    )


class SetSlideNotesInput(BaseModel):
    """Input for setting speaker notes."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(
        ...,
        description="1-based index of the slide.",
    )
    notes_text: Optional[str] = Field(
        default=None,
        description="The speaker notes text to set. If omitted, only formatting is applied to existing notes. "
        "\\n = paragraph break (Enter), \\v = line break (Shift+Enter) within the same paragraph, "
        "and ppt_get_slide_notes reads them back the same way.",
    )
    font_name: Optional[str] = Field(
        default=None,
        description="Latin font name (e.g. 'Arial'). Also sets the East Asian font unless font_name_fareast is provided.",
    )
    font_name_fareast: Optional[str] = Field(
        default=None,
        description="East Asian (CJK) font name (e.g. 'BIZ UDPゴシック'). Overrides the Far East font independently of font_name.",
    )
    font_size: Optional[float] = Field(
        default=None,
        description="Font size in points. Note: formatting affects printed notes and PDF export only — the Notes pane and Presenter View ignore font size (Presenter View has its own A+/A- zoom).",
    )
    bold: Optional[bool] = Field(
        default=None,
        description="Bold on/off.",
    )
    italic: Optional[bool] = Field(
        default=None,
        description="Italic on/off.",
    )
    color: Optional[str] = Field(
        default=None,
        description="Font color as '#RRGGBB' hex string.",
    )


class GetSlideNotesInput(BaseModel):
    """Input for getting speaker notes."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(
        ...,
        description="1-based index of the slide.",
    )


# ---------------------------------------------------------------------------
# Helper to resolve a presentation
# ---------------------------------------------------------------------------
def _resolve_presentation(
    app,
    presentation_index: Optional[int] = None,
    presentation_name: Optional[str] = None,
):
    """Return a Presentation COM object by index, name, or ActivePresentation.

    Args:
        app: PowerPoint Application COM object.
        presentation_index: 1-based index of the presentation.
        presentation_name: File name of the presentation (e.g. 'MySlides.pptx').

    Raises:
        ValueError: If both parameters are provided, or if the name matches
            zero or multiple presentations.
        RuntimeError: If no presentations are open.
    """
    if presentation_index is not None and presentation_name is not None:
        raise ValueError(
            "Specify either presentation_index or presentation_name, not both"
        )

    if presentation_index is not None:
        count = app.Presentations.Count
        if presentation_index < 1 or presentation_index > count:
            raise ValueError(
                f"Presentation index {presentation_index} out of range (1-{count})"
            )
        return app.Presentations(presentation_index)

    if presentation_name is not None:
        count = app.Presentations.Count
        if count == 0:
            raise RuntimeError(
                "No presentation is open. "
                "Use ppt_create_presentation or ppt_open_presentation first."
            )
        matches = []
        available = []
        for i in range(1, count + 1):
            pres = app.Presentations(i)
            name = pres.Name
            available.append(f"  [{i}] {name}")
            if name == presentation_name:
                matches.append((i, pres))
        if not matches:
            # A new deck's Name follows its first slide's title once it has
            # one, and its FullName keeps the name it was created with, the
            # one a caller was told (#371).
            matches = [(i, app.Presentations(i)) for i in range(1, count + 1)
                       if app.Presentations(i).FullName == presentation_name]
        if len(matches) == 1:
            return matches[0][1]
        if len(matches) > 1:
            match_list = ", ".join(
                f"[{idx}] {presentation_name}" for idx, _ in matches
            )
            raise ValueError(
                f"Multiple presentations match name '{presentation_name}': "
                f"{match_list}. Use presentation_index to disambiguate."
            )
        raise ValueError(
            f"No presentation named '{presentation_name}'. "
            f"Available presentations:\n" + "\n".join(available)
        )

    if app.Presentations.Count == 0:
        raise RuntimeError(
            "No presentation is open. "
            "Use ppt_create_presentation or ppt_open_presentation first."
        )
    # Fall back to session-level target (or ActivePresentation if none set)
    return ppt._get_pres_impl()


# ---------------------------------------------------------------------------
# Implementation functions (run on COM thread via ppt.execute)
# ---------------------------------------------------------------------------
class _LayoutMatch(NamedTuple):
    """One design that contains a custom layout with the requested name."""
    design_index: int
    design_name: str
    custom_layout: object


def _find_layout_matches(pres, layout_name: str, design_index: Optional[int]):
    """Find custom layouts matching ``layout_name`` across designs.

    Returns a list of _LayoutMatch (design_index, design_name, custom_layout) —
    one per design that contains a layout with that exact name. When
    design_index is given, only that design is searched.
    """
    if design_index is not None:
        search = [design_index]
    else:
        search = range(1, pres.Designs.Count + 1)

    matches = []
    for d in search:
        design = pres.Designs(d)
        master = design.SlideMaster
        for i in range(1, master.CustomLayouts.Count + 1):
            lay = master.CustomLayouts(i)
            if lay.Name == layout_name:
                matches.append(_LayoutMatch(d, design.Name, lay))
                break  # at most one layout of a given name per design
    return matches


def _on_default_master(pres):
    """A test for a layout match: is it in the default master's design?

    By master name, the historical selection order; in the rare case two
    designs share a master name the pick may differ, but the ambiguity
    warning lists every candidate so the caller can override with
    design_index or like_slide_index.
    """
    try:
        default_master_name = pres.SlideMaster.Name
    except Exception:
        return lambda match: False

    def test(match):
        try:
            return pres.Designs(match.design_index).SlideMaster.Name == default_master_name
        except Exception:
            return False
    return test


def _resolve_named_layout(pres, layout_name: str, design_index: Optional[int],
                          preferences=()):
    """The custom layout called ``layout_name``, and the designs it is in.

    Answers (chosen _LayoutMatch, design names when more than one design has
    the name, else None). ``preferences`` are tests on a match, tried in
    order when the name is in several designs; the first design that passes
    one is chosen, else the first design found. A name no design has is a
    ValueError listing the layouts of the designs that were searched.
    """
    if design_index is not None and (
        design_index < 1 or design_index > pres.Designs.Count
    ):
        raise ValueError(
            f"Design index {design_index} out of range "
            f"(1-{pres.Designs.Count})"
        )

    matches = _find_layout_matches(pres, layout_name, design_index)

    if not matches:
        # Collect available layouts for the error message, scoped to the
        # same designs that were actually searched — otherwise a design_index
        # lookup would list layouts from unrelated designs (including the one
        # where the name does exist), contradicting the "not found" message.
        error_search = (
            [design_index] if design_index is not None
            else range(1, pres.Designs.Count + 1)
        )
        available = {}
        for d in error_search:
            design = pres.Designs(d)
            m = design.SlideMaster
            names = []
            for i in range(1, m.CustomLayouts.Count + 1):
                names.append(m.CustomLayouts(i).Name)
            available[design.Name] = names
        hint = ""
        if (design_index is not None
                and layout_name.lower().strip().replace(" ", "_") in LAYOUT_NAME_MAP):
            hint = (
                f" With design_index, '{layout_name}' is looked up by name in that "
                "design, not as a built-in type: pass a name from the list, or "
                "drop design_index to use the built-in layout."
            )
        raise ValueError(
            f"Layout '{layout_name}' not found. "
            f"Available custom layouts by design: {available}.{hint}"
        )

    if len(matches) == 1:
        return matches[0], None
    chosen = matches[0]
    for prefer in preferences:
        preferred = [m for m in matches if prefer(m)]
        if preferred:
            chosen = preferred[0]
            break
    return chosen, [m.design_name for m in matches]


def _add_slide_impl(
    position: Optional[int],
    layout: Optional[int],
    layout_name: Optional[str],
    design_index: Optional[int] = None,
    count: int = 1,
    like_slide_index: Optional[int] = None,
) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(app)

    if position is None:
        position = pres.Slides.Count + 1

    if position < 1 or position > pres.Slides.Count + 1:
        raise ValueError(
            f"Position {position} out of range (1-{pres.Slides.Count + 1})"
        )

    # Resolve layout once before the loop
    use_custom_layout = False
    custom_layout = None
    friendly_layout = None
    layout_val = None
    resolved_layout_name = None
    resolved_design_name = None
    layout_ambiguous = False
    ambiguous_designs = None

    if like_slide_index is not None:
        # Highest precedence: inherit the exact CustomLayout (design + layout)
        # of an existing slide. Using the object reference directly means there
        # is no layout-name ambiguity across designs.
        if like_slide_index < 1 or like_slide_index > pres.Slides.Count:
            raise ValueError(
                f"like_slide_index {like_slide_index} out of range "
                f"(1-{pres.Slides.Count})"
            )
        src_slide = pres.Slides(like_slide_index)
        custom_layout = src_slide.CustomLayout
        use_custom_layout = True
        resolved_layout_name = custom_layout.Name
        try:
            resolved_design_name = src_slide.Design.Name
        except Exception:
            resolved_design_name = None
    elif layout_name:
        # Check friendly name map first, unless a design is named: then the
        # name is that design's ('Title Only' on an English template), as
        # ppt_set_slide_layout reads it.
        friendly_key = layout_name.lower().strip().replace(" ", "_")
        if friendly_key in LAYOUT_NAME_MAP and design_index is None:
            friendly_layout = LAYOUT_NAME_MAP[friendly_key]
        else:
            chosen, ambiguous_designs = _resolve_named_layout(
                pres, layout_name, design_index, [_on_default_master(pres)])
            layout_ambiguous = ambiguous_designs is not None

            custom_layout = chosen.custom_layout
            resolved_design_name = chosen.design_name
            use_custom_layout = True
            resolved_layout_name = custom_layout.Name
    else:
        layout_val = layout if layout is not None else ppLayoutBlank

    # Add slides in a loop
    created_slides = []
    for i in range(count):
        insert_pos = position + i
        if use_custom_layout:
            slide = pres.Slides.AddSlide(Index=insert_pos, pCustomLayout=custom_layout)
        elif friendly_layout is not None:
            slide = pres.Slides.Add(Index=insert_pos, Layout=friendly_layout)
        else:
            slide = pres.Slides.Add(Index=insert_pos, Layout=layout_val)
        created_slides.append({
            "slide_index": slide.SlideIndex,
            "slide_id": slide.SlideID,
        })

    # Navigate to the last created slide
    nav_goto_slide(app, created_slides[-1]["slide_index"])

    # Read actual layout from the first created slide
    first_slide = pres.Slides(created_slides[0]["slide_index"])

    # Resolve the actually-applied layout/design names for caller verification.
    final_layout_name = resolved_layout_name
    final_design_name = resolved_design_name
    try:
        if final_layout_name is None:
            final_layout_name = first_slide.CustomLayout.Name
        if final_design_name is None:
            final_design_name = first_slide.Design.Name
    except Exception:
        pass

    result = {
        "success": True,
        "slides_created": len(created_slides),
        "slides": created_slides,
        # "layout" is always the PpSlideLayout integer constant; the
        # human-readable custom layout name is in "layout_name".
        "layout": first_slide.Layout,
        "layout_name": final_layout_name,
        "design_name": final_design_name,
    }

    # Surface ambiguous layout-name matches so callers can detect a possible
    # wrong-design selection (the issue's core failure mode).
    if layout_ambiguous:
        result["layout_ambiguous"] = True
        result["warning"] = (
            f"Layout '{layout_name}' exists in multiple designs "
            f"({', '.join(ambiguous_designs)}); used design "
            f"'{final_design_name}'. Pass design_index or like_slide_index "
            f"to select a specific one."
        )

    # Backward compatibility: include top-level slide_index/slide_id for count=1
    if count == 1:
        result["slide_index"] = created_slides[0]["slide_index"]
        result["slide_id"] = created_slides[0]["slide_id"]

    return result


# Placeholder types that fill the same role, so a layout change carries the
# content of one into another: a body's text lands in a content placeholder.
# Footers, dates and slide numbers are left out; the master draws them.
_TITLE_FAMILY = frozenset({1, 3, 5})          # title, center title, vertical title
_FOOTER_FAMILY = frozenset({13, 14, 15, 16})  # slide number, header, footer, date


def _placeholder_family(placeholder_type) -> Optional[str]:
    if placeholder_type in _TITLE_FAMILY:
        return "title"
    if placeholder_type in _FOOTER_FAMILY or placeholder_type is None:
        return None
    return "content"


def placeholders_left_over(slide_placeholders, layout_types) -> list:
    """The placeholders a layout change kept although the layout has no place
    for them.

    PowerPoint keeps a placeholder that holds something when the new layout
    has none of its kind left, rather than lose the content; it stays where it
    was, on top of or under the new layout's boxes. This answers, for each
    family (titles, content) where the slide now has more filled placeholders
    than the layout offers, those placeholders' names, so the caller can move,
    merge or delete them. It cannot tell which one of the family is the
    leftover, so it names them all.

    ``slide_placeholders`` is a list of (name, PpPlaceholderType, has_content);
    ``layout_types`` the PpPlaceholderType of each placeholder on the layout.
    """
    offered = {}
    for placeholder_type in layout_types:
        family = _placeholder_family(placeholder_type)
        if family:
            offered[family] = offered.get(family, 0) + 1
    present = {}
    for name, placeholder_type, has_content in slide_placeholders:
        family = _placeholder_family(placeholder_type)
        if family and has_content:
            present.setdefault(family, []).append(name)
    left = []
    for family, names in present.items():
        extra = len(names) - offered.get(family, 0)
        if extra > 0:
            left.append({"family": family, "extra": extra, "placeholders": names,
                         "layout_offers": offered.get(family, 0)})
    return left


def layout_change_warning(slides: list) -> Optional[str]:
    """One line about the placeholders a layout change left over, if any."""
    affected = [s for s in slides if s.get("placeholders_left_over")]
    if not affected:
        return None
    parts = []
    nowhere = False
    for s in affected:
        for left in s["placeholders_left_over"]:
            nowhere = nowhere or not left.get("layout_offers")
            parts.append(
                f"slide {s['slide_index']}: {left['extra']} more {left['family']} "
                f"placeholder(s) with content than the layout offers "
                f"({', '.join(left['placeholders'])})")
    advice = (
        "Move its text into the layout's placeholder (ppt_set_placeholder_text) "
        "and delete it (ppt_delete_shape), or reposition it (ppt_update_shape)."
    )
    if nowhere:
        advice = (
            "Where the layout has no placeholder of that kind, keep it and "
            "reposition it (ppt_update_shape), delete it (ppt_delete_shape), "
            "or pick a layout that has one; elsewhere move its text into the "
            "layout's placeholder (ppt_set_placeholder_text) and delete it."
        )
    return (
        "PowerPoint keeps a filled placeholder the new layout has no place for "
        "on the slide (where it was, or moved to the slide's left edge): "
        + "; ".join(parts) + ". " + advice
    )


def _target_slides(total: int, slide_index: Optional[int], slide_indices) -> list:
    """The slides a call names, checked against the deck before any write."""
    wanted = [slide_index] if slide_indices is None else list(slide_indices)
    bad = [i for i in wanted if i < 1 or i > total]
    if bad:
        raise ValueError(
            f"Slide index {', '.join(map(str, bad))} out of range (1-{total})")
    return wanted


_MSO_PLACEHOLDER = 14


def _com_slide_placeholders(slide) -> list:
    """(name, PpPlaceholderType, has content) for each placeholder on a slide.

    Read from Shapes, not Shapes.Placeholders: a placeholder the new layout
    has no place for drops out of Placeholders on a real deck, while it stays
    on the slide as a shape of type msoPlaceholder (Windows, Office 16).
    """
    found = []
    shapes = slide.Shapes
    for i in range(1, shapes.Count + 1):
        shape = shapes(i)
        try:
            if shape.Type != _MSO_PLACEHOLDER:
                continue
        except Exception:
            continue
        try:
            placeholder_type = shape.PlaceholderFormat.Type
        except Exception:
            placeholder_type = None
        has_content = True
        try:
            if shape.HasTextFrame:
                has_content = bool(shape.TextFrame.HasText)
        except Exception:
            pass
        found.append((shape.Name, placeholder_type, has_content))
    return found


def _com_layout_types(custom_layout) -> list:
    types = []
    placeholders = custom_layout.Shapes.Placeholders
    for i in range(1, placeholders.Count + 1):
        try:
            types.append(placeholders(i).PlaceholderFormat.Type)
        except Exception:
            types.append(None)
    return types


def _set_slide_layout_impl(
    slide_index: Optional[int],
    slide_indices: Optional[list],
    layout: Optional[int],
    layout_name: Optional[str],
    design_index: Optional[int] = None,
    like_slide_index: Optional[int] = None,
) -> dict:
    """Put existing slides on another layout, keeping what is on them.

    PowerPoint's own Layout button: placeholders move to the new layout's
    places and keep their text, other shapes stay as they are. Every slide is
    checked before the first one changes, and each is read back after.
    """
    app = ppt._get_app_impl()
    pres = _resolve_presentation(app)
    total = pres.Slides.Count
    targets = _target_slides(total, slide_index, slide_indices)

    custom_layout = None
    layout_val = None
    ambiguous = None
    if like_slide_index is not None:
        if like_slide_index > total:
            raise ValueError(
                f"like_slide_index {like_slide_index} out of range (1-{total})")
        custom_layout = pres.Slides(like_slide_index).CustomLayout
    elif layout_name:
        friendly_key = layout_name.lower().strip().replace(" ", "_")
        # A friendly name goes by type, on the slide's own design. With a
        # design named, the name is looked up in that design instead: an
        # English template's 'Title Only' is also a friendly name, and going
        # by type would leave the slide on its own design without a word.
        if friendly_key in LAYOUT_NAME_MAP and design_index is None:
            layout_val = LAYOUT_NAME_MAP[friendly_key]
        else:
            first = pres.Slides(targets[0])
            try:
                own_design = first.Design.Name
            except Exception:
                own_design = None
            chosen, ambiguous = _resolve_named_layout(
                pres, layout_name, design_index,
                [lambda m: m.design_name == own_design, _on_default_master(pres)])
            custom_layout = chosen.custom_layout
    else:
        layout_val = layout

    wanted_name = custom_layout.Name if custom_layout is not None else None
    changed = []
    not_applied = []
    for index in targets:
        slide = pres.Slides(index)
        try:
            before = slide.CustomLayout.Name
        except Exception:
            before = None
        try:
            if custom_layout is not None:
                slide.CustomLayout = custom_layout
            else:
                slide.Layout = layout_val
        except Exception as e:
            done = ", ".join(str(c["slide_index"]) for c in changed)
            raise RuntimeError(
                f"Changing the layout of slide {index} failed: {e}"
                + (f" (slides {done} were already changed)" if done else "")
            ) from e
        slide = pres.Slides(index)
        now = slide.CustomLayout
        entry = {
            "slide_index": index,
            "slide_id": slide.SlideID,
            "layout_before": before,
            "layout_name": now.Name,
            "layout": slide.Layout,
        }
        left = placeholders_left_over(_com_slide_placeholders(slide), _com_layout_types(now))
        if left:
            entry["placeholders_left_over"] = left
        if custom_layout is not None and now.Name != wanted_name:
            not_applied.append(index)
        elif custom_layout is None and entry["layout"] != layout_val:
            # A built-in layout is found in the slide's master by type, and a
            # template may answer with a near type; say so, it is not wrong.
            entry["layout_requested"] = layout_val
        changed.append(entry)

    nav_goto_slide(app, targets[0])

    try:
        design_name = pres.Slides(targets[0]).Design.Name
    except Exception:
        design_name = None
    result = {
        "success": not not_applied,
        "slides_changed": len(changed) - len(not_applied),
        "slides": changed,
        "layout_name": changed[0]["layout_name"],
        "design_name": design_name,
    }
    warnings = []
    if not_applied:
        result["error"] = (
            f"PowerPoint did not put slide(s) {', '.join(map(str, not_applied))} "
            "on the layout asked for; read back above under 'slides'. "
            "ppt_list_layouts lists the layouts each master has."
        )
    if ambiguous:
        result["layout_ambiguous"] = True
        warnings.append(
            f"Layout '{layout_name}' exists in multiple designs "
            f"({', '.join(ambiguous)}); used design '{design_name}'. Pass "
            "design_index or like_slide_index to select a specific one.")
    near = [c["slide_index"] for c in changed if "layout_requested" in c]
    if near:
        warnings.append(
            f"Slide(s) {', '.join(map(str, near))} read back as PpSlideLayout "
            f"{changed[0]['layout']} ('{changed[0]['layout_name']}'), not "
            f"{layout_val}: the master has no layout of that exact type and "
            "PowerPoint chose the nearest. Pass layout_name with a name from "
            "ppt_list_layouts to pick one yourself.")
    left_warning = layout_change_warning(changed)
    if left_warning:
        warnings.append(left_warning)
    if warnings:
        result["warnings"] = warnings
    return result


def _delete_slide_impl(
    slide_index: Optional[int] = None,
    slide_indices: Optional[list] = None,
    from_index: Optional[int] = None,
    to_index: Optional[int] = None,
) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(app)
    total = pres.Slides.Count

    # Normalize the three input forms into a sorted, de-duplicated index set.
    if slide_index is not None:
        targets = [slide_index]
    elif slide_indices is not None:
        targets = list(slide_indices)
    else:
        targets = list(range(from_index, to_index + 1))

    targets = sorted(set(targets))
    if not targets:
        raise ValueError("No slides to delete")

    out_of_range = [i for i in targets if i < 1 or i > total]
    if out_of_range:
        raise ValueError(
            f"Slide index(es) {out_of_range} out of range (1-{total})"
        )
    if len(targets) >= total:
        raise ValueError(
            "Cannot delete every slide. A presentation must keep at least "
            f"one slide (requested {len(targets)} of {total})"
        )

    # Navigate to the lowest target before deleting so the editor follows.
    nav_goto_slide(app, targets[0])

    # Delete from the highest index first so earlier indices stay valid.
    for idx in sorted(targets, reverse=True):
        pres.Slides(idx).Delete()

    result = {
        "success": True,
        "deleted_indices": targets,
        "deleted_count": len(targets),
        "remaining_count": pres.Slides.Count,
    }
    # Backward compatibility for single-slide callers.
    if slide_index is not None:
        result["deleted_index"] = slide_index
    return result


def _duplicate_slide_impl(
    slide_index: int,
    insert_at: Optional[int] = None,
    count: int = 1,
) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(app)

    if slide_index < 1 or slide_index > pres.Slides.Count:
        raise ValueError(
            f"Slide index {slide_index} out of range (1-{pres.Slides.Count})"
        )

    # Validate an explicit insert_at up front (raise rather than silently clamp,
    # consistent with ppt_copy_slide). Up to one past the end is allowed.
    if insert_at is not None and insert_at != -1 and insert_at > pres.Slides.Count + 1:
        raise ValueError(
            f"insert_at {insert_at} out of range "
            f"(1-{pres.Slides.Count + 1})"
        )

    nav_goto_slide(app, slide_index)

    # Track the source by SlideID — once we start moving copies around, its
    # index can shift (e.g. inserting a copy before it), so a fixed index is
    # unsafe across iterations.
    src_id = pres.Slides(slide_index).SlideID

    new_indices = []
    new_ids = []
    for i in range(count):
        cur_src_idx = pres.Slides.FindBySlideID(src_id).SlideIndex
        new_slide = pres.Slides(cur_src_idx).Duplicate()(1)
        new_id = new_slide.SlideID

        # Resolve the desired FINAL 1-based position of this copy. insert_at was
        # validated above, so each target lands in a valid range as the deck
        # grows; min() is a defensive cap, not a silent correctness clamp.
        if insert_at is None:
            target = cur_src_idx + 1 + i          # right after the source, in order
        elif insert_at == -1:
            target = pres.Slides.Count             # append (count includes the copy)
        else:
            target = min(insert_at + i, pres.Slides.Count)

        if new_slide.SlideIndex != target:
            new_slide.MoveTo(target)

        new_indices.append(new_slide.SlideIndex)
        new_ids.append(new_id)

    nav_goto_slide(app, new_indices[-1])

    result = {
        "success": True,
        "count": len(new_indices),
        "new_slide_indices": new_indices,
        "new_slide_ids": new_ids,
    }
    # Backward compatibility for single-copy callers.
    if count == 1:
        result["new_slide_index"] = new_indices[0]
        result["new_slide_id"] = new_ids[0]
    return result


def _compute_final_order(all_ids: list, src_ids: list, new_position: int) -> list:
    """Compute the desired final order of slide IDs for a bulk move.

    ``all_ids`` is every slide ID in current order; ``src_ids`` is the selected
    IDs in their original relative order. The selected slides occupy positions
    ``new_position .. new_position + len(src_ids) - 1`` and the unselected slides
    keep their relative order around them. Pure function (no COM) so the
    order-building logic is unit-testable without PowerPoint.
    """
    selected = set(src_ids)
    others = [sid for sid in all_ids if sid not in selected]
    return others[: new_position - 1] + list(src_ids) + others[new_position - 1:]


def _move_slide_impl(
    new_position: int,
    slide_index: Optional[int] = None,
    slide_indices: Optional[list] = None,
) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(app)
    total = pres.Slides.Count

    # Normalize to a sorted, de-duplicated list of source indices.
    sources = [slide_index] if slide_index is not None else list(slide_indices)
    sources = sorted(set(sources))

    out_of_range = [i for i in sources if i < 1 or i > total]
    if out_of_range:
        raise ValueError(
            f"Slide index(es) {out_of_range} out of range (1-{total})"
        )

    k = len(sources)
    max_start = total - k + 1
    if new_position < 1 or new_position > max_start:
        raise ValueError(
            f"new_position {new_position} out of range (1-{max_start}) "
            f"for a block of {k} slide(s)"
        )

    nav_goto_slide(app, sources[0])

    # Build the FULL desired final order of slide IDs, then realize it. A
    # direction heuristic based on sources[0] is not enough: a non-contiguous
    # selection that straddles the target can leave a member outside the block
    # (e.g. [1,4,5] -> position 2). Instead, lay out the final order explicitly
    # via _compute_final_order. Read every ID once (total COM calls) and derive
    # src_ids from that list rather than re-crossing the COM boundary per slide.
    all_ids = [pres.Slides(i).SlideID for i in range(1, total + 1)]
    src_ids = [all_ids[i - 1] for i in sources]
    final_ids = _compute_final_order(all_ids, src_ids, new_position)

    # Realize the target order left-to-right. Invariant: once we reach position
    # f, positions 1..f-1 already hold their final slide, so the slide wanted at
    # f is necessarily at some index >= f. MoveTo(f) then shifts only positions
    # >= f, never disturbing what is already placed.
    for f in range(1, total + 1):
        cur_idx = pres.Slides.FindBySlideID(final_ids[f - 1]).SlideIndex
        if cur_idx != f:
            pres.Slides(cur_idx).MoveTo(toPos=f)

    result = {
        "success": True,
        "moved_slide_ids": src_ids,
        "moved_count": k,
        "new_start_position": new_position,
    }
    # Backward compatibility for single-slide callers.
    if slide_index is not None:
        result["moved_from"] = slide_index
        result["moved_to"] = new_position
    return result


def _copy_slide_impl(
    slide_index: Optional[int],
    slide_indices: Optional[list],
    source_presentation_index: Optional[int],
    source_presentation_name: Optional[str],
    to_presentation_index: Optional[int],
    to_presentation_name: Optional[str],
    insert_at: Optional[int],
) -> dict:
    app = ppt._get_app_impl()

    src_pres = _resolve_presentation(
        app,
        presentation_index=source_presentation_index,
        presentation_name=source_presentation_name,
    )
    dst_pres = _resolve_presentation(
        app,
        presentation_index=to_presentation_index,
        presentation_name=to_presentation_name,
    )

    sources = [slide_index] if slide_index is not None else list(slide_indices)

    src_total = src_pres.Slides.Count
    out_of_range = [i for i in sources if i < 1 or i > src_total]
    if out_of_range:
        raise ValueError(
            f"Source slide index(es) {out_of_range} out of range "
            f"(1-{src_total})"
        )

    append = insert_at is None or insert_at == -1
    if not append:
        # Allow inserting anywhere from the front up to one past the end.
        if insert_at < 1 or insert_at > dst_pres.Slides.Count + 1:
            raise ValueError(
                f"insert_at {insert_at} out of range "
                f"(1-{dst_pres.Slides.Count + 1})"
            )

    # Capture source SlideIDs up front. For a same-presentation copy each
    # insert shifts the numbering, so a fixed src_i would select the wrong
    # slide on later iterations — resolve by SlideID each time instead.
    src_ids = [src_pres.Slides(i).SlideID for i in sources]
    expected = [_slide_fingerprint(src_pres.Slides.FindBySlideID(sid)) for sid in src_ids]
    first = dst_pres.Slides.Count + 1 if append else insert_at

    # On failure every slide that was not there before is removed again (also
    # one a raising COM call inserted), so the destination stays as it was.
    before = {s.SlideID for s in dst_pres.Slides}
    inserted = []  # SlideIDs of the copies, in source order
    clip = None
    folder = tempfile.mkdtemp(prefix="ppt-mcp-copy-")
    try:
        snapshot = _snapshot(src_pres, folder)
        if snapshot:
            method = "insert_from_file"
            _insert_from_file(dst_pres, snapshot, sources, first - 1, inserted)
            _check_copies(dst_pres, inserted, expected, sources)
        else:
            method = "clipboard"
            clip = _mac_clipboard()
            try:
                _paste_checked(src_pres, dst_pres, src_ids, expected, sources,
                               first, inserted, clip.claim if clip else None)
            finally:
                if clip:
                    clip.restore()
    except Exception:
        for slide in [s for s in dst_pres.Slides if s.SlideID not in before]:
            try:
                slide.Delete()
            except Exception:
                pass
        raise
    finally:
        _remove_folder(folder)

    copies = [dst_pres.Slides.FindBySlideID(sid) for sid in inserted]
    new_indices = [s.SlideIndex for s in copies]

    # Navigate the destination's window to the last copy.
    try:
        nav_goto_slide(app, new_indices[-1])
    except Exception:
        pass

    result = {
        "success": True,
        "copied_count": len(new_indices),
        "new_slide_indices": new_indices,
        "copied": [
            {"source_index": src_i, "new_index": s.SlideIndex, "title": _slide_title(s)}
            for src_i, s in zip(sources, copies)
        ],
        "method": method,
        "target_presentation": dst_pres.Name,
        "source_presentation": src_pres.Name,
    }
    if clip and clip.warnings:
        result["warnings"] = clip.warnings
    return result


# Open XML extensions SaveCopyAs keeps in the presentation's own format;
# anything else (e.g. a new, never saved presentation) is written as .pptx.
_SNAPSHOT_EXTENSIONS = {".pptx", ".pptm", ".potx", ".potm", ".ppsx", ".ppsm"}
# Legacy binary formats are no zip either way, so they go via the clipboard
# without saving a snapshot first.
_LEGACY_EXTENSIONS = {".ppt", ".pot", ".pps"}

# How often a clipboard copy is tried before giving up. Right after Copy() the
# clipboard can still hold the previous slide, so a paste may bring the wrong
# one; it is then removed and copied again.
_PASTE_ATTEMPTS = 3

# Placeholders whose text depends on the slide's position or the day, not on
# its content.
_VOLATILE_PLACEHOLDERS = {ppPlaceholderSlideNumber, ppPlaceholderFooter,
                          ppPlaceholderDate}


def _slide_fingerprint(slide) -> tuple:
    """Type and text of each shape, to tell a slide's copy from another slide."""
    parts = []
    for shape in slide.Shapes:
        text = ""
        try:
            if (shape.Type == msoPlaceholder
                    and shape.PlaceholderFormat.Type in _VOLATILE_PLACEHOLDERS):
                continue
            if shape.HasTextFrame and shape.TextFrame.HasText:
                text = shape.TextFrame.TextRange.Text
        except Exception:
            pass
        parts.append((shape.Type, text))
    return tuple(parts)


def _remove_folder(folder: str) -> None:
    """Delete the snapshot folder; PowerPoint may release the file late."""
    for attempt in range(3):
        shutil.rmtree(folder, ignore_errors=True)
        if not os.path.exists(folder):
            return
        time.sleep(0.2 * (attempt + 1))
    logger.warning("Could not delete the slide snapshot in %s", folder)


def _slide_title(slide) -> str:
    try:
        if slide.Shapes.HasTitle:
            return slide.Shapes.Title.TextFrame.TextRange.Text
    except Exception:
        pass
    return ""


def _runs(indices: list) -> list:
    """Split slide indices into (start, end) runs of consecutive slides,
    keeping the given order: [2, 3, 4, 7, 5] -> [(2, 4), (7, 7), (5, 5)]."""
    runs = []
    for i in indices:
        if runs and i == runs[-1][1] + 1:
            runs[-1][1] = i
        else:
            runs.append([i, i])
    return [tuple(r) for r in runs]


def _snapshot(src_pres, folder: str) -> Optional[str]:
    """Save the source as it is in memory (unsaved changes included) to a file
    in folder and return its path.

    Returns None when the slides cannot be read from a file without a prompt:
    the snapshot is password-protected (InsertFromFile would ask for the
    password), is in a legacy binary format, or cannot be saved at all.
    """
    ext = os.path.splitext(src_pres.Name)[1].lower()
    if ext in _LEGACY_EXTENSIONS:
        return None
    if ext not in _SNAPSHOT_EXTENSIONS:
        ext = ".pptx"
    path = os.path.join(folder, "source" + ext)
    try:
        src_pres.SaveCopyAs(path)
    except Exception as e:
        logger.info("SaveCopyAs failed, copying via the clipboard: %s", e)
        return None
    # A password-protected OOXML file is saved as an encrypted OLE container
    # rather than a zip; Presentation.Password cannot tell, it reads
    # '********' either way.
    if not zipfile.is_zipfile(path):
        return None
    return path


def _insert_from_file(dst_pres, path: str, sources: list, after: int,
                      inserted: list) -> None:
    """Insert the source slides from the snapshot at path after slide `after`,
    one InsertFromFile call per run of consecutive slides."""
    for start, end in _runs(sources):
        count = dst_pres.Slides.InsertFromFile(path, after, start, end)
        inserted.extend(dst_pres.Slides(after + k).SlideID for k in range(1, count + 1))
        after += count


def _check_copies(dst_pres, inserted: list, expected: list, sources: list) -> None:
    if len(inserted) != len(expected):
        raise RuntimeError(
            f"Expected {len(expected)} copied slide(s), PowerPoint inserted "
            f"{len(inserted)}"
        )
    for sid, fingerprint, src_i in zip(inserted, expected, sources):
        if _slide_fingerprint(dst_pres.Slides.FindBySlideID(sid)) != fingerprint:
            raise RuntimeError(
                f"The copy of source slide {src_i} does not match it"
            )


def _mac_clipboard():
    """The user's clipboard, taken, when this runs on the Mac through its VBA
    (backend.vba), where a tool puts it back; None on Windows."""
    if not vba.active():
        return None
    from ppt_mac.gvml_paste import Clipboard

    return Clipboard.take()


def _paste_checked(src_pres, dst_pres, src_ids: list, expected: list,
                   sources: list, first: int, inserted: list,
                   copied=None) -> None:
    """Copy slide by slide via the clipboard, checking each pasted slide
    against its source. ``copied`` is called after each copy."""
    for j, sid in enumerate(src_ids):
        for attempt in range(_PASTE_ATTEMPTS):
            src_pres.Slides.FindBySlideID(sid).Copy()
            if copied:
                copied()
            # Paste(Index) inserts before slide Index; there is no slide one
            # past the end to paste before, so fall back to append in that case.
            if first + j > dst_pres.Slides.Count:
                rng = dst_pres.Slides.Paste()
            else:
                rng = dst_pres.Slides.Paste(first + j)
            if rng.Count == 1 and _slide_fingerprint(rng(1)) == expected[j]:
                inserted.append(rng(1).SlideID)
                break
            rng.Delete()
            time.sleep(0.2 * (attempt + 1))
        else:
            raise RuntimeError(
                f"Source slide {sources[j]} could not be copied: the pasted "
                f"slide did not match it in {_PASTE_ATTEMPTS} attempts"
            )


def _list_slides_impl(
    presentation_index: Optional[int],
    presentation_name: Optional[str],
) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(
        app, presentation_index=presentation_index, presentation_name=presentation_name
    )

    slides = []
    for i in range(1, pres.Slides.Count + 1):
        slide = pres.Slides(i)

        layout_name = ""
        try:
            layout_name = slide.CustomLayout.Name
        except Exception:
            pass

        has_notes = False
        try:
            notes_text = slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
            has_notes = len(notes_text.strip()) > 0
        except Exception:
            pass

        slides.append({
            "index": slide.SlideIndex,
            "slide_id": slide.SlideID,
            "name": slide.Name,
            "layout": slide.Layout,
            "layout_name": layout_name,
            "hidden": bool(slide.SlideShowTransition.Hidden),
            "shapes_count": slide.Shapes.Count,
            "has_notes": has_notes,
        })

    return {"slides_count": pres.Slides.Count, "slides": slides}


def _get_slide_info_impl(slide_index: int) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(app)

    if slide_index < 1 or slide_index > pres.Slides.Count:
        raise ValueError(
            f"Slide index {slide_index} out of range (1-{pres.Slides.Count})"
        )

    slide = pres.Slides(slide_index)
    trans = slide.SlideShowTransition

    layout_name = ""
    try:
        layout_name = slide.CustomLayout.Name
    except Exception:
        pass

    title_text = ""
    has_title = bool(slide.Shapes.HasTitle)
    if has_title:
        try:
            title_text = slide.Shapes.Title.TextFrame.TextRange.Text
        except Exception:
            pass

    notes_text = ""
    try:
        notes_text = slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
    except Exception:
        pass

    design_name = ""
    try:
        design_name = slide.Design.Name
    except Exception:
        pass

    return {
        "index": slide.SlideIndex,
        "slide_id": slide.SlideID,
        "slide_number": slide.SlideNumber,
        "name": slide.Name,
        "layout": slide.Layout,
        "layout_name": layout_name,
        "hidden": bool(trans.Hidden),
        "shapes_count": slide.Shapes.Count,
        "has_title": has_title,
        "title_text": title_text,
        "notes_text": notes_text,
        "follow_master_background": bool(slide.FollowMasterBackground),
        "transition_effect": trans.EntryEffect,
        "advance_on_click": bool(trans.AdvanceOnClick),
        "advance_on_time": bool(trans.AdvanceOnTime),
        "advance_time": trans.AdvanceTime,
        "design_name": design_name,
    }


def _set_slide_notes_impl(
    slide_index: int,
    notes_text: Optional[str],
    font_name: Optional[str],
    font_name_fareast: Optional[str],
    font_size: Optional[float],
    bold: Optional[bool],
    italic: Optional[bool],
    color: Optional[str],
) -> dict:
    app = ppt._get_app_impl()
    nav_goto_slide(app, slide_index)
    pres = _resolve_presentation(app)

    if slide_index < 1 or slide_index > pres.Slides.Count:
        raise ValueError(
            f"Slide index {slide_index} out of range (1-{pres.Slides.Count})"
        )

    slide = pres.Slides(slide_index)
    text_range = slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange

    if notes_text is not None:
        text_range.Text = notes_text

    # Apply formatting to entire notes text range
    font = text_range.Font
    if font_name is not None:
        font.Name = font_name
        if font_name_fareast is None:
            font.NameFarEast = font_name
    if font_name_fareast is not None:
        font.NameFarEast = font_name_fareast
    if font_size is not None:
        font.Size = font_size
    if bold is not None:
        font.Bold = msoTrue if bold else msoFalse
    if italic is not None:
        font.Italic = msoTrue if italic else msoFalse
    if color is not None:
        font.Color.RGB = hex_to_int(color)

    return {"success": True}


def _get_slide_notes_impl(slide_index: int) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(app)

    if slide_index < 1 or slide_index > pres.Slides.Count:
        raise ValueError(
            f"Slide index {slide_index} out of range (1-{pres.Slides.Count})"
        )

    slide = pres.Slides(slide_index)
    try:
        notes_text = slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
    except Exception:
        notes_text = ""

    return {"slide_index": slide_index, "notes_text": notes_text}


# ---------------------------------------------------------------------------
# MCP tool functions (return JSON strings)
# ---------------------------------------------------------------------------
def add_slide(params: AddSlideInput) -> str:
    """Add a new slide to the active presentation."""
    try:
        result = ppt.execute(
            _add_slide_impl, params.position, params.layout,
            params.layout_name, params.design_index, params.count,
            params.like_slide_index,
        )
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def set_slide_layout(params: SetSlideLayoutInput) -> str:
    """Change the layout of existing slides in place."""
    try:
        result = ppt.execute(
            _set_slide_layout_impl, params.slide_index, params.slide_indices,
            params.layout, params.layout_name, params.design_index,
            params.like_slide_index,
        )
        # Placeholders moved to the new layout's places: check the slides
        # whole, as a copy is checked.
        report_slides(result, [s["slide_index"] for s in result.get("slides") or []])
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def delete_slide(params: DeleteSlideInput) -> str:
    """Delete one or more slides."""
    try:
        result = ppt.execute(
            _delete_slide_impl,
            params.slide_index,
            params.slide_indices,
            params.from_index,
            params.to_index,
        )
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def duplicate_slide(params: DuplicateSlideInput) -> str:
    """Duplicate a slide."""
    try:
        result = ppt.execute(
            _duplicate_slide_impl,
            params.slide_index,
            params.insert_at,
            params.count,
        )
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def move_slide(params: MoveSlideInput) -> str:
    """Move one or more slides to a new position."""
    try:
        result = ppt.execute(
            _move_slide_impl,
            params.new_position,
            params.slide_index,
            params.slide_indices,
        )
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def copy_slide(params: CopySlideInput) -> str:
    """Copy slides, optionally into another open presentation."""
    try:
        result = ppt.execute(
            _copy_slide_impl,
            params.slide_index,
            params.slide_indices,
            params.source_presentation_index,
            params.source_presentation_name,
            params.to_presentation_index,
            params.to_presentation_name,
            params.insert_at,
        )
        if params.to_presentation_index is None and params.to_presentation_name is None:
            # Into this deck: its new slides are checked as it is. Into
            # another, the check would read this one instead.
            report_slides(result, result.get("new_slide_indices") or [])
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def list_slides(params: ListSlidesInput) -> str:
    """List all slides in the active presentation."""
    try:
        result = ppt.execute(
            _list_slides_impl,
            params.presentation_index,
            params.presentation_name,
        )
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def _notes_for_caller(result):
    """Speaker notes in a result with \n between paragraphs, as they were sent.

    PowerPoint keeps a paragraph break as \r, which a caller reading the
    JSON does not take for a new line.
    """
    if isinstance(result, dict) and isinstance(result.get("notes_text"), str):
        result["notes_text"] = _from_powerpoint(result["notes_text"])
    return result


def get_slide_info(params: GetSlideInfoInput) -> str:
    """Get detailed info about a specific slide."""
    try:
        result = ppt.execute(_get_slide_info_impl, params.slide_index)
        return json.dumps(_notes_for_caller(result))
    except Exception as e:
        return json.dumps({"error": str(e)})


def set_slide_notes(params: SetSlideNotesInput) -> str:
    """Set speaker notes for a slide."""
    try:
        result = ppt.execute(
            _set_slide_notes_impl,
            params.slide_index,
            # \n is a paragraph break to a caller and \r to PowerPoint, as in
            # ppt_set_text. Sent as it was, notes written on several lines
            # came back as one (#194).
            None if params.notes_text is None else _for_powerpoint(params.notes_text),
            params.font_name,
            params.font_name_fareast,
            params.font_size,
            params.bold,
            params.italic,
            params.color,
        )
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


def get_slide_notes(params: GetSlideNotesInput) -> str:
    """Get speaker notes for a slide."""
    try:
        result = ppt.execute(_get_slide_notes_impl, params.slide_index)
        return json.dumps(_notes_for_caller(result))
    except Exception as e:
        return json.dumps({"error": str(e)})


class GotoSlideInput(BaseModel):
    """Input for navigating to a specific slide."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    slide_index: int = Field(
        ...,
        description="1-based index of the slide to navigate to.",
        ge=1,
    )


def _goto_slide_impl(slide_index: int) -> dict:
    pres = ppt._get_pres_impl()
    if slide_index < 1 or slide_index > pres.Slides.Count:
        raise ValueError(
            f"Slide index {slide_index} out of range (1-{pres.Slides.Count})"
        )
    window = ppt._get_target_window_impl()
    if window is None:
        raise RuntimeError(
            "The target presentation has no window to navigate "
            "(opened with with_window=False?)."
        )
    window.View.GotoSlide(slide_index)
    return {
        "success": True,
        "active_slide_index": slide_index,
    }


def goto_slide(params: GotoSlideInput) -> str:
    """Navigate the active window to display a specific slide."""
    try:
        result = ppt.execute(_goto_slide_impl, params.slide_index)
        return json.dumps(result)
    except Exception as e:
        return json.dumps({"error": str(e)})


# ---------------------------------------------------------------------------
# Tool registration
# ---------------------------------------------------------------------------
def register_tools(mcp):
    """Register all slide tools with the MCP server."""

    @mcp.tool(
        name="ppt_add_slide",
        annotations={
            "title": "Add Slide",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_add_slide(params: AddSlideInput) -> str:
        """Add a new slide to the active presentation.

        To add a slide that looks just like an existing one, pass
        like_slide_index — it inherits that slide's exact design + layout with
        no layout-name ambiguity (this only copies the look, not the content;
        use ppt_duplicate_slide for a full copy). This is the recommended path.

        Otherwise pass layout_name (a friendly name such as 'blank', 'title',
        'title_only', or a custom layout name from the slide master) or layout
        (a PpSlideLayout integer constant; a name passed here is treated like
        layout_name).
        Position is 1-based; omit to append at the end.
        Use design_index to pick a layout from a specific slide master/design.
        Use count to create multiple slides at once; when count > 1, returns
        a slides list instead of a single slide_index.

        The response includes the actually-applied layout_name and design_name.
        If layout_name matched layouts in multiple designs, the response also
        includes layout_ambiguous=true and a warning naming the candidates.
        """
        return await run_offloaded(add_slide, params)

    @mcp.tool(
        name="ppt_set_slide_layout",
        annotations={
            "title": "Set Slide Layout",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_set_slide_layout(params: SetSlideLayoutInput) -> str:
        """Change the layout of existing slides in place, keeping their content.

        What PowerPoint's Layout button does: the slide stays where it is, its
        placeholders move to the new layout's places and keep their text, and
        every other shape is left alone.

        Name the slides with slide_index or slide_indices, and the layout with
        exactly one of layout_name (a name from ppt_list_layouts, e.g. 'Title
        Only', or a friendly name such as 'title_only', 'two_column_text',
        'blank'), layout (a PpSlideLayout constant) or like_slide_index (the
        layout of another slide). Each slide is read back: the result gives
        layout_before and layout_name per slide. A filled placeholder the new
        layout has no place for is kept where it was, and is named under
        placeholders_left_over and in warnings; layout_issues reports what now
        overlaps.
        """
        return await run_offloaded(set_slide_layout, params)

    @mcp.tool(
        name="ppt_delete_slide",
        annotations={
            "title": "Delete Slide",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_delete_slide(params: DeleteSlideInput) -> str:
        """Delete one or more slides in a single call.

        Provide exactly one of:
          - slide_index: a single 1-based index, or
          - slide_indices: a list of 1-based indices, or
          - from_index + to_index: an inclusive 1-based range.

        For the list/range forms, slides are removed highest-index-first
        internally, so every index you pass refers to the CURRENT numbering —
        no manual bookkeeping for index shifting. Deleting all slides is
        rejected (a presentation must keep at least one).
        """
        return await run_offloaded(delete_slide, params)

    @mcp.tool(
        name="ppt_duplicate_slide",
        annotations={
            "title": "Duplicate Slide",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_duplicate_slide(params: DuplicateSlideInput) -> str:
        """Duplicate a slide, optionally at a target position and N times.

        - insert_at omitted: copies go immediately after the source (historical
          behavior).
        - insert_at = -1: append at the end.
        - insert_at = N: the first copy ends up at 1-based position N; extra
          copies (count > 1) follow consecutively.

        This collapses the old "duplicate then move" two-call dance into one.
        Returns new_slide_indices / new_slide_ids (plus new_slide_index for a
        single copy).
        """
        return await run_offloaded(duplicate_slide, params)

    @mcp.tool(
        name="ppt_move_slide",
        annotations={
            "title": "Move Slide",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_move_slide(params: MoveSlideInput) -> str:
        """Move one or more slides to a new position within the presentation.

        Provide exactly one of:
          - slide_index: a single slide, or
          - slide_indices: a block of slides (relative order preserved).

        new_position is the 1-based destination of the first moved slide; a
        block ends up contiguous at new_position..new_position+k-1. All indices
        refer to the CURRENT numbering — the move is anchored on slide IDs so
        index shifting is handled internally.
        """
        return await run_offloaded(move_slide, params)

    @mcp.tool(
        name="ppt_copy_slide",
        annotations={
            "title": "Copy Slide",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_copy_slide(params: CopySlideInput) -> str:
        """Copy one or more slides, optionally into another open presentation.

        Provide exactly one of slide_index or slide_indices for the source.
        By default the source and destination are the active presentation; set
        source_presentation_* / to_presentation_* (by index or name) to copy
        between different open files — e.g. pull layout slides from a template
        deck into the deck you are building.

        insert_at is the 1-based destination position for the first copy; omit
        it (or use -1) to append at the end. The slides come from a snapshot of
        the source (unsaved changes included) via InsertFromFile and do not
        touch the clipboard; a password-protected source is copied via the
        clipboard instead. Either way the copies take on the destination's
        design (slide master and layouts), and each copy is checked against
        its source. On macOS the slides go through the clipboard, which is
        put back afterwards.

        Both presentations must already be open (use ppt_open_presentation).
        Returns new_slide_indices, per copy its source index and title
        (copied), and the destination presentation name.
        """
        return await run_offloaded(copy_slide, params)

    @mcp.tool(
        name="ppt_list_slides",
        annotations={
            "title": "List Slides",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_list_slides(params: ListSlidesInput) -> str:
        """List all slides in the active or specified presentation.

        Returns each slide's index, ID, name, layout, hidden status,
        shape count, and whether it has speaker notes.
        """
        return await run_offloaded(list_slides, params)

    @mcp.tool(
        name="ppt_get_slide_info",
        annotations={
            "title": "Get Slide Info",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_get_slide_info(params: GetSlideInfoInput) -> str:
        """Get detailed information about a specific slide.

        Returns layout, shapes count, title text, speaker notes,
        transition settings, background info, and design name.
        """
        return await run_offloaded(get_slide_info, params)

    @mcp.tool(
        name="ppt_set_slide_notes",
        annotations={
            "title": "Set Slide Notes",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_set_slide_notes(params: SetSlideNotesInput) -> str:
        """Set the speaker notes text and/or formatting for a slide.

        Replaces any existing notes with the provided text. Optionally applies
        font formatting (font_name, font_size, bold, italic, color).
        If notes_text is omitted, only formatting is applied to existing notes.

        Line breaks work as in ppt_set_text. \\n is a paragraph break
        (Enter) and starts a new paragraph, and \\v is a line break
        (Shift+Enter) inside the same paragraph. ppt_get_slide_notes returns
        them the same way.

        **Important**: Font formatting affects printed notes pages and PDF
        export only. The Notes pane and Presenter View ignore these settings
        (Presenter View has its own A+/A- zoom controls).
        """
        return await run_offloaded(set_slide_notes, params)

    @mcp.tool(
        name="ppt_get_slide_notes",
        annotations={
            "title": "Get Slide Notes",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_get_slide_notes(params: GetSlideNotesInput) -> str:
        """Get the speaker notes text for a slide.

        Returns the notes text. If no notes exist, returns an empty string.
        Paragraphs are separated by \\n and line breaks inside one are \\v,
        as ppt_set_slide_notes takes them.
        """
        return await run_offloaded(get_slide_notes, params)

    @mcp.tool(
        name="ppt_goto_slide",
        annotations={
            "title": "Go To Slide",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_goto_slide(params: GotoSlideInput) -> str:
        """Navigate the active window to display a specific slide.

        Changes which slide is shown in the PowerPoint editor.
        Useful for jumping to a slide you want to view or edit.
        """
        return await run_offloaded(goto_slide, params)


# ---------------------------------------------------------------------------
# macOS
# ---------------------------------------------------------------------------
# The implementations above walk COM. Their Apple Event counterparts have the
# same names and signatures, so on macOS they simply take their place; nothing
# else in this module changes.
from backend import IS_MACOS, use_mac_impls  # noqa: E402

if IS_MACOS:  # pragma: no cover - platform specific
    from ppt_mac import slides as _mac_slides

    use_mac_impls(globals(), _mac_slides)
