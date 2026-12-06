"""A tool that edits shapes acting on a custom layout instead of a slide.

The slide master's layouts hold the shapes every slide on them shows: a rule
under the title, a band down the left edge, a logo. ppt_add_layout makes a
layout and its frame; these helpers let the ordinary shape tools
(ppt_add_shape, ppt_update_shape, ppt_set_fill, ...) draw on one afterwards,
so a layout is edited with the same calls as a slide.

A tool takes ``layout_name`` (and ``design_index`` when the deck has several
designs) in place of ``slide_index``. A layout is found by its exact name,
as ppt_list_layouts answers it: an edit lands on every slide that follows the
layout, so it is never guessed from a friendly name or a near match.
"""

import functools
import inspect
from typing import Optional

from pydantic import Field

from backend import ppt

LAYOUT_NAME_DESCRIPTION = (
    "Draw on this custom layout of the slide master instead of a slide: its "
    "exact name, as ppt_list_layouts answers it. Every slide that follows the "
    "layout shows the change. Give slide_index or layout_name, not both."
)
DESIGN_INDEX_DESCRIPTION = (
    "With layout_name: the design (slide master) the layout is in, 1-based. "
    "Needed only when several designs have a layout of that name."
)
SLIDE_INDEX_DESCRIPTION = (
    "1-based slide index. Leave out when layout_name names a layout instead."
)


def slide_index_field():
    return Field(None, ge=1, description=SLIDE_INDEX_DESCRIPTION)


def layout_name_field():
    return Field(None, min_length=1, description=LAYOUT_NAME_DESCRIPTION)


def design_index_field():
    return Field(None, ge=1, description=DESIGN_INDEX_DESCRIPTION)


def check_target(slide_index, layout_name, design_index) -> None:
    """Exactly one of a slide and a layout; design_index only with a layout.

    Called from the input models' validators, so a call that names neither or
    both is refused before PowerPoint is touched.
    """
    if slide_index is None and layout_name is None:
        raise ValueError(
            "Give slide_index for a slide, or layout_name for a custom layout "
            "of the slide master.")
    if slide_index is not None and layout_name is not None:
        raise ValueError(
            "Give slide_index or layout_name, not both: layout_name edits the "
            "layout, and every slide that follows it shows the change.")
    if design_index is not None and layout_name is None:
        raise ValueError(
            "design_index picks the design a layout_name is looked up in; "
            "leave it out for a slide.")


def find_layout(pres, layout_name: str, design_index: Optional[int]):
    """The custom layout called ``layout_name``, and the design it is in.

    Answers (custom_layout, design_index). A name no searched design has, or
    one that several designs have when no design_index says which, is a
    ValueError naming the layouts there are.
    """
    designs = pres.Designs
    count = designs.Count
    if design_index is not None and design_index > count:
        raise ValueError(
            f"design_index {design_index} is out of range: the deck has "
            f"{count} design(s).")
    search = [design_index] if design_index is not None else range(1, count + 1)

    found, names = [], {}
    for d in search:
        master = designs(d).SlideMaster
        layouts = master.CustomLayouts
        here = []
        for i in range(1, layouts.Count + 1):
            layout = layouts(i)
            name = layout.Name
            here.append(name)
            if name == layout_name:
                found.append((layout, d))
        names[d] = here

    if not found:
        listed = "; ".join(
            f"design {d}: {', '.join(n)}" for d, n in names.items())
        raise ValueError(
            f"No custom layout is called '{layout_name}'. The layouts are: "
            f"{listed}. Make one with ppt_add_layout.")
    if len(found) > 1:
        raise ValueError(
            f"Designs {', '.join(str(d) for _, d in found)} each have a layout "
            f"called '{layout_name}'. Say which with design_index.")
    return found[0]


def target_of(pres, slide_index, layout_name=None, design_index=None):
    """The slide or the custom layout a tool works on.

    The caller shows a slide in the window itself, with its own goto_slide,
    before calling this; a layout has no slide to show.
    """
    if layout_name is None:
        return pres.Slides(slide_index)
    layout, _ = find_layout(pres, layout_name, design_index)
    return layout


def layout_reach(result: dict, layout_name, design_index) -> dict:
    """Say, in a layout edit's result, which slides show it.

    Nothing for a slide edit. For a layout: its name and design, the slides
    that follow it, and that the edit was not checked, since the layout
    checks measure slides.
    """
    if layout_name is None:
        return result
    pres = ppt._get_pres_impl()
    layout, design = find_layout(pres, layout_name, design_index)
    slides = pres.Slides
    following = []
    for i in range(1, slides.Count + 1):
        slide = slides(i)
        try:
            if slide.CustomLayout.Name == layout_name and slide.Design.Index == design:
                following.append(i)
        except Exception:  # noqa: BLE001 - a slide that cannot say is not counted
            continue
    result["layout_name"] = layout_name
    result["design_index"] = design
    result["slides_on_layout"] = following
    result["note"] = (
        "Edited the layout, not a slide. The edit was not checked: run "
        "ppt_check_layout on a slide that follows the layout"
        + (f" (slide {following[0]})." if following else
           "; none does yet, so add one with ppt_add_slide layout_name.")
    )
    return result


def _searched_layout(layout_name) -> str:
    return (f"The shape was looked for on the layout '{layout_name}', not on a "
            "slide: ppt_list_shapes with layout_name lists the layout's shapes, "
            "and a shape a slide shows may be on the slide itself (slide_index).")


def reaches_layout(impl):
    """Add layout_reach to an implementation's result when it took a layout.

    The implementation takes ``layout_name`` and ``design_index`` as its last
    arguments; its result is left alone for a slide, and for an error. A
    shape it could not find on a layout says the layout was searched: the
    shape lookups word that as "not found on slide".
    """
    signature = inspect.signature(impl)

    @functools.wraps(impl)
    def wrapper(*args, **kwargs):
        bound = signature.bind(*args, **kwargs).arguments
        layout_name = bound.get("layout_name")
        try:
            result = impl(*args, **kwargs)
        except Exception as exc:
            if layout_name is not None and "not found" in str(exc) and exc.args:
                exc.args = (f"{exc.args[0]}. {_searched_layout(layout_name)}",
                            *exc.args[1:])
            raise
        if layout_name is None or not isinstance(result, dict):
            return result
        if "error" in result:
            result["layout_name"] = layout_name
            return result
        return layout_reach(result, layout_name, bound.get("design_index"))

    return wrapper
