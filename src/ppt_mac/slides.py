"""Slide-level operations, on Apple Events.

Mirrors ``ppt_com/slides.py``. Same function names, same signatures, same
returned shapes; what differs is the walk through PowerPoint's object model.

Four things about PowerPoint for Mac shape everything below.

**Slides cannot be addressed by name.** The dictionary declares no ``name`` on
``slide``, on ``custom layout`` or on ``design``, so the fields Windows fills
with "Slide 3" or "Title and Content" come back as null here. An invented value
would read as real and be wrong, which is worse than an honest null. The one
exception is a built-in layout ``ppt_add_slide`` was given by name, where the
name is what the caller passed rather than anything read back.

**There is no FindBySlideID.** Following a slide across a move means reading
every slide ID and looking the wanted one up. That is one Apple Event for the
whole deck, so it is cheap, and it is what ``_slide_ids`` does.

**Slides are only ever moved backwards.** ``move ... to before slide N`` reads
N against the deck as it stands before the move, so a forward move would land
one place short. Every reorder here instead builds the deck left to right,
where the slide wanted next is always at or after the position it is going to.
See ``_realize_order``.

**Nothing is trusted because it did not raise.** Every mutation is read back.
"""

import logging
from typing import Optional

from appscript import k

from backend.mac_ae import (
    count,
    elements,
    full_names as _full_names,
    error_number,
    is_missing,
    osascript,
    positional,
    ppt,
    resolve_presentation as _resolve_presentation,
    target_window,
    windows_constant,
)
from backend.mac_enums import (
    PpEntryEffect,
    PpPlaceholderType,
    PpSlideLayout,
    to_keyword,
)
from ppt_com.constants import (
    ppLayoutBlank,
    ppPlaceholderCenterTitle,
    ppPlaceholderTitle,
    ppPlaceholderVerticalTitle,
)
from utils.color import hex_to_rgb_list
from utils.navigation import goto_slide as nav_goto_slide

logger = logging.getLogger(__name__)

# The placeholder that carries speaker notes, in both object models. Windows
# reaches it as NotesPage.Shapes.Placeholders(2).
_NOTES_PLACEHOLDER = 2

# Placeholder types that count as a slide title, so `has_title` answers what
# Windows' Shapes.HasTitle answers. There is no HasTitle here. Translated once
# at import, so a table that ever stopped carrying one of them fails on load
# rather than turning ppt_get_slide_info into an error at the worst moment.
_TITLE_PLACEHOLDERS = frozenset(
    to_keyword(PpPlaceholderType, value, "placeholder type")
    for value in (ppPlaceholderTitle, ppPlaceholderCenterTitle,
                  ppPlaceholderVerticalTitle)
)


# ---------------------------------------------------------------------------
# Small helpers over the object model
# ---------------------------------------------------------------------------
def _presentation_index(app, pres) -> int:
    """The 1-based position of a presentation among the open ones."""
    full_name = pres.full_name()
    names = _full_names(app)
    if full_name not in names:
        raise RuntimeError(
            "The presentation is no longer open in PowerPoint."
        )
    return names.index(full_name) + 1


def _slide_count(pres) -> int:
    """How many slides the deck has.

    Named rather than inlined because several callers here take a parameter
    called ``count``, which would otherwise shadow the helper of that name.
    """
    from backend.mac_ae import slide_total

    return slide_total(pres)


def _shape_count(container) -> int:
    """How many shapes a slide or a custom layout holds.

    Named for the same reason as ``_slide_count``, so that a caller taking a
    parameter called ``count`` can still reach it.
    """
    return count(container.shapes)


def _slide_ids(pres) -> list:
    """Every slide ID in order, in one Apple Event.

    This is the stand-in for FindBySlideID. Reading the whole list and
    indexing into it costs one event, where following a slide by walking the
    deck would cost one per slide.
    """
    return [int(value) for value in elements(pres.slides.slide_ID)]


def _windows_constant(table: dict, keyword):
    """``windows_constant`` with the missing value folded into the same answer.

    The fields this module reads come back as ``missing value`` when PowerPoint
    has nothing to report, and a caller here wants None for that as much as it
    wants None for a keyword the table does not carry. A plausible wrong
    constant is the failure this whole layer exists to avoid, so neither case
    reaches for the nearest match.
    """
    if is_missing(keyword):
        return None
    return windows_constant(table, keyword)


def _custom_layout_name(layout_ref):
    """A custom layout's name, or None when PowerPoint will not say.

    ``custom layout`` declares no ``name`` in PowerPoint for Mac's dictionary,
    so this normally answers nothing at all. It is still asked, so that a
    PowerPoint which grows the property starts working with no code change,
    and a missing value counts as absent rather than as a match.
    """
    try:
        value = layout_ref.name()
    except Exception:
        return None
    if is_missing(value):
        return None
    text = str(value).strip()
    return text or None


def _notes_text_range(slide):
    """The text range holding a slide's speaker notes.

    ``notes page`` is itself a slide here, so the placeholder walk is the same
    one Windows makes through NotesPage.Shapes.Placeholders(2).
    """
    return (
        slide.notes_page
        .place_holders[_NOTES_PLACEHOLDER]
        .text_frame
        .text_range
    )


def _realize_order(pres, final_ids: list) -> None:
    """Put the deck's slides into the given order, and prove that it took.

    Every move made here is backwards, from a higher index to a lower one.
    Working left to right guarantees it. Once positions 1 to f-1 hold their
    final slide, the slide wanted at f is at some index at or after f. Placing
    a slide further back still works, because the slides that belong ahead of
    it move past it one at a time.

    The order is simulated locally as the moves go out, so only one extra
    Apple Event is spent, on the check at the end.
    """
    ids = _slide_ids(pres)
    if len(ids) != len(final_ids):
        raise RuntimeError(
            "The deck changed while its slides were being reordered "
            f"({len(ids)} slides, expected {len(final_ids)})."
        )

    for position in range(1, len(final_ids) + 1):
        wanted = final_ids[position - 1]
        current = ids.index(wanted) + 1
        if current == position:
            continue
        pres.slides[current].move(to=pres.slides[position].before)
        ids.insert(position - 1, ids.pop(current - 1))

    if _slide_ids(pres) != list(final_ids):
        raise RuntimeError(
            "PowerPoint accepted the moves but the slides did not end up in "
            "the requested order."
        )


def _duplicate_once(app, pres, slide_index: int) -> int:
    """Duplicate one slide and return the new slide's ID.

    PowerPoint for Mac has no duplicate command of its own. ``ref.duplicate()``
    raises "unpack requires a buffer of 4 bytes", a struct error rather than an
    Apple Event one, because appscript falls back to a code PowerPoint does not
    answer, and the AppleScript ``duplicate slide`` answers "Parameter error"
    (-50) on PowerPoint 16.114. So the slide is copied and pasted into its own
    presentation; see _paste_copy.
    """
    return _paste_copy(app, pres, slide_index, pres)


def _paste_copy(app, src_pres, slide_index: int, dst_pres) -> int:
    """Copy one slide and paste it into a presentation, answering the copy's ID.

    `paste object` takes the presentation to paste into, the one named and
    not whichever is in front, and puts the slide at its end. The user's
    clipboard is put back afterwards, and the copy is found by diffing the
    destination's slide IDs rather than by trusting a return value.
    """
    from ppt_mac.gvml_paste import Clipboard

    before = _slide_ids(dst_pres)
    src_index = _presentation_index(app, src_pres)
    dst_index = _presentation_index(app, dst_pres)
    clip = Clipboard.take()
    try:
        osascript(
            'tell application "Microsoft PowerPoint" to copy object '
            f"slide {slide_index} of presentation {src_index}"
        )
        clip.claim()
        osascript(
            'tell application "Microsoft PowerPoint" to paste object '
            f"presentation {dst_index}"
        )
    finally:
        clip.restore()
        for warning in clip.warnings:
            logger.warning("Copying slide %d: %s", slide_index, warning)
    after = _slide_ids(dst_pres)
    fresh = [sid for sid in after if sid not in set(before)]
    if len(fresh) != 1:
        raise RuntimeError(
            f"PowerPoint reported no error but did not copy slide {slide_index} "
            f"(the deck it went to went from {len(before)} to {len(after)} "
            "slides)."
        )
    return fresh[0]


def _layout_by_name(app, pres, layout_name: str, design_index: Optional[int],
                    count: int) -> dict:
    """Make ``count`` slides on a template's layout found by name.

    The dictionary has no layout names and will not hand a master's layout
    to a slide (see ``utils.layouts``), so the names are read from the file
    on disk, matched exactly as Windows matches them. Nor will a custom
    layout pass from one slide to another: setting a new slide's
    ``custom layout`` to an existing slide's answers -1708 for one (16.114,
    the Ion theme's "Quote with Caption"). So the slides are pasted, from a
    copy of the file holding one slide on the layout; each lands at the
    deck's end on its own layout of that name, placeholders and all. If a
    paste fails, the slides already pasted are removed.

    Answers ``slide_ids`` (the new slides, in order), ``layout_name``,
    ``design_name`` and, when the name is in more than one design,
    ``ambiguous`` (the designs' names).
    """
    from utils import layouts

    path = _saved_file(pres, f"Layout '{layout_name}' cannot be looked up")

    all_masters = layouts.masters(path)
    if design_index is not None and not 1 <= design_index <= len(all_masters):
        raise ValueError(f"Design index {design_index} out of range (1-{len(all_masters)})")
    matches = layouts.find(path, layout_name, design_index)
    if not matches:
        searched = [m for m in all_masters if design_index in (None, m.index)]
        available = {m.name: [lay.name for lay in m.layouts] for m in searched}
        raise ValueError(
            f"Layout '{layout_name}' not found. Available custom layouts by "
            f"design: {available} (read from the deck's saved file; a layout "
            "added since the last save is not listed until the deck is saved)"
            + (f". With design_index, '{layout_name}' is looked up by name in that "
               "design, not as a built-in type: pass a name from the list, or drop "
               "design_index to use the built-in layout."
               if design_index is not None and _friendly_layout(
                   layout_name.lower().strip().replace(" ", "_")) is not None else "")
        )
    master, layout = matches[0]  # the first design, as Windows prefers the default
    return {
        "layout_name": layout.name,
        "design_name": master.name or None,
        "ambiguous": [m.name for m, _ in matches] if len(matches) > 1 else None,
        "slide_ids": _paste_on_layout(app, pres, path, layout.part, count),
    }


def _saved_file(pres, what: str) -> str:
    """The deck's file on disk, or a ValueError saying it has to be saved."""
    import os

    try:
        path = pres.full_name()
    except Exception:
        path = None
    path = None if path is None or is_missing(path) else str(path)
    if not path or not os.path.isfile(path):
        raise ValueError(
            f"{what}: PowerPoint for Mac names no layouts through scripting, "
            "so they are read from the deck's saved file, and this deck has "
            "not been saved. Save it (ppt_save_presentation_as), or use a "
            "built-in layout ('blank', 'title', 'title_only', "
            "'section_header', 'comparison', 'content_with_caption', "
            "'picture_with_caption')."
        )
    return path


def _paste_on_layout(app, pres, path: str, layout_part: str, count: int) -> list:
    """Paste ``count`` slides on the layout ``layout_part`` of the deck's file,
    from a copy of it holding one slide on that layout; answers their IDs."""
    import os
    import uuid

    from backend.mac_ae import EXPORT_STAGING_DIR, staging_dir
    from ppt_mac.presentation import _open_and_find
    from utils import layouts

    staging_dir(EXPORT_STAGING_DIR)
    copy_path = os.path.join(EXPORT_STAGING_DIR, f"ppt-mcp layout {uuid.uuid4().hex[:8]}.pptx")
    helper = None
    pasted = []
    try:
        layouts.one_slide_copy(path, layout_part, copy_path)
        helper = _open_and_find(app, copy_path)
        for _ in range(count):
            pasted.append(_paste_copy(app, helper, 1, pres))
    except Exception:
        _remove_slides(pres, pasted)
        raise
    finally:
        if helper is not None:
            try:
                helper.close(saving=k.no)
            except Exception:
                logger.warning("Could not close the layout copy %s", copy_path, exc_info=True)
        if os.path.exists(copy_path):
            os.remove(copy_path)
    return pasted


def _like_saved_slide(app, pres, like_slide_index: int, count: int) -> dict:
    """``like_slide_index`` for a slide whose custom layout PowerPoint will not
    hand to another slide (-1708): the slide's layout is read from the saved
    file and pasted, as ``_layout_by_name`` does."""
    from utils import layouts

    what = f"The layout of slide {like_slide_index} cannot be copied"
    path = _saved_file(pres, what)
    slide_id = _slide_ids(pres)[like_slide_index - 1]
    part = layouts.slide_layouts(path).get(slide_id)
    if part is None:
        raise ValueError(
            f"{what}: PowerPoint for Mac will not pass a custom layout from one "
            "slide to another, so it is read from the deck's saved file, and "
            f"slide {like_slide_index} is not in it yet. Save the deck and try "
            "again."
        )
    for master in layouts.masters(path):
        for layout in master.layouts:
            if layout.part == part:
                return {"layout_name": layout.name, "design_name": master.name or None,
                        "slide_ids": _paste_on_layout(app, pres, path, part, count)}
    raise ValueError(f"{what}: its layout is not listed by any master in the saved file.")


def _remove_slides(pres, slide_ids) -> None:
    """Delete the slides with these IDs, last first, after a failed add."""
    for slide_id in reversed(list(slide_ids)):
        try:
            ids = _slide_ids(pres)
            if slide_id in ids:
                pres.slides[ids.index(slide_id) + 1].delete()
        except Exception:
            logger.warning("Could not remove slide %s after a failed add", slide_id, exc_info=True)


def _friendly_layout(key: str) -> Optional[int]:
    """Look a friendly layout name up in the table ppt_com/slides.py owns.

    Imported when called rather than at module scope. ppt_com/slides.py imports
    this module from its own last line, so a module level import here would run
    while that module is still half built.
    """
    from ppt_com.slides import LAYOUT_NAME_MAP

    return LAYOUT_NAME_MAP.get(key)


# ---------------------------------------------------------------------------
# Helper to resolve a presentation
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Implementation functions (run on the Apple Event thread via ppt.execute)
# ---------------------------------------------------------------------------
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
    total = _slide_count(pres)

    if position is None:
        position = total + 1

    if position < 1 or position > total + 1:
        raise ValueError(f"Position {position} out of range (1-{total + 1})")

    # Resolve the layout once, before the loop.
    custom_layout = None
    layout_keyword = None
    resolved_layout_name = None
    resolved_design_name = None
    pasted_ids = []
    ambiguous = None

    if like_slide_index is not None:
        # Highest precedence, and the only way to reach a design's own layouts
        # here. The layout is carried as an object reference, so it needs no
        # name, which is exactly what PowerPoint for Mac declines to give.
        if like_slide_index < 1 or like_slide_index > total:
            raise ValueError(
                f"like_slide_index {like_slide_index} out of range (1-{total})"
            )
        custom_layout = pres.slides[like_slide_index].custom_layout.get()
        resolved_layout_name = _custom_layout_name(
            pres.slides[like_slide_index].custom_layout
        )
    elif layout_name:
        friendly_key = layout_name.lower().strip().replace(" ", "_")
        friendly = _friendly_layout(friendly_key)
        if friendly is not None and design_index is None:
            layout_keyword = to_keyword(PpSlideLayout, friendly, "slide layout")
            # Report the name that was asked for and applied. `custom layout`
            # declares no name here, so reading it back answers nothing, and
            # answering null for a layout this call chose itself told the
            # caller their own argument had been ignored.
            resolved_layout_name = friendly_key
        else:
            found = _layout_by_name(app, pres, layout_name, design_index, count)
            pasted_ids = found["slide_ids"]
            resolved_layout_name = found["layout_name"]
            resolved_design_name = found["design_name"]
            ambiguous = found["ambiguous"]
    else:
        layout_keyword = to_keyword(
            PpSlideLayout,
            layout if layout is not None else ppLayoutBlank,
            "slide layout",
        )

    # Create every slide at the end of the deck, then put the block where it
    # was asked for. `at=pres.end` is the working form; `at=pres.slides.end`
    # raises -1708.
    existing_ids = [sid for sid in _slide_ids(pres) if sid not in set(pasted_ids)]
    new_ids = list(pasted_ids)
    try:
        for _ in range(count - len(new_ids)):
            expected = _slide_count(pres) + 1
            if custom_layout is not None:
                # Windows makes the slide and applies the layout in one call.
                # There is no such form here, so the slide is made and the
                # layout assigned to it, and the placeholders that are
                # supposed to come with it are checked for below.
                created = app.make(new=k.slide, at=pres.end)
                new_ids.append(int(created.slide_ID()))
                created.custom_layout.set(custom_layout)
            else:
                created = app.make(
                    new=k.slide, at=pres.end, with_properties={k.layout: layout_keyword}
                )
                new_ids.append(int(created.slide_ID()))
            if _slide_count(pres) != expected:
                raise RuntimeError(
                    "PowerPoint reported no error but did not add a slide."
                )
    except Exception as exc:
        _remove_slides(pres, new_ids)
        # A custom layout, as opposed to one of the built-in ones, will not
        # pass from one slide to another (-1708, 16.114); the saved file
        # names it, and a slide on it can be pasted instead.
        if like_slide_index is None or error_number(exc) != -1708:
            raise
        found = _like_saved_slide(app, pres, like_slide_index, count)
        new_ids = found["slide_ids"]
        resolved_layout_name = found["layout_name"]
        resolved_design_name = found["design_name"]
        custom_layout = None

    final_ids = (
        existing_ids[: position - 1] + new_ids + existing_ids[position - 1:]
    )
    _realize_order(pres, final_ids)

    ids_now = _slide_ids(pres)
    created_slides = [
        {"slide_index": ids_now.index(slide_id) + 1, "slide_id": slide_id}
        for slide_id in new_ids
    ]

    # Navigate to the last created slide.
    nav_goto_slide(app, created_slides[-1]["slide_index"])

    first_slide = pres.slides[created_slides[0]["slide_index"]]
    final_layout_name = resolved_layout_name
    if final_layout_name is None:
        final_layout_name = _custom_layout_name(first_slide.custom_layout)

    # Assigning a layout after the fact is not the same call Windows makes, so
    # check that the layout's placeholders actually came across. A slide that
    # names the right layout and carries none of its boxes would otherwise
    # look like a success.
    warning = None
    if custom_layout is not None and _shape_count(first_slide) == 0:
        if _shape_count(custom_layout) > 0:
            warning = (
                "The layout was applied but the new slide has no shapes, so "
                "its placeholders did not come across. PowerPoint for Mac has "
                "no way to create a slide with a layout in one step. Use "
                "ppt_duplicate_slide to get a copy that keeps the boxes."
            )

    return {
        "success": True,
        "slides_created": len(created_slides),
        "slides": created_slides,
        # "layout" is always the PpSlideLayout integer constant, translated
        # back from the enumerator PowerPoint answers with.
        "layout": _windows_constant(PpSlideLayout, first_slide.layout()),
        "layout_name": final_layout_name,
        # `design` carries no name in the dictionary; a layout found by name
        # was found in the saved file, which does name its design.
        "design_name": resolved_design_name,
        **({"warning": warning} if warning else {}),
        **({"layout_ambiguous": True,
            "warning": (f"Layout '{layout_name}' exists in multiple designs "
                        f"({', '.join(ambiguous)}); used design "
                        f"'{resolved_design_name}'. Pass design_index or "
                        "like_slide_index to select a specific one.")}
           if ambiguous else {}),
        # Backward compatibility: a single slide also reports at the top level.
        **(
            {
                "slide_index": created_slides[0]["slide_index"],
                "slide_id": created_slides[0]["slide_id"],
            }
            if count == 1
            else {}
        ),
    }


def _custom_layout_refusal(layout_name: Optional[str], like_slide_index,
                           argument: Optional[str] = None) -> dict:
    """The answer for a template's own layout when the VBA route is not there."""
    from backend.unsupported import refusal

    if argument is None:
        argument = "like_slide_index" if like_slide_index is not None else "layout_name"
    return refusal(
        "ppt_set_slide_layout",
        "Apple Events put an existing slide on one of the built-in layouts "
        "(title, text, two_column_text, title_only, blank, section_header, "
        "comparison, content_with_caption, picture_with_caption) but not on a "
        "template's own layout: setting a slide's `custom layout` answers "
        "-1708 on PowerPoint for Mac 16.114. PowerPoint's VBA does it, through "
        "the ppt-mcp add-in, which could not be used for this call.",
        [
            "ppt_set_slide_layout with a built-in layout_name, e.g. 'title_only'",
            "ppt_add_slide with this layout_name, then move the content over",
        ],
        error=(
            f"ppt_set_slide_layout cannot take this {argument} on macOS without "
            "the VBA add-in"
            + (f" ('{layout_name}' is not one of the built-in layouts)"
               if argument == "layout_name" else "")
        ),
    )


def _ae_slide_placeholders(slide) -> list:
    """(name, PpPlaceholderType, has content) for each placeholder on a slide."""
    from ppt_mac.placeholders import _placeholder_type_value, _placeholders

    found = []
    for shape in _placeholders(slide):
        has_content = True
        try:
            if shape.has_text_frame():
                has_content = bool(shape.text_frame.has_text())
        except Exception:
            pass
        found.append((shape.name(), _placeholder_type_value(shape), has_content))
    return found


# The placeholders each built-in layout type has, as PpPlaceholderType values
# (1 title, 2 body, 3 center title, 4 subtitle, 7 object, 18 picture).
# A slide's `custom layout` here answers no shapes at all (16.114: a count of
# 0, and -1728 for their names), so what the layout offers cannot be read
# from it; the built-in types are the only ones this route sets, and each has
# the same placeholders in every template, which is what makes it that type.
_BUILTIN_LAYOUT_PLACEHOLDERS = {
    1: (3, 4),            # title
    2: (1, 2),            # text
    3: (1, 2, 2),         # two_column_text
    11: (1,),             # title_only
    12: (),               # blank
    33: (1, 2),           # section_header
    34: (1, 2, 7, 2, 7),  # comparison
    35: (1, 7, 2),        # content_with_caption
    36: (1, 18, 2),       # picture_with_caption
}


def _set_slide_layout_impl(
    slide_index: Optional[int],
    slide_indices: Optional[list],
    layout: Optional[int],
    layout_name: Optional[str],
    design_index: Optional[int] = None,
    like_slide_index: Optional[int] = None,
) -> dict:
    from ppt_com.slides import (
        LAYOUT_NAME_MAP, _target_slides, layout_change_warning, placeholders_left_over,
    )

    app = ppt._get_app_impl()
    pres = _resolve_presentation(app)
    total = _slide_count(pres)
    targets = _target_slides(total, slide_index, slide_indices)

    friendly_key = None
    if like_slide_index is not None:
        if like_slide_index > total:
            raise ValueError(
                f"like_slide_index {like_slide_index} out of range (1-{total})")
        return _custom_layout_refusal(None, like_slide_index)
    if design_index is not None:
        # Apple Events set the built-in type on the slide's own design; they
        # cannot pick another design's layout.
        return _custom_layout_refusal(layout_name, None, "design_index")
    if layout_name:
        friendly_key = layout_name.lower().strip().replace(" ", "_")
        if friendly_key not in LAYOUT_NAME_MAP:
            return _custom_layout_refusal(layout_name, None)
        wanted = LAYOUT_NAME_MAP[friendly_key]
    else:
        wanted = layout
        friendly_key = next((key for key, value in LAYOUT_NAME_MAP.items()
                             if value == wanted), None)
    keyword = to_keyword(PpSlideLayout, wanted, "slide layout")

    changed = []
    not_applied = []
    for index in targets:
        slide = pres.slides[index]
        before = _windows_constant(PpSlideLayout, slide.layout())
        try:
            slide.layout.set(keyword)
        except Exception as e:
            done = ", ".join(str(c["slide_index"]) for c in changed)
            raise RuntimeError(
                f"Changing the layout of slide {index} failed: {e}"
                + (f" (slides {done} were already changed)" if done else "")
            ) from e
        slide = pres.slides[index]
        now = _windows_constant(PpSlideLayout, slide.layout())
        entry = {
            "slide_index": index,
            "slide_id": int(slide.slide_ID()),
            # PowerPoint for Mac names no layouts; the built-in type is what
            # it answers, before and after. Both go by the friendly name where
            # there is one, so before and after read alike; the type is kept.
            "layout_before": next((key for key, value in LAYOUT_NAME_MAP.items()
                                   if value == before), before),
            "layout_before_type": before,
            "layout_name": friendly_key,
            "layout": now,
        }
        layout_types = _BUILTIN_LAYOUT_PLACEHOLDERS.get(now)
        if layout_types is not None:
            left = placeholders_left_over(_ae_slide_placeholders(slide), layout_types)
            if left:
                entry["placeholders_left_over"] = left
        if now != wanted:
            not_applied.append(index)
        changed.append(entry)

    nav_goto_slide(app, targets[0])

    result = {
        "success": not not_applied,
        "slides_changed": len(changed) - len(not_applied),
        "slides": changed,
        "layout_name": friendly_key,
        "design_name": None,
    }
    if not_applied:
        result["error"] = (
            f"PowerPoint reported no error but slide(s) "
            f"{', '.join(map(str, not_applied))} are not on PpSlideLayout "
            f"{wanted}; read back above under 'slides'."
        )
    warning = layout_change_warning(changed)
    if warning:
        result["warnings"] = [warning]
    return result


def _delete_slide_impl(
    slide_index: Optional[int] = None,
    slide_indices: Optional[list] = None,
    from_index: Optional[int] = None,
    to_index: Optional[int] = None,
) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(app)
    total = _slide_count(pres)

    # Normalise the three input forms into a sorted, de-duplicated index set.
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
        raise ValueError(f"Slide index(es) {out_of_range} out of range (1-{total})")
    if len(targets) >= total:
        raise ValueError(
            "Cannot delete every slide. A presentation must keep at least "
            f"one slide (requested {len(targets)} of {total})"
        )

    # Navigate to the lowest target before deleting so the editor follows.
    nav_goto_slide(app, targets[0])

    # Delete from the highest index first so earlier indices stay valid.
    for idx in sorted(targets, reverse=True):
        pres.slides[idx].delete()

    remaining = _slide_count(pres)
    if remaining != total - len(targets):
        raise RuntimeError(
            "PowerPoint reported no error but the deck still has "
            f"{remaining} slides, where {total - len(targets)} were expected."
        )

    result = {
        "success": True,
        "deleted_indices": targets,
        "deleted_count": len(targets),
        "remaining_count": remaining,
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
    total = _slide_count(pres)

    if slide_index < 1 or slide_index > total:
        raise ValueError(f"Slide index {slide_index} out of range (1-{total})")

    # Validate an explicit insert_at up front (raise rather than silently
    # clamp, consistent with ppt_copy_slide). Up to one past the end is fine.
    if insert_at is not None and insert_at != -1 and insert_at > total + 1:
        raise ValueError(f"insert_at {insert_at} out of range (1-{total + 1})")

    nav_goto_slide(app, slide_index)

    # Track the source by slide ID. Once copies start moving around, its index
    # shifts, so a fixed index is unsafe across iterations.
    src_id = _slide_ids(pres)[slide_index - 1]

    new_ids = []
    for i in range(count):
        ids = _slide_ids(pres)
        cur_src_idx = ids.index(src_id) + 1
        new_id = _duplicate_once(app, pres, cur_src_idx)

        # The copy lands immediately after the source. Resolve where it should
        # finish, then rebuild the whole order rather than nudging it, because
        # only a full left-to-right pass keeps every move backwards.
        ids = _slide_ids(pres)
        if insert_at is None:
            target = cur_src_idx + 1 + i
        elif insert_at == -1:
            target = len(ids)
        else:
            target = min(insert_at + i, len(ids))

        without = [sid for sid in ids if sid != new_id]
        _realize_order(pres, without[: target - 1] + [new_id] + without[target - 1:])
        new_ids.append(new_id)

    ids_now = _slide_ids(pres)
    new_indices = [ids_now.index(sid) + 1 for sid in new_ids]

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


def _move_slide_impl(
    new_position: int,
    slide_index: Optional[int] = None,
    slide_indices: Optional[list] = None,
) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(app)
    total = _slide_count(pres)

    # Normalise to a sorted, de-duplicated list of source indices.
    sources = [slide_index] if slide_index is not None else list(slide_indices)
    sources = sorted(set(sources))

    out_of_range = [i for i in sources if i < 1 or i > total]
    if out_of_range:
        raise ValueError(f"Slide index(es) {out_of_range} out of range (1-{total})")

    block = len(sources)
    max_start = total - block + 1
    if new_position < 1 or new_position > max_start:
        raise ValueError(
            f"new_position {new_position} out of range (1-{max_start}) "
            f"for a block of {block} slide(s)"
        )

    nav_goto_slide(app, sources[0])

    # Build the full desired final order of slide IDs, then realise it. A
    # direction heuristic based on sources[0] is not enough, because a
    # non-contiguous selection that straddles the target can leave a member
    # outside the block (for example [1,4,5] to position 2).
    # _compute_final_order is the same pure function the Windows side uses,
    # imported when called because ppt_com/slides.py imports this module from
    # its own last line.
    from ppt_com.slides import _compute_final_order

    all_ids = _slide_ids(pres)
    src_ids = [all_ids[i - 1] for i in sources]
    _realize_order(pres, _compute_final_order(all_ids, src_ids, new_position))

    result = {
        "success": True,
        "moved_slide_ids": src_ids,
        "moved_count": block,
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

    if src_pres.full_name() != dst_pres.full_name():
        return _copy_across(app, src_pres, dst_pres, slide_index, slide_indices,
                            insert_at)

    sources = [slide_index] if slide_index is not None else list(slide_indices)

    src_total = _slide_count(src_pres)
    out_of_range = [i for i in sources if i < 1 or i > src_total]
    if out_of_range:
        raise ValueError(
            f"Source slide index(es) {out_of_range} out of range (1-{src_total})"
        )

    append = insert_at is None or insert_at == -1
    if not append:
        # Allow inserting anywhere from the front up to one past the end.
        if insert_at < 1 or insert_at > src_total + 1:
            raise ValueError(f"insert_at {insert_at} out of range (1-{src_total + 1})")

    # Within one deck a copy is a duplicate, which is a verified route here.
    src_ids = [_slide_ids(src_pres)[i - 1] for i in sources]

    new_ids = []
    for sid in src_ids:
        ids = _slide_ids(src_pres)
        new_ids.append(_duplicate_once(app, src_pres, ids.index(sid) + 1))

    ids = _slide_ids(src_pres)
    without = [s for s in ids if s not in set(new_ids)]
    target = len(without) + 1 if append else insert_at
    _realize_order(
        src_pres, without[: target - 1] + new_ids + without[target - 1:]
    )

    ids_now = _slide_ids(src_pres)
    new_indices = [ids_now.index(sid) + 1 for sid in new_ids]

    # Navigate the window to the last copy.
    try:
        nav_goto_slide(app, new_indices[-1])
    except Exception:
        pass

    return {
        "success": True,
        "copied_count": len(new_indices),
        "new_slide_indices": new_indices,
        "target_presentation": dst_pres.name(),
        "source_presentation": src_pres.name(),
    }


def _copy_across(app, src_pres, dst_pres, slide_index, slide_indices, insert_at) -> dict:
    """Copy slides into another open presentation, through the clipboard.

    Windows inserts from a saved copy of the source, or pastes; here each
    slide is pasted into the destination by name (see _paste_copy), at its
    end, and the copies are then moved to insert_at. If anything fails, every
    slide that was not in the destination before is removed again, so it is
    left as it was.
    """
    sources = [slide_index] if slide_index is not None else list(slide_indices)

    src_total = _slide_count(src_pres)
    out_of_range = [i for i in sources if i < 1 or i > src_total]
    if out_of_range:
        raise ValueError(
            f"Source slide index(es) {out_of_range} out of range (1-{src_total})"
        )
    dst_total = _slide_count(dst_pres)
    append = insert_at is None or insert_at == -1
    if not append and (insert_at < 1 or insert_at > dst_total + 1):
        raise ValueError(f"insert_at {insert_at} out of range (1-{dst_total + 1})")

    before = _slide_ids(dst_pres)
    new_ids = []
    try:
        for index in sources:
            new_ids.append(_paste_copy(app, src_pres, index, dst_pres))
        target = len(before) + 1 if append else insert_at
        _realize_order(dst_pres, before[: target - 1] + new_ids + before[target - 1:])
    except Exception:
        for sid in reversed(_slide_ids(dst_pres)):
            if sid not in set(before):
                try:
                    dst_pres.slides[_slide_ids(dst_pres).index(sid) + 1].delete()
                except Exception:
                    pass
        raise

    ids_now = _slide_ids(dst_pres)
    new_indices = [ids_now.index(sid) + 1 for sid in new_ids]
    return {
        "success": True,
        "copied_count": len(new_indices),
        "new_slide_indices": new_indices,
        "copied": [
            {"source_index": src_i, "new_index": new_i}
            for src_i, new_i in zip(sources, new_indices)
        ],
        "method": "clipboard",
        "target_presentation": dst_pres.name(),
        "source_presentation": src_pres.name(),
    }


def _list_slides_impl(
    presentation_index: Optional[int],
    presentation_name: Optional[str],
) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(
        app,
        presentation_index=presentation_index,
        presentation_name=presentation_name,
    )

    slides = []
    for slide in elements(pres.slides):
        has_notes = False
        try:
            notes_text = _notes_text_range(slide).content()
            has_notes = not is_missing(notes_text) and len(notes_text.strip()) > 0
        except Exception:
            pass

        slides.append({
            "index": slide.slide_index(),
            "slide_id": int(slide.slide_ID()),
            # `slide` declares no name in PowerPoint for Mac's dictionary.
            # Windows reports "Slide 3" here; inventing that would read as
            # real and would not survive being passed back in.
            "name": None,
            "layout": _windows_constant(PpSlideLayout, slide.layout()),
            "layout_name": _custom_layout_name(slide.custom_layout),
            "hidden": bool(slide.slide_show_transition.hidden()),
            "shapes_count": count(slide.shapes),
            "has_notes": has_notes,
        })

    return {"slides_count": len(slides), "slides": slides}


def _get_slide_info_impl(slide_index: int) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(app)
    total = _slide_count(pres)

    if slide_index < 1 or slide_index > total:
        raise ValueError(f"Slide index {slide_index} out of range (1-{total})")

    slide = pres.slides[slide_index]
    trans = slide.slide_show_transition

    # There is no Shapes.HasTitle here, so the title is found the way Windows
    # would have to without it, by looking for a title placeholder.
    has_title = False
    title_text = ""
    try:
        for holder in positional(slide.place_holders):
            if holder.placeholder_type() in _TITLE_PLACEHOLDERS:
                has_title = True
                content = holder.text_frame.text_range.content()
                title_text = "" if is_missing(content) else content
                break
    except Exception:
        pass

    notes_text = ""
    try:
        content = _notes_text_range(slide).content()
        notes_text = "" if is_missing(content) else content
    except Exception:
        pass

    return {
        "index": slide.slide_index(),
        "slide_id": int(slide.slide_ID()),
        "slide_number": slide.slide_number(),
        # See _list_slides_impl for why these three are null on macOS.
        "name": None,
        "layout": _windows_constant(PpSlideLayout, slide.layout()),
        "layout_name": _custom_layout_name(slide.custom_layout),
        "hidden": bool(trans.hidden()),
        "shapes_count": count(slide.shapes),
        "has_title": has_title,
        "title_text": title_text,
        "notes_text": notes_text,
        "follow_master_background": bool(slide.follow_master_background()),
        "transition_effect": _windows_constant(PpEntryEffect, trans.entry_effect()),
        "advance_on_click": bool(trans.advance_on_click()),
        "advance_on_time": bool(trans.advance_on_time()),
        "advance_time": trans.advance_time(),
        "design_name": None,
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
    total = _slide_count(pres)

    if slide_index < 1 or slide_index > total:
        raise ValueError(f"Slide index {slide_index} out of range (1-{total})")

    text_range = _notes_text_range(pres.slides[slide_index])

    if notes_text is not None:
        text_range.content.set(notes_text)
        written = text_range.content()
        # Compared for presence rather than character by character, because
        # PowerPoint rewrites paragraph breaks as it stores them. Text that
        # went in and came back empty is the failure worth catching.
        if notes_text.strip() and (is_missing(written) or not written.strip()):
            raise RuntimeError(
                "PowerPoint reported no error but the speaker notes are empty."
            )

    # Apply formatting to the whole notes text range.
    font = text_range.font
    if font_name is not None:
        font.font_name.set(font_name)
        if font_name_fareast is None:
            font.east_asian_name.set(font_name)
    if font_name_fareast is not None:
        font.east_asian_name.set(font_name_fareast)
        if font_name is not None:
            # The East Asian name also lands on the Latin characters on the
            # Mac; the Latin name written again puts them back.
            font.font_name.set(font_name)
    if font_size is not None:
        font.font_size.set(font_size)
    if bold is not None:
        font.bold.set(bool(bold))
    if italic is not None:
        font.italic.set(bool(italic))
    if color is not None:
        font.font_color.set(hex_to_rgb_list(color))

    return {"success": True}


def _get_slide_notes_impl(slide_index: int) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(app)
    total = _slide_count(pres)

    if slide_index < 1 or slide_index > total:
        raise ValueError(f"Slide index {slide_index} out of range (1-{total})")

    try:
        content = _notes_text_range(pres.slides[slide_index]).content()
        notes_text = "" if is_missing(content) else content
    except Exception:
        notes_text = ""

    return {"slide_index": slide_index, "notes_text": notes_text}


def _goto_slide_impl(slide_index: int) -> dict:
    pres = ppt._get_pres_impl()
    total = _slide_count(pres)
    if slide_index < 1 or slide_index > total:
        raise ValueError(f"Slide index {slide_index} out of range (1-{total})")

    # Showing a slide needs a window, and a deck can outlive its own.
    # `target_window` explains that state and says how to get out of it, which
    # the bare -1728 from `document_windows[1]` does not.
    view = target_window(pres).view
    view.go_to_slide(number=slide_index)

    # Read the window back. A view that did not move is the silent no-op this
    # tool exists to avoid, and it is one cheap event to rule out.
    try:
        landed = view.slide.slide_index()
    except Exception:
        landed = None
    if landed is not None and landed != slide_index:
        raise RuntimeError(
            "PowerPoint accepted the navigation but the window is showing "
            f"slide {landed}, not slide {slide_index}."
        )

    return {
        "success": True,
        "active_slide_index": slide_index,
    }
