"""Custom slide layouts on macOS.

Mirrors ``ppt_com/layouts.py``. PowerPoint for Mac's Apple Event dictionary
gives a custom layout no name and answers no shapes for it (MACOS_PORT.md),
so nothing here can copy, name or draw on a layout. ``ppt_add_layout`` runs
its Windows implementation through PowerPoint's VBA (backend/vba/routes.py)
whenever the add-in loads; this is the answer when it does not.
"""

from backend.unsupported import refusal as _refusal


def _add_layout_impl(name, based_on, design_index, title, lead, slide_number,
                     lines, rectangles, background_color, replace):
    """Refuse: without VBA there is no way to make or edit a layout."""
    return _refusal(
        "ppt_add_layout",
        "PowerPoint for Mac's Apple Event dictionary cannot copy a custom "
        "layout, gives it no name and answers no shapes for it, so a layout "
        "cannot be made or drawn on without PowerPoint's VBA, and the ppt-mcp "
        "add-in did not load.",
        [
            "Load the ppt-mcp VBA add-in (README, macOS) and call again",
            "Build the frame on the first content slide and copy it with "
            "ppt_duplicate_slide or ppt_add_slide like_slide_index",
        ],
    )
