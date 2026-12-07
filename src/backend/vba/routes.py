"""Which macOS tool implementations take the VBA route, and when.

Each entry names a ``ppt_com`` module and one of its ``_*_impl`` functions.
The value says, from the call's arguments, whether this call takes the route:
``ALWAYS`` for a tool whose Apple Event implementation refuses or goes
through the clipboard, or a test of the arguments for a tool that refuses
only some of them on the Mac. Everything else keeps its Apple Event
implementation, and so does every routed tool whenever the add-in cannot be
loaded.

Each route was checked on PowerPoint for Mac 16.114 by reading the result
back from the saved file, and for the edits, that the shape kept its id and
its animations, which the clipboard route loses.
"""


def ALWAYS(arguments) -> bool:  # noqa: N802 - reads as a constant in the table
    return True


def given(*names):
    """The call passes at least one of these arguments."""
    def condition(arguments):
        return any(arguments.get(n) is not None for n in names)
    condition.__name__ = "given(" + ", ".join(names) + ")"
    return condition


def text_target(arguments) -> bool:
    return arguments.get("target") == "text"


def reflection_details(arguments) -> bool:
    return text_target(arguments) or given("blur", "offset", "size", "transparency")(arguments)


def media_levels(arguments) -> bool:
    # Volume, mute, trimming and fades: MediaFormat, which the Mac's VBA has
    # and its dictionary does not. Looping and hiding the frame alone stay on
    # the Apple Event route, which sets them.
    return given("volume", "muted", "start_point", "end_point", "fade_in", "fade_out")(arguments)


def shrink_to_fit(arguments) -> bool:
    return arguments.get("auto_size") == "shrink_to_fit"


def no_bubble_sizes(arguments) -> bool:
    # Through Excel, which writes names and values only; the Apple Event route
    # sets bubble sizes in the chart's XML.
    return not any(isinstance(s, dict) and "sizes" in s for s in arguments.get("series") or [])


_EXCEL_ID = "com.microsoft.Excel"
_EXCEL_PLACES = ("/Applications/Microsoft Excel.app", "~/Applications/Microsoft Excel.app")
_excel_found = False

NO_EXCEL_REFUSAL_NOTE = (
    "Microsoft Excel is not installed on this Mac, and PowerPoint for Mac's "
    "VBA writes chart data through it, so this call stayed on the Apple Event "
    "route."
)
NO_EXCEL_NOTE = (
    "Microsoft Excel is not installed on this Mac, and PowerPoint for Mac's "
    "VBA writes chart data through it, so the data was written into the "
    "chart's XML instead. With Excel installed, the chart is edited in place "
    "and keeps its id and animations."
)


def excel_installed() -> bool:
    """Whether this Mac has Microsoft Excel, which the VBA route's chart data
    goes through. Found once, it is not looked for again; not found, it is
    looked for on each call, so an Excel installed meanwhile is used."""
    global _excel_found
    if _excel_found:
        return True
    import os
    import subprocess

    found = any(os.path.isdir(os.path.expanduser(p)) for p in _EXCEL_PLACES)
    if not found:
        try:
            out = subprocess.run(
                ["/usr/bin/mdfind", f"kMDItemCFBundleIdentifier == '{_EXCEL_ID}'"],
                capture_output=True, text=True, timeout=5, check=False,
            ).stdout
            found = any(line.strip() for line in out.splitlines())
        except (OSError, subprocess.SubprocessError):
            # Spotlight could not say; the VBA route then answers for itself.
            found = True
    _excel_found = found
    return found


def chart_data_through_excel(arguments):
    """Chart data takes the route when Excel can write it.

    Answers the notes for a refusal and for a recreated chart, rather than
    False, when the route would have taken the call and Excel is missing:
    the Apple Event route runs, and says why.
    """
    if not no_bubble_sizes(arguments):
        return False
    return True if excel_installed() else (NO_EXCEL_REFUSAL_NOTE, NO_EXCEL_NOTE)


def keeps_layout(arguments) -> bool:
    """A SmartArt edit that does not pick a layout.

    Layouts are picked from ppt_list_smartart_layouts, which lists the 162
    PowerPoint for Mac installs, numbered in its own order, with no deck open.
    Its VBA knows 159 of them, in another order, and none until a deck is
    open; so adding a SmartArt and changing its layout stay where the list
    is. Colour schemes and styles come in the same order on both sides.
    """
    return arguments.get("action") != "change_layout"


def template_layout(arguments) -> bool:
    """A layout change to a template's own layout: by name, from a slide, or
    in a named design.

    Apple Events set a slide's built-in layout type but not its custom
    layout (-1708 on 16.114); VBA's Slide.CustomLayout takes one.
    """
    if arguments.get("like_slide_index") is not None or arguments.get("design_index") is not None:
        return True
    name = arguments.get("layout_name")
    if not name:
        return False
    from ppt_com.slides import LAYOUT_NAME_MAP

    return name.lower().strip().replace(" ", "_") not in LAYOUT_NAME_MAP


def group_member(arguments) -> bool:
    """The text tool's target is inside a group.

    A ``"Group/Member"`` path is; so is a name that no top-level shape on the
    slide has, since the tools reach a group's member by its own name too. A
    top-level shape stays on the Apple Event route, which edits it in place
    already; only a member goes through the clipboard there. So does a call
    that sets a highlight: the Windows code for one needs pywin32 and
    ExecuteMso, neither of which the Mac has, and it would fail after the
    first write.
    """
    # Character spacing is TextFrame2's, which the add-in does not write out;
    # the Apple Event route says why a group's member cannot take it.
    if arguments.get("char_spacing") is not None:
        return False
    if arguments.get("highlight_color") is not None or any(
        isinstance(run, dict) and run.get("highlight_color") is not None
        for run in arguments.get("runs") or []
    ):
        return False
    target = arguments.get("shape_name_or_index")
    if not isinstance(target, str):
        return False
    if "/" in target:
        return True
    from backend import ppt

    try:
        names = ppt._get_pres_impl().slides[arguments["slide_index"]].shapes.name.get()
    except Exception:  # noqa: BLE001 - let the Apple Event route answer
        return False
    return target not in names


def layout_or_group_member(arguments) -> bool:
    """A custom layout's shape, or a group's member, as group_member says.

    A layout's shape with a highlight or char_spacing stays off the add-in:
    the Windows code writes the other font properties first and then fails on
    the highlight (pywin32, ExecuteMso) or on TextFrame2, which the add-in does
    not write out. The Apple Event route refuses that call before any write.
    """
    if arguments.get("layout_name") is not None:
        return (arguments.get("highlight_color") is None
                and arguments.get("char_spacing") is None)
    return group_member(arguments)


ROUTES = {
    # Refused on the Mac: nothing in the dictionary reaches them.
    ("ppt_com.advanced_ops", "_select_shapes_impl"): ALWAYS,
    ("ppt_com.advanced_ops", "_set_tag_impl"): ALWAYS,
    ("ppt_com.advanced_ops", "_get_tags_impl"): ALWAYS,
    ("ppt_com.advanced_ops", "_copy_animation_impl"): ALWAYS,
    ("ppt_com.animation", "_remove_animation_impl"): ALWAYS,
    ("ppt_com.tables", "_set_table_style_impl"): ALWAYS,
    # A custom layout has no name and no shapes in the dictionary.
    ("ppt_com.layouts", "_add_layout_impl"): ALWAYS,
    # Listed by Apple Events with no names, and a layout ppt_add_layout made
    # was not counted (2026-12-06: layout_count 0 after four were made).
    ("ppt_com.placeholders", "_list_layouts_impl"): ALWAYS,
    ("ppt_com.placeholders", "_list_designs_impl"): ALWAYS,
    # Through the clipboard on the Mac, which recreates the shape.
    ("ppt_com.charts", "_format_chart_impl"): ALWAYS,
    ("ppt_com.charts", "_format_chart_axis_impl"): ALWAYS,
    ("ppt_com.charts", "_set_chart_series_impl"): ALWAYS,
    ("ppt_com.charts", "_change_chart_type_impl"): ALWAYS,
    ("ppt_com.charts", "_get_chart_data_impl"): ALWAYS,
    ("ppt_com.charts", "_set_chart_data_impl"): chart_data_through_excel,
    ("ppt_com.freeform", "_get_shape_nodes_impl"): ALWAYS,
    ("ppt_com.freeform", "_set_node_editing_type_impl"): ALWAYS,
    ("ppt_com.freeform", "_set_node_position_impl"): ALWAYS,
    ("ppt_com.freeform", "_insert_node_impl"): ALWAYS,
    ("ppt_com.freeform", "_delete_node_impl"): ALWAYS,
    ("ppt_com.freeform", "_set_segment_type_impl"): ALWAYS,
    ("ppt_com.freeform", "_build_freeform_impl"): ALWAYS,
    ("ppt_com.groups", "_group_shapes_impl"): ALWAYS,
    ("ppt_com.groups", "_get_group_items_impl"): ALWAYS,
    ("ppt_com.slides", "_duplicate_slide_impl"): ALWAYS,
    # Modern comments, the only kind PowerPoint makes now, are not in the
    # dictionary: a slide's `comment` elements answer none of them, and
    # `make` is refused. VBA's Comments has them, with author and date.
    ("ppt_com.comments", "_add_comment_impl"): ALWAYS,
    ("ppt_com.comments", "_list_comments_impl"): ALWAYS,
    ("ppt_com.comments", "_delete_comment_impl"): ALWAYS,
    # Editing a SmartArt, but not changing its layout (see keeps_layout).
    ("ppt_com.smartart", "_modify_smartart_impl"): keeps_layout,
    ("ppt_com.slides", "_copy_slide_impl"): ALWAYS,
    # Through the clipboard on the Mac only for a group's member.
    ("ppt_com.text", "_copy_deck_impl"): ALWAYS,
    ("ppt_com.text", "_set_text_impl"): group_member,
    ("ppt_com.text", "_format_text_impl"): layout_or_group_member,
    # A template's own layout by name: the Mac reads names from the saved file
    # and pastes a slide on the layout; VBA finds the layout itself.
    ("ppt_com.slides", "_add_slide_impl"): given("layout_name"),
    # The same for an existing slide: a template's layout goes through VBA.
    ("ppt_com.slides", "_set_slide_layout_impl"): template_layout,
    # Arguments the Mac refuses; the rest of these tools' calls stay as they are.
    ("ppt_com.hyperlinks", "_add_hyperlink_impl"): given("screen_tip"),
    ("ppt_com.tables", "_add_table_row_impl"): given("position"),
    ("ppt_com.tables", "_add_table_column_impl"): given("position"),
    ("ppt_com.animation", "_add_animation_impl"): given("trigger_shape"),
    ("ppt_com.effects", "_set_reflection_impl"): reflection_details,
    ("ppt_com.effects", "_set_glow_impl"): text_target,
    ("ppt_com.formatting", "_set_shadow_impl"): text_target,
    ("ppt_com.text", "_set_textframe_impl"): shrink_to_fit,
    ("ppt_com.media", "_set_media_settings_impl"): media_levels,
    # A custom layout of the slide master: Apple Events answer no shapes for
    # one, so drawing on it takes VBA (ppt_com/layout_target.py).
    ("ppt_com.shapes", "_add_shape_impl"): given("layout_name"),
    ("ppt_com.shapes", "_add_textbox_impl"): given("layout_name"),
    ("ppt_com.shapes", "_add_picture_impl"): given("layout_name"),
    ("ppt_com.shapes", "_add_line_impl"): given("layout_name"),
    ("ppt_com.shapes", "_list_shapes_impl"): given("layout_name"),
    ("ppt_com.shapes", "_get_shape_info_impl"): given("layout_name"),
    ("ppt_com.shapes", "_update_many_impl"): given("layout_name"),
    # Alt text: Apple Events have none; VBA's AlternativeText is saved.
    ("ppt_com.shapes", "_update_shape_impl"): given("layout_name", "alt_text"),
    ("ppt_com.shapes", "_delete_shape_impl"): given("layout_name"),
    ("ppt_com.shapes", "_duplicate_shape_impl"): given("layout_name"),
    ("ppt_com.shapes", "_set_zorder_impl"): given("layout_name"),
    ("ppt_com.formatting", "_set_fill_impl"): given("layout_name"),
    ("ppt_com.formatting", "_set_line_impl"): given("layout_name"),
}

# Left on the Apple Event route, and why. MACOS_PORT.md says the same.
NOT_ROUTED = {
    "ppt_merge_shapes": "PowerPoint for Mac's VBA has no MergeShapes either",
    "ppt_execute_mso": "CommandBars.ExecuteMso and GetEnabledMso do not work in PowerPoint for Mac's VBA",
    "ppt_start_undo_entry": "PowerPoint for Mac's VBA has no StartNewUndoEntry",
    "ppt_set_window_state": "Application.WindowState changes nothing on the Mac",
    "ppt_add_chart": "PowerPoint for Mac's VBA has no AddChart2",
    "bubble sizes on ppt_set_chart_data": "through VBA the data goes through Excel, which writes names and values only",
    "ppt_list_smartart_layouts, ppt_add_smartart, changing a SmartArt's layout":
        "PowerPoint for Mac's VBA knows 159 layouts in its own order, and none with no deck open; "
        "the Mac's list holds 162, needs no deck, and numbers the layouts these take",
    "link_to_file on ppt_add_video / ppt_add_audio": "a linked file outside PowerPoint's container raises a macOS sandbox prompt",
}


def route_for(module_name, impl_name):
    return ROUTES.get((module_name, impl_name))
