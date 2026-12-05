# Tools

ppt-mcp has <!--tools-->159<!--/tools--> tools in <!--categories-->27<!--/categories--> categories. Each tool's own description, which your client shows, says what it takes. On macOS some tools work differently or refuse: [MACOS_PORT.md](MACOS_PORT.md) lists them. There, a call that PowerPoint for Mac's VBA add-in would have taken but that ran without it, because `PPT_MAC_VBA=off` or because the add-in could not be loaded, says so: a refusal carries a `hint` naming the reason, and a shape that had to be recreated gets a warning that the add-in would have edited it in place.

| Category | Tools | Description |
|----------|------:|-------------|
| **App** | 5 | Connect to PowerPoint, app info, active window, window state (on macOS, normal and maximized on the front deck's window; minimized is refused), list presentations |
| **Presentation** | 8 | Create (with templates), open (a local file, or on Windows a SharePoint or OneDrive URL), save, close (quitting a PowerPoint the server started once its last deck is closed, and saying so, or saying it is still shutting down), info, activate target, list templates. A `presentation_name` matches a deck's current name first, then its full name, so on Windows a new deck can still be named as it was created after its name has followed its first title |
| **Slides** | 11 | Add (a `design_index` looks `layout_name` up by name in that design, so a friendly name there must be the design's own name), change the layout of existing slides in place (keeping their content, read back, and naming a filled placeholder the new layout has no place for; a `design_index` looks the name up in that design, even a built-in name; on macOS a template's own layout or a `design_index` needs the VBA add-in, and the built-in layouts work without it), delete (bulk), duplicate (positional/multi), move (bulk), copy (cross-presentation), list, info, notes, navigation |
| **Shapes** | 10 | Add shapes (turned with `rotation` as they are made, read back) / textboxes (keeping the height they are given with `auto_size` "none") / pictures / lines (with z-order placement, including behind the text), list, info (position, fill, line, text frame), update (one shape, a set, or the whole slide, absolute or by offset), delete, z-order |
| **Text** | 10 | Set text (whole frame, one span keeping its formatting, or as runs), get text (with measurement and overflow), format one span or many in a batch (including the space between characters; a span given a size stands on the text's baseline instead of being centred on the line), paragraph format (line spacing as a multiple or as an exact height in points, which keeps a line in place when a number in it is enlarged), bullets (a plain bullet is drawn in Arial at 1.2 so it can be seen, and the gap from the bullet to the text can be set), find/replace (optionally inside groups, whole words including phrases with spaces), textframe, extract all text as Markdown (read from a temporary copy of the deck where it can be, which on a long deck is many times faster and leaves the deck as it was; spaces at the edge of a bold or italic run are written outside its markers, so the Markdown renders), typography check |
| **Placeholders** | 6 | List, get, set placeholder content |
| **Formatting** | 3 | Fill, line, shadow (on the shape or on its text) |
| **Tables** | 13 | Add tables, get/set cells, batch set data, merge/split cells, add/delete rows/columns, styles, layout, borders |
| **Export** | 4 | PDF, images, slide preview (a preview that fails answers `error` with the reason, as every tool does), clipboard copy |
| **Slideshow** | 6 | Start, stop, next, previous, go to slide, status |
| **Charts** | 7 | Add charts (on Windows, all but a few rarer types such as 3-D area, cone and stock without starting Excel), set/get data (on Windows, setting it swaps in a copy of the chart under a new shape id without starting Excel where it can, its animations, the animations it starts and the connectors on it handed over, then reads the chart back, and data that did not land is an error while a label Excel read differently is a warning; a scatter or bubble chart takes its x values from the categories, and every bubble series needs its `sizes`; a bubble chart that would have to go through Excel, which drops them, is refused; on macOS the data goes through Excel, and on a Mac without Excel it is written into the chart's XML instead, which recreates the chart under a new id without its animations, and the answer says so), format, format axis, series (colour, line weight, data labels and their size), change type |
| **Animation** | 6 | Transitions, add/list/update/remove/clear animations (entrance, exit, emphasis, motion path, interactive sequences) |
| **Themes** | 4 | Apply themes, get/set theme colors, headers/footers |
| **Groups** | 3 | Group, ungroup, get group items |
| **Connectors** | 2 | Add, format |
| **Hyperlinks** | 3 | Add, get, remove |
| **Sections** | 3 | Add, list, manage |
| **Properties** | 2 | Set/get presentation metadata |
| **Media** | 3 | Video, audio, media settings (on macOS, trimming with `start_point` and `end_point` goes through the VBA add-in, and is refused without it) |
| **SmartArt** | 3 | Add, modify, list layouts |
| **Edit Operations** | 6 | Undo and redo (on the target presentation), copy shapes/formatting between slides |
| **Layout** | 8 | Align, distribute, slide size, background, flip, merge shapes, layout check (including an arrowhead drawn on or against the shape it points at, and slips of typing: a word twice, two spaces, a space before a comma or full stop; a link whose words say nothing on their own; text in a language Office has no spelling dictionary for) |
| **Effects** | 3 | Glow and reflection (on the shape or on its text), soft edge |
| **Comments** | 3 | Add (the answer gives who PowerPoint signed it as, the signed-in Office user, and where it placed it; on macOS, through the VBA add-in, it belongs to the slide rather than a point on it), list (each comment's date is local time, with no zone), delete |
| **Advanced** | 19 | Tags, fonts (list the deck's or this computer's, set defaults, bulk replace), crop, picture format, shape export, visibility, selection, view, animation copy, picture from URL, SVG icons, icon search, aspect ratio lock, batch apply, default shape style |
| **Freeform** | 7 | Build freeform paths, get/set node positions, insert/delete nodes, node editing type, segment type |
| **Skills** | 1 | Read the guides the server ships (slide design, storylines), for a client that does not list MCP skills; they are also served as `skill://` resources and, on mcp 2.x, through the Skills extension |
| | **159** | |
