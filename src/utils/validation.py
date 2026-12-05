"""Shared validation helpers for MCP tool functions."""

# An instruction rather than a preference, and no longer than it has to be.
#
# "Below the recommended minimum" was read as a note and argued with: callers
# shrink text to make a layout fit, then answer the warning by saying the size
# was deliberate. "You should" says what to do instead.
#
# Length matters. This fires once per undersized write and a deck can draw it
# dozens of times, so the sizing table stays in the server instructions rather
# than being repeated here.
#
# The floor is 12 pt, not 16. A 16 pt floor told callers to set notes, labels
# and sources as large as body text, and with body text pushed to 20 pt and
# up, slides came out as a few oversized lines floating in empty space. Notes
# beside a diagram are 12 to 14 pt in professionally made decks; a source line
# is 10. Below 12 only a source or footnote belongs, so the warning says that.
FONT_SIZE_WARNING = (
    "Warning: font_size {size}pt is too small for anything but a source or a "
    "footnote. You should use 16pt or more for body text and 12pt or more for notes."
)


def font_size_warning(font_size: float | None) -> str | None:
    """Return a warning string if font_size is too small, else None."""
    if font_size is not None and font_size < 12:
        return FONT_SIZE_WARNING.format(size=font_size)
    return None
