"""The format ppt_save_presentation_as writes, shared by both platforms.

A file's extension says what is in it, and PowerPoint believes it: a deck
written in the .pptx format under a .ppsx name is refused when it is opened
("the file's extension has been changed", PowerPoint for Mac 16.115.3,
2026-12-13). PowerPoint for Mac's save as writes the format it is told and
nothing else, so the format is worked out here from the extension when none is
given, and a format that disagrees with the extension is refused before
PowerPoint is touched.

Kept apart from ppt_com/presentation.py so ppt_mac/presentation.py can import
it: that module imports the Mac one from its own last line.
"""

import os
from typing import Optional

from ppt_com.constants import (
    ppSaveAsDefault,
    ppSaveAsJPG,
    ppSaveAsOpenDocumentPresentation,
    ppSaveAsOpenXMLPresentation,
    ppSaveAsOpenXMLPresentationMacroEnabled,
    ppSaveAsOpenXMLShow,
    ppSaveAsOpenXMLShowMacroEnabled,
    ppSaveAsOpenXMLTemplate,
    ppSaveAsOpenXMLTemplateMacroEnabled,
    ppSaveAsPDF,
    ppSaveAsPNG,
    ppSaveAsPresentation,
    ppSaveAsShow,
    ppSaveAsTemplate,
    ppSaveAsXPS,
)

#: Format names ppt_save_presentation_as takes, and their PpSaveAsFileType.
SAVE_FORMAT_MAP = {
    "pptx": ppSaveAsOpenXMLPresentation,
    "pptm": ppSaveAsOpenXMLPresentationMacroEnabled,
    "ppsx": ppSaveAsOpenXMLShow,
    "ppsm": ppSaveAsOpenXMLShowMacroEnabled,
    "potx": ppSaveAsOpenXMLTemplate,
    "potm": ppSaveAsOpenXMLTemplateMacroEnabled,
    "ppt": ppSaveAsPresentation,
    "pps": ppSaveAsShow,
    "pot": ppSaveAsTemplate,
    "pdf": ppSaveAsPDF,
    "xps": ppSaveAsXPS,
    "odp": ppSaveAsOpenDocumentPresentation,
    "png": ppSaveAsPNG,
    "jpg": ppSaveAsJPG,
    "default": ppSaveAsDefault,
}

#: The format each extension holds.
EXTENSION_FORMATS = {f".{name}": name for name in SAVE_FORMAT_MAP if name != "default"}
EXTENSION_FORMATS[".jpeg"] = "jpg"


def save_format_key(file_path: str, format: Optional[str]) -> Optional[str]:
    """The SAVE_FORMAT_MAP key a save as of ``file_path`` writes, or None for
    a path with no extension and no format (PowerPoint's own default).

    Raises ValueError for a format not in the map, an extension no format
    holds, or a format the extension contradicts.
    """
    extension = os.path.splitext(file_path)[1].lower()
    held = EXTENSION_FORMATS.get(extension)
    if format:
        key = format.lower().strip()
        if key not in SAVE_FORMAT_MAP:
            raise ValueError(
                f"Unknown format '{format}'. Supported: {list(SAVE_FORMAT_MAP)}")
        if key != "default" and held is not None and held != key:
            raise ValueError(
                f"format '{key}' and the extension of {file_path} disagree: a "
                f"{extension} file holds the {held} format, and PowerPoint refuses "
                f"to open one written as {key}. Leave format out to write {held}, "
                f"or name the file .{key}.")
        return key
    if not extension:
        return None
    if held is None:
        raise ValueError(
            f"No format is known for the extension {extension} of {file_path}. "
            f"Use one of {sorted(EXTENSION_FORMATS)}, or give format.")
    return held
