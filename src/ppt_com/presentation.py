"""Presentation-level operations for PowerPoint COM automation.

Create, open, save, close, and query PowerPoint presentations.
"""

import glob as glob_mod
import logging
import os
from typing import Optional

from pydantic import BaseModel, Field, ConfigDict, model_validator

from utils.answers import to_json
from utils.offload import run_offloaded
from utils.color import int_to_hex
from backend import ppt, quit_if_ours
from utils.onedrive import resolve_local_path
from utils.com_wrapper import pywintypes
from utils import autosave, coauthoring
from ppt_com.constants import (
    msoTrue,
    msoFalse,
)
from ppt_com.save_formats import SAVE_FORMAT_MAP, save_format_key
from utils.units import (
    SLIDE_WIDTH_16_9,
    SLIDE_HEIGHT_16_9,
    SLIDE_WIDTH_4_3,
    SLIDE_HEIGHT_4_3,
)

logger = logging.getLogger(__name__)

# Mapping of preset names to (width, height) in points
SLIDE_SIZE_PRESETS = {
    "16:9": (SLIDE_WIDTH_16_9, SLIDE_HEIGHT_16_9),
    "4:3": (SLIDE_WIDTH_4_3, SLIDE_HEIGHT_4_3),
}


# ---------------------------------------------------------------------------
# Pydantic input models
# ---------------------------------------------------------------------------
class CreatePresentationInput(BaseModel):
    """Input for creating a new presentation."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    template_path: Optional[str] = Field(
        default=None,
        description=(
            "Absolute path to a PowerPoint template file (.potx, .potm, .pot). "
            "When provided, creates a new presentation based on this template, "
            "preserving all slides, layouts, themes, and custom data. "
            "Size parameters (preset, slide_width, slide_height) are ignored "
            "when a template is used."
        ),
    )
    slide_width: Optional[float] = Field(
        default=None,
        description=(
            "Slide width in points (72 points = 1 inch). "
            "Ignored if preset or template_path is provided."
        ),
    )
    slide_height: Optional[float] = Field(
        default=None,
        description=(
            "Slide height in points (72 points = 1 inch). "
            "Ignored if preset or template_path is provided."
        ),
    )
    preset: Optional[str] = Field(
        default=None,
        description=(
            "Slide size preset. Supported values: '16:9' (widescreen, 960x540 pt), "
            "'4:3' (standard, 720x540 pt). Overrides slide_width/slide_height. "
            "Ignored if template_path is provided."
        ),
    )
    activate: bool = Field(
        default=True,
        description=(
            "If true (default), the newly created presentation becomes the "
            "session target — subsequent tool calls operate on it regardless "
            "of which window the user clicks into. Set false to keep an "
            "existing session target."
        ),
    )


class OpenPresentationInput(BaseModel):
    """Input for opening an existing presentation."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    file_path: str = Field(
        ...,
        description=(
            "Full path to the presentation file (.pptx, .pptm, .ppt, .potx, etc.), "
            "or, on Windows, the https:// URL of a file in SharePoint or OneDrive "
            "(a direct URL or a sharing link). A deck opened from a sharing link "
            "is afterwards named by the full_name this tool returns."
        ),
    )
    read_only: bool = Field(
        default=False,
        description="If true, open in read-only mode.",
    )
    with_window: bool = Field(
        default=True,
        description="If true, open with a visible window. Set false for background processing.",
    )
    activate: bool = Field(
        default=True,
        description=(
            "If true (default), the opened presentation becomes the session "
            "target — subsequent tool calls operate on it regardless of which "
            "window the user clicks into. Set false to keep an existing "
            "session target."
        ),
    )


class SavePresentationInput(BaseModel):
    """Input for saving the active presentation."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    presentation_index: Optional[int] = Field(
        default=None,
        description=(
            "1-based index of the presentation to save. "
            "If omitted, saves the active presentation."
        ),
    )
    presentation_name: Optional[str] = Field(
        default=None,
        description=(
            "Name of the presentation (e.g. 'MySlides.pptx'). "
            "Alternative to presentation_index. If omitted, uses the active presentation."
        ),
    )


class SavePresentationAsInput(BaseModel):
    """Input for SaveAs operation."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    file_path: str = Field(
        ...,
        description="Target file path for saving.",
    )
    format: Optional[str] = Field(
        default=None,
        description=(
            "Output format: 'pptx', 'pptm', 'ppsx' (a slide show file), 'ppsm', "
            "'potx', 'potm', 'ppt', 'pps', 'pot', 'pdf', 'xps', 'odp', 'png', 'jpg', "
            "or 'default'. If omitted, the file's extension decides it (.ppsx writes "
            "a slide show file); an extension no format holds is refused. A format "
            "the extension contradicts (pptx into a .ppsx) is refused, since "
            "PowerPoint will not open the file."
        ),
    )
    presentation_index: Optional[int] = Field(
        default=None,
        description=(
            "1-based index of the presentation to save. "
            "If omitted, saves the active presentation."
        ),
    )
    presentation_name: Optional[str] = Field(
        default=None,
        description=(
            "Name of the presentation (e.g. 'MySlides.pptx'). "
            "Alternative to presentation_index. If omitted, uses the active presentation."
        ),
    )

    @model_validator(mode="after")
    def _format_matches_the_extension(self):
        save_format_key(self.file_path, self.format)
        return self


class ClosePresentationInput(BaseModel):
    """Input for closing a presentation."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    save_changes: bool = Field(
        default=False,
        description="If true, save the presentation before closing. If false, discard unsaved changes.",
    )
    presentation_index: Optional[int] = Field(
        default=None,
        description=(
            "1-based index of the presentation to close. "
            "If omitted, closes the active presentation."
        ),
    )
    presentation_name: Optional[str] = Field(
        default=None,
        description=(
            "Name of the presentation (e.g. 'MySlides.pptx'). "
            "Alternative to presentation_index. If omitted, uses the active presentation."
        ),
    )
    keep_powerpoint_open: bool = Field(
        default=False,
        description=(
            "When this closes the last presentation of a PowerPoint this server "
            "started, PowerPoint is quit, so no empty window is left behind. "
            "Set true to keep it running, e.g. to open another deck straight "
            "away. A PowerPoint the user started is never quit."
        ),
    )


class GetPresentationInfoInput(BaseModel):
    """Input for getting presentation info."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    presentation_index: Optional[int] = Field(
        default=None,
        description=(
            "1-based index of the presentation to query. "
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


class ActivatePresentationInput(BaseModel):
    """Input for activating a specific presentation as the MCP target."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    presentation_index: Optional[int] = Field(
        default=None,
        description=(
            "1-based index of the presentation to activate. "
            "Use ppt_list_presentations to see available indices."
        ),
    )
    presentation_name: Optional[str] = Field(
        default=None,
        description=(
            "File name of the presentation to activate (e.g. 'demo.pptx'). "
            "Alternative to presentation_index."
        ),
    )


class ListTemplatesInput(BaseModel):
    """Input for listing available PowerPoint templates."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    templates_dir: Optional[str] = Field(
        default=None,
        description=(
            "Directory to scan for template files (.potx, .potm). "
            "If omitted, auto-detects the personal templates folder."
        ),
    )


# ---------------------------------------------------------------------------
# Helper to resolve a presentation by index or active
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
def _create_presentation_impl(
    template_path: Optional[str],
    slide_width: Optional[float],
    slide_height: Optional[float],
    preset: Optional[str],
    activate: bool,
) -> dict:
    # Creating a new presentation legitimately needs PowerPoint, so launch it
    # if it isn't already running.
    app = ppt._get_app_impl(allow_launch=True)
    # The user just asked to create a deck — make sure it's actually visible
    # to them, even if PowerPoint was running hidden.
    if not app.Visible:
        app.Visible = True

    if template_path:
        # Create from template using Open + Untitled=msoTrue
        abs_path = os.path.abspath(template_path)
        if not os.path.exists(abs_path):
            raise FileNotFoundError(f"Template not found: {abs_path}")

        # Positional args: FileName, ReadOnly, Untitled, WithWindow
        pres = app.Presentations.Open(abs_path, 0, -1, -1)
    else:
        # Create blank presentation (existing behavior)
        pres = app.Presentations.Add()

        # Apply preset if specified
        if preset:
            preset_key = preset.strip()
            if preset_key not in SLIDE_SIZE_PRESETS:
                raise ValueError(
                    f"Unknown preset '{preset}'. Supported: {list(SLIDE_SIZE_PRESETS.keys())}"
                )
            w, h = SLIDE_SIZE_PRESETS[preset_key]
            pres.PageSetup.SlideWidth = w
            pres.PageSetup.SlideHeight = h
        elif slide_width is not None and slide_height is not None:
            pres.PageSetup.SlideWidth = slide_width
            pres.PageSetup.SlideHeight = slide_height

    template_name = ""
    try:
        template_name = pres.TemplateName
    except Exception:
        pass

    # Find the 1-based index of the newly created presentation
    pres_index = None
    for i in range(1, app.Presentations.Count + 1):
        if app.Presentations(i).Name == pres.Name:
            pres_index = i
            break

    if activate:
        try:
            pres.Windows(1).Activate()
        except Exception as e:
            logger.warning("Could not activate new presentation window: %s", e)
        ppt._target_pres_full_name = pres.FullName

    return {
        "success": True,
        "presentation_index": pres_index,
        "name": pres.Name,
        "slides_count": pres.Slides.Count,
        "slide_width": pres.PageSetup.SlideWidth,
        "slide_height": pres.PageSetup.SlideHeight,
        "template_name": template_name,
        "activated": activate,
    }


def _is_url(file_path: str) -> bool:
    return file_path.strip().lower().startswith(("http://", "https://"))


def _open_presentation_impl(
    file_path: str,
    read_only: bool,
    with_window: bool,
    activate: bool,
) -> dict:
    # A SharePoint or OneDrive URL is not a path os can check; PowerPoint opens
    # it directly and reports its own error when the URL is wrong.
    if _is_url(file_path):
        file_path = file_path.strip()
    elif not os.path.exists(file_path):
        raise FileNotFoundError(f"File not found: {file_path}")

    # Opening a file legitimately needs PowerPoint, so launch it if not running.
    app = ppt._get_app_impl(allow_launch=True)
    # The user just asked to open a deck — make sure it's actually visible
    # to them, even if PowerPoint was running hidden. Skip this when the
    # caller explicitly requested with_window=False (headless automation).
    if with_window and not app.Visible:
        app.Visible = True
    pres = app.Presentations.Open(
        FileName=file_path,
        ReadOnly=msoTrue if read_only else msoFalse,
        Untitled=msoFalse,
        WithWindow=msoTrue if with_window else msoFalse,
    )

    # Find the 1-based index of the opened presentation
    pres_index = None
    for i in range(1, app.Presentations.Count + 1):
        if app.Presentations(i).Name == pres.Name:
            pres_index = i
            break

    if activate and with_window:
        try:
            pres.Windows(1).Activate()
        except Exception as e:
            logger.warning("Could not activate opened presentation window: %s", e)
        ppt._target_pres_full_name = pres.FullName
    elif activate and not with_window:
        # Headless open — no window to activate but still set the session
        # target so subsequent tool calls land on this deck.
        ppt._target_pres_full_name = pres.FullName

    return {
        "success": True,
        "presentation_index": pres_index,
        "name": pres.Name,
        "full_name": pres.FullName,
        "slides_count": pres.Slides.Count,
        "read_only": int(pres.ReadOnly) == -1,  # msoTrue=-1; bool() misidentifies msoCTrue(1)
        "activated": activate,
        **autosave.autosave_field(pres),
        **_coauthoring_field(pres),
    }


def _coauthoring_field(pres) -> dict:
    """{"coauthoring": state} for a deck on a server, {} otherwise."""
    try:
        state = coauthoring.status(pres, with_count=True)
    except Exception:
        return {}
    return {coauthoring.FIELD: state} if state is not None else {}


def _save_presentation_impl(
    presentation_index: Optional[int],
    presentation_name: Optional[str],
) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(
        app, presentation_index=presentation_index, presentation_name=presentation_name
    )
    # Saving is how PowerPoint takes in what co-authors have saved; see
    # utils/coauthoring.py for what a save then reports.
    pending = coauthoring.on_server(pres) and bool(pres.Coauthoring.PendingUpdates)
    pres.Save()
    result = {
        "success": True,
        "name": pres.Name,
        "saved": bool(pres.Saved),
    }
    if coauthoring.on_server(pres):
        result[coauthoring.FIELD] = coauthoring.after_save(pres, pending)
    return result


def _save_presentation_as_impl(
    file_path: str,
    format: Optional[str],
    presentation_index: Optional[int],
    presentation_name: Optional[str],
) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(
        app, presentation_index=presentation_index, presentation_name=presentation_name
    )

    kwargs = {"FileName": file_path}
    # The format is named whenever the extension says it, so a .ppsx holds a
    # slide show file rather than whatever PowerPoint's default is.
    fmt_key = save_format_key(file_path, format)
    if fmt_key is not None:
        kwargs["FileFormat"] = SAVE_FORMAT_MAP[fmt_key]

    pres.SaveAs(**kwargs)
    return {
        "success": True,
        "name": pres.Name,
        "full_name": pres.FullName,
    }


def _close_presentation_impl(
    save_changes: bool,
    presentation_index: Optional[int],
    presentation_name: Optional[str],
    keep_powerpoint_open: bool = False,
) -> dict:
    app = ppt._get_app_impl()
    # A deck in Protected View is not in Presentations, so it is found by
    # its window, when no ordinary deck has the name.
    window = None
    if presentation_name is not None and presentation_index is None:
        if not any(app.Presentations(i).Name == presentation_name
                   for i in range(1, app.Presentations.Count + 1)):
            window = _protected_view_named(app, presentation_name)
    if window is not None:
        pres = window.Presentation
    else:
        pres = _resolve_presentation(
            app, presentation_index=presentation_index, presentation_name=presentation_name
        )
        window = _protected_view_window(app, pres)
    name = pres.Name

    if window is not None:
        # Read-only: it takes neither a save nor being marked as saved, and
        # it is closed through its window.
        if save_changes:
            raise ValueError(
                f"'{name}' is open in Protected View, which is read-only, so it "
                "cannot be saved. Close it with save_changes=false, or choose "
                "Enable Editing in PowerPoint first."
            )
        window.Close()
    else:
        if save_changes:
            pres.Save()
        else:
            # Suppress "save changes?" dialog
            pres.Saved = True
        pres.Close()
    result = {"success": True, "closed": name}
    if not keep_powerpoint_open and _nothing_is_open(app):
        result.update(quit_if_ours(lambda: app.Quit()))
    return result


def protected_view_windows(app):
    """Every Protected View window. A PowerPoint without the collection has
    none; any other failure to read them is raised, not taken for none."""
    try:
        windows = app.ProtectedViewWindows
    except AttributeError:
        return []
    return [windows(i) for i in range(1, windows.Count + 1)]


def _protected_view_named(app, name):
    """The Protected View window showing the deck ``name`` (file name or full
    name), or None."""
    for window in protected_view_windows(app):
        try:
            deck = window.Presentation
            if name in (deck.Name, deck.FullName):
                return window
        except Exception:  # noqa: BLE001 - a window closing as it is read
            continue
    return None


def _protected_view_window(app, pres):
    """The Protected View window ``pres`` is shown in, or None."""
    try:
        path = pres.FullName
        for i in range(1, app.ProtectedViewWindows.Count + 1):
            window = app.ProtectedViewWindows(i)
            if window.Presentation.FullName == path:
                return window
    except Exception:  # noqa: BLE001 - no such window to be found: close as usual
        return None
    return None


def _nothing_is_open(app) -> bool:
    """No presentation and no Protected View window is open.

    A file the user is reading in Protected View is not in ``Presentations``,
    and quitting PowerPoint would close it.
    """
    if app.Presentations.Count != 0:
        return False
    try:
        return app.ProtectedViewWindows.Count == 0
    except Exception:  # noqa: BLE001 - cannot tell, so leave PowerPoint running
        return False


def _get_presentation_info_impl(
    presentation_index: Optional[int],
    presentation_name: Optional[str],
) -> dict:
    app = ppt._get_app_impl()
    pres = _resolve_presentation(
        app, presentation_index=presentation_index, presentation_name=presentation_name
    )
    page = pres.PageSetup

    template_name = ""
    try:
        template_name = pres.TemplateName
    except Exception:
        pass

    # Fonts: title/body, Latin/East Asian from theme font scheme
    fonts = {
        "title_latin": None,
        "title_east_asian": None,
        "body_latin": None,
        "body_east_asian": None,
    }
    try:
        try:
            font_scheme = pres.Designs(1).SlideMaster.Theme.ThemeFontScheme
        except Exception:
            font_scheme = pres.SlideMaster.Theme.ThemeFontScheme

        def _clean_font(name):
            if name and name.startswith("+"):
                return None
            return name or None

        fonts["body_latin"] = _clean_font(font_scheme.MinorFont(1).Name)
        fonts["body_east_asian"] = _clean_font(font_scheme.MinorFont(3).Name)
        fonts["title_latin"] = _clean_font(font_scheme.MajorFont(1).Name)
        fonts["title_east_asian"] = _clean_font(font_scheme.MajorFont(3).Name)
    except Exception:
        pass

    # Accent colors: accent1–accent6 from theme color scheme (indices 5–10)
    accent_colors = {
        "accent1": None,
        "accent2": None,
        "accent3": None,
        "accent4": None,
        "accent5": None,
        "accent6": None,
    }
    try:
        color_scheme = pres.SlideMaster.Theme.ThemeColorScheme
        accent_keys = ["accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]
        for i, key in enumerate(accent_keys, start=5):
            try:
                rgb_int = color_scheme(i).RGB
                accent_colors[key] = int_to_hex(int(rgb_int))
            except Exception:
                pass
    except Exception:
        pass

    full_name = pres.FullName
    local_path = resolve_local_path(full_name)
    local_dir = os.path.dirname(local_path) if local_path else None

    return {
        "name": pres.Name,
        "full_name": full_name,
        "local_path": local_path,
        "local_dir": local_dir,
        "path": pres.Path,
        "slides_count": pres.Slides.Count,
        "read_only": int(pres.ReadOnly) == -1,  # msoTrue=-1; bool() misidentifies msoCTrue(1)
        **autosave.save_state(pres),
        "slide_width": page.SlideWidth,
        "slide_height": page.SlideHeight,
        "slide_width_inches": round(page.SlideWidth / 72.0, 3),
        "slide_height_inches": round(page.SlideHeight / 72.0, 3),
        "first_slide_number": page.FirstSlideNumber,
        "template_name": template_name,
        "fonts": fonts,
        "accent_colors": accent_colors,
        **_coauthoring_field(pres),
    }


def _get_default_templates_dir() -> Optional[str]:
    """Resolve the default personal templates folder.

    Priority:
    1. Registry: HKCU\\Software\\Microsoft\\Office\\16.0\\PowerPoint\\Options → PersonalTemplates
    2. Fallback: check common paths and return the first that exists
    3. Return None if no directory is found
    """
    # 1. Try registry. Imported lazily so this module stays importable on
    # macOS, which has no registry and reaches the fallback below instead.
    try:
        import winreg

        key = winreg.OpenKey(
            winreg.HKEY_CURRENT_USER,
            r"Software\Microsoft\Office\16.0\PowerPoint\Options",
        )
        path, _ = winreg.QueryValueEx(key, "PersonalTemplates")
        winreg.CloseKey(key)
        if path and os.path.isdir(path):
            return path
    except (ImportError, FileNotFoundError, OSError):
        pass

    # 2. Fallback: check common paths in order
    user_profile = os.environ.get("USERPROFILE", "")
    candidates = [
        os.path.join(user_profile, "OneDrive", "ドキュメント", "Office のカスタム テンプレート"),
        os.path.join(user_profile, "Documents", "Custom Office Templates"),
        os.path.join(user_profile, "Documents", "Office のカスタム テンプレート"),
    ]
    for candidate in candidates:
        if os.path.isdir(candidate):
            return candidate

    # 3. None found
    return None


def _activate_presentation_impl(
    presentation_index: Optional[int],
    presentation_name: Optional[str],
) -> dict:
    if presentation_index is None and presentation_name is None:
        raise ValueError(
            "Specify either presentation_index or presentation_name."
        )
    if presentation_index is not None and presentation_name is not None:
        raise ValueError(
            "Specify either presentation_index or presentation_name, not both."
        )
    name_or_index = presentation_index if presentation_index is not None else presentation_name
    return ppt._set_target_pres_impl(name_or_index)


def _list_templates_impl(templates_dir: Optional[str]) -> dict:
    """List PowerPoint template files (.potx, .potm) in a directory.

    This function does NOT require COM access.
    """
    if templates_dir is None:
        templates_dir = _get_default_templates_dir()

    if templates_dir is None:
        return {
            "templates_dir": None,
            "count": 0,
            "templates": [],
            "error": "Could not find a templates directory. Specify templates_dir explicitly.",
        }

    if not os.path.isdir(templates_dir):
        return {
            "templates_dir": templates_dir,
            "count": 0,
            "templates": [],
            "error": f"Directory not found: {templates_dir}",
        }

    templates = []
    for ext in ("*.potx", "*.potm"):
        pattern = os.path.join(templates_dir, ext)
        for filepath in glob_mod.glob(pattern):
            templates.append({
                "name": os.path.splitext(os.path.basename(filepath))[0],
                "file_name": os.path.basename(filepath),
                "file_path": os.path.abspath(filepath),
            })

    templates.sort(key=lambda t: t["name"])
    return {
        "templates_dir": templates_dir,
        "count": len(templates),
        "templates": templates,
    }


# ---------------------------------------------------------------------------
# MCP tool functions (return JSON strings)
# ---------------------------------------------------------------------------
def create_presentation(params: CreatePresentationInput) -> str:
    """Create a new presentation, optionally from a template."""
    try:
        result = ppt.execute(
            _create_presentation_impl,
            params.template_path,
            params.slide_width,
            params.slide_height,
            params.preset,
            params.activate,
        )
        return to_json(result)
    except Exception as e:
        return to_json({"error": str(e)})


def open_presentation(params: OpenPresentationInput) -> str:
    """Open an existing presentation file."""
    try:
        result = ppt.execute(
            _open_presentation_impl,
            params.file_path,
            params.read_only,
            params.with_window,
            params.activate,
        )
        return to_json(result)
    except Exception as e:
        if _is_url(params.file_path) and isinstance(e, pywintypes.com_error):
            # PowerPoint's own error for a URL it cannot open is a bare E_FAIL
            # with no description, which says nothing about what went wrong.
            # Anything else (a timeout, PowerPoint busy or missing) is not
            # about the URL and is reported as it is.
            return to_json({"error": (
                f"PowerPoint could not open {params.file_path}. Check that the "
                "URL is right and that PowerPoint is signed in to an account "
                f"that can open it. ({e})"
            )})
        return to_json({"error": str(e)})


def save_presentation(params: SavePresentationInput) -> str:
    """Save the active or specified presentation."""
    try:
        result = ppt.execute(
            _save_presentation_impl,
            params.presentation_index,
            params.presentation_name,
        )
        return to_json(result)
    except Exception as e:
        return to_json({"error": str(e)})


def save_presentation_as(params: SavePresentationAsInput) -> str:
    """Save a presentation with a new name and/or format."""
    try:
        result = ppt.execute(
            _save_presentation_as_impl,
            params.file_path,
            params.format,
            params.presentation_index,
            params.presentation_name,
        )
        return to_json(result)
    except Exception as e:
        return to_json({"error": str(e)})


def close_presentation(params: ClosePresentationInput) -> str:
    """Close a presentation, optionally saving first."""
    try:
        result = ppt.execute(
            _close_presentation_impl,
            params.save_changes,
            params.presentation_index,
            params.presentation_name,
            params.keep_powerpoint_open,
        )
        return to_json(result)
    except Exception as e:
        return to_json({"error": str(e)})


def get_presentation_info(params: GetPresentationInfoInput) -> str:
    """Get detailed info about a presentation."""
    try:
        result = ppt.execute(
            _get_presentation_info_impl,
            params.presentation_index,
            params.presentation_name,
        )
        return to_json(result)
    except Exception as e:
        return to_json({"error": str(e)})


def activate_presentation(params: ActivatePresentationInput) -> str:
    """Activate a presentation as the MCP session target."""
    try:
        result = ppt.execute(
            _activate_presentation_impl,
            params.presentation_index,
            params.presentation_name,
        )
        return to_json(result)
    except Exception as e:
        return to_json({"error": str(e)})


def list_templates(params: ListTemplatesInput) -> str:
    """List available PowerPoint template files."""
    try:
        result = _list_templates_impl(params.templates_dir)
        return to_json(result)
    except Exception as e:
        return to_json({"error": str(e)})


# ---------------------------------------------------------------------------
# Tool registration
# ---------------------------------------------------------------------------
def register_tools(mcp):
    """Register all presentation tools with the MCP server."""

    @mcp.tool(
        name="ppt_create_presentation",
        annotations={
            "title": "Create Presentation",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_create_presentation(params: CreatePresentationInput) -> str:
        """Create a new PowerPoint presentation.

        Optionally create from a template file (.potx, .potm) by providing
        template_path. This preserves all slides, layouts, themes, and
        custom data from the template (like double-clicking a .potx file).

        For blank presentations, set slide dimensions via a preset ('16:9'
        or '4:3') or explicit width/height in points (72 pt = 1 inch).
        Size parameters are ignored when a template is used.

        By default the newly created presentation becomes the MCP session
        target, so subsequent tool calls operate on it even if the user
        clicks into another window. Pass `activate=false` to keep the
        existing target.
        """
        return await run_offloaded(create_presentation, params)

    @mcp.tool(
        name="ppt_open_presentation",
        annotations={
            "title": "Open Presentation",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": True,
        },
    )
    async def tool_open_presentation(params: OpenPresentationInput) -> str:
        """Open an existing PowerPoint file.

        Supports .pptx, .pptm, .ppt, .potx, .ppsx and other PowerPoint formats.
        Set read_only=true to prevent accidental edits.
        Set with_window=false for background processing.

        By default the opened presentation becomes the MCP session target,
        so subsequent tool calls operate on it even if the user clicks into
        another window. Pass `activate=false` to keep the existing target.
        """
        return await run_offloaded(open_presentation, params)

    @mcp.tool(
        name="ppt_save_presentation",
        annotations={
            "title": "Save Presentation",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": True,
        },
    )
    async def tool_save_presentation(params: SavePresentationInput) -> str:
        """Save the active or specified presentation to its current file.

        This overwrites the existing file. Use ppt_save_presentation_as to
        save to a new location or format.

        For a file on a server that others edit, saving also merges the
        changes they have saved (result field coauthoring).
        """
        return await run_offloaded(save_presentation, params)

    @mcp.tool(
        name="ppt_save_presentation_as",
        annotations={
            "title": "Save Presentation As",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": False,
            "openWorldHint": True,
        },
    )
    async def tool_save_presentation_as(params: SavePresentationAsInput) -> str:
        """Save a presentation to a new file path and/or format.

        Supported formats: 'pptx', 'pdf', 'png', 'jpg', 'default'.
        Note: SaveAs changes the presentation's name to the new path. On macOS
        a path outside PowerPoint's container cannot be held open, so the deck
        stays in the container and the given path receives a copy that later
        saves refresh; the result says so and names it in `also_copied_to`.
        For image formats (png/jpg), a folder of individual slide images is created.
        """
        return await run_offloaded(save_presentation_as, params)

    @mcp.tool(
        name="ppt_close_presentation",
        annotations={
            "title": "Close Presentation",
            "readOnlyHint": False,
            "destructiveHint": True,
            "idempotentHint": False,
            "openWorldHint": False,
        },
    )
    async def tool_close_presentation(params: ClosePresentationInput) -> str:
        """Close a presentation.

        Set save_changes=true to save before closing.
        If save_changes=false (default), unsaved changes are discarded without
        prompting the user.

        Closing the last presentation of a PowerPoint this server started
        quits PowerPoint too; keep_powerpoint_open=true keeps it running.

        On Windows a file open in Protected View is closed by its
        presentation_name (file name or full name), without saving.
        """
        return await run_offloaded(close_presentation, params)

    @mcp.tool(
        name="ppt_get_presentation_info",
        annotations={
            "title": "Get Presentation Info",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_get_presentation_info(
        params: GetPresentationInfoInput,
    ) -> str:
        """Get detailed information about a presentation.

        Returns name, file path, local_path (resolved from OneDrive URL),
        local_dir (directory of local_path), slide count, dimensions,
        save status, template name, default fonts (title/body,
        Latin/East Asian), and accent colors (accent1–accent6).
        """
        return await run_offloaded(get_presentation_info, params)

    @mcp.tool(
        name="ppt_activate_presentation",
        annotations={
            "title": "Activate Presentation",
            "readOnlyHint": False,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_activate_presentation(params: ActivatePresentationInput) -> str:
        """Set the target presentation for all subsequent MCP tool calls.

        Once activated, every tool (ppt_add_shape, ppt_set_text, ppt_add_slide,
        etc.) will operate on this presentation — regardless of which window is
        currently active in PowerPoint.

        Call this once at the start of a session, or whenever you need to switch
        to a different presentation. Use ppt_list_presentations to see available
        names and indices.

        Returns the name, full path, and 1-based index of the activated presentation.
        """
        return await run_offloaded(activate_presentation, params)

    @mcp.tool(
        name="ppt_list_templates",
        annotations={
            "title": "List Templates",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": True,
        },
    )
    async def tool_list_templates(params: ListTemplatesInput) -> str:
        """List available PowerPoint template files (.potx, .potm).

        Scans the personal templates folder (auto-detected) or a
        specified directory. Returns template names, file names, and
        absolute paths. Use a returned file_path with
        ppt_create_presentation's template_path to create from a template.
        """
        return await run_offloaded(list_templates, params)


# ---------------------------------------------------------------------------
# macOS
# ---------------------------------------------------------------------------
# The implementations above walk COM. Their Apple Event counterparts have the
# same names and signatures, so on macOS they simply take their place; nothing
# else in this module changes.
from backend import IS_MACOS, use_mac_impls  # noqa: E402

if IS_MACOS:  # pragma: no cover - platform specific
    from ppt_mac import presentation as _mac_presentation

    use_mac_impls(globals(), _mac_presentation)
