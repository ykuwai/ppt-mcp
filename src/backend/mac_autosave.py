"""Which open decks AutoSave is on for, on macOS.

PowerPoint for Mac's scripting dictionary has no word for AutoSave (16.97), but
its VBA answers ``Presentation.AutoSaveOn``, so it is read through the add-in,
in 5 to 10 ms once the add-in is loaded. Without the add-in it is not known,
and the deck is answered as if AutoSave were off: a deck on a server can have
it switched off, so its address alone does not say.
"""

import logging

from backend import vba
from utils.autosave import autosave_field
from utils.com_wrapper import composed

logger = logging.getLogger(__name__)


def _may_autosave(full_name) -> bool:
    """AutoSave needs a deck on OneDrive or SharePoint; the add-in is not
    loaded to ask about any other."""
    if not isinstance(full_name, str):
        return False
    name = full_name.lower()
    return name.startswith(("http://", "https://")) or "onedrive" in name


def _names_impl() -> set:
    app = vba.current().app
    decks = [app.Presentations(i) for i in range(1, app.Presentations.Count + 1)]
    return {composed(deck.FullName) for deck in decks if autosave_field(deck)}


def autosaved(full_names) -> set:
    """Those of ``full_names`` that PowerPoint saves by itself."""
    asked = {name for name in full_names if _may_autosave(name)}
    if not asked or not vba.ENABLED:
        return set()
    try:
        on = vba.run(_names_impl)
        return {name for name in asked if composed(name) in on}
    except Exception:  # noqa: BLE001 - not known is answered like off
        logger.debug("AutoSave could not be read through the VBA bridge", exc_info=True)
        return set()


def autosave_of(full_name) -> dict:
    """{"autosave": True} when AutoSave is on for the deck, {} otherwise."""
    return {"autosave": True} if autosaved([full_name]) else {}
