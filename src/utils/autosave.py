"""Whether PowerPoint saves a deck by itself.

With AutoSave on (a deck on OneDrive or SharePoint), ``Saved`` is false for a
moment after every change and says nothing the user has to act on, yet a model
that reads it tells them the deck is not saved. Such a deck answers
``autosave: true`` in place of ``saved``.
"""

FIELD = "autosave"


def autosave_field(pres) -> dict:
    """{"autosave": True} when AutoSave is on, {} when it is off or PowerPoint
    does not say (before 2016 there is no AutoSaveOn)."""
    try:
        return {FIELD: True} if pres.AutoSaveOn in (True, -1) else {}
    except Exception:  # noqa: BLE001 - not known is answered like off
        return {}


def save_state(pres) -> dict:
    """{"autosave": True}, or {"saved": bool} for a deck the user saves."""
    return autosave_field(pres) or {"saved": bool(pres.Saved)}
