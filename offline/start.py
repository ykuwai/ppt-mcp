"""Start the server from this folder, with the icons in it. The launcher beside
this file runs it; check.py takes its settings from here."""
import os
from pathlib import Path


def use_local_icons():
    """Point the server at the bundle's icons, unless the client's settings
    name another place. Versions before 2.4.0 come without them."""
    icons = Path(__file__).resolve().parent / "icons"
    if icons.is_dir():
        os.environ.setdefault("PPT_ICON_BASE_URL", (icons / "svg-400").as_uri())
        os.environ.setdefault("PPT_ICON_METADATA_URL", (icons / "icons.json").as_uri())


if __name__ == "__main__":
    use_local_icons()
    from src.server import main

    main()
