"""An installed server writes its bytecode, whatever PYTHONDONTWRITEBYTECODE says.

The Claude app on macOS starts MCP servers with PYTHONDONTWRITEBYTECODE=1, and
uvx installs without compiling, so an installed server compiled itself and its
dependencies again at every start. src/__init__.py turns writing back on for a
copy under site-packages, and leaves a checkout alone.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def _writes_bytecode(parent: Path) -> bool:
    env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1")
    code = (
        "import sys\n"
        f"sys.path.insert(0, {str(parent)!r})\n"
        "import src\n"
        "print(not sys.dont_write_bytecode)\n"
    )
    out = subprocess.run([sys.executable, "-c", code], capture_output=True,
                         text=True, env=env, timeout=60)
    assert out.returncode == 0, out.stderr
    return out.stdout.strip() == "True"


def test_an_installed_copy_writes_its_bytecode(tmp_path):
    site = tmp_path / "lib" / "site-packages"
    (site / "src").mkdir(parents=True)
    shutil.copy(ROOT / "src" / "__init__.py", site / "src" / "__init__.py")
    assert _writes_bytecode(site)


def test_a_checkout_keeps_the_setting():
    assert not _writes_bytecode(ROOT)
