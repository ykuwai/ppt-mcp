"""The tools are registered when first needed, not when the server starts.

In catalog mode a client that connects sees three tools, so the server answers
`initialize` and `tools/list` before it imports the tool modules and builds
some 160 input schemas; the first call, ppt_describe or lookup by name
registers the rest. Each check runs in a fresh interpreter, since what matters
is what one import of the server loads.
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]

# A tool module that only registration imports.
HEAVY = "ppt_com.charts"


def _run(code: str, mode: str = "catalog") -> dict:
    env = dict(os.environ, PPT_TOOL_MODE=mode)
    prelude = (
        "import sys, json, asyncio\n"
        f"sys.path.insert(0, {str(ROOT)!r})\n"
        "import src.server as s\n"
    )
    out = subprocess.run(
        [sys.executable, "-c", prelude + code],
        capture_output=True, text=True, encoding="utf-8", env=env, cwd=ROOT,
        timeout=120,
    )
    assert out.returncode == 0, out.stderr
    return json.loads(out.stdout.strip().splitlines()[-1])


def test_catalog_mode_starts_without_the_tool_modules():
    got = _run(
        "names = [t.name for t in asyncio.run(s.mcp.list_tools())]\n"
        f"print(json.dumps({{'heavy': {HEAVY!r} in sys.modules, 'names': names,"
        " 'registered': s._tools_registered}))\n"
    )
    assert got["names"] == ["ppt_describe", "ppt_run", "ppt_run_steps"]
    assert got["registered"] is False
    assert got["heavy"] is False


def test_looking_a_tool_up_registers_them_all():
    got = _run(
        "tool = s.mcp._registered_tool('ppt_add_chart')\n"
        "print(json.dumps({'found': tool is not None,"
        " 'count': len(s.mcp._tool_manager.list_tools()),"
        f" 'heavy': {HEAVY!r} in sys.modules,"
        " 'presentation': s._presentation_arg_count}))\n"
    )
    assert got["found"] is True
    assert got["count"] > 100
    assert got["heavy"] is True
    # The schema post-processing ran on them, and left the catalog tools alone.
    assert got["presentation"] > 100


def test_the_catalog_list_names_every_tool():
    got = _run(
        "lines = asyncio.run(s.ppt_describe())\n"
        "print(json.dumps({'lines': lines.count('\\n') + 1,"
        " 'run_schema': s.mcp._registered_tool('ppt_run').parameters}))\n"
    )
    assert got["lines"] > 100
    # ppt_run's own schema is not slimmed or given a second `presentation`.
    props = got["run_schema"]["properties"]
    assert set(props) == {"tool", "params", "presentation"}


def test_full_mode_registers_at_import():
    got = _run(
        "names = [t.name for t in asyncio.run(s.mcp.list_tools())]\n"
        "print(json.dumps({'registered': s._tools_registered, 'count': len(names),"
        " 'catalog': [n for n in names if n in s._CATALOG_TOOLS]}))\n",
        mode="full",
    )
    assert got["registered"] is True
    assert got["count"] > 100
    assert got["catalog"] == []


def test_threads_asking_at_once_all_see_every_tool():
    # One registers; the others wait for it rather than see half the tools.
    got = _run(
        "import threading\n"
        "counts = []\n"
        "def ask():\n"
        "    counts.append(len(s.mcp._tool_manager.list_tools()))\n"
        "threads = [threading.Thread(target=ask) for _ in range(8)]\n"
        "[t.start() for t in threads]; [t.join() for t in threads]\n"
        "print(json.dumps({'counts': counts}))\n"
    )
    assert len(got["counts"]) == 8
    assert len(set(got["counts"])) == 1 and got["counts"][0] > 100


def test_a_failed_registration_is_reported_by_every_call():
    # Not only the first: later calls must not go on with the tools that made it.
    got = _run(
        "import ppt_com.charts as charts\n"
        "def broken(mcp):\n"
        "    raise ValueError('broken on purpose')\n"
        "charts.register_tools = broken\n"
        "said = []\n"
        "def ask(name, args):\n"
        "    try:\n"
        "        said.append(str(asyncio.run(s.mcp.call_tool(name, args))))\n"
        "    except Exception as exc:\n"
        "        said.append(str(exc))\n"
        # ppt_add_slide is registered before the charts.
        "ask('ppt_run', {'tool': 'ppt_add_slide'})\n"
        "ask('ppt_run', {'tool': 'ppt_add_slide'})\n"
        "ask('ppt_describe', {})\n"
        "ask('ppt_describe', {'names': ['ppt_add_slide']})\n"
        "ask('ppt_add_slide', {'params': {}})\n"
        "names = [t.name for t in asyncio.run(s.mcp.list_tools())]\n"
        "print(json.dumps({'said': said, 'names': names}))\n"
    )
    assert len(got["said"]) == 5
    for text in got["said"]:
        assert "broken on purpose" in text, text
    assert got["names"] == ["ppt_describe", "ppt_run", "ppt_run_steps"]
