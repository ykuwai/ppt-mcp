"""Check the offline bundle: Python, the platform's bridge to PowerPoint, the
server and its tools, the VBA add-in and the icons. Run by check.cmd (Windows)
or check.command (macOS). It needs neither PowerPoint nor a network, and does
not start PowerPoint."""
import asyncio
import os
import sys
import sysconfig
from importlib import metadata
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))  # python -I leaves this folder out
import start  # noqa: E402

problems = []


def step(label, run):
    try:
        print(f"ok    {label}: {run()}")
    except Exception as e:  # noqa: BLE001 - report every step, then fail once
        problems.append(label)
        print(f"FAIL  {label}: {type(e).__name__}: {e}")


step("Python", lambda: f"{sys.version.split()[0]} ({sysconfig.get_platform()}) at {sys.executable}")
if sys.platform == "win32":
    step("pywin32", lambda: __import__("win32com.client").__name__ + " imports")
else:
    step("appscript", lambda: __import__("appscript").__name__ + " imports")
    step("Quartz", lambda: __import__("Quartz").__name__ + " imports (slide pictures)")

start.use_local_icons()
from src import server  # noqa: E402


def tools():
    # Listing them through the tool manager loads them all, in catalog mode too.
    names = {t.name for t in server.mcp._tool_manager.list_tools()}
    names -= getattr(server, "_CATALOG_TOOLS", frozenset())
    if len(names) < 100:
        raise ValueError(f"only {len(names)} tools")
    return f"ppt-mcp {metadata.version('ppt-mcp')}, {len(names)} tools"


step("server", tools)
step("tool list", lambda: "catalog mode: " + ", ".join(sorted(t.name for t in asyncio.run(server.mcp.list_tools())))
     if getattr(server, "CATALOG_MODE", False) else "every tool listed")

if sys.platform == "darwin":
    def add_in():
        file = Path(server.__file__).parent / "backend" / "vba" / "ppt-mcp-bridge.ppam"
        if not file.parent.is_dir():
            return "none in this version"
        state = "off (PPT_MAC_VBA=off)" if os.environ.get("PPT_MAC_VBA", "").lower() == "off" else "on"
        return f"{file.name}, {file.stat().st_size} bytes; {state}"

    step("VBA add-in", add_in)

if (HERE / "icons").is_dir():
    def icon_search():
        from ppt_com import advanced_ops

        return "home: " + ", ".join(i["name"] for i in advanced_ops._search_icons("home", 3))

    def icon_file():
        from ppt_com import advanced_ops
        from utils.download import open_url

        with open_url(f"{advanced_ops.ICON_PACKAGE_BASE}/outlined/home.svg", "read an icon") as svg:
            return f"home.svg, {len(svg.read())} bytes, from {advanced_ops.ICON_PACKAGE_BASE}"

    step("icon search", icon_search)
    step("icon file", icon_file)
else:
    print("      icons: this version downloads them, so they need a network")

print()
print("All good." if not problems else f"{len(problems)} problem(s): {', '.join(problems)}")
sys.exit(1 if problems else 0)
