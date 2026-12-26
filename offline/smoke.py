"""Start an unpacked offline bundle the way an MCP client does, through its
launcher, and check what it answers: the handshake, the tools it lists and, in
catalog mode, the catalog itself. Needs neither PowerPoint nor a network, and
starts no PowerPoint.

    <bundle>/python/python.exe -I offline/smoke.py <bundle>      (Windows)
    <bundle>/python/bin/python3 -I offline/smoke.py <bundle>     (macOS)

It runs with the bundle's own Python, so the MCP client it uses is the one
the bundle ships.
"""
import asyncio
import re
import sys
from importlib import metadata
from pathlib import Path

from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client

TIMEOUT = 120  # seconds; a start takes a few
CATALOG = ["ppt_describe", "ppt_run", "ppt_run_steps"]


async def main(bundle: Path):
    name = next(bundle.glob("run-*")).stem.removeprefix("run-")
    if sys.platform == "win32":
        server = StdioServerParameters(command="cmd", args=["/c", str(bundle / f"run-{name}.cmd")])
    else:
        server = StdioServerParameters(command=str(bundle / f"run-{name}.sh"))
    async with stdio_client(server) as (read, write):
        async with ClientSession(read, write) as session:
            started = await session.initialize()
            listed = sorted(t.name for t in (await session.list_tools()).tools)
            catalog = await session.call_tool("ppt_describe", {}) if listed == CATALOG else None
    # mcp 2.x names the fields in snake_case, 1.x in camelCase.
    info = getattr(started, "server_info", None) or started.serverInfo
    print(f"server: {info.name}; package {metadata.version(name)}")
    problems = []
    if catalog is None:
        # Before 3.0.0 every tool is listed.
        print(f"listed: {len(listed)} tools")
        tools = listed
    else:
        print(f"listed: {', '.join(listed)}")
        text = "".join(getattr(c, "text", "") for c in catalog.content)
        tools = set(re.findall(r"ppt_\w+", text))
        print(f"catalog: {len(tools)} tools")
        failed = getattr(catalog, "is_error", None)
        if catalog.isError if failed is None else failed:
            problems.append("ppt_describe failed")
    if len(tools) < 100 or "ppt_add_slide" not in tools:
        problems.append(f"only {len(tools)} tools, or no ppt_add_slide")
    if problems:
        sys.exit("FAIL: " + "; ".join(problems))
    print("Smoke test passed.")


if __name__ == "__main__":
    try:
        asyncio.run(asyncio.wait_for(main(Path(sys.argv[1]).resolve()), TIMEOUT))
    except TimeoutError:
        sys.exit(f"FAIL: no full answer from the server within {TIMEOUT} s; what it logged is above")
