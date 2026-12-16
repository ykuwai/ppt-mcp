"""ppt-mcp.

Bytecode for an installed server. The Claude app on macOS starts its MCP
servers with PYTHONDONTWRITEBYTECODE=1, and uvx installs a package without
compiling it, so a server installed that way compiled every module of itself
and of its dependencies (mcp, pydantic, ...) again at each start, which took
longer than the start itself. An installed copy, one under site-packages, is
not anyone's source tree, so its bytecode is written there as Python would by
default. A checkout run from source is left as the setting says.

This runs before anything else of the package, the `ppt-mcp` entry point
included, and so before mcp is imported.
"""

import sys

if sys.dont_write_bytecode and "site-packages" in __file__.replace("\\", "/").split("/"):
    sys.dont_write_bytecode = False
