"""The Agent Skills ppt-mcp ships, and how they are served.

A skill is a folder under ``src/skills/`` holding a ``SKILL.md`` (YAML
frontmatter with ``name`` and ``description``, then Markdown) and, one level
down, the reference files it links to. They teach a model to use this server
and to make slides worth looking at, so they travel with the server rather
than being installed apart from it.

They reach a client three ways, because clients differ in what they read:

1. Every file is an MCP resource, ``skill://<name>/<path>``, on both SDK
   majors. A client that knows nothing of skills can still read them.
2. On a server built with mcp 2.x, the Skills extension
   (``io.modelcontextprotocol/skills``, SEP-2640) answers ``skills/list`` and
   ``skills/get``, so a client that supports it (Claude Code 2.1.331 or later,
   on protocol revision 2026-07-28) lists them as skills of its own.
3. ``ppt_read_skill``, an ordinary tool, returns the same text, for a client
   with neither, Claude Desktop's chat among them.

``PPT_SKILLS=off`` in the server's ``env`` serves none of them, for a user
who builds decks their own way: no extension, no resources, no
``ppt_read_skill``, and the server instructions neither name the skills nor
give their design advice.

The bytes a client is told the digest and size of are the bytes it is served:
each file is decoded once and the digest is taken over that text re-encoded,
so a checkout that turned LF into CRLF still answers with matching digests.
"""

import hashlib
import logging
import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

logger = logging.getLogger(__name__)

SKILLS_DIR = Path(__file__).resolve().parent.parent / "skills"


def _enabled(value: str) -> bool:
    """Whether the skills are served, from PPT_SKILLS."""
    value = value.strip().lower()
    if value in ("on", "true", "1", "yes", ""):
        return True
    if value in ("off", "false", "0", "no"):
        return False
    # Read at import, so a typo must not stop the server from starting.
    logger.warning(
        "PPT_SKILLS=%r is not a setting; use 'on' (the default), or 'off' to "
        "serve no skills. Using 'on'.", value)
    return True


ENABLED = _enabled(os.getenv("PPT_SKILLS", "on"))
EXTENSION_ID = "io.modelcontextprotocol/skills"
SCHEME = "skill://"
# How long a client may keep a listing before asking again. The skills only
# change with the server, so a long time; "public" because every user of
# this server is served the same ones.
CACHE = {"ttlMs": 3_600_000, "cacheScope": "public"}

# The frontmatter is held to a form any YAML parser reads the same way as the
# few lines below do, because a host compares what it parses itself with
# what skills/list said, field by field: these keys only, each value on its
# line, a description in double quotes with no quote or backslash inside.
_KEYS = ("name", "description")
_NAME_CHARS = set("abcdefghijklmnopqrstuvwxyz0123456789-")


@dataclass(frozen=True)
class SkillFile:
    path: str      # relative to the skill's folder, with forward slashes
    uri: str
    text: str
    mime_type: str
    digest: str
    size: int


@dataclass(frozen=True)
class Skill:
    name: str
    description: str
    frontmatter: dict
    files: tuple = field(default_factory=tuple)

    @property
    def uri(self) -> str:
        return f"{SCHEME}{self.name}/SKILL.md"

    def file(self, path: str) -> Optional[SkillFile]:
        for f in self.files:
            if f.path == path:
                return f
        return None

    def entry(self) -> dict:
        """The skill as skills/list and skills/get describe it."""
        return {
            "uri": self.uri,
            "frontmatter": dict(self.frontmatter),
            "resources": [{"uri": f.uri, "digest": f.digest, "size": f.size}
                          for f in self.files],
        }


def parse_frontmatter(text: str, where: str = "SKILL.md") -> dict:
    """``name`` and ``description`` from a SKILL.md, in the one form allowed."""
    lines = text.split("\n")
    if not lines or lines[0].strip() != "---":
        raise ValueError(f"{where}: does not start with a '---' frontmatter line")
    try:
        end = next(i for i, line in enumerate(lines[1:], start=1) if line.strip() == "---")
    except StopIteration:
        raise ValueError(f"{where}: the frontmatter has no closing '---'") from None
    found = {}
    for line in lines[1:end]:
        if not line.strip():
            continue
        key, sep, value = line.partition(":")
        key, value = key.strip(), value.strip()
        if not sep or key not in _KEYS or key in found:
            raise ValueError(
                f"{where}: frontmatter line {line!r} is not one of "
                f"{', '.join(_KEYS)}, once each, as 'key: value'")
        if key == "description":
            if len(value) < 2 or value[0] != '"' or value[-1] != '"':
                raise ValueError(f"{where}: the description must be in double quotes")
            value = value[1:-1]
            if '"' in value or "\\" in value:
                raise ValueError(f"{where}: the description may not hold '\"' or '\\'")
        found[key] = value
    missing = [k for k in _KEYS if not found.get(k)]
    if missing:
        raise ValueError(f"{where}: frontmatter lacks {', '.join(missing)}")
    name = found["name"]
    if (len(name) > 64 or set(name) - _NAME_CHARS or name.startswith("-")
            or name.endswith("-") or "--" in name):
        raise ValueError(
            f"{where}: name {name!r} must be 1-64 lowercase letters, digits and "
            "single hyphens, not at either end")
    if len(found["description"]) > 1024:
        raise ValueError(f"{where}: the description is over 1024 characters")
    return found


def _mime_type(path: str) -> str:
    return "text/markdown" if path.endswith(".md") else "text/plain"


def load_skill(folder: Path) -> Skill:
    files = []
    for path in sorted(p for p in folder.rglob("*") if p.is_file()):
        relative = path.relative_to(folder).as_posix()
        if relative.startswith(".") or "/." in relative or "__pycache__" in relative:
            continue
        # A Windows checkout may turn LF into CRLF; serve LF everywhere so
        # the manifest is the same on every platform.
        text = path.read_bytes().decode("utf-8").replace("\r\n", "\n")
        data = text.encode("utf-8")
        files.append(SkillFile(
            path=relative, uri=f"{SCHEME}{folder.name}/{relative}", text=text,
            mime_type=_mime_type(relative),
            digest="sha256:" + hashlib.sha256(data).hexdigest(), size=len(data)))
    skill_md = next((f for f in files if f.path == "SKILL.md"), None)
    if skill_md is None:
        raise ValueError(f"{folder}: has no SKILL.md")
    frontmatter = parse_frontmatter(skill_md.text, f"{folder.name}/SKILL.md")
    if frontmatter["name"] != folder.name:
        raise ValueError(
            f"{folder.name}/SKILL.md: name {frontmatter['name']!r} is not the folder's name")
    # SKILL.md first, as hosts read the manifest top down.
    files.sort(key=lambda f: (f.path != "SKILL.md", f.path))
    return Skill(name=frontmatter["name"], description=frontmatter["description"],
                 frontmatter=frontmatter, files=tuple(files))


_SKILLS: Optional[tuple] = None


def skills() -> tuple:
    """Every skill shipped, by name. A skill that does not load is left out
    and logged, so one bad file cannot stop the server from starting."""
    global _SKILLS
    if _SKILLS is None:
        found = []
        if SKILLS_DIR.is_dir():
            for folder in sorted(p for p in SKILLS_DIR.iterdir() if p.is_dir()):
                if not (folder / "SKILL.md").is_file():
                    continue
                try:
                    found.append(load_skill(folder))
                except (OSError, ValueError, UnicodeDecodeError):
                    logger.warning("Skill %s not loaded", folder.name, exc_info=True)
        _SKILLS = tuple(found)
    return _SKILLS


def served() -> tuple:
    """The skills a client is offered: every one, or none with PPT_SKILLS=off."""
    return skills() if ENABLED else ()


def find(name: str) -> Optional[Skill]:
    return next((s for s in skills() if s.name == name), None)


def by_uri(uri: str) -> Optional[Skill]:
    return next((s for s in skills() if s.uri == uri), None)


def instructions_note() -> str:
    """What the server instructions say about the skills: names and where."""
    if not served():
        return ""
    lines = [
        "",
        "## Skills",
        "",
        "This server ships guides for building decks with it. Read the one that fits "
        "before starting: through your client's skills if it lists them, else as the "
        "resource `skill://<name>/SKILL.md`, else with `ppt_read_skill` (`name`, then "
        "`file` for a reference the guide links to).",
        "",
    ]
    for s in skills():
        first = s.description.split(". ")[0].rstrip(".")
        lines.append(f"- `{s.name}`: {first}.")
    return "\n".join(lines) + "\n"


def register_resources(mcp) -> int:
    """Every skill file as a resource of ``mcp``; answers how many."""
    try:
        from mcp.server.mcpserver.resources import TextResource  # mcp >= 2.0
    except ModuleNotFoundError:
        from mcp.server.fastmcp.resources import TextResource  # mcp 1.x
    count = 0
    for s in served():
        for f in s.files:
            is_main = f.path == "SKILL.md"
            mcp.add_resource(TextResource(
                uri=f.uri,
                name=s.name if is_main else f"{s.name}/{f.path}",
                description=s.description if is_main else None,
                mime_type=f.mime_type,
                text=f.text,
            ))
            count += 1
    return count


def extensions() -> list:
    """The Skills extension for MCPServer(extensions=...), where the SDK has it.

    mcp 1.x has no extensions and speaks no protocol revision that carries
    them, so there the list is empty and the resources and the tool are the
    way in.
    """
    if not served():
        return []
    try:
        from mcp.server.extension import Extension, MethodBinding
        from mcp.shared.exceptions import MCPError
        from mcp.types import INVALID_PARAMS, PaginatedRequestParams, RequestParams
    except ImportError:
        return []

    class GetSkillParams(RequestParams):
        uri: str

    class SkillsExtension(Extension):
        identifier = EXTENSION_ID

        def methods(self):
            return [
                MethodBinding("skills/list", PaginatedRequestParams, self._list),
                MethodBinding("skills/get", GetSkillParams, self._get),
            ]

        async def _list(self, ctx, params):
            # Every skill fits on one page.
            return {"resultType": "complete", "skills": [s.entry() for s in skills()], **CACHE}

        async def _get(self, ctx, params):
            skill = by_uri(params.uri)
            if skill is None:
                raise MCPError(code=INVALID_PARAMS, message=(
                    f"No skill at {params.uri!r}. skills/list names the "
                    f"{len(skills())} this server has."))
            return {"resultType": "complete", "skill": skill.entry(), **CACHE}

    return [SkillsExtension()]
