"""The skills shipped with the server, and the three ways they are served.

A host checks what skills/list says against what it reads: the size, then the
digest, then the frontmatter field by field. So the files are held to a form
where those agree by construction, and the server is checked to serve exactly
what it lists. The extension half runs only where the SDK has extensions
(mcp 2.x); the resources and the tool are checked on any SDK.
"""

import asyncio
import hashlib
import json
import re
import sys

import pytest

sys.path.insert(0, "src")

from ppt_com.skills import ReadSkillInput, read_skill  # noqa: E402
from utils import skills  # noqa: E402


SHIPPED = skills.skills()


def test_the_skills_are_shipped():
    assert {s.name for s in SHIPPED} >= {"slide-design", "deck-storytelling"}
    # Every folder with a SKILL.md loaded; none was dropped for a bad file.
    folders = {p.name for p in skills.SKILLS_DIR.iterdir() if (p / "SKILL.md").is_file()}
    assert folders == {s.name for s in SHIPPED}


@pytest.mark.parametrize("skill", SHIPPED, ids=lambda s: s.name)
class TestEachSkill:
    def test_the_manifest_is_the_bytes_served(self, skill):
        for f in skill.files:
            data = f.text.encode("utf-8")
            assert f.size == len(data)
            assert f.digest == "sha256:" + hashlib.sha256(data).hexdigest()
        assert skill.files[0].path == "SKILL.md"
        assert len({f.uri for f in skill.files}) == len(skill.files)

    def test_files_are_small_markdown_with_lf(self, skill):
        for f in skill.files:
            assert f.path.endswith(".md"), f.path
            assert f.size < 100_000, f.path  # Claude Code's limit for a scanned file
            assert "\r" not in f.text, f"{f.path} has CR line endings"
            assert f.path.count("/") <= 1, f"{f.path} is nested deeper than one folder"
        assert sum(f.size for f in skill.files) < 400_000
        assert len(skill.file("SKILL.md").text.splitlines()) < 500

    def test_relative_links_resolve(self, skill):
        for f in skill.files:
            for target in re.findall(r"\]\(([^)#\s]+)\)", f.text):
                if "://" in target or target.startswith("mailto:"):
                    continue
                base = f.path.rsplit("/", 1)[0] + "/" if "/" in f.path else ""
                path = target[2:] if target.startswith("./") else target
                if path.startswith("../"):
                    path = path[3:]
                else:
                    path = base + path
                assert skill.file(path), f"{f.path} links to {target}, which the skill does not have"

    def test_the_tools_it_names_exist(self, skill):
        import pathlib

        files = [pathlib.Path("src/server.py"), *pathlib.Path("src/ppt_com").glob("*.py")]
        real = {n for p in files for n in re.findall(r'name="(ppt_\w+)"', p.read_text(encoding="utf-8"))}
        for f in skill.files:
            named = set(re.findall(r"\bppt_[a-z_]+[a-z]\b", f.text)) - {"ppt_com", "ppt_mac", "ppt_mcp"}
            assert named <= real, f"{f.path} names tools that do not exist: {sorted(named - real)}"


class TestFrontmatter:
    def test_the_allowed_form(self):
        assert skills.parse_frontmatter('---\nname: a-b\ndescription: "Does x. Use when y."\n---\n# A') == {
            "name": "a-b", "description": "Does x. Use when y."}

    @pytest.mark.parametrize("text,match", [
        ("# no frontmatter", "does not start"),
        ('---\nname: a\ndescription: "x"\n', "no closing"),
        ('---\nname: a\ndescription: plain\n---\n', "double quotes"),
        ('---\nname: a\ndescription: "say \\"hi\\""\n---\n', "may not hold"),
        ('---\nname: a\ndescription: "x"\nlicense: MIT\n---\n', "not one of"),
        ('---\nname: Bad_Name\ndescription: "x"\n---\n', "lowercase"),
        ('---\nname: a--b\ndescription: "x"\n---\n', "lowercase"),
        ('---\nname: a\n---\n', "lacks description"),
    ])
    def test_anything_else_is_refused(self, text, match):
        with pytest.raises(ValueError, match=match):
            skills.parse_frontmatter(text)

    def test_a_yaml_parser_reads_it_the_same(self):
        yaml = pytest.importorskip("yaml")
        for s in SHIPPED:
            text = s.file("SKILL.md").text
            assert yaml.safe_load(text.split("---", 2)[1]) == s.frontmatter


class TestTheTool:
    def _call(self, **kw):
        return json.loads(read_skill(ReadSkillInput(**kw)))

    def test_no_arguments_lists_them(self):
        listed = self._call()["skills"]
        assert [s["name"] for s in listed] == [s.name for s in SHIPPED]
        assert all(s["description"] and "SKILL.md" in s["files"] for s in listed)

    def test_a_name_answers_its_skill_md(self):
        answer = self._call(name="slide-design")
        assert answer["file"] == "SKILL.md"
        assert answer["text"] == skills.find("slide-design").file("SKILL.md").text

    def test_a_file_answers_that_reference(self):
        skill = skills.find("slide-design")
        reference = next(f for f in skill.files if f.path != "SKILL.md")
        assert self._call(name="slide-design", file=reference.path)["text"] == reference.text

    @pytest.mark.parametrize("kw,match", [
        ({"name": "nope"}, "No skill called 'nope'"),
        ({"name": "slide-design", "file": "../ppt-mcp-workflow/SKILL.md"}, "has no file"),
        ({"name": "slide-design", "file": "/etc/passwd"}, "has no file"),
        ({"file": "SKILL.md"}, "file needs name"),
    ])
    def test_what_is_not_there_is_an_error_naming_what_is(self, kw, match):
        assert match in self._call(**kw)["error"]


def _server():
    import src.server as server

    return server


def test_every_file_is_a_resource_under_the_uri_the_manifest_gives():
    server = _server()

    async def listed():
        return {str(r.uri): r for r in await server.mcp.list_resources()}

    resources = asyncio.run(listed())
    for s in SHIPPED:
        for f in s.files:
            assert f.uri in resources, f.uri
            # mcp 2.x names it mime_type, 1.x mimeType.
            resource = resources[f.uri]
            mime = getattr(resource, "mime_type", None) or getattr(resource, "mimeType", None)
            assert mime == "text/markdown", f.uri


def test_the_instructions_name_each_skill_and_the_way_in():
    instructions = _server().mcp.instructions
    assert "## Skills" in instructions and "ppt_read_skill" in instructions
    for s in SHIPPED:
        assert f"`{s.name}`" in instructions


def test_on_mcp_1_there_is_no_extension_and_nothing_breaks():
    try:
        import mcp.server.extension  # noqa: F401
    except ImportError:
        assert skills.extensions() == []
    else:
        assert [e.identifier for e in skills.extensions()] == [skills.EXTENSION_ID]


class TestTheExtension:
    """skills/list and skills/get over a real client session (mcp 2.x)."""

    @pytest.fixture
    def run(self):
        pytest.importorskip("mcp.server.extension")
        from typing import Any

        import mcp_types as types
        from mcp import Client
        from pydantic import TypeAdapter

        server = _server()

        def run(body):
            async def main():
                async with Client(server.mcp) as client:
                    async def request(method, params):
                        return await client.session.send_request(
                            types.Request[Any, Any](method=method, params=params), TypeAdapter(dict))
                    return await body(client, request)
            return asyncio.run(main())
        return run

    def test_it_is_advertised(self, run):
        async def body(client, request):
            return client.server_capabilities.extensions
        assert run(body) == {skills.EXTENSION_ID: {}}

    def test_list_answers_every_skill_with_its_manifest(self, run):
        async def body(client, request):
            return await request("skills/list", {})
        answer = run(body)
        assert answer["resultType"] == "complete"
        assert answer["ttlMs"] > 0 and answer["cacheScope"] == "public"
        assert answer["skills"] == [s.entry() for s in SHIPPED]

    def test_get_answers_one_and_what_it_lists_reads_back_byte_for_byte(self, run):
        async def body(client, request):
            entry = (await request("skills/get", {"uri": "skill://slide-design/SKILL.md"}))["skill"]
            texts = {}
            for resource in entry["resources"]:
                read = await client.read_resource(resource["uri"])
                texts[resource["uri"]] = read.contents[0].text
            return entry, texts
        entry, texts = run(body)
        assert entry["frontmatter"]["name"] == "slide-design"
        for resource in entry["resources"]:
            data = texts[resource["uri"]].encode("utf-8")
            assert len(data) == resource["size"]
            assert "sha256:" + hashlib.sha256(data).hexdigest() == resource["digest"]

    def test_an_unknown_skill_is_invalid_params(self, run):
        from mcp.shared.exceptions import MCPError

        async def body(client, request):
            with pytest.raises(MCPError) as caught:
                await request("skills/get", {"uri": "skill://nope/SKILL.md"})
            return caught.value
        error = run(body)
        assert error.error.code == -32602
        assert "skill://nope/SKILL.md" in str(error)


# ---------------------------------------------------------------------------
# PPT_SKILLS=off: a server that serves no skills
# ---------------------------------------------------------------------------
_OFF_PROBE = r"""
import asyncio, json, sys
sys.path.insert(0, "src")
import server
from utils import skills

async def main():
    tools = [t.name for t in await server.mcp.list_tools()]
    resources = [str(r.uri) for r in await server.mcp.list_resources()]
    catalog = str(await server.mcp.call_tool("ppt_describe", {})) if "ppt_describe" in tools else ""
    print(json.dumps({
        "instructions": server.mcp.instructions, "tools": tools,
        "resources": resources, "catalog_names_it": "ppt_read_skill" in catalog,
        "extensions": len(skills.extensions()),
    }))

asyncio.run(main())
"""


def _server_with(**env):
    import json
    import os
    import subprocess

    out = subprocess.run(
        [sys.executable, "-c", _OFF_PROBE], capture_output=True, text=True,
        encoding="utf-8", timeout=120, env={**os.environ, **env},
        cwd=os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    assert out.returncode == 0, out.stderr[-2000:]
    return json.loads(out.stdout.strip().splitlines()[-1])


class TestTurnedOff:
    def test_no_skill_reaches_a_client_and_the_advice_goes_with_them(self):
        got = _server_with(PPT_SKILLS="off", PPT_TOOL_MODE="full")
        assert "ppt_read_skill" not in got["tools"]
        assert "ppt_add_slide" in got["tools"]
        assert not [r for r in got["resources"] if r.startswith(skills.SCHEME)]
        assert got["extensions"] == 0
        instructions = got["instructions"]
        assert "## Skills" not in instructions and "slide-design" not in instructions
        assert "One message per slide" not in instructions
        # What the tools need is still said.
        assert "Standard 16:9 slide = 960 × 540 pt" in instructions
        assert "**Placeholders.**" in instructions

    def test_the_catalog_does_not_name_the_skill_tool(self):
        got = _server_with(PPT_SKILLS="off", PPT_TOOL_MODE="catalog")
        assert got["catalog_names_it"] is False

    def test_on_by_default_the_advice_is_there(self):
        got = _server_with(PPT_SKILLS="on", PPT_TOOL_MODE="full")
        assert "ppt_read_skill" in got["tools"]
        assert "One message per slide" in got["instructions"]


@pytest.mark.parametrize("value, expected", [
    ("off", False), ("OFF", False), ("0", False), ("no", False),
    ("on", True), ("", True), ("yes", True),
])
def test_the_setting_reads_on_and_off(value, expected):
    assert skills._enabled(value) is expected


def test_a_typo_keeps_the_skills_and_says_so(caplog):
    with caplog.at_level("WARNING"):
        assert skills._enabled("of") is True
    assert "PPT_SKILLS='of' is not a setting" in caplog.text
