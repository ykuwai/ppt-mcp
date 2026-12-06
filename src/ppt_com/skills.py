"""ppt_read_skill: the server's skills, for a client that cannot read them
any other way.

The skills themselves, and the other two ways they are served, are in
``utils/skills.py``. This tool never touches PowerPoint.
"""

import json
from typing import Optional

from pydantic import BaseModel, ConfigDict, Field

from utils import skills
from utils.offload import run_offloaded


class ReadSkillInput(BaseModel):
    """Input for reading one of the server's skills."""
    model_config = ConfigDict(str_strip_whitespace=True, extra="forbid")

    name: Optional[str] = Field(
        default=None,
        description="The skill to read, e.g. 'slide-design'. Omit to list the skills.",
    )
    file: Optional[str] = Field(
        default=None,
        description=(
            "A file of the skill other than its SKILL.md, as the skill links "
            "to it, e.g. 'references/layout-patterns.md'. Needs name."
        ),
    )


def read_skill(params: ReadSkillInput) -> str:
    """List the skills, or answer one skill's file."""
    if params.name is None:
        if params.file is not None:
            return json.dumps({"error": "file needs name: give the skill it belongs to."})
        return json.dumps({
            "skills": [{"name": s.name, "description": s.description,
                        "files": [f.path for f in s.files]} for s in skills.skills()],
            "hint": "Read one with name; its SKILL.md links to the files listed.",
        }, ensure_ascii=False)
    skill = skills.find(params.name)
    if skill is None:
        return json.dumps({"error": (
            f"No skill called '{params.name}'. The skills are: "
            f"{', '.join(s.name for s in skills.skills())}.")}, ensure_ascii=False)
    path = params.file or "SKILL.md"
    # Looked up in the skill's own list of files, never joined to a path.
    found = skill.file(path.lstrip("./") if path.startswith("./") else path)
    if found is None:
        return json.dumps({"error": (
            f"Skill '{skill.name}' has no file '{path}'. Its files are: "
            f"{', '.join(f.path for f in skill.files)}.")}, ensure_ascii=False)
    return json.dumps({"name": skill.name, "file": found.path, "uri": found.uri,
                       "text": found.text}, ensure_ascii=False)


def register_tools(mcp):
    """Register the skill tool with the MCP server."""

    @mcp.tool(
        name="ppt_read_skill",
        annotations={
            "title": "Read Skill",
            "readOnlyHint": True,
            "destructiveHint": False,
            "idempotentHint": True,
            "openWorldHint": False,
        },
    )
    async def tool_read_skill(params: ReadSkillInput) -> str:
        """Read the guides this server ships: how to drive it, and how to make slides look good.

        With no arguments, lists the skills with what each is for. With name,
        returns that skill's SKILL.md; with name and file, one of the reference
        files it links to. Clients that list MCP skills show the same guides
        as skills, and they are also the resources skill://<name>/<file>.
        """
        return await run_offloaded(read_skill, params)
