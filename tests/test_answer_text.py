"""A tool's answer holds its text as text, not as \\uXXXX escapes."""

import ast
import json
from pathlib import Path

import pytest

from utils.answers import to_json

SRC = Path(__file__).resolve().parent.parent / "src"


@pytest.mark.parametrize("text", ["FDE実践講座.pptx", "– “é” שלום", "🎉"])
def test_text_is_written_as_it_is(text):
    answer = to_json({"name": text})
    assert text in answer and "\\u" not in answer
    assert json.loads(answer) == {"name": text}


def test_half_an_emoji_can_still_be_sent():
    value = {"text": "実践" + "🎉".encode("utf-16-le")[:2].decode("utf-16-le", "surrogatepass")}
    answer = to_json(value)
    assert "実践" in answer and "\\ud83c" in answer
    answer.encode("utf-8")
    assert json.loads(answer) == value


def test_no_tool_answers_with_json_dumps():
    found = []
    for folder in ("ppt_com", "ppt_mac", "backend"):
        for path in sorted((SRC / folder).rglob("*.py")):
            for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
                if isinstance(node, ast.Attribute) and node.attr == "dumps":
                    found.append(f"{path.relative_to(SRC)}:{node.lineno}")
    assert not found, f"use utils.answers.to_json instead of json.dumps: {found}"
