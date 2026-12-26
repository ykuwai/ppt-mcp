"""The release job's list of files in a release's notes."""

import subprocess
import sys
from pathlib import Path

SCRIPT = Path(__file__).parent.parent / ".github" / "scripts" / "put-file-list.py"
OLD = "<!-- files -->\nOLD LIST\n\n- `a`\n<!-- /files -->"
NEW = "<!-- files -->\nNEW LIST\n<!-- /files -->"


def put(tmp_path, notes, newline="\n"):
    (tmp_path / "notes.md").write_text(notes, encoding="utf-8", newline=newline)
    (tmp_path / "new.md").write_text(NEW + "\n", encoding="utf-8")
    done = subprocess.run(
        [sys.executable, str(SCRIPT), str(tmp_path / "notes.md"), str(tmp_path / "new.md")],
        capture_output=True, encoding="utf-8", check=True,
    )
    return done.stdout


def test_notes_without_a_list_get_it_at_the_end(tmp_path):
    assert put(tmp_path, "## 🍎 macOS\n\nText\n") == f"## 🍎 macOS\n\nText\n\n{NEW}\n"
    assert put(tmp_path, "") == f"{NEW}\n"


def test_an_earlier_list_is_replaced_where_it_is(tmp_path):
    assert put(tmp_path, f"Intro\n\n{OLD}\n\n## Later\n") == f"Intro\n\n{NEW}\n\n## Later\n"


def test_a_second_run_changes_nothing(tmp_path):
    once = put(tmp_path, "Intro\n")
    assert put(tmp_path, once) == once


def test_crlf_notes(tmp_path):
    assert put(tmp_path, f"Intro\n\n{OLD}\n\nLater\n", newline="\r\n") == f"Intro\n\n{NEW}\n\nLater\n"


def test_spaces_after_the_markers(tmp_path):
    old = OLD.replace("-->", "-->  ")
    assert put(tmp_path, f"Intro\n\n{old}\n\nLater\n") == f"Intro\n\n{NEW}\n\nLater\n"


def test_a_stray_opening_marker_is_not_taken(tmp_path):
    before = "Mentions <!-- files --> inline.\n<!-- files -->\n\nIntro\n\n"
    assert put(tmp_path, before + OLD + "\n") == before + NEW + "\n"
