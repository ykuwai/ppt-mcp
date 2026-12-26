"""Print release notes with the list of the release's files in them.

Usage: put-file-list.py NOTES LIST

LIST is one block from <!-- files --> to <!-- /files -->. It takes the place
of such a block in NOTES, or goes at the end of notes that have none; nothing
else in the notes changes, except that line ends are written as LF.
"""
import re
import sys

# Each marker on a line of its own, the opener the last one before the closer,
# so a stray opener earlier in the notes is not taken.
BLOCK = re.compile(r"^<!-- files -->[ \t]*\n(?:(?!^<!-- files -->[ \t]*$).)*?^<!-- /files -->[ \t]*$", re.S | re.M)

# Notes edited in the browser can come back with CRLF line ends.
with open(sys.argv[1], encoding="utf-8", newline="") as f:
    notes = f.read().replace("\r\n", "\n").rstrip("\n")
with open(sys.argv[2], encoding="utf-8") as f:
    new = f.read().strip("\n")
sys.stdout.reconfigure(encoding="utf-8", newline="\n")
found = BLOCK.search(notes)
if found:
    notes = notes[: found.start()] + new + notes[found.end():]
else:
    notes = f"{notes}\n\n{new}" if notes else new
print(notes)
