"""Print release notes with their file list replaced.

Usage: replace-file-list.py NOTES NEW_LIST

The list is the text between <!-- files --> and <!-- /files -->. Notes
written before those markers have it as a "**Offline bundles**" paragraph,
then the bundle lines ("- `...-offline-...`"), then the line
"`SHA256SUMS.txt` has their checksums."; that exact wording is matched.

Line ends are written as LF. Exit 0 with the new notes on stdout, 3 when the
notes have no file list. Any other failure is an error.
"""
import re
import sys

PATTERNS = (
    # Each marker on a line of its own, the opener the last one before the
    # closer, so a stray opener earlier in the notes is not taken.
    re.compile(r"^<!-- files -->\n(?:(?!^<!-- files -->$).)*?^<!-- /files -->$", re.S | re.M),
    re.compile(
        r"^\*\*Offline bundles\*\*[^\n]*\n\n"
        r"(?:- `[^`\n]*-offline-[^`\n]*`[^\n]*(?:\n|$))+"
        r"(?:\n`SHA256SUMS\.txt` has their checksums\.[^\n]*)?",
        re.M,
    ),
)

# Notes edited in the browser can come back with CRLF line ends.
with open(sys.argv[1], encoding="utf-8", newline="") as f:
    notes = f.read().replace("\r\n", "\n")
with open(sys.argv[2], encoding="utf-8") as f:
    new = f.read().strip("\n")
sys.stdout.reconfigure(encoding="utf-8", newline="\n")
for pattern in PATTERNS:
    found = pattern.search(notes)
    if found:
        # One blank line after the list, whatever the match took with it.
        end = notes[found.end():].lstrip("\n")
        sys.stdout.write(notes[: found.start()] + new + ("\n\n" + end if end else "\n"))
        sys.exit(0)
sys.exit(3)
