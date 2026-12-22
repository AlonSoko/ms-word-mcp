"""The release job's rewrite of the file list in a release's notes."""

import subprocess
import sys
from pathlib import Path

SCRIPT = Path(__file__).parent.parent / ".github" / "scripts" / "replace-file-list.py"
NEW = "<!-- files -->\nNEW LIST\n<!-- /files -->\n"

BUNDLES = (
    "- `x-offline-win-x64.tar.gz`: Windows x64\n"
    "- `x-offline-win-arm64.tar.gz`: Windows on ARM\n"
    "- `x-offline-macos-arm64.tar.gz`: macOS"
)
# Without the checksum line.
NO_SUMS = f"Intro\n\n**Offline bundles**, built from this tag: x.\n\n{BUNDLES}\n"
# As publish.yml wrote it before the files had a version in their names.
UNVERSIONED = f"Intro\n\n**Offline bundles**: x.\n\n{BUNDLES}\n\n`SHA256SUMS.txt` has their checksums.\n"


def run(tmp_path, notes, newline="\n"):
    (tmp_path / "notes.md").write_text(notes, encoding="utf-8", newline=newline)
    (tmp_path / "new.md").write_text(NEW, encoding="utf-8")
    done = subprocess.run(
        [sys.executable, str(SCRIPT), str(tmp_path / "notes.md"), str(tmp_path / "new.md")],
        capture_output=True, encoding="utf-8",
    )
    return done.returncode, done.stdout


def test_lists_of_every_earlier_wording_are_replaced(tmp_path):
    for notes in (NO_SUMS, UNVERSIONED):
        rc, out = run(tmp_path, notes)
        assert rc == 0
        assert out == "Intro\n\n" + NEW
        assert "offline-win-x64" not in out


def test_text_after_the_list_stays_with_one_blank_line(tmp_path):
    for notes in (NO_SUMS + "\n## Later\n", NO_SUMS + "## Later\n", UNVERSIONED + "\nLater, `SHA256SUMS.txt` has their checksums.\n"):
        rc, out = run(tmp_path, notes)
        assert rc == 0
        before, after = out.split("<!-- /files -->\n")
        assert after.startswith("\n") and not after.startswith("\n\n")
        assert after.strip() in ("## Later", "Later, `SHA256SUMS.txt` has their checksums.")


def test_a_second_run_changes_nothing(tmp_path):
    _, once = run(tmp_path, UNVERSIONED + "\nLater\n")
    rc, twice = run(tmp_path, once)
    assert rc == 0 and twice == once


def test_crlf_notes(tmp_path):
    rc, out = run(tmp_path, UNVERSIONED + "\nLater\n", newline="\r\n")
    assert rc == 0
    assert out == "Intro\n\n" + NEW + "\nLater\n"


def test_a_stray_opening_marker_is_not_taken(tmp_path):
    notes = "Mentions <!-- files --> inline.\n<!-- files -->\n\nIntro\n\n" + NEW + "\nLater\n"
    rc, out = run(tmp_path, notes)
    assert rc == 0
    assert out.startswith("Mentions <!-- files --> inline.\n<!-- files -->\n\nIntro\n\n")
    assert out.endswith(NEW + "\nLater\n")


def test_notes_without_a_list(tmp_path):
    rc, out = run(tmp_path, "Just notes.\n")
    assert rc == 3 and out == ""
