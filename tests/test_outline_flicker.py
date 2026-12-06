"""Outline levels on the Mac come from the paragraph's format.

Measured on Word 16.114 for Mac: each read of a paragraph's own outline level
(`outline level of paragraph`, or `Paragraph.OutlineLevel` through the VBA
bridge) makes Word redraw its Styles gallery, which flickers: 3 to 5 redraws
in 10 reads. The same level read from the paragraph's format (`outline level
of paragraph format`, `Paragraph.Format.OutlineLevel`) answers the same, with
no redraw. Word on Windows does not flicker on either.
"""

import re
from pathlib import Path

SRC = Path(__file__).resolve().parents[1] / "src" / "ms_word_mcp"


def test_the_mac_tools_read_outline_levels_through_the_format():
    code = (SRC / "tools" / "mac.py").read_text(encoding="utf-8")
    reads = re.findall(r"(\w+)\.outline_level\.get\(\)", code)
    assert reads and set(reads) == {"paragraph_format"}


def test_the_bridge_reads_outline_levels_through_the_format():
    code = (SRC / "backend" / "vba" / "WordMcpBridge.bas").read_text(encoding="utf-8")
    reads = re.findall(r"(\w+)\.OutlineLevel\b", code)
    assert reads and set(reads) == {"Format"}
