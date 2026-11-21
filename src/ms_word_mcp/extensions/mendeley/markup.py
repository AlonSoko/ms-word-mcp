"""citeproc-js's HTML as text and the formatting of its spans, for Word.

citeproc-js writes formatting as HTML: <i>, <b>, <sup>, <sub>, a span for
small caps, underline or upright text inside italics, and, in a
bibliography, a div per entry, its number in a left-margin div when the
style aligns a second field. Word gets the text, and each span's formatting
applied to it, as Mendeley Cite's own HTML insertion gives it.
"""

from __future__ import annotations

import html
import re
from html.parser import HTMLParser

#: What a span may be: Word's font properties of the same names.
FLAGS = ("italic", "bold", "superscript", "subscript", "small_caps", "underline")

_STYLE = {"font-style:italic": ("italic", True), "font-style:normal": ("italic", False),
          "font-weight:bold": ("bold", True), "font-weight:normal": ("bold", False),
          "font-variant:small-caps": ("small_caps", True), "font-variant:normal": ("small_caps", False),
          "text-decoration:underline": ("underline", True), "text-decoration:none": ("underline", False),
          "vertical-align:sup": ("superscript", True), "vertical-align:sub": ("subscript", True),
          "vertical-align:baseline": ("superscript", False)}
_TAGS = {"i": ("italic", True), "em": ("italic", True), "b": ("bold", True), "strong": ("bold", True),
         "sup": ("superscript", True), "sub": ("subscript", True), "u": ("underline", True)}


class _Reader(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.text: list[str] = []
        self.pos = 0
        self.stack: list[dict] = [dict.fromkeys(FLAGS, False)]
        self.opened: list[bool] = []
        self.spans: list[tuple[int, int, frozenset]] = []
        self.margin_end: int | None = None
        self._in_margin = False
        self._block_start = True

    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        state = dict(self.stack[-1])
        changed = False
        if tag in _TAGS:
            key, value = _TAGS[tag]
            state[key] = value
            changed = True
        for decl in re.split(r";\s*", (attrs.get("style") or "").replace(" ", "")):
            if decl in _STYLE:
                key, value = _STYLE[decl]
                state[key] = value
                changed = True
        if tag == "div" and "csl-left-margin" in (attrs.get("class") or ""):
            self._in_margin = True
        if tag == "div":
            self._block_start = True
        if tag in ("span", "div") or changed:
            self.stack.append(state)
            self.opened.append(True)
        else:
            self.opened.append(False)

    def handle_endtag(self, tag):
        if tag == "div":
            self._block_start = True
        if tag == "div" and self._in_margin:
            self._in_margin = False
            self.margin_end = self.pos
        if self.opened and self.opened.pop():
            self.stack.pop()

    def handle_startendtag(self, tag, attrs):
        if tag == "br":
            self.handle_data("\v")

    def handle_data(self, data):
        # As HTML shows text: whitespace (a title's line break among it) is one space,
        # and none starts a block or follows one.
        data = re.sub(r"[ \t\n\r\f]+", " ", data)
        if data.startswith(" ") and (not self.text or self.text[-1].endswith((" ", "\v")) or self._block_start):
            data = data[1:]
        if not data:
            return
        self._block_start = False
        flags = frozenset(k for k, v in self.stack[-1].items() if v)
        start = self.pos
        self.text.append(data)
        self.pos += len(data)
        if flags:
            if self.spans and self.spans[-1][1] == start and self.spans[-1][2] == flags:
                self.spans[-1] = (self.spans[-1][0], self.pos, flags)
            else:
                self.spans.append((start, self.pos, flags))


def runs(fragment: str) -> tuple[str, list[tuple[int, int, frozenset]]]:
    """A citation's HTML: (its text, [(start, end, formatting)]) in characters."""
    r = _Reader()
    r.feed(fragment)
    r.close()
    return "".join(r.text), r.spans


def entry(fragment: str) -> tuple[str, list[tuple[int, int, frozenset]]]:
    """A bibliography entry's HTML (a csl-entry div): its text, with a tab after a
    number set in the margin ("[1]\\tS.I. Zandalinas..."), and its spans."""
    r = _Reader()
    r.feed(fragment.strip())
    r.close()
    text = "".join(r.text)
    spans = r.spans
    if r.margin_end is not None:
        cut = r.margin_end
        rest = text[cut:].lstrip()
        dropped = len(text[cut:]) - len(rest)
        text = text[:cut] + "\t" + rest
        spans = [(s + (1 - dropped if s >= cut else 0), e + (1 - dropped if e > cut else 0), f)
                 for s, e, f in spans]
    trail = len(text) - len(text.rstrip(" "))
    if trail:
        text = text[:-trail]
        spans = [(s, min(e, len(text)), f) for s, e, f in spans if s < len(text)]
    return text, spans


def plain(fragment: str) -> str:
    return html.unescape(re.sub(r"<[^>]+>", "", fragment))
