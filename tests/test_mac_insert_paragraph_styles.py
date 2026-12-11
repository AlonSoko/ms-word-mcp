"""Word for Mac styles the paragraphs word_insert_paragraphs wrote without asking
where each run of them is.

Each run of paragraphs given one style cost 9 Apple Events (where it starts and
ends, its style found again, set, the font reset): 4.9 s for 93 paragraphs in 55
runs on Word 16.114. The places now come from the text just inserted (Word is
asked for the first start and the last end, which must agree), each style is
found once, and the runs go to the VBA bridge in one request, or take 3 events
each without it.
"""

from __future__ import annotations

import pytest

from ms_word_mcp.backend.bridge import BridgeError, Unavailable
from ms_word_mcp.tools import _vba, mac


class FakeRange:
    def __init__(self, log, start, end):
        self.log, self.span = log, (start, end)
        outer = self

        class Style:
            def set(self, value):
                outer.log.append(("style", outer.span, value))

        class Font:
            def reset(self):
                outer.log.append(("reset", outer.span))

        self.style, self.font_object = Style(), Font()


class FakeDoc:
    def __init__(self, log):
        self.log = log

    def create_range(self, start, end_):
        self.log.append(("range", (start, end_)))
        return FakeRange(self.log, start, end_)


@pytest.fixture
def word(monkeypatch):
    log, sent = [], []
    places = {}  # paragraph number -> (start, end), as Word answers them

    def bounds(doc, index):
        log.append(("bounds", index))
        return places[index]

    def batch(document, ops):
        sent.append(ops)
        return [None] * len(ops)

    monkeypatch.setattr(mac, "_bounds", bounds)
    monkeypatch.setattr(mac, "_full", lambda doc: "/x/doc.docx")
    monkeypatch.setattr(mac, "_style_value", lambda doc, name: f"<{name}>")
    monkeypatch.setattr(_vba, "batch", batch)
    return FakeDoc(log), log, sent, places


PARAS = [{"text": "Title", "style": "Heading 1"},
         {"text": "café \U0001F600", "style": "Normal"},  # the emoji is 2 units
         {"text": "one\vtwo", "style": "Normal"},
         {"text": "Mine", "style": "My Style"}]
TEXTS = [p["text"] for p in PARAS]
# From 100: "Title" 5+1, "café 😀" 7+1, "one\vtwo" 7+1, "Mine" 4+1
SPANS = [(100, 106), (106, 114), (114, 122), (122, 127)]


def test_the_runs_go_to_the_bridge_in_one_request(word):
    doc, log, sent, places = word
    places.update({3: (100, 106), 6: (122, 127)})
    mac._style_paragraphs(doc, PARAS, TEXTS, 3)
    assert log == [("bounds", 3), ("bounds", 6)]  # nothing else asked over Apple Events
    assert sent == [[
        ("let", "Range(n100;n106)", "Style", -2), ("call", "Range(n100;n106)/Font", "Reset"),
        ("let", "Range(n106;n122)", "Style", -1), ("call", "Range(n106;n122)/Font", "Reset"),
        ("let", "Range(n122;n127)", "Style", "My Style"),
        ("call", "Range(n122;n127)/Font", "Reset")]]


@pytest.mark.parametrize("refusal", [Unavailable("off"), BridgeError("no")])
def test_without_the_bridge_a_run_takes_three_events(word, monkeypatch, refusal):
    doc, log, sent, places = word
    places.update({3: (100, 106), 6: (122, 127)})

    def refuse(document, ops):
        raise refusal

    monkeypatch.setattr(_vba, "batch", refuse)
    mac._style_paragraphs(doc, PARAS, TEXTS, 3)
    assert log == [("bounds", 3), ("bounds", 6),
                   ("range", (100, 106)), ("style", (100, 106), "<Heading 1>"),
                   ("reset", (100, 106)),
                   ("range", (106, 122)), ("style", (106, 122), "<Normal>"),
                   ("reset", (106, 122)),
                   ("range", (122, 127)), ("style", (122, 127), "<My Style>"),
                   ("reset", (122, 127))]


def test_places_word_disagrees_with_are_asked_for(word):
    """Word changed the text (the last paragraph ends elsewhere): each run's
    places are asked for, as before, and the bridge is not used."""
    doc, log, sent, places = word
    places.update({3: (100, 106), 4: (106, 115), 5: (115, 123), 6: (123, 128)})
    mac._style_paragraphs(doc, PARAS, TEXTS, 3)
    assert sent == []
    assert ("range", (106, 123)) in log and ("range", (123, 128)) in log


def test_a_style_that_is_not_there_stops_before_anything_is_styled(word, monkeypatch):
    doc, log, sent, places = word

    def missing(doc, name):
        if name == "My Style":
            raise ValueError("There is no style 'My Style'.")
        return f"<{name}>"

    monkeypatch.setattr(mac, "_style_value", missing)
    with pytest.raises(ValueError, match="no style 'My Style'"):
        mac._style_paragraphs(doc, PARAS, TEXTS, 3)
    assert sent == [] and log == []


def test_paragraphs_without_a_style_ask_nothing(word):
    doc, log, sent, places = word
    mac._style_paragraphs(doc, [{"text": "a"}], ["a"], 1)
    assert log == [] and sent == []


def test_new_spans_count_utf16_units_and_the_paragraph_mark(word):
    doc, log, sent, places = word
    places.update({3: (100, 106), 6: (122, 127)})
    assert mac._new_spans(doc, TEXTS, 3) == SPANS
