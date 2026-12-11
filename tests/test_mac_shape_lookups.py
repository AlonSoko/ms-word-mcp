"""Word for Mac finds shapes with fewer Apple Events.

Making one shape read every shape's name one at a time, and the shapes of every
header and footer of every section, 4 times or more (checking the name, before
and after making it, finding it again for the answer): 170 to 276 events a
shape, growing by about 9 with each shape already there (Word 16.114). The
body's names now come in one event, and while a shape is made in the body the
headers' and footers' shapes are read once.
"""

from __future__ import annotations

import pytest

from ms_word_mcp.tools import shapes

appscript = pytest.importorskip("appscript")  # Word for Mac's side; not on Windows


class Names:
    def __init__(self, doc):
        self.doc = doc

    def get(self):
        self.doc.asked.append("every name")
        if self.doc.bulk is Exception:
            raise RuntimeError("-1728")
        return self.doc.bulk


class Shape:
    def __init__(self, doc, i):
        self.doc, self.i = doc, i

    @property
    def name(self):
        doc, i = self.doc, self.i

        class One:
            def get(_):
                doc.asked.append(f"name {i}")
                return doc.names[i - 1]

        return One()


class Shapes:
    def __init__(self, doc):
        self.doc = doc
        self.name = Names(doc)

    def __getitem__(self, i):
        return Shape(self.doc, i)


class Doc:
    def __init__(self, names, bulk=None):
        self.names, self.asked = names, []
        self.bulk = list(names) if bulk is None else bulk
        self.shapes = Shapes(self)

    def count(self, each):
        return len(self.names)


@pytest.fixture(autouse=True)
def _k(monkeypatch):
    monkeypatch.setattr(appscript, "k", type("K", (), {"shape": "shape"}))


def test_the_names_come_in_one_event():
    doc = Doc(["Hub", "Box 1", "Box 2"])
    assert shapes._mac_names(doc) == ["Hub", "Box 1", "Box 2"]
    assert doc.asked == ["every name"]


@pytest.mark.parametrize("bulk", [Exception, ["Hub"], ["Hub", None, "Box 2"]])
def test_names_are_asked_one_by_one_when_the_one_event_does_not_answer_them(bulk):
    doc = Doc(["Hub", "Box 1", "Box 2"], bulk=bulk)
    assert shapes._mac_names(doc) == ["Hub", "Box 1", "Box 2"]
    assert doc.asked[-3:] == ["name 1", "name 2", "name 3"]


def test_no_shapes_asks_nothing_more():
    doc = Doc([])
    assert shapes._mac_names(doc) == [] and doc.asked == []


@pytest.fixture
def hf_reads(monkeypatch):
    reads = []

    def read(doc):
        reads.append(doc)
        return [("ref", "Logo", ("header", "primary", 1))]

    monkeypatch.setattr(shapes, "_mac_read_hf_shapes", read)
    return reads


def test_headers_are_read_once_while_a_shape_is_made_in_the_body(hf_reads):
    with shapes._headers_unchanged({"name": "Box"}):
        for _ in range(4):
            assert shapes._mac_hf_shapes("doc") == [("ref", "Logo", ("header", "primary", 1))]
    assert len(hf_reads) == 1
    shapes._mac_hf_shapes("doc")  # outside: read again
    assert len(hf_reads) == 2


def test_headers_are_read_each_time_when_the_shape_goes_into_one(hf_reads):
    spec = {"header_footer": {"section": 1, "part": "header", "which": "primary"}}
    with shapes._headers_unchanged(spec):
        shapes._mac_hf_shapes("doc")
        shapes._mac_hf_shapes("doc")
    assert len(hf_reads) == 2


def test_a_caller_cannot_change_what_is_kept(hf_reads):
    with shapes._headers_unchanged({}):
        shapes._mac_hf_shapes("doc").clear()
        assert shapes._mac_hf_shapes("doc") == [("ref", "Logo", ("header", "primary", 1))]
