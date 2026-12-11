"""A new table's cells are written on the Mac in one VBA bridge request."""
from types import SimpleNamespace

from ms_word_mcp.tools import _vba, mac, tables


def _table(start=100, end=180):
    value = lambda v: SimpleNamespace(get=lambda: v)  # noqa: E731
    return SimpleNamespace(text_object=SimpleNamespace(start_of_content=value(start),
                                                       end_of_content=value(end)))


def _bridge(monkeypatch, fail=None, why=None):
    sent = []

    def batch(document, ops):
        sent.append((document, ops))
        if fail:
            raise fail

    monkeypatch.setattr(_vba, "usable", lambda: why)
    monkeypatch.setattr(_vba, "batch", batch)
    monkeypatch.setattr(mac, "_full", lambda doc: "/docs/report.docx")
    return sent


def test_the_cells_go_in_one_request_with_the_screen_off(monkeypatch):
    sent = _bridge(monkeypatch)
    rows = [["Region", "Q3"], ["North", "1.1"], ["South", ""]]
    assert tables._mac_fill_by_bridge(None, _table(), 2, rows, None) is True
    assert len(sent) == 1
    document, ops = sent[0]
    assert document == "/docs/report.docx"
    assert ops[0] == ("let", "Application", "ScreenUpdating", False)
    cells = "Range(n100;n180)/Tables/Item(n1)/Range/Cells"
    assert ops[1:] == [
        ("let", f"{cells}/Item(n1)/Range", "Text", "Region"),
        ("let", f"{cells}/Item(n2)/Range", "Text", "Q3"),
        ("let", f"{cells}/Item(n3)/Range", "Text", "North"),
        ("let", f"{cells}/Item(n4)/Range", "Text", "1.1"),
        ("let", f"{cells}/Item(n5)/Range", "Text", "South"),   # the empty cell is left
    ]


def test_a_short_row_keeps_its_cells_in_the_grid(monkeypatch):
    sent = _bridge(monkeypatch)
    rows = [["a", "b", "c"], ["d"], ["g", "h", "i"]]
    tables._mac_fill_by_bridge(None, _table(), 3, rows, None)
    texts = {op[1].split("/Cells/")[1]: op[3] for op in sent[0][1][1:]}
    assert texts == {"Item(n1)/Range": "a", "Item(n2)/Range": "b", "Item(n3)/Range": "c",
                     "Item(n4)/Range": "d",
                     "Item(n7)/Range": "g", "Item(n8)/Range": "h", "Item(n9)/Range": "i"}


def test_new_lines_become_line_breaks_as_one_by_one(monkeypatch):
    sent = _bridge(monkeypatch)
    tables._mac_fill_by_bridge(None, _table(), 1, [["one\ntwo\r\nthree"]], None)
    assert sent[0][1][1][3] == "one\vtwo\vthree"


def test_column_alignments_go_in_the_same_request(monkeypatch):
    sent = _bridge(monkeypatch)
    rows = [["a", "b", "c"], ["d", "e", "f"]]
    tables._mac_fill_by_bridge(None, _table(), 3, rows, [None, "right", "center"])
    aligned = [(op[1].split("/Cells/")[1], op[3]) for op in sent[0][1] if op[2] == "Alignment"]
    assert aligned == [("Item(n2)/Range/ParagraphFormat", 2), ("Item(n5)/Range/ParagraphFormat", 2),
                       ("Item(n3)/Range/ParagraphFormat", 1), ("Item(n6)/Range/ParagraphFormat", 1)]


def test_without_the_bridge_nothing_is_sent(monkeypatch):
    sent = _bridge(monkeypatch, why="the bridge setting is off")
    assert tables._mac_fill_by_bridge(None, _table(), 1, [["a"]], None) is False
    assert sent == []


def test_a_refused_request_leaves_the_cells_to_be_written_one_by_one(monkeypatch):
    _bridge(monkeypatch, fail=_vba.BridgeError("The requested member does not exist."))
    assert tables._mac_fill_by_bridge(None, _table(), 1, [["a"]], None) is False
    _bridge(monkeypatch, fail=_vba.Unavailable("no bridge"))
    assert tables._mac_fill_by_bridge(None, _table(), 1, [["a"]], None) is False
