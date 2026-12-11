"""Tables: the parts that do not need Word."""

import pytest
from pydantic import ValidationError

from ms_word_mcp.tools import tables


def test_a_tables_text_is_cut_into_rows_of_cells():
    # Each cell ends in \r\x07, and so does each row after its cells.
    text = "Item\r\x07Qty\r\x07\r\x07Two\rlines\r\x07\r\x07\r\x07"
    assert tables._rows_from_tokens(text, [2, 2]) == [["Item", "Qty"], ["Two\nlines", ""]]


def test_rows_of_merged_cells_hold_fewer_cells():
    text = "Total\r\x07\r\x07a\r\x07b\r\x07\r\x07"
    assert tables._rows_from_tokens(text, [1, 2]) == [["Total"], ["a", "b"]]


def _settled(heading_rows, after_row, n, total, bold_rows=()):
    done = []
    tables._settle_new_rows(lambda r: r in heading_rows, lambda r: r in bold_rows,
                            lambda r, h, b: done.append((r, h, b)), after_row,
                            after_row + 1, n, total)
    return done


def test_rows_added_under_the_headings_are_plain_data():
    assert _settled({1}, 1, 2, 3) == [(2, False, False), (3, False, False)]


def test_rows_added_inside_or_above_the_headings_stay_as_they_came():
    assert _settled({1, 2, 3}, 1, 1, 4) == []
    assert _settled({1, 2}, 0, 1, 3) == []


def test_rows_added_among_data_take_the_bold_of_the_row_above():
    # Added before a bold total row (row 5), after a plain row 4.
    assert _settled({1}, 4, 1, 6, bold_rows={6}) == [(5, None, False)]
    assert _settled({1}, 3, 1, 5, bold_rows={3}) == [(4, None, True)]


def test_columns_wider_than_the_text_warn():
    assert tables._width_warning([200, 240], 424.0)
    assert tables._width_warning([200, 224], 424.0) == []


def test_insert_checks_its_shape():
    ok = tables.InsertTableInput(rows=[["a", "b"], ["c"]], column_widths=[100, 50])
    assert ok.header_rows == 1
    with pytest.raises(ValidationError, match="2 columns"):
        tables.InsertTableInput(rows=[["a", "b"]], column_widths=[100])
    with pytest.raises(ValidationError, match="not both"):
        tables.InsertTableInput(rows=[["a"]], after=1, before=2)
    with pytest.raises(ValidationError, match="header_rows"):
        tables.InsertTableInput(rows=[["a"]], header_rows=2)


def test_format_cells_needs_something_to_do():
    with pytest.raises(ValidationError, match="at least one"):
        tables.FormatCellsInput(table=1)
    assert tables.FormatCellsInput(table=1, shading="none").shading == "none"


def test_new_lines_in_a_cell_become_line_breaks():
    assert tables._text("a\nb\r\nc") == "a\vb\vc"


def test_a_color_differing_across_a_range_has_no_rgb():
    from ms_word_mcp.tools import _props as P

    assert P.hex_of(P.WD_UNDEFINED) is None          # wdUndefined, not #7F9698
    assert P.hex_of(P.WD_COLOR_AUTOMATIC) is None
    assert P.hex_of(-738148353) is None              # a theme colour (0xD400BFFF)
    assert P.hex_of(0x00D06F1F) == "#1F6FD0"
