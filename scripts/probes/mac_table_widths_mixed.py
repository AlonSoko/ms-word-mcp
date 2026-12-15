"""Measure what `uniform` and a table's rows answer on Word for Mac for a table
with columns of other widths, and for one with merged cells, in a scratch
document closed unsaved.

    uv run python scripts/probes/mac_table_widths_mixed.py
"""

import appscript
from appscript import k

from ms_word_mcp.backend.mac import _decode_wide_integers

_decode_wide_integers()
w = appscript.app(id="com.microsoft.Word", terms="sdef")


def attempt(label, f):
    try:
        print(f"{label} -> {f()!r}")
    except Exception as e:  # noqa: BLE001
        lines = str(e).splitlines()
        print(f"{label} FAILED: {' '.join(x.strip() for x in lines[:3])[:200]}")


def new_tables(d):
    """Three 3x3 tables, made from the last empty paragraph up."""
    d.create_range(start=0, end_=0).content.set("\r\r\r\r\r\r")
    for p in (5, 3, 1):
        s = d.paragraphs[p].text_object.start_of_content.get()
        d.make(new=k.table, at=d.create_range(start=s, end_=s),
               with_properties={k.number_of_rows: 3, k.number_of_columns: 3})
    return d.tables[1], d.tables[2], d.tables[3]


def cells_per_row(tb):
    return [tb.rows[r].cells.count() for r in range(1, int(tb.number_of_rows.get()) + 1)]


def widths(tb, ws):
    for i, width in enumerate(ws, start=1):
        tb.columns[i].preferred_width_type.set(k.preferred_width_points)
        tb.columns[i].preferred_width.set(width)
        tb.columns[i].width.set(width)
    return [round(tb.columns[i].width.get()) for i in range(1, len(ws) + 1)]


cell = lambda tb, r, c: tb.get_cell_from_table(row=r, column=c)  # noqa: E731

d = w.create_new_document()
try:
    tb, across, down = new_tables(d)
    attempt("plain: uniform", lambda: tb.uniform.get())
    attempt("mixed: set widths 150/230/88", lambda: widths(tb, [150, 230, 88]))
    attempt("mixed: uniform", lambda: tb.uniform.get())
    attempt("mixed: cells per row", lambda: cells_per_row(tb))
    attempt("mixed: set widths 138/255/75", lambda: widths(tb, [138, 255, 75]))

    attempt("across: merge (1,1)-(1,2)", lambda: cell(across, 1, 1).merge_cell(with_=cell(across, 1, 2)))
    attempt("across: uniform", lambda: across.uniform.get())
    attempt("across: number of columns", lambda: across.number_of_columns.get())
    attempt("across: cells per row", lambda: cells_per_row(across))
    attempt("across: set widths 100/100/100", lambda: widths(across, [100, 100, 100]))

    attempt("down: merge (1,1)-(2,1)", lambda: cell(down, 1, 1).merge_cell(with_=cell(down, 2, 1)))
    attempt("down: uniform", lambda: down.uniform.get())
    attempt("down: cells per row", lambda: cells_per_row(down))
    attempt("down: set widths 100/100/100", lambda: widths(down, [100, 100, 100]))
finally:
    d.close(saving=k.no)
