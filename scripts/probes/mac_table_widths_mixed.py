"""Measure what `uniform` and a table's rows answer on Word for Mac for a table
with columns of other widths, for one whose cells' borders are set, and for
ones with merged cells, in scratch documents closed unsaved.

    uv run python scripts/probes/mac_table_widths_mixed.py
    WORD_VBA_BRIDGE=off uv run python scripts/probes/mac_table_widths_mixed.py

The second part goes through the server's tools, as a client would; with the
bridge off it measures deleting a column without it.
"""

import asyncio
import json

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


# -- through the server: a table built with widths, then given borders ------------

async def through_the_server():
    from ms_word_mcp import backend
    from ms_word_mcp.server import mcp

    async def call(tool, params):
        out = await mcp.call_tool(tool, {"params": params})
        blocks = out[0] if isinstance(out, tuple) else getattr(out, "content", out)
        return json.loads(blocks[0].text)

    def table():
        return [x for x in w.documents.get() if x.name.get() == name][0].tables[1]

    backend.word.start()
    name = (await call("word_create_document", {}))["name"]
    try:
        await call("word_insert_paragraphs", {"after": 0, "paragraphs": [
            {"text": "Costs"}, {"text": "After."}]})
        await call("word_insert_table", {"after": 1, "column_widths": [150, 230, 88], "rows": [
            ["Item", "Details", "Cost"], ["Shelving", "Six bookcases", "$4,800"],
            ["Total", "", "$19,800"]]})
        attempt("server: uniform after word_insert_table", lambda: table().uniform.get())
        line = {"style": "single", "width": 0.5, "color": "#A6B4CC"}
        await call("word_format_table_cells", {"table": 1, "size": 10,
                   "vertical_alignment": "center", "borders": {
                       "top": line, "bottom": line, "inside_horizontal": line,
                       "left": {"style": "none"}, "right": {"style": "none"},
                       "inside_vertical": {"style": "none"}}})
        attempt("server: uniform after borders", lambda: table().uniform.get())
        out = await call("word_set_table", {"table": 1, "column_widths": [138, 255, 75]})
        print("server: word_set_table widths ->", out.get("error") or [
            round(table().columns[i].width.get()) for i in (1, 2, 3)])
        out = await call("word_delete_table_columns", {"table": 1, "start": 2})
        print("server: word_delete_table_columns 2 ->", out.get("error") or out["columns"])
        await call("word_merge_table_cells", {"table": 1, "from_row": 3, "from_column": 1,
                                              "to_row": 3, "to_column": 2})
        before = table().style.name_local.get()
        out = await call("word_set_table", {"table": 1, "style": "Table Grid",
                                            "column_widths": [100, 100]})
        print("server: style and widths after a merge across ->", out.get("error"))
        print("server: style before and after ->", repr(before),
              repr(table().style.name_local.get()))
    finally:
        [x for x in w.documents.get() if x.name.get() == name][0].close(saving=k.no)


asyncio.run(through_the_server())
