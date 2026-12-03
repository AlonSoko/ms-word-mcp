# Extensions

Word's own object model is the core of ms-word-mcp. Third-party Word add-ins
keep things of their own in a document: a reference manager's citations, a
template's fields. Support for one such add-in is an **extension**: a module
of `src/ms_word_mcp/extensions/`, loaded only when you turn it on.

## Turning extensions on

Every extension is off unless the `WORD_EXTENSIONS` setting names it:

| `WORD_EXTENSIONS` | What loads |
|---|---|
| not set, empty, `off` or `none` | no extension (the default) |
| `mendeley` | that one |
| `mendeley,other` | those, separated by commas |
| `all` | every extension there is |

Set it in the MCP client's environment for the server, for example:

```json
{
  "mcpServers": {
    "word": {
      "command": "ms-word-mcp",
      "env": { "WORD_EXTENSIONS": "mendeley" }
    }
  }
}
```

`word_get_app_info` says which extensions there are and which are on
(`extensions`). A name that is no extension is not an error that stops the
server: it is logged, reported there under `unknown`, and the others load.

An extension's tools appear in word_describe's catalog under a heading of
their own, after the core's, and work the same way: through `word_run` and
`word_run_steps` in catalog mode, listed themselves with
`WORD_TOOL_MODE=full`.

## Writing one

An extension's `__init__.py` declares:

| Name | What |
|---|---|
| `NAME` | the name `WORD_EXTENSIONS` takes, lower case |
| `ADD_IN` | the Word add-in it works with |
| `DESCRIPTION` | what it adds, in a line |
| `AREA` | the heading of its tools in word_describe's catalog |
| `register(mcp)` | adds its tools, as a module of `tools/` does |

An extension is a folder of its own, so that two extensions never share a
file:

| Path | What |
|---|---|
| `extensions/<name>/__init__.py` | the extension |
| `extensions/<name>/README.md` | its tools and how they work |
| `extensions/<name>/tests/` | its unit tests (`test_*.py`): `pytest` runs them with the core's |
| `extensions/<name>/tests/live.py` | `run(lc)`: its live steps, which `scripts/live_check.py` runs for each extension `WORD_EXTENSIONS` names (`WORD_EXTENSIONS=all` for every one), with itself as `lc` (`lc.step`, `lc.call_document`, the tool modules) |

The wheel leaves each extension's `tests/` out.

Its tools follow the core's rules: each has a Windows body and a Mac body
(`@mac_impl`), takes its arguments as one pydantic `Input`, and answers a
dict. It builds on the core's helpers rather than reaching into Word again:
`tools/content_controls.py` for content controls, which work on both
platforms (on the Mac through the VBA bridge).

It may also declare `REQUIRES`: the modules it needs that ms-word-mcp does
not, each with how to install it, as a package extra
(`{"py_mini_racer": "pip install ms-word-mcp[mendeley]"}`). Turned on
without them, it is not loaded, and `word_get_app_info` says what to install.

A module that lacks one of the names above, needs what is not installed, or
fails to import or register, is left out, logged, and reported under
`broken` with why; the server starts without it.

The core's documentation (README, TOOLS.md) lists the core's tools; an
extension's tools are listed in its README.

## The extensions

| Extension | For | Its README |
|---|---|---|
| `mendeley` | Mendeley Cite, Mendeley Reference Manager's Word add-in (and Mendeley Desktop's older citations) | [mendeley/README.md](../src/ms_word_mcp/extensions/mendeley/README.md) |
