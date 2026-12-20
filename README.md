<h1 align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ms-word-mcp/main/assets/word-mcp-logo-letter.svg" alt="Word MCP (ms-word-mcp)" width="400">
</h1>

<p align="center">
  <strong>English (en)</strong> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
</p>

<p align="center">
  <a href="https://pypi.org/project/ms-word-mcp/"><img src="https://img.shields.io/pypi/v/ms-word-mcp.svg" alt="PyPI"></a>
  <a href="https://www.python.org/"><img src="https://img.shields.io/badge/Python-3.10%2B-blue.svg" alt="Python"></a>
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/LICENSE"><img src="https://img.shields.io/badge/License-MIT-green.svg" alt="License"></a>
  <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS-0078d4.svg" alt="Platform">
  <a href="https://pepy.tech/projects/ms-word-mcp"><img src="https://static.pepy.tech/personalized-badge/ms-word-mcp?period=total&units=ABBREVIATION&left_color=BLACK&right_color=GREEN&left_text=downloads" alt="Downloads"></a>
  <a href="https://github.com/ykuwai/ms-word-mcp/stargazers"><img src="https://img.shields.io/github/stars/ykuwai/ms-word-mcp?style=flat" alt="GitHub stars"></a>
</p>

<p align="center">
  <strong>Real-time Microsoft Word control on Windows and macOS —<br>an MCP server with <!--tools-->108<!--/tools--> tools that works in the document beside you.</strong>
</p>

<p align="center">
  🧩 One of three sister projects for the Office apps: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <strong>Word</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **Not a Microsoft product.** ms-word-mcp is an independent, open-source project. It is not made, endorsed, sponsored or supported by Microsoft, and it is not affiliated with Microsoft in any way. Microsoft, Word, Microsoft 365 and Office are trademarks of the Microsoft group of companies; they appear here only to name the software this project works with.

An MCP (Model Context Protocol) server that gives AI agents control of a live Microsoft Word, over COM on Windows and Apple Events on macOS. Unlike file-based libraries such as python-docx, it works in the Word you have open, and you can keep typing while it writes elsewhere in the same document.

> **Status:** stable (1.x). Tool names, arguments and settings keep working through every 1.x release. See [What 1.x Keeps](#-what-1x-keeps).

## 🎬 Demo

An agent writing a two-page proposal in a live Word window (4x speed):

https://github.com/user-attachments/assets/74cf44dc-807b-4fd1-9a39-36a8a9e1b414

## ✨ Key Features

- **Working beside you** — Every write goes through a range, never your cursor or selection. The window scrolls to what changed
- **Read back after every write** — A result says what Word actually holds now, and lists under `warnings` whatever did not take
- **Every script** — Latin, East Asian (Chinese, Japanese, Korean) and complex-script (Arabic, Hebrew...) text each have their own font; grid spacing, ruby, emphasis marks, vertical text and full-width numbering are built in
- **Styles first** — Every character and paragraph property can be set on a style as well as on text, so a document's look is defined once
- **Equations** — From LaTeX or UnicodeMath, built by Word's own equation editor, numbered (1), (2)... at the right margin by fields that renumber themselves
- **Sees the page** — The model can look at a picture of a page as Word lays it out, without capturing your screen
- **Safe by default** — Macros stay off while a document opens, and fields that reach outside the document are refused unless you allow them
- **Windows and macOS** — The same tools, arguments and answers; where Word for Mac cannot do something, the tool says so

## 📋 Requirements

- Windows 10 or 11, or macOS
- Microsoft Word (Microsoft 365 or 2021 and later)
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

On macOS the first tool call raises the system's automation prompt, and Word has to be allowed there once. See [macOS support](#-macos-support) for what differs.

## 🚀 Getting Started

Standard config — works in Claude Desktop, Cursor, `.mcp.json`, and most other MCP clients:

```json
{
  "mcpServers": {
    "word": {
      "command": "uvx",
      "args": ["ms-word-mcp"]
    }
  }
}
```

### Claude Code

**User-scoped** (available in all projects)
```bash
claude mcp add --scope user word uvx ms-word-mcp
```

**Project-scoped** (stored in `.mcp.json`, shared with your team)
```bash
claude mcp add --scope project word uvx ms-word-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-word-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy13b3JkLW1jcCJdfQ==)

Or add manually to `~/.cursor/mcp.json` using the standard config above.

### Claude Desktop

Edit `claude_desktop_config.json` using the standard config above. It is at `%APPDATA%\Claude\` on Windows and `~/Library/Application Support/Claude/` on macOS.

### Codex

Edit `~/.codex/config.toml`:

```toml
[mcp_servers.ms-word-mcp]
command = "uvx"
args = ["ms-word-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"word","command":"uvx","args":["ms-word-mcp"]}'
```

### From source

```bash
git clone https://github.com/ykuwai/ms-word-mcp.git
cd ms-word-mcp
uv sync
```

```json
{
  "mcpServers": {
    "word": {
      "command": "uv",
      "args": ["--directory", "/path/to/ms-word-mcp", "run", "ms-word-mcp"]
    }
  }
}
```

## 🛠️ Tool Categories

Documents, reading, writing, formatting, styles, lists, tables, pictures, captions and cross-references, the page, equations, floating shapes and pictures, footnotes and endnotes, comments, spelling and a health check, hyperlinks and bookmarks, fields and tables of contents, the view, a picture of a page, and undo.

The full list of tools, by category, is in [TOOLS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/TOOLS.md). Comments are not here yet.

## 💡 Example Prompts

Just describe what you want in plain language — no code required.

**Simple** — topic only

> *"Write a one-page memo announcing the move to a four-day work week."*

**With a look** — topic and style

> *"Write a two-page proposal for a new office library. Serif body text, navy headings, and a table of the costs."*

**Fixing what exists** — an open document

> *"Open report.docx. The headings are only bold text and the bullets are typed by hand: turn them into real headings and lists, then add a table of contents."*

**Japanese layout**

> *"Set this notice in vertical Japanese on A4, 40 characters by 30 lines, with ruby on the difficult names."*

**Mathematics**

> *"Add the normal distribution's density as a numbered equation after the second paragraph, and refer to it by its number in the text."*

**Keywords that help:**

| Aspect | Keywords / Phrases | What it does |
|---|---|---|
| **Structure** | `real headings` · `table of contents` · `numbered sections` | Uses Word's styles and fields, so navigation and page numbers work |
| **Look** | `serif body` · `navy headings` · `Yu Mincho for Japanese` | Defines the look on styles, once for the document |
| **Page** | `A4` · `two columns` · `40 characters by 30 lines` · `page numbers at the foot` | Sets paper, margins, columns and the document grid |
| **Tables** | `table of the costs` · `merge the header` · `shade the first row` | Builds the table with all its cells at once, then formats it |
| **Pictures and shapes** | `caption each figure` · `wrap the text around it` · `behind the text` | Adds captions and cross-references, or floats pictures and shapes |
| **Checking** | `check how each page looks` | Has the model look at the page images and correct the layout |

## ⚙️ Advanced Configuration

Set these in the server's `env`.

| Variable | Default | What it does |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` lists three tools (`word_describe`, `word_run`, `word_run_steps`) that reach all the others, which saves a large part of the context window. `full` lists every tool by its own name, for clients that approve or block tools one by one |
| `WORD_FOLLOW_EDITS` | `on` | `off` leaves the window where you put it while the model writes. You can also ask the assistant to stop following edits at any point |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | `on` allows fields that reach outside the document, such as INCLUDETEXT, LINK and DDE |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | `on` allows files on network paths |
| `WORD_VBA_BRIDGE` | `on` | Loads a few of the server's own macros into Word. They read and replace text much faster, and on macOS reach what Word for Mac's scripting cannot. `off` leaves them out |
| `WORD_EXTENSIONS` | off | Loads support for third-party Word add-ins by name (`mendeley`), or `all`. See [EXTENSIONS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/EXTENSIONS.md) |
| `WORD_MAC_FILES_DIR` | the document's folder | On macOS, where Word writes the PDF a page picture is drawn from, for a moment |

```json
{
  "mcpServers": {
    "word": {
      "command": "uvx",
      "args": ["ms-word-mcp"],
      "env": { "WORD_FOLLOW_EDITS": "off" }
    }
  }
}
```

### 🔒 Security

The server runs on your computer with your permissions. It opens no port and makes no network request of its own. An AI using it can read and change any document open in Word, and text inside a document can try to steer it, so check what it does with documents you received from someone else. Macros stay off while a document opens, the only macros the server runs are its own, and fields and network paths that reach outside the document are refused unless you allow them above. A document opened through the server does not get Word's Protected View, so open only documents you would open yourself. To report a vulnerability, see [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 What 1.x Keeps

Tool names and their arguments, the fields a tool returns, catalog mode and the settings above keep working through every 1.x release. New ones may be added. Anything that is to go is first marked deprecated, keeps working, and is removed no earlier than 2.0. The wording of messages, the macros themselves and extensions for third-party add-ins are not covered.

## 🍎 macOS Support

The same tools work on macOS. Where Word for Mac's scripting cannot reach something, such as content controls, comment replies, grouping shapes or right-to-left paragraphs, the server's macros fill in, and without them the tool says so.

- Each change is its own Undo step
- Word for Mac is sandboxed, so saving outside its own folder may make Word ask for access, and macOS may ask once whether the server's app may use Word's data
- On macOS 14 and later, the app that runs the server needs Full Disk Access for the macros to load

## 🧩 Sister Projects

Word MCP is one of three sister projects that give AI agents the Office apps open on your own computer. They are built the same way: each drives the real app that is open on your desktop (over COM on Windows and Apple Events on macOS), works on both platforms, and lists its tools in catalog mode. Use them together for the whole Office suite:

| Project | App | Install | Maintainer |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-word-mcp** (this project) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

For example, one agent can read the figures from a Word report, build slides from them in PowerPoint, and leave a draft in Outlook with the deck attached.

## 🤝 Contributing

Pull requests are welcome. Base them on `develop`, one topic each, with tests.

```bash
uv run pytest -q                    # no Word needed
uv run python scripts/live_check.py # runs every tool on a real Word, in a scratch document
```

The live check creates a document, runs the tools on it, prints PASS or FAIL for each step, exports a PDF and closes the document. It touches no other document.

On Windows, while a client has the server running, `uv sync` cannot replace `.venv\Scripts\ms-word-mcp.exe`; run the tests with `uv run --no-sync`, or stop the server first.

## 📄 License

MIT

## 🙏 Credits

- [@AlonSoko](https://github.com/AlonSoko) — a major contributor, with dozens of pull requests
- [ppt-mcp](https://github.com/ykuwai/ppt-mcp) — the design this server is built on
- [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk) — MCP server framework
- [pywin32](https://github.com/mhammond/pywin32) — Windows COM automation
- [appscript](https://github.com/hhas/appscript) — macOS Apple Event bridge
- [Model Context Protocol](https://modelcontextprotocol.io/) — by Anthropic
