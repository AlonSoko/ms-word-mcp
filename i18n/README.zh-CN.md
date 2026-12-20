<h1 align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ms-word-mcp/main/assets/word-mcp-logo-letter.svg" alt="Word MCP (ms-word-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <strong>简体中文 (zh-CN)</strong> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>在 Windows 和 macOS 上实时控制 Microsoft Word —<br>提供 <!--tools-->108<!--/tools--> 个工具的 MCP 服务器，就在你身边的文档里工作。</strong>
</p>

<p align="center">
  🧩 面向 Office 应用的三个姊妹项目之一： <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <strong>Word</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **这不是 Microsoft 的产品。** ms-word-mcp 是一个独立的开源项目，并非由 Microsoft 开发、认可、赞助或支持，与 Microsoft 没有任何关联。Microsoft、Word、Microsoft 365 和 Office 是 Microsoft 集团的商标，此处仅用于说明本项目所配合的软件。

这是一个 MCP（Model Context Protocol）服务器，让 AI 智能体能够控制正在运行的 Microsoft Word：在 Windows 上通过 COM，在 macOS 上通过 Apple Events。与 python-docx 这类基于文件的库不同，它直接在你打开的 Word 中工作；它在文档的别处写入时，你可以在同一个文档里继续打字。

> **状态：** 稳定版（1.x）。工具名称、参数和设置在整个 1.x 期间保持可用。参见[1.x 保持不变的内容](#-1x-保持不变的内容)。

## 🎬 演示

智能体在打开的 Word 窗口中撰写两页提案（4 倍速）：

https://github.com/user-attachments/assets/74cf44dc-807b-4fd1-9a39-36a8a9e1b414

## ✨ 主要特性

- **在你身边工作** — 每次写入都通过区域（Range）进行，从不动用你的光标或选区。窗口会滚动到改动之处
- **每次写入后读回** — 结果会说明 Word 现在实际的内容，没有生效的部分列在 `warnings` 中
- **支持各种文字** — 西文、东亚文字（中文、日文、韩文）和复杂文种（阿拉伯文、希伯来文等）各有自己的字体；网格间距、拼音指南（ruby）、着重号、竖排和全角编号均已内置
- **样式优先** — 每个字符和段落属性既可以设在文字上，也可以设在样式上，文档的外观只需定义一次
- **公式** — 由 LaTeX 或 UnicodeMath 生成，用 Word 自己的公式编辑器构建，右边距处的编号 (1)、(2)… 由会自动重新编号的域实现
- **看到页面** — 模型可以查看 Word 排好版的页面图片，不会截取你的屏幕
- **默认安全** — 打开文档期间宏保持关闭；会触及文档以外内容的域，除非你允许，否则一律拒绝
- **Windows 和 macOS** — 工具、参数和返回结果都相同；遇到 Mac 版 Word 做不到的事，工具会明确说明

## 📋 环境要求

- Windows 10 或 11，或 macOS
- Microsoft Word（Microsoft 365 或 2021 及以上版本）
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

在 macOS 上，第一次调用工具时系统会弹出自动化授权提示，需要在其中允许一次 Word。与 Windows 的差异请参阅 [macOS 支持](#macos-support)。

## 🚀 快速开始

标准配置 — 适用于 Claude Desktop、Cursor、`.mcp.json` 以及大多数其他 MCP 客户端：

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

**用户级**（所有项目可用）
```bash
claude mcp add --scope user word uvx ms-word-mcp
```

**项目级**（保存在 `.mcp.json` 中，可与团队共享）
```bash
claude mcp add --scope project word uvx ms-word-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-word-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy13b3JkLW1jcCJdfQ==)

也可以手动把上面的标准配置加到 `~/.cursor/mcp.json` 中。

### Claude Desktop

用上面的标准配置编辑 `claude_desktop_config.json`。该文件在 Windows 上位于 `%APPDATA%\Claude\`，在 macOS 上位于 `~/Library/Application Support/Claude/`。

### Codex

编辑 `~/.codex/config.toml`：

```toml
[mcp_servers.ms-word-mcp]
command = "uvx"
args = ["ms-word-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"word","command":"uvx","args":["ms-word-mcp"]}'
```

### 从源码运行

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

## 🛠️ 工具类别

文档、读取、写入、格式、样式、列表、表格、图片、题注和交叉引用、页面、公式、浮动形状和图片、脚注和尾注、批注、拼写和健康检查、超链接和书签、域和目录、视图、页面图片，以及撤销。

全部工具按类别列在 [TOOLS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/TOOLS.md)（英文）中。批注暂未列入。

## 💡 提示词示例

用平常的话描述你想要什么就行，不需要写代码。

**简单** — 只给主题

> *“写一页备忘录，宣布改为每周四天工作制。”*

**指定外观** — 主题 + 风格

> *“写一份两页的提案，建议新设一个办公室图书角。正文用衬线字体，标题用海军蓝，再加一张费用表。”*

**修改现有文档** — 一个已打开的文档

> *“打开 report.docx。里面的标题只是加粗的文字，项目符号是手打的：把它们改成真正的标题和列表，然后加上目录。”*

**日文版式**

> *“把这份通知排成 A4 竖排日文，每行 40 字、每页 30 行，难读的名字加上注音。”*

**数学**

> *“在第二段之后插入正态分布的概率密度，作为带编号的公式，并在正文中按编号引用它。”*

**有帮助的关键词：**

| 方面 | 关键词 / 说法 | 作用 |
|---|---|---|
| **结构** | `真正的标题` · `目录` · `带编号的章节` | 使用 Word 的样式和域，导航窗格和页码都能正常工作 |
| **外观** | `衬线正文` · `海军蓝标题` · `日文用 Yu Mincho` | 在样式上定义外观，整个文档只需一次 |
| **页面** | `A4` · `两栏` · `每行 40 字、每页 30 行` · `页脚放页码` | 设置纸张、页边距、分栏和文档网格 |
| **表格** | `费用表` · `合并表头` · `首行加底纹` | 一次填好所有单元格建表，再设置格式 |
| **图片和形状** | `给每张图加题注` · `文字环绕` · `衬于文字下方` | 添加题注和交叉引用，或让图片和形状浮动 |
| **检查** | `检查每页的效果` | 让模型查看页面图片并修正版式 |

## ⚙️ 高级配置

在服务器的 `env` 中设置。

| 变量 | 默认值 | 作用 |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` 只列出三个可调用其余所有工具的工具（`word_describe`、`word_run`、`word_run_steps`），可节省大量上下文。`full` 按名称列出每个工具，适合逐个批准或禁止工具的客户端 |
| `WORD_FOLLOW_EDITS` | `on` | `off` 时模型写入期间窗口保持不动。也可以在对话中随时让助手停止跟随 |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | `on` 时允许 INCLUDETEXT、LINK、DDE 等指向文档外部的域 |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | `on` 时允许网络路径上的文件 |
| `WORD_VBA_BRIDGE` | `on` | 把服务器自带的几个宏加载到 Word。它们读取和替换文本快得多，并在 macOS 上补足 Mac 版 Word 脚本够不到的功能。`off` 时不加载 |
| `WORD_EXTENSIONS` | 关 | 按名称（`mendeley`）或 `all` 加载对第三方 Word 加载项的支持。见 [EXTENSIONS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/EXTENSIONS.md) |
| `WORD_MAC_FILES_DIR` | 文档所在文件夹 | 在 macOS 上，Word 为绘制页面图片而临时写出 PDF 的位置 |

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

### 🔒 安全

服务器在你的电脑上以你的权限运行。它不开放端口，也不自行发起网络请求。使用它的 AI 可以读写 Word 中打开的任何文档，文档里的文字也可能试图引导 AI，所以对别人发来的文档，请留意它做了什么。打开文档时宏保持关闭，服务器只运行自己的宏，指向文档外部的域和网络路径除非你在上面的设置中允许，否则都会被拒绝。通过服务器打开的文档不会进入 Word 的受保护视图，所以只打开你自己也会打开的文档。报告漏洞请见 [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md)。

## 🔒 1.x 保持不变的内容

工具名称及其参数、工具返回的字段、目录模式和上面的设置在整个 1.x 期间都保持可用。可能会新增内容。要移除的内容会先标为弃用，继续可用，最早在 2.0 才移除。消息的措辞、宏本身以及第三方加载项的扩展不在此列。

<a id="macos-support"></a>

## 🍎 macOS 支持

在 macOS 上可以使用相同的工具。内容控件、批注回复、组合形状、从右到左的段落等 Mac 版 Word 脚本够不到的地方，由服务器的宏补足，没有宏时工具会直接说明。

- 每次修改都是单独的一步撤销
- Mac 版 Word 运行在沙盒中，保存到它自己的文件夹以外可能会让 Word 请求访问权限，macOS 也可能询问一次服务器所在的应用能否使用 Word 的数据
- 在 macOS 14 及以上，运行服务器的应用需要完全磁盘访问权限才能加载宏

## 🧩 姊妹项目

Word MCP 是三个姊妹项目之一，它们让 AI 智能体使用你电脑上打开的 Office 应用。三者的做法相同：操作你桌面上打开的真实应用（Windows 上通过 COM，macOS 上通过 Apple Events），两个平台都能用，并以目录模式列出工具。把它们一起用，就能覆盖整个 Office 套件：

| 项目 | 应用 | 安装 | 维护者 |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-word-mcp** （本项目） | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

例如，一个智能体可以从 Word 报告中读出数字，在 PowerPoint 里做成幻灯片，再在 Outlook 里留下一封附上这份幻灯片的草稿。

## 🤝 参与贡献

欢迎提交拉取请求。请基于 `develop` 分支，每个请求只涉及一个主题，并附带测试。

```bash
uv run pytest -q                    # no Word needed
uv run python scripts/live_check.py # runs every tool on a real Word, in a scratch document
```

实机检查会新建一个文档，在其中运行各个工具，为每一步打印 PASS 或 FAIL，导出一个 PDF 并关闭该文档。它不会触碰其他任何文档。

在 Windows 上，客户端运行着服务器时，`uv sync` 无法替换 `.venv\Scripts\ms-word-mcp.exe`；请用 `uv run --no-sync` 运行测试，或先停止服务器。

## 📄 许可证

MIT

## 🙏 致谢

- [@AlonSoko](https://github.com/AlonSoko) — 主要贡献者，提交了数十个拉取请求
- [ppt-mcp](https://github.com/ykuwai/ppt-mcp) — 本服务器所依据的设计
- [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk) — MCP 服务器框架
- [pywin32](https://github.com/mhammond/pywin32) — Windows COM 自动化
- [appscript](https://github.com/hhas/appscript) — macOS Apple Event 桥接
- [Model Context Protocol](https://modelcontextprotocol.io/) — 由 Anthropic 推出
