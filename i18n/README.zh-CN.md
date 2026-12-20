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
- **看得到页面** — `word_get_page_image` 把 Word 排出的页面以图片交给模型，不截取你的屏幕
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

## 🔍 功能详解

### 🎯 指定目标文档

`word_activate_document` 选定之后每次调用都作用于哪个文档，无论前台是哪个窗口。这个选择对整个服务器只有一个值，而 Claude Desktop 这样的客户端会让所有对话共用同一个服务器，所以几个对话同时工作时，请在每次调用时传 `document`。它只对当次调用生效，可以是完整路径或文件名。指定的文档没有打开时会报错，绝不会退而改用另一个文档。

### ✍️ 在你身边工作

写入通过区域进行，所以你的光标和选区留在原处。每次写入都会把文档窗口滚动到改动之处；如果该文档还开了第二个窗口（视图 > 新建窗口），则最后一个窗口跟随改动，第一个窗口停在你所在的位置。要让所有窗口都不动，可以在对话的任何时候让助手停止跟随编辑（它会调用 `word_follow_edits`）；设置 `WORD_FOLLOW_EDITS=off` 则让服务器一启动就是这样。在 ARM 版 Windows 上（Word 以 x64 模拟运行），在含分节符的文档中这样滚动后，曾观察到 Word 偶尔在它自己的排版代码中退出（#44）；在 x64 PC 上把同样的步骤重复 18 轮，没有出现。如果你遇到 Word 这样退出，请关闭跟随。

在 Windows 上，当文档是活动文档时，每次工具调用在 Word 中是一步撤销；否则结果会在 `undo` 中说明。

### ✅ 值得信赖的结果

每次写入都会读回 Word 现在的内容。带 `warnings` 的结果只完成了一部分，警告会说明哪些没有生效。带 `error` 的结果，除非另有说明，否则什么都没有改动。

每个成员和常量都对照过 Microsoft 的文档（[docs/reference](https://github.com/ykuwai/ms-word-mcp/tree/main/docs/reference)），文档没有写明的部分则在真实的 Word 上实测过（[docs/PROBES.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/PROBES.md)）。

### 🌏 支持各种文字

- **所有文字都有三种字体** — 西文、东亚文字和复杂文种分别设置
- **东亚版式** — 以网格行为单位的间距、以字符宽度为单位的缩进、换行规则、标点溢出边界、着重号、竖排、纵中横（竖排文字中横排的数字，`word_format_text` 的 `horizontal_in_vertical`），以及用 `word_add_ruby` 添加的拼音指南（注音假名），可用 `word_remove_ruby` 去掉
- **列表编号** — 全角数字、①、一、ア、가、א、α、а 等

### 🎨 样式

`word_set_style` 可在样式上定义任意字符和段落属性；`word_format_text` 和 `word_set_paragraph_format` 接受同样的属性，用于例外情况。英文的内置样式名（"Normal"、"Heading 1"、"TOC 1"…）在任何语言版本的 Word 中都能用。

从右到左的文字（希伯来文、阿拉伯文）：在段落或样式上设置 `direction: "right_to_left"`。段落方向改变时，Word 会保留段落的起始或末尾对齐，所以请在同一次调用中给出 `alignment` 来选定对齐的一侧；对齐方向翻转时，结果会注明。样式的新方向会作用到只使用该样式的段落（Word 会让它们保持原样，在每个段落上写入旧方向；服务器则给它们新方向）。它们的语言用 `word_set_language` 标记，对希伯来文和阿拉伯文，它设置的是 Word 的复杂文种语言；样式不能设置语言。以数字开头的段落可能丢掉数字后的空格：在文字开头加一个从右到左标记（U+200F）即可保留。

### 🧮 公式

`word_insert_equation` 接受 LaTeX 或 UnicodeMath，由 Word 自己的公式编辑器构建。使用 `numbered` 时，编号位于右边距，并且是一个域，所以插入一个公式会让后面的公式重新编号。`word_insert_inline_equation` 把公式放在段落的文字之间：文字的开头或末尾，或替换一个占位符；`word_get_equation` 和 `word_set_equation` 按它在段落中的位置（`nth`）访问它。使用 `chapter` 时，带编号的公式和题注（`word_insert_caption`）在每章内计数，如 (2.1) 和 Figure 2.1，章号取自它们之前的带编号标题。

### 🗂️ 内容控件

`word_list_content_controls`、`word_insert_content_control`、`word_set_content_control` 和 `word_delete_content_control` 读写模板、表单和加载项保存在文档中的带标记的框：它们的文字、标记、标题和锁定。即使标记长达数万个字符（加载项会把数据存在里面），也能完整传递。`word_insert_content_control` 配合 `around`，可以把文档中已有的文字连同格式一起变成控件的内容。在 Mac 上，它们通过 [VBA 桥](#the-vba-bridge) 实现，因为 Mac 版 Word 的脚本不支持内容控件。

`word_unlink_fields` 把域变成它们所显示的文字，保留原有格式：可以是某种类型（`kind`）的域，或代码中含有某段文字（`contains`）的域，范围包括正文、脚注和尾注。

### 🖼️ 形状和浮动图片

`word_insert_shape`、`word_insert_text_box`、`word_insert_line` 和 `word_insert_floating_picture` 添加对象，并设置文字环绕、位置、叠放次序、填充、线条和文字。`word_set_shape` 可在之后修改它们：裁剪图片和调淡图片，在浮动与嵌入之间切换图片，以及把形状锚定到另一个段落（`anchor_to`）。使用 `header_footer` 时，它们会放进页眉或页脚，作为每页都有的徽标或横线（在 Mac 上，页眉页脚中的浮动图片通过 [VBA 桥](#the-vba-bridge) 实现）。

### 📄 查看页面

`word_get_page_image` 返回 Word 排出的页面，让模型能检查读回文字所看不出的版式问题。在 Windows 上，页面直接来自 Word。在 macOS 上，Word 会短暂保存一个 PDF，再从中绘制页面。两者都不截取屏幕。

## ⚙️ 高级配置

| 变量 | 默认值 | 作用 |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` 只列出三个工具，通过它们调用其余工具；`full` 列出每个工具。 |
| `WORD_FOLLOW_EDITS` | `on` | 把文档窗口滚动到每处改动。服务器运行期间，可用 `word_follow_edits` 开启或关闭。 |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | 允许会触及文档以外内容的域：INCLUDETEXT、INCLUDEPICTURE、INCLUDE、LINK、IMPORT、RD、EMBED、DATABASE、DDE、DDEAUTO、MACROBUTTON、PRINT、ASK、FILLIN。关闭时，`word_insert_field` 拒绝插入它们，`word_update_fields` 让文档中已有的这类域保持原样。开启时，Word 可能会弹出自己的对话框询问你，工具会一直等到你作答。 |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | 允许使用网络路径（`\\server\share\...`）指定的文件。关闭时一律拒绝：保存到网络路径会把文档发送到那台服务器，即使只是检查文件是否存在，也会用你的凭据连接它。 |
| `WORD_VBA_BRIDGE` | `on` | 把服务器的 VBA 桥载入 Word：几个宏，可在一次调用中读取段落、查找和替换，在 Mac 上还能处理批注的回复和完成状态。关闭时，一切仍按原来的方式读取，只是更慢，且在 Mac 上会拒绝回复或解决批注。请参阅 [VBA 桥](#the-vba-bridge)。 |
| `WORD_EXTENSIONS` | off | 按名称（`mendeley`）、以逗号分隔或用 `all`，载入针对第三方 Word 加载项的扩展。默认关闭。请参阅 [docs/EXTENSIONS.md](../docs/EXTENSIONS.md)。 |
| `WORD_MAC_FILES_DIR` | 文档所在的文件夹 | macOS：Word 短暂写入 PDF（用于绘制页面图片）的位置。默认是文档自己的文件夹；从未保存过的文档则是 Word 自己的文件夹。 |

在服务器的 `env` 中设置：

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

### 工具列表：目录模式

客户端每次请求都会附上它所列出的每个工具的说明，而这些工具的说明共约 180,000 个字符。默认情况下，服务器只列出三个工具，约 2,500 个字符，模型通过它们调用其余工具：

| 工具 | 作用 |
|---|---|
| `word_describe` | 不带名称时，返回所有工具的列表，每个一行。带名称时，返回这些工具的完整说明和参数。 |
| `word_run` | 运行一个工具：`{"tool": "word_insert_paragraphs", "params": {...}}`。 |
| `word_run_steps` | 在一次调用中按顺序运行多个工具。后面的步骤可以使用前面步骤的返回值：`"$prev.key"` 是上一步的 `key`，`"$2.inserted.0.index"` 是第二步的。第一个失败的步骤会终止运行并说明原因。 |

工具本身完全相同。目录模式放弃的是在客户端中按工具控制的能力：按名称批准或禁止某个工具，只作用于上面这三个工具，而不是每个工具。依赖这种控制的客户端可设置 `WORD_TOOL_MODE=full`。

### Word 忙碌时

调用按请求的顺序逐个送达 Word。Word 打开了对话框或菜单时，调用最多等待 15 秒让它关闭，然后回复 Word 正忙。在 Windows 上超过 45 秒、在 macOS 上超过 69 秒仍未完成的调用会被放弃，服务器继续处理下一个。可能耗时更长的工具，例如大规模的查找和替换，会及时停下并返回 `complete: false` 和一条警告，以便再次调用继续。

如果 Word 没有运行，`word_create_document` 和 `word_open_document` 会启动它；其他工具会回复 Word 未运行。

<a id="the-vba-bridge"></a>

### VBA 桥

通过 COM 或 Apple Events 读取一个段落，每个属性都要问 Word 一次，200 个段落要花 8 到 27 秒。服务器附带一个 Word 模板 `ms-word-mcp-bridge.dotm`，其中的宏在 Word 内部用一次调用读完它们。宏的源码是 [`WordMcpBridge.bas`](../src/ms_word_mcp/backend/vba/WordMcpBridge.bas)，并有测试检查模板确实由它构建。

| `word_get_paragraphs`，200 个段落 | 不用桥 | 用桥 |
|---|---|---|
| Windows | 8.1 秒；带 `detail` 时 11.7 秒 | 0.28 秒；带 `detail` 时 0.30 秒 |
| macOS | 6.9 秒；带 `detail` 时 26.9 秒 | 0.45 秒；带 `detail` 时 0.53 秒 |

`word_find_replace` 也通过它实现：3,000 处匹配在一次调用中全部替换，Windows 上用时 2.4 秒，macOS 上 7.4 秒，而以前一次调用只能处理 740 处和 1,249 处。在 macOS 上它还带来了通配符搜索，整个替换也成为一步撤销。

返回结果相同，而在 Mac 上 `detail` 现在给出的内容与 Windows 一致（部分加粗的段落读作混合，主题色和自动颜色读作无）。在 Mac 上，桥还能触及 Mac 版 Word 脚本所缺少的功能：批注的回复和完成状态、添加表格列、新建样式、段落方向和制表位、复杂文种的字号和下划线颜色，以及形状的替代文字和垂直对齐方式。

第一次需要模板的调用会把它设为服务器所连接的 Word 的全局模板，服务器停止时再把它移除，让你的 Word 恢复原样。在 Windows 上，它通过 `AddIns.Add` 从包中添加。Mac 版 Word 的脚本无法添加模板，所以模板会被复制到 Word 自己的文件夹，短暂打开一下（这会基于它新建一个文档），由该文档的宏添加模板，然后关闭该文档。如果无法使用桥，例如宏被策略禁用时，工具会按原来的方式读取，`word_get_app_info` 会在 `vba_bridge` 中说明原因；`vba_bridge_version` 给出模板的版本。

在 macOS 14 及以上版本，向其他应用的文件夹写入需要用户许可：运行服务器的应用（Claude Code 是终端，Claude 桌面应用是 Claude 本身）需要获得完全磁盘访问权限（系统设置 > 隐私与安全性 > 完全磁盘访问权限），然后重启该应用。没有这项权限时无法载入桥，`vba_bridge` 会说明这一点并指出是哪个应用。

### 🔒 安全

服务器在你的电脑上以你的权限运行，通过 stdio 与一个本地客户端通信；它不打开任何端口，自身也不发出任何网络请求。

使用这些工具的 AI 可以读取和修改 Word 中打开的任何文档，打开 Word 能打开的任何文件，并在你的账户能写入或读取的任何位置保存或嵌入文件。文档、网页或其他工具返回结果中的文字可能试图操纵 AI，所以对别人发来的文档，请留意它做了什么，并在要紧的地方逐一批准它的工具调用。

服务器对此采取的措施：

- 打开文档或基于模板新建文档时，宏处于禁用状态。否则 Word 会运行它们。文档打开后宏仍保持关闭。
- 它只运行自己的宏，即包中桥模板里的宏，而且这些宏只做工具要求的事：读取段落、查找和替换、处理批注，以及在 Mac 上设置脚本触及不到的格式。设置 `WORD_VBA_BRIDGE=off` 即可不用它们。
- 会触及文档以外内容的域一律拒绝并保持不动，除非你设置了 `WORD_ALLOW_ACTIVE_FIELDS`。
- 网络路径一律拒绝，除非你设置了 `WORD_ALLOW_NETWORK_PATHS`。
- 新建的链接只能指向 http、https、mailto 或 tel，或相对于文档的路径。文档中已有的链接保持原样。

它不做的事：通过这些工具打开的文档不会进入 Word 的受保护的视图，所以只打开你自己也会打开的文档。

报告漏洞请参阅 [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md)。

## 🔒 1.x 保持不变的内容

从 1.0 起，以下内容在每个 1.x 版本中都保持可用：

- **工具名称及其参数。** 可能新增工具和可选参数，但不会重命名、删除，也不会把参数改为必填。
- **工具返回结果中的字段。** 可能出现新字段，已有字段的名称和含义不变。
- **目录模式：** `word_describe`、`word_run` 和 `word_run_steps`，以及步骤中的 `$prev` 和 `$N`。
- **[高级配置](#-高级配置)中的设置**，包括名称、取值和默认值。

要移除的内容会先在其说明和发布说明中标记为已弃用，并继续可用，最早在 2.0 才会移除。

不在此范围内：消息和警告的措辞、VBA 桥中的宏（`WORD_VBA_BRIDGE` 设置本身在范围内）、面向第三方加载项的扩展（随加载项变化），以及 Word 本身在不同版本间的行为差异。

<a id="macos-support"></a>

## 🍎 macOS 支持

工具相同，参数相同，返回结果也相同。不同之处在于 Mac 版 Word 的脚本能触及哪些功能；遇到触及不到的地方，工具会明确说明。

以下功能只能通过 [VBA 桥](#the-vba-bridge) 使用，因为 Mac 版 Word 的脚本触及不到（没有桥时，工具会明确说明）：

- `word_insert_table_columns`、新建样式，以及把样式链接到编号
- 段落方向（从右到左）和制表位
- 复杂文种文字的字号和下划线的颜色
- 样式的 `quick_style` 和 `priority`
- 浮动形状的替代文字，以及形状中文字的垂直位置
- 组合和取消组合形状（`word_group_shapes`、`word_ungroup_shape`），以及 `word_list_shapes` 中组合的 `members`
- 页眉或页脚中的浮动图片
- 内容控件（`word_list_content_controls` 等）
- 脚注和尾注中的域转为文字（`word_unlink_fields`）
- 批注的回复和完成状态、通配符搜索，以及在位于文档末尾的公式之后添加文字

较小的差异：

- 每处改动各算一步撤销，因为 Mac 版 Word 的脚本无法把它们合并。工具会在结果中说明。通过 [VBA 桥](#the-vba-bridge) 进行的替换算一步。
- 第一次载入 [VBA 桥](#the-vba-bridge) 时，会打开一个基于其模板新建的文档，大约一秒钟，并在 Word 自己的文件夹中留下模板和一个锁定文件。
- Mac 版 Word 运行在沙盒中：只有在 `~/Library/Containers/com.microsoft.Word/Data/Documents` 内它才能不经询问地写入，保存到其他位置时 Word 可能会请求访问权限。
- Word 对自己文件夹以外的每个文件都会询问你，所以 `word_insert_picture` 会把副本短暂放进 Word 的文件夹，再从那里读取。第一次时，macOS 可能会询问一次是否允许运行服务器的应用使用 Word 的数据。
- `word_get_page_image` 会让 Word 在文档旁边短暂保存一个 PDF。对于从未保存过的文档，PDF 放在 Word 自己的文件夹中，macOS 可能会问同样的问题。
- Mac 版 Word 只能在活动文档中创建表格，所以插入表格时会把该文档短暂切到前台，之后再把原来的活动文档切回来。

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
