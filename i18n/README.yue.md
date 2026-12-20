<h1 align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ms-word-mcp/main/assets/word-mcp-logo-letter.svg" alt="Word MCP (ms-word-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <strong>粵語 (yue)</strong> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>喺 Windows 同 macOS 上面即時操作 Microsoft Word —<br>一個有 <!--tools-->108<!--/tools--> 個工具嘅 MCP 伺服器，喺你隔籬同一份文件入面一齊做嘢。</strong>
</p>

<p align="center">
  🧩 Office 應用程式三個姊妹項目之一： <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <strong>Word</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **呢個唔係 Microsoft 嘅產品。** ms-word-mcp 係一個獨立嘅開源項目，唔係由 Microsoft 開發、認可、贊助或者支援，同 Microsoft 亦冇任何關係。Microsoft、Word、Microsoft 365 同 Office 係 Microsoft 集團嘅商標，喺度出現只係用嚟講明呢個項目配合邊啲軟件。

呢個係一個 MCP（Model Context Protocol）伺服器，等 AI agent 可以控制一個開緊嘅 Microsoft Word：喺 Windows 透過 COM，喺 macOS 透過 Apple Events。佢同 python-docx 呢類處理檔案嘅程式庫唔同，係直接喺你開咗嘅 Word 入面做嘢；佢喺同一份文件另一處寫緊嘢嗰陣，你照樣可以繼續打字。

> **狀態：** 穩定版（1.x）。工具名、參數同設定喺所有 1.x 版本都會繼續用得。詳情睇 [1.x 保證唔變嘅嘢](#-1x-保證唔變嘅嘢)。

## 🎬 示範

一個 agent 喺開緊嘅 Word 視窗入面寫一份兩頁嘅建議書（四倍速）：

https://github.com/user-attachments/assets/74cf44dc-807b-4fd1-9a39-36a8a9e1b414

## ✨ 主要功能

- **喺你隔籬做嘢** — 每次寫入都經一個範圍，從來唔會郁你嘅游標或者選取範圍。個視窗會捲去改咗嘅地方
- **寫完即刻讀返** — 結果會講明 Word 而家實際入面係乜，冇生效嘅嘢就列喺 `warnings` 下面
- **乜嘢文字都得** — 拉丁文、東亞文字（中文、日文、韓文）同複雜文字（阿拉伯文、希伯來文……）各自有自己嘅字型；格線間距、注音標示、強調符號、直書同全形編號全部內置
- **樣式優先** — 每一樣字元同段落屬性，除咗可以設喺文字上面，亦可以設喺樣式度，所以一份文件嘅外觀定義一次就得
- **方程式** — 由 LaTeX 或者 UnicodeMath 輸入，用 Word 自己嘅方程式編輯器砌出嚟，喺右邊界編上 (1)、(2)……，編號係會自動重新編號嘅功能變數
- **睇到版面** — 模型可以睇 Word 排好版嘅頁面圖片，唔會截你個畫面
- **預設夠安全** — 開文件嗰陣巨集保持關閉；會連出文件以外嘅功能變數一律拒絕，除非你容許
- **Windows 同 macOS** — 同一套工具、參數同回應；Mac 版 Word 做唔到嘅嘢，工具會直接話你知

## 📋 系統要求

- Windows 10 或 11，或者 macOS
- Microsoft Word（Microsoft 365，或者 2021 及之後嘅版本）
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

喺 macOS，第一次呼叫工具嗰陣系統會彈出自動化權限提示，要喺度容許 Word 一次。同 Windows 有咩唔同，睇 [macOS 支援](#-macos-支援)。

## 🚀 開始使用

標準設定 — Claude Desktop、Cursor、`.mcp.json` 同大部分其他 MCP 用戶端都用得：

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

**用戶層面**（所有項目都用得）
```bash
claude mcp add --scope user word uvx ms-word-mcp
```

**項目層面**（存喺 `.mcp.json`，可以同團隊共用）
```bash
claude mcp add --scope project word uvx ms-word-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-word-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy13b3JkLW1jcCJdfQ==)

又或者自己將上面嘅標準設定加入 `~/.cursor/mcp.json`。

### Claude Desktop

用上面嘅標準設定改 `claude_desktop_config.json`。個檔案喺 Windows 係 `%APPDATA%\Claude\`，喺 macOS 係 `~/Library/Application Support/Claude/`。

### Codex

改 `~/.codex/config.toml`：

```toml
[mcp_servers.ms-word-mcp]
command = "uvx"
args = ["ms-word-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"word","command":"uvx","args":["ms-word-mcp"]}'
```

### 由原始碼安裝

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

## 🛠️ 工具類別

文件、讀取、寫入、格式、樣式、清單、表格、圖片、標號同交互參照、版面、方程式、浮動圖案同圖片、註腳同章節附註、註解、拼字同健康檢查、超連結同書籤、功能變數同目錄、檢視、一頁嘅圖片，仲有復原。

按類別分好嘅完整工具清單喺 [TOOLS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/TOOLS.md)。註解暫時未喺度。

## 💡 Prompt 例子

用平時講嘢咁講你想做咩就得，唔使寫程式。

**簡單** — 淨係講題目

> *「寫一頁備忘，宣佈改做一個禮拜返四日工。」*

**講埋外觀** — 題目加風格

> *「寫一份兩頁嘅建議書，提議喺寫字樓開一個圖書角。內文用襯線字型，標題用海軍藍，再加一個費用表。」*

**執返現有文件** — 一份開咗嘅文件

> *「開 report.docx。入面啲標題只係粗體字，項目符號係人手打嘅：將佢哋變做真正嘅標題同清單，再加個目錄。」*

**日文排版**

> *「將呢份通告排成 A4 直書日文，每行 40 字、每頁 30 行，難讀嘅名加注音。」*

**數學**

> *「喺第二段之後加常態分佈嘅密度函數，做一條有編號嘅方程式，再喺內文用編號引用佢。」*

**有用嘅關鍵字：**

| 方面 | 關鍵字 / 講法 | 作用 |
|---|---|---|
| **結構** | `真正嘅標題` · `目錄` · `有編號嘅章節` | 用 Word 嘅樣式同功能變數，所以導覽窗格同頁碼都用得 |
| **外觀** | `襯線內文` · `海軍藍標題` · `日文用 Yu Mincho` | 喺樣式度定義外觀，成份文件設一次就得 |
| **版面** | `A4` · `兩欄` · `每行 40 字、每頁 30 行` · `頁尾加頁碼` | 設定紙張、邊界、欄同文件格線 |
| **表格** | `費用表` · `合併標題列` · `第一列加網底` | 一次過填好所有儲存格砌個表，再設定格式 |
| **圖片同圖案** | `每幅圖加標號` · `文繞圖` · `文字在前` | 加標號同交互參照，或者令圖片同圖案浮動 |
| **檢查** | `睇吓每頁效果點` | 叫模型睇頁面圖片，再修正版面 |

## ⚙️ 進階設定

喺伺服器嘅 `env` 設定。

| 變數 | 預設值 | 作用 |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` 只列出三個可以用到其他所有工具嘅工具（`word_describe`、`word_run`、`word_run_steps`），慳返好多上下文。`full` 逐個工具用名列出，啱逐個批准或者封鎖工具嘅客戶端 |
| `WORD_FOLLOW_EDITS` | `on` | `off` 嘅話模型寫緊嘢嗰陣視窗唔會郁。傾偈途中都可以隨時叫助手停止跟住 |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | `on` 嘅話容許 INCLUDETEXT、LINK、DDE 呢類指去文件外面嘅功能變數 |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | `on` 嘅話容許網絡路徑上面嘅檔案 |
| `WORD_VBA_BRIDGE` | `on` | 將伺服器自己嘅幾個巨集載入 Word。佢哋讀同取代文字快好多，喺 macOS 仲補返 Mac 版 Word 腳本掂唔到嘅功能。`off` 就唔載入 |
| `WORD_EXTENSIONS` | 關 | 用名（`mendeley`）或者 `all` 載入第三方 Word 增益集嘅支援。睇 [EXTENSIONS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/EXTENSIONS.md) |
| `WORD_MAC_FILES_DIR` | 文件所在資料夾 | 喺 macOS，Word 為咗畫頁面圖片暫時寫出 PDF 嘅位置 |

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

伺服器喺你部電腦上用你嘅權限運行。佢唔開任何埠，亦唔會自己連網絡。用佢嘅 AI 可以讀寫 Word 開咗嘅任何文件，文件入面嘅字亦可能想引導 AI，所以人哋傳俾你嘅文件，要留意佢做咗啲咩。開文件期間巨集保持關閉，伺服器只會行自己嘅巨集，指去文件外面嘅功能變數同網絡路徑，除非你喺上面設定容許，否則一律拒絕。經伺服器開嘅文件唔會用 Word 嘅保護檢視，所以只開你自己都會開嘅文件。報告漏洞請睇 [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md)。

## 🔒 1.x 保證唔變嘅嘢

工具名同參數、工具傳返嘅欄位、目錄模式同上面嘅設定，喺所有 1.x 版本都會繼續用得。可能會加新嘢。要攞走嘅嘢會先標做棄用，照樣用得，最早到 2.0 先移除。訊息嘅字眼、巨集本身同第三方增益集嘅擴充唔包括在內。

## 🍎 macOS 支援

喺 macOS 都用得同一套工具。內容控制項、註解回覆、組合圖案、由右至左嘅段落呢啲 Mac 版 Word 腳本掂唔到嘅地方，由伺服器嘅巨集補返，冇巨集嘅話工具會直接講。

- 每次改動都係獨立一步復原
- Mac 版 Word 喺沙盒入面行，存去佢自己資料夾以外嘅地方，Word 可能會要求存取權限，macOS 亦可能問一次伺服器嗰個 app 可唔可以用 Word 嘅資料
- 喺 macOS 14 或以上，行伺服器嘅 app 要有「全磁碟取用權限」先載入到巨集

## 🧩 姊妹項目

Word MCP 係三個姊妹項目之一，佢哋等 AI agent 可以用你自己部電腦上面開緊嘅 Office 應用程式。三個嘅做法一樣：操作你桌面上真正開緊嘅 app（Windows 經 COM，macOS 經 Apple Events），兩個平台都用得，仲會用目錄模式列出工具。三個一齊用，成套 Office 都搞掂：

| 項目 | 應用程式 | 安裝 | 維護者 |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-word-mcp**（呢個項目） | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

例如一個 agent 可以由 Word 報告讀出啲數字，喺 PowerPoint 整成簡報，再喺 Outlook 留低一封夾附住份簡報嘅草稿。

## 🤝 參與貢獻

歡迎開 pull request。請以 `develop` 為基礎，每個一個主題，附埋測試。

```bash
uv run pytest -q                    # no Word needed
uv run python scripts/live_check.py # runs every tool on a real Word, in a scratch document
```

實測會開一份文件，喺上面行晒啲工具，每一步印出 PASS 或者 FAIL，匯出一個 PDF，然後閂咗份文件。佢唔會掂任何其他文件。

喺 Windows，如果有用戶端行緊伺服器，`uv sync` 就換唔到 `.venv\Scripts\ms-word-mcp.exe`；用 `uv run --no-sync` 行測試，或者先停咗個伺服器。

## 📄 授權

MIT

## 🙏 鳴謝

- [@AlonSoko](https://github.com/AlonSoko) — 主要貢獻者之一，提交咗幾十個 pull request
- [ppt-mcp](https://github.com/ykuwai/ppt-mcp) — 呢個伺服器所根據嘅設計
- [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk) — MCP 伺服器框架
- [pywin32](https://github.com/mhammond/pywin32) — Windows COM 自動化
- [appscript](https://github.com/hhas/appscript) — macOS Apple Event 橋接
- [Model Context Protocol](https://modelcontextprotocol.io/) — 由 Anthropic 開發
