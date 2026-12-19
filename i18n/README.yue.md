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
- **睇到版面** — `word_get_page_image` 俾模型睇 Word 排好版嘅一頁圖片，唔使影你個螢幕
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

## 🔍 功能詳解

### 🎯 指定目標文件

`word_activate_document` 揀定之後所有呼叫都會處理邊份文件，唔理前面係邊個視窗。呢個選擇係成個伺服器共用一個值，而 Claude Desktop 呢類用戶端會將所有對話都經同一個伺服器行，所以幾個對話同時做嘢嗰陣，每次呼叫都要傳 `document`。佢只作用喺嗰次呼叫，接受完整路徑或者檔名。冇開嘅文件會報錯，永遠唔會轉頭用另一份。

### ✍️ 喺你隔籬做嘢

寫入係經範圍做，所以你嘅游標同選取範圍會留喺原位。每次寫入都會將文件個視窗捲去改咗嘅地方；如果份文件開咗第二個視窗（檢視 > 開新視窗），就係最後嗰個跟住捲，第一個就留喺你睇緊嘅位置。想所有視窗都唔郁，對話入面任何時候都可以叫助手停止跟住編輯（佢會呼叫 `word_follow_edits`）；`WORD_FOLLOW_EDITS=off` 就令伺服器一開始就係咁。喺 ARM 版 Windows（Word 用模擬方式以 x64 行），喺有分節符號嘅文件咁樣捲完之後，曾經見過 Word 間中喺佢自己嘅排版程式碼入面結束咗（#44）；喺 x64 電腦上面將同樣步驟重複 18 輪，就未見過。如果你嘅 Word 咁樣結束，就閂咗跟住編輯。

喺 Windows，當份文件係作用中嘅文件，每次工具呼叫就係 Word 入面一步復原；如果唔係，結果會喺 `undo` 下面講明。

### ✅ 信得過嘅回應

每次寫入都會讀返 Word 而家入面係乜。有 `warnings` 嘅結果代表只係部分生效，warnings 會講明邊啲冇生效。有 `error` 嘅結果代表乜都冇改，除非佢另外講明。

每個成員同常數都對照過 Microsoft 嘅文件（[docs/reference](https://github.com/ykuwai/ms-word-mcp/tree/main/docs/reference)），文件冇講明嘅地方就喺真 Word 上面實測（[docs/PROBES.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/PROBES.md)）。

### 🌏 乜嘢文字都得

- **所有文字三種字型** — 拉丁文、東亞文字同複雜文字分開設定
- **東亞排版** — 以格線行數計嘅間距、以字元闊度計嘅縮排、斷行規則、標點懸尾、強調符號、直書、直書內橫排（直書入面橫住排嘅數字，即 `word_format_text` 嘅 `horizontal_in_vertical`），同埋用 `word_add_ruby` 加注音標示（振假名），再用 `word_remove_ruby` 拎走
- **清單編號** — 全形數字、①、一、ア、가、א、α、а 等等

### 🎨 樣式

`word_set_style` 可以喺樣式度定義任何字元同段落屬性；`word_format_text` 同 `word_set_paragraph_format` 接受同一套屬性，用嚟處理例外。英文嘅內建樣式名（"Normal"、"Heading 1"、"TOC 1"……）喺任何語言版本嘅 Word 都用得。

由右至左嘅文字（希伯來文、阿拉伯文）：喺段落或者樣式度設 `direction: "right_to_left"`。段落改方向嗰陣，Word 會保留佢嘅開頭或者結尾對齊，所以要喺同一次呼叫畀埋 `alignment` 去揀靠邊一邊；如果靠邊嗰邊調轉咗，結果會講明。樣式嘅新方向會套用落淨係用住嗰個樣式嘅段落（Word 本身會保持佢哋原狀，喺每段寫低舊方向；伺服器會俾佢哋新方向）。佢哋嘅語言用 `word_set_language` 標記，佢會為希伯來文同阿拉伯文設定 Word 嘅複雜文字語言；樣式就冇得設語言。以數字開頭嘅段落可能會冇咗數字後面個空格：喺文字開頭加一個由右至左標記（U+200F）就保得住。

### 🧮 方程式

`word_insert_equation` 接受 LaTeX 或者 UnicodeMath，交俾 Word 自己嘅方程式編輯器砌出嚟。加 `numbered` 嘅話，編號會擺喺右邊界，而且係一個功能變數，所以插入一條方程式之後，其餘嘅會自動重新編號。`word_insert_inline_equation` 將方程式擺喺段落嘅字之間：文字開頭、結尾，或者取代一個佔位符；`word_get_equation` 同 `word_set_equation` 就按佢喺段落入面嘅位置（`nth`）搵到佢。加 `chapter` 嘅話，有編號嘅方程式同標號（`word_insert_caption`）會喺每章入面各自計數，例如 (2.1) 同 Figure 2.1，章號由佢哋前面嗰個有編號嘅標題攞。

### 🗂️ 內容控制項

`word_list_content_controls`、`word_insert_content_control`、`word_set_content_control` 同 `word_delete_content_control` 讀寫範本、表單同增益集喺文件入面留低嘅帶標籤方框：佢哋嘅文字、標籤、標題同鎖定。增益集會將資料存喺標籤入面，就算標籤長到幾萬個字元，都會完整傳到。`word_insert_content_control` 加 `around`，可以將文件入面已經有嘅文字連格式一齊變成控制項嘅內容。喺 Mac，佢哋經 [VBA 橋](#vba-橋) 做，因為 Mac 版 Word 嘅 script 冇內容控制項。

`word_unlink_fields` 將功能變數變返佢哋顯示緊嘅文字，格式照舊：可以揀某一類（`kind`），或者代碼包含某段文字（`contains`）嘅功能變數，範圍包括內文、註腳同章節附註。

### 🖼️ 圖案同浮動圖片

`word_insert_shape`、`word_insert_text_box`、`word_insert_line` 同 `word_insert_floating_picture` 加入物件，可以設文繞圖、位置、圖層次序、填滿、線條同文字。`word_set_shape` 之後可以改佢哋：裁剪同淡化圖片、將圖片喺浮動同文字排列之間轉換，仲可以將圖案錨定去另一段（`anchor_to`）。加 `header_footer` 嘅話，佢哋就會擺入頁首或者頁尾，做每頁都有嘅標誌或者橫線（喺 Mac，頁首頁尾入面嘅浮動圖片經 [VBA 橋](#vba-橋) 做）。

### 📄 睇到版面

`word_get_page_image` 傳返 Word 排好版嘅一頁，等模型檢查一啲淨係讀返文字睇唔出嘅版面問題。喺 Windows，頁面直接由 Word 攞。喺 macOS，Word 會暫時存一個 PDF，再由佢畫出頁面。兩個都唔會影你個螢幕。

## ⚙️ 進階設定

| 變數 | 預設 | 作用 |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` 列出三個工具，經佢哋去用其餘嘅；`full` 列出每一個工具。 |
| `WORD_FOLLOW_EDITS` | `on` | 將文件個視窗捲去每處改動。伺服器行緊嗰陣，`word_follow_edits` 可以開或者閂。 |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | 容許會連出文件以外嘅功能變數：INCLUDETEXT、INCLUDEPICTURE、INCLUDE、LINK、IMPORT、RD、EMBED、DATABASE、DDE、DDEAUTO、MACROBUTTON、PRINT、ASK、FILLIN。閂住嗰陣，`word_insert_field` 會拒絕佢哋，`word_update_fields` 會將文件入面已經有嘅保持原狀。開咗嘅話，Word 可能會停低，用佢自己嘅對話框問你，工具會一直等到你回應。 |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | 容許用網絡路徑（`\\server\share\...`）指定嘅檔案。閂住嗰陣會拒絕：存去網絡路徑會將文件傳去嗰部伺服器，就算淨係檢查個檔案存唔存在，都會用你嘅憑證連過去。 |
| `WORD_VBA_BRIDGE` | `on` | 將伺服器嘅 VBA 橋載入 Word：幾個巨集，一次呼叫就讀晒段落、做尋找同取代，喺 Mac 仲處理註解嘅回覆同完成狀態。閂咗嘅話，所有嘢照舊讀，不過慢啲，而且喺 Mac 回覆或者解決註解會被拒絕。睇 [VBA 橋](#vba-橋)。 |
| `WORD_EXTENSIONS` | off | 為第三方 Word 增益集載入擴充功能，按名（`mendeley`），用逗號分隔，或者 `all`。預設閂。睇 [docs/EXTENSIONS.md](../docs/EXTENSIONS.md)。 |
| `WORD_MAC_FILES_DIR` | 文件所在資料夾 | macOS：Word 暫時寫入嗰個 PDF（用嚟畫頁面圖片）嘅位置。預設係文件自己嘅資料夾；從未儲存過嘅文件就用 Word 自己嘅資料夾。 |

喺伺服器嘅 `env` 度設定：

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

### 工具清單：目錄模式

用戶端每次發出請求，都會連埋佢列出嘅每個工具嘅說明一齊送出，而呢啲工具嘅說明加埋大約有 180,000 個字元。伺服器預設改為只列三個工具，大約 2,500 個字元，模型經佢哋去用其餘嘅工具：

| 工具 | 作用 |
|---|---|
| `word_describe` | 唔畀名就傳返所有工具嘅清單，每個一行。畀名就傳返嗰啲工具嘅完整說明同參數。 |
| `word_run` | 執行一個工具：`{"tool": "word_insert_paragraphs", "params": {...}}`。 |
| `word_run_steps` | 一次呼叫入面按次序執行幾個工具。後面嘅步驟可以用前面步驟嘅回應：`"$prev.key"` 係上一步嘅 `key`，`"$2.inserted.0.index"` 係第二步嘅。第一個失敗嘅步驟會結束成個流程，並講明原因。 |

啲工具本身完全一樣。目錄模式犧牲咗嘅，係喺用戶端逐個工具控制嘅能力：按名批准或者封鎖某個工具，只會作用喺上面三個工具，而唔係每個工具。靠呢種控制嘅用戶端可以設定 `WORD_TOOL_MODE=full`。

### Word 忙緊嘅時候

呼叫會按要求嘅次序，逐個傳去 Word。如果 Word 開住對話框或者選單，呼叫會等最多 15 秒俾佢閂咗，之後就回應話 Word 忙緊。喺 Windows 超過 45 秒、喺 macOS 超過 69 秒仲未完嘅呼叫會被放棄，伺服器會繼續處理下一個。可能要用耐啲嘅工具，例如大量嘅尋找同取代，會喺夠鐘之前停低，回應 `complete: false` 加一個警告，等你可以再呼叫一次。

如果 Word 冇開，`word_create_document` 同 `word_open_document` 會幫你開；其他工具就會回應話 Word 冇開。

### VBA 橋

經 COM 或者 Apple Events 讀一段文字，每個屬性都要問 Word 一次，200 段要 8 至 27 秒。伺服器附帶一個 Word 範本 `ms-word-mcp-bridge.dotm`，佢嘅巨集喺 Word 入面一次呼叫就讀晒。巨集嘅原始碼係 [`WordMcpBridge.bas`](../src/ms_word_mcp/backend/vba/WordMcpBridge.bas)，有測試檢查個範本係由佢建置出嚟。

| `word_get_paragraphs`，200 段 | 冇橋 | 有橋 |
|---|---|---|
| Windows | 8.1 秒；加 `detail` 11.7 秒 | 0.28 秒；加 `detail` 0.30 秒 |
| macOS | 6.9 秒；加 `detail` 26.9 秒 | 0.45 秒；加 `detail` 0.53 秒 |

`word_find_replace` 都會經橋做：3,000 個符合項目一次呼叫就取代晒，Windows 用 2.4 秒，macOS 用 7.4 秒；以前一次呼叫只做到 740 同 1,249 個。喺 macOS 仲多咗萬用字元搜尋，而且成次取代係一步復原。

回應係一樣嘅，而喺 Mac，`detail` 而家同 Windows 俾出一樣嘅結果（混合咗嘅段落，粗體會讀成混合；佈景主題色同自動色會讀成冇）。喺 Mac，橋仲做到 Mac 版 Word 嘅 script 做唔到嘅嘢：註解嘅回覆同完成狀態、加表格欄、新增樣式、段落方向同定位點、複雜文字嘅大小同底線顏色，同埋圖案嘅替代文字同垂直錨點。

第一個需要範本嘅呼叫，會將佢變成伺服器連住嗰個 Word 嘅全域範本，伺服器停嗰陣會再拎走，所以你個 Word 會還原返原狀。喺 Windows，佢用 `AddIns.Add` 由套件加入。Mac 版 Word 嘅 script 加唔到全域範本，所以個範本會複製去 Word 自己嘅資料夾，暫時開一開（會由佢開一份新文件），再由嗰份文件嘅巨集加入範本，然後閂咗佢。如果用唔到橋，例如因為原則閂咗巨集，工具會照舊讀，而 `word_get_app_info` 會喺 `vba_bridge` 講明原因；`vba_bridge_version` 俾出範本嘅版本。

喺 macOS 14 或以上，要寫入其他 app 嘅資料夾需要用戶批准：伺服器所行嘅 app（Claude Code 係終端機，Claude 桌面 app 就係 Claude 本身）要有「全磁碟取用權限」（系統設定 > 私隱與安全性 > 全磁碟取用權限），然後重新啟動。冇呢個權限就載入唔到橋，`vba_bridge` 會講明，仲會講出係邊個 app。

### 🔒 安全

伺服器喺你部電腦度、用你嘅權限行，經 stdio 同一個本機用戶端溝通；佢唔會開任何埠，自己亦唔會發出任何網絡請求。

用緊呢啲工具嘅 AI 可以讀同改 Word 入面開咗嘅任何文件、開 Word 開得到嘅任何檔案，亦可以喺你帳戶寫得到或者讀得到嘅任何地方儲存或者嵌入檔案。文件、網頁或者其他工具回應入面嘅文字可能會試圖操控 AI，所以如果係人哋傳俾你嘅文件，要留意吓 AI 做咗啲咩；重要嘅地方就逐個批准佢嘅工具呼叫。

伺服器點樣應對：

- 開文件或者由範本建立文件嗰陣，巨集會停用。否則 Word 會行佢哋。文件會喺巨集閂住嘅狀態下保持開住。
- 佢只會行自己嘅巨集，即係套件入面橋範本嘅巨集，而且只做工具要求嘅嘢：讀段落、尋找同取代、處理註解，同埋喺 Mac 設定 script 掂唔到嘅格式。`WORD_VBA_BRIDGE=off` 就唔會用佢哋。
- 會連出文件以外嘅功能變數會被拒絕同保持原狀，除非你設定 `WORD_ALLOW_ACTIVE_FIELDS`。
- 網絡路徑會被拒絕，除非你設定 `WORD_ALLOW_NETWORK_PATHS`。
- 新嘅連結只可以指去 http、https、mailto 或者 tel，或者相對於文件嘅路徑。文件本身已經有嘅連結就保持原狀。

佢做唔到嘅：經呢啲工具開嘅文件冇 Word 嘅保護檢視，所以淨係開你自己都會開嘅文件。

要報告安全漏洞，睇 [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md)。

## 🔒 1.x 保證唔變嘅嘢

由 1.0 開始，以下呢啲喺所有 1.x 版本都會繼續用得：

- **工具名同佢哋嘅參數。** 會加新工具同新嘅選擇性參數；冇一個會改名、移除或者變成必填。
- **工具傳返嚟嘅欄位。** 可能會多咗新欄位；已有嘅會保留名同意思。
- **目錄模式：** `word_describe`、`word_run` 同 `word_run_steps`，連埋步驟入面嘅 `$prev` 同 `$N`。
- **[進階設定](#-進階設定)入面嘅設定**，包括名、值同預設。

任何要淘汰嘅嘢，會先喺佢嘅說明同版本說明入面標做已棄用，照樣用得，最早要到 2.0 先會移除。

唔包括：訊息同警告嘅字眼、VBA 橋入面嘅巨集（`WORD_VBA_BRIDGE` 呢個設定本身係包括嘅）、第三方增益集嘅擴充功能（跟增益集走），同埋 Word 自己喺唔同版本之間嘅唔同做法。

## 🍎 macOS 支援

同一套工具、同一套參數、同一樣嘅回應。唔同嘅地方係 Mac 版 Word 嘅 script 掂得到啲咩；掂唔到嘅，工具會直接話你知。

以下呢啲只可以經 [VBA 橋](#vba-橋) 做，因為 Mac 版 Word 嘅 script 掂唔到（冇橋嘅話工具會講明）：

- `word_insert_table_columns`、新增樣式，同埋將樣式連去編號
- 段落方向（由右至左）同定位點
- 複雜文字嘅大小同底線嘅顏色
- 樣式嘅 `quick_style` 同 `priority`
- 浮動圖案嘅替代文字，同埋文字喺入面由上至下嘅位置
- 組成群組同取消群組（`word_group_shapes`、`word_ungroup_shape`），同埋 `word_list_shapes` 入面群組嘅 `members`
- 頁首或者頁尾入面嘅浮動圖片
- 內容控制項（`word_list_content_controls` 同其餘嗰啲）
- 註腳同章節附註入面嘅功能變數，變返佢哋嘅文字（`word_unlink_fields`）
- 註解嘅回覆同完成狀態、萬用字元搜尋，同埋喺文件最尾嗰條方程式之後加嘅文字

細啲嘅分別：

- 每處改動都係獨立一步復原，因為 Mac 版 Word 嘅 script 冇得將佢哋合併。工具會喺結果講明。經 [VBA 橋](#vba-橋) 做嘅取代係一步。
- 第一次載入 [VBA 橋](#vba-橋) 嗰陣，會開一份由佢範本建立嘅文件大約一秒，並喺 Word 自己嘅資料夾留低範本同一個鎖定檔。
- Mac 版 Word 喺沙盒入面行：佢只可以喺 `~/Library/Containers/com.microsoft.Word/Data/Documents` 入面唔使問就寫入，存去其他地方 Word 可能會要求存取權限。
- Word 對佢資料夾以外嘅每個檔案都會問你，所以 `word_insert_picture` 會暫時將一個副本擺入 Word 嘅資料夾，喺嗰度讀。第一次嗰陣，macOS 可能會問一次，伺服器所行嘅 app 可唔可以用 Word 嘅資料。
- `word_get_page_image` 會叫 Word 喺文件隔籬暫時存一個 PDF。從未儲存過嘅文件，PDF 會擺喺 Word 自己嘅資料夾，macOS 可能會問同一個問題。
- Mac 版 Word 只會喺作用中嘅文件整表格，所以插入表格嗰陣會暫時將嗰份文件擺上前，之後再將之前作用中嗰份還返。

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
