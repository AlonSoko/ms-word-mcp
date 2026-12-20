<h1 align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ms-word-mcp/main/assets/word-mcp-logo-letter.svg" alt="Word MCP (ms-word-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/README.md">English (en)</a> · <strong>日本語 (ja)</strong> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>Windows と macOS の Microsoft Word をリアルタイムに操作——<br>あなたの隣で同じ文書を編集する、<!--tools-->108<!--/tools--> ツールの MCP サーバー</strong>
</p>

<p align="center">
  🧩 Office アプリのための 3 つの姉妹プロジェクトのひとつ： <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <strong>Word</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **Microsoft の製品ではありません。** ms-word-mcp は独立したオープンソースのプロジェクトです。Microsoft が作成、推奨、後援、サポートするものではなく、Microsoft とは一切関係がありません。Microsoft、Word、Microsoft 365、Office は Microsoft グループの商標で、このプロジェクトが連携するソフトウェアを示すためだけに記載しています。

AI エージェントが、起動中の Microsoft Word を操作できるようにする MCP（Model Context Protocol）サーバーです。Windows では COM、macOS では Apple Events を使います。python-docx のようにファイルを書き換えるライブラリとは違い、開いている Word の中で動くので、AI が別の場所を書いている間も同じ文書で入力を続けられます。

> **状況:** 安定版（1.x）です。ツール名、引数、設定は 1.x のあいだ変わりません。[1.x で保つもの](#-1x-で保つもの) を参照してください。

## 🎬 デモ

エージェントが実際の Word ウィンドウで 2 ページの企画書を書く様子（4倍速）:

https://github.com/user-attachments/assets/74cf44dc-807b-4fd1-9a39-36a8a9e1b414

## ✨ 主な特長

- **隣で一緒に作業** — 書き込みはすべて Range を通し、カーソルや選択範囲には触れません。ウィンドウは変更箇所までスクロールします
- **書き込むたびに読み戻す** — 結果には Word が今持っている内容を返し、反映されなかったものは `warnings` に挙げます
- **あらゆる文字体系** — 欧文、東アジア文字（日本語・中国語・韓国語）、複雑な文字（アラビア語・ヘブライ語など）にそれぞれフォントを指定できます。文書グリッド、ルビ、傍点、縦書き、全角の段落番号にも対応しています
- **スタイルが基本** — 文字と段落のプロパティはすべてスタイルにも設定できるので、文書の見た目を 1 か所で定義できます
- **数式** — LaTeX または UnicodeMath から Word 自身の数式エディターで組み立て、右端の (1)、(2)… はフィールドなので自動で振り直されます
- **ページを見る** — Word がレイアウトしたページの画像をモデルが見られます。画面のキャプチャはしません
- **既定で安全** — 文書を開く間はマクロを無効にし、文書の外に手を伸ばすフィールドは許可しない限り拒否します
- **Windows と macOS** — ツール、引数、応答は同じです。Word for Mac でできないことは、ツールがそう答えます

## 📋 必要なもの

- Windows 10 / 11、または macOS
- Microsoft Word（Microsoft 365 または 2021 以降）
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

macOS では、最初のツール呼び出しでシステムのオートメーションの確認が出るので、Word を一度許可してください。違いは [macOS 対応](#-macos-対応) を参照してください。

## 🚀 はじめかた

標準の設定です。Claude Desktop、Cursor、`.mcp.json` など多くの MCP クライアントで使えます。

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

**ユーザー単位**（すべてのプロジェクトで使用）
```bash
claude mcp add --scope user word uvx ms-word-mcp
```

**プロジェクト単位**（`.mcp.json` に保存してチームで共有）
```bash
claude mcp add --scope project word uvx ms-word-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-word-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy13b3JkLW1jcCJdfQ==)

または、上の標準の設定を `~/.cursor/mcp.json` に追加します。

### Claude Desktop

上の標準の設定を `claude_desktop_config.json` に書きます。場所は Windows が `%APPDATA%\Claude\`、macOS が `~/Library/Application Support/Claude/` です。

### Codex

`~/.codex/config.toml` に書きます。

```toml
[mcp_servers.ms-word-mcp]
command = "uvx"
args = ["ms-word-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"word","command":"uvx","args":["ms-word-mcp"]}'
```

### ソースから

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

## 🛠️ ツールの種類

文書、読み取り、書き込み、書式、スタイル、箇条書き、表、画像・キャプション・相互参照、ページ設定、数式、浮動の図形と画像、脚注と文末脚注、コメント、スペルチェックと文書チェック、ハイパーリンクとブックマーク、フィールドと目次、表示、ページの画像、元に戻す。

全ツールの一覧は [TOOLS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/TOOLS.md) にあります。コメントにはまだ対応していません。

## 💡 プロンプトの例

やりたいことを普通の言葉で伝えるだけで、コードは要りません。

**シンプルに** — テーマだけ

> *「週休 3 日制への移行を知らせる 1 ページの社内通知を書いて」*

**見た目も指定** — テーマとスタイル

> *「社内図書室を新設する 2 ページの企画書を書いて。本文は明朝、見出しは紺色で、費用の表も入れて」*

**今ある文書を直す**

> *「report.docx を開いて。見出しは太字にしただけ、箇条書きは手打ちなので、本物の見出しと箇条書きに直して目次も付けて」*

**和文の組版**

> *「このお知らせを A4 の縦書き、40 字 × 30 行で組んで、難しい名前にはルビを振って」*

**数式**

> *「2 段落目のあとに正規分布の密度関数を番号付きの数式で入れて、本文からその番号で参照して」*

**効く言葉:**

| 観点 | 言葉の例 | 効果 |
|---|---|---|
| **構成** | `本物の見出し` · `目次` · `章番号` | Word のスタイルとフィールドを使うので、ナビゲーションやページ番号が機能します |
| **見た目** | `本文は明朝` · `見出しは紺色` · `和文は游明朝` | 見た目をスタイルに、文書全体で一度だけ定義します |
| **ページ** | `A4` · `2 段組` · `40 字 × 30 行` · `下にページ番号` | 用紙、余白、段組、文書グリッドを設定します |
| **表** | `費用の表` · `見出しを結合` · `1 行目に網掛け` | すべてのセルを一度に作ってから書式を整えます |
| **画像と図形** | `図に番号を付けて` · `文字を回り込ませて` · `文字の背面に` | キャプションと相互参照を付け、画像や図形を浮動にします |
| **確認** | `各ページの見た目を確かめて` | モデルがページ画像を見てレイアウトを直します |

## ⚙️ 詳細設定

サーバーの `env` に設定します。

| 変数 | 既定値 | 内容 |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` は他のすべてのツールに届く 3 つのツール（`word_describe`、`word_run`、`word_run_steps`）だけを並べ、コンテキストを大きく節約します。`full` はすべてのツールを名前ごとに並べます。ツールを 1 つずつ許可、禁止するクライアント向けです |
| `WORD_FOLLOW_EDITS` | `on` | `off` にするとモデルが書いている間もウィンドウが動きません。会話の途中でアシスタントに頼んで止めることもできます |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | `on` にすると INCLUDETEXT、LINK、DDE など文書の外に届くフィールドを許可します |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | `on` にするとネットワークパス上のファイルを許可します |
| `WORD_VBA_BRIDGE` | `on` | サーバー自身のマクロを Word に読み込みます。テキストの読み取りと置換がずっと速くなり、macOS では Mac 版 Word のスクリプトが届かない機能を補います。`off` で外します |
| `WORD_EXTENSIONS` | オフ | サードパーティの Word アドイン向けの対応を名前（`mendeley`）か `all` で読み込みます。[EXTENSIONS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/EXTENSIONS.md) を参照してください |
| `WORD_MAC_FILES_DIR` | 文書のフォルダー | macOS で、ページの画像を描くための PDF を Word が一時的に書き出す場所 |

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

### 🔒 セキュリティ

サーバーはあなたのコンピューター上で、あなたの権限で動きます。ポートを開かず、自分からネットワークに接続することもありません。これを使う AI は Word で開いているどの文書も読み書きでき、文書の中の文章が AI を誘導しようとすることもあるので、人から受け取った文書での動きは確かめてください。文書を開くあいだマクロは止めたままにし、サーバーが動かすマクロは自分のものだけです。文書の外に届くフィールドとネットワークパスは、上の設定で許可しない限り拒否します。サーバー経由で開いた文書には Word の保護ビューがかからないので、自分でも開く文書だけを開いてください。脆弱性の報告は [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md) を参照してください。

## 🔒 1.x で保つもの

ツール名と引数、ツールが返すフィールド、カタログモード、上の設定は 1.x のあいだ動き続けます。新しいものは追加されることがあります。なくすものはまず非推奨と示し、動かしたまま、2.0 より前には削除しません。メッセージの文言、マクロそのもの、サードパーティのアドイン向けの拡張は対象外です。

## 🍎 macOS 対応

macOS でも同じツールが使えます。コンテンツ コントロール、コメントへの返信、図形のグループ化、右から左の段落など、Mac 版 Word のスクリプトが届かないところはサーバーのマクロが補い、マクロがなければツールがそう返します。

- 変更は 1 つずつ別の取り消し単位になります
- Mac 版 Word はサンドボックス内で動くので、Word 自身のフォルダーの外に保存すると Word がアクセスの許可を求めることがあり、macOS がサーバーのアプリに Word のデータの利用を一度確認することもあります
- macOS 14 以降では、マクロを読み込むためにサーバーを動かすアプリにフルディスクアクセスが必要です

## 🧩 姉妹プロジェクト

Word MCP は、あなたのコンピューターで開いている Office アプリを AI エージェントが使えるようにする 3 つの姉妹プロジェクトのひとつです。どれも同じ作りです。デスクトップで開いている本物のアプリを操作し（Windows では COM、macOS では Apple Events）、両方のプラットフォームで動き、ツールをカタログモードで一覧します。組み合わせれば Office 全体を使えます。

| プロジェクト | アプリ | インストール | メンテナー |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-word-mcp** （このプロジェクト） | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

たとえば 1 つのエージェントが、Word の報告書から数字を読み取り、PowerPoint でスライドにまとめ、そのスライドを添付した下書きを Outlook に残せます。

## 🤝 コントリビュート

プルリクエストを歓迎します。`develop` をベースに、1 トピックずつ、テスト付きでお願いします。

```bash
uv run pytest -q                    # Word は不要
uv run python scripts/live_check.py # 実機の Word の作業用文書で全ツールを実行
```

live check は文書を作り、ツールを実行して各ステップの PASS か FAIL を表示し、PDF を書き出して文書を閉じます。他の文書には触れません。

Windows では、クライアントがサーバーを動かしている間は `uv sync` が `.venv\Scripts\ms-word-mcp.exe` を置き換えられません。テストは `uv run --no-sync` で実行するか、先にサーバーを止めてください。

## 📄 ライセンス

MIT

## 🙏 クレジット

- [@AlonSoko](https://github.com/AlonSoko) — 数十件のプルリクエストを寄せた主要なコントリビューター
- [ppt-mcp](https://github.com/ykuwai/ppt-mcp) — このサーバーの設計のもと
- [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk) — MCP サーバーのフレームワーク
- [pywin32](https://github.com/mhammond/pywin32) — Windows の COM 操作
- [appscript](https://github.com/hhas/appscript) — macOS の Apple Event ブリッジ
- [Model Context Protocol](https://modelcontextprotocol.io/) — Anthropic による
