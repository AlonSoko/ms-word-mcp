<h1 align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ms-word-mcp/main/assets/word-mcp-logo-letter.svg" alt="Word MCP (ms-word-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <strong>Deutsch (de)</strong> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>Microsoft Word in Echtzeit steuern, unter Windows und macOS –<br>ein MCP-Server mit <!--tools-->108<!--/tools--> Tools, der neben Ihnen im selben Dokument arbeitet.</strong>
</p>

<p align="center">
  🧩 Eines von drei Schwesterprojekten für die Office-Apps: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <strong>Word</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **Kein Microsoft-Produkt.** ms-word-mcp ist ein unabhängiges Open-Source-Projekt. Es wird nicht von Microsoft entwickelt, empfohlen, gesponsert oder unterstützt und steht in keinerlei Verbindung zu Microsoft. Microsoft, Word, Microsoft 365 und Office sind Marken der Microsoft-Unternehmensgruppe; sie werden hier nur genannt, um die Software zu bezeichnen, mit der dieses Projekt arbeitet.

Ein MCP-Server (Model Context Protocol), der KI-Agenten ein laufendes Microsoft Word steuern lässt, über COM unter Windows und Apple Events unter macOS. Anders als dateibasierte Bibliotheken wie python-docx arbeitet er in dem Word, das Sie geöffnet haben, und Sie können weitertippen, während er an anderer Stelle im selben Dokument schreibt.

> **Status:** stabil (1.x). Tool-Namen, Argumente und Einstellungen funktionieren in jedem 1.x-Release weiter. Siehe [Was 1.x beibehält](#-was-1x-beibehält).

## 🎬 Demo

Ein Agent schreibt einen zweiseitigen Vorschlag in einem geöffneten Word-Fenster (4-fache Geschwindigkeit):

https://github.com/user-attachments/assets/74cf44dc-807b-4fd1-9a39-36a8a9e1b414

## ✨ Wichtigste Funktionen

- **Arbeitet neben Ihnen** – Jeder Schreibvorgang läuft über einen Bereich (Range), nie über Ihren Cursor oder Ihre Auswahl. Das Fenster scrollt zu dem, was sich geändert hat
- **Nach jedem Schreiben zurückgelesen** – Ein Ergebnis sagt, was Word jetzt tatsächlich enthält, und listet unter `warnings` auf, was nicht übernommen wurde
- **Jedes Schriftsystem** – Lateinischer, ostasiatischer (Chinesisch, Japanisch, Koreanisch) und komplexer Text (Arabisch, Hebräisch …) haben jeweils eine eigene Schriftart; Rasterabstände, Ruby, Betonungszeichen, vertikaler Text und Nummerierung in voller Breite sind eingebaut
- **Formatvorlagen zuerst** – Jede Zeichen- und Absatzeigenschaft lässt sich auf einer Formatvorlage ebenso wie direkt am Text setzen, sodass das Aussehen eines Dokuments nur einmal festgelegt wird
- **Formeln** – Aus LaTeX oder UnicodeMath, gebaut vom Formel-Editor von Word selbst und am rechten Rand mit (1), (2) … nummeriert, durch Felder, die sich selbst neu nummerieren
- **Sieht die Seite** — Das Modell kann ein Bild der Seite ansehen, wie Word sie setzt, ohne Ihren Bildschirm aufzunehmen
- **Standardmäßig sicher** – Makros bleiben aus, während ein Dokument geöffnet wird, und Felder, die über das Dokument hinausgreifen, werden abgelehnt, sofern Sie sie nicht erlauben
- **Windows und macOS** – Dieselben Tools, Argumente und Antworten; wo Word für Mac etwas nicht kann, sagt das Tool es

## 📋 Voraussetzungen

- Windows 10 oder 11 oder macOS
- Microsoft Word (Microsoft 365 oder 2021 und neuer)
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

Unter macOS löst der erste Tool-Aufruf die Automatisierungsabfrage des Systems aus, und Word muss dort einmal erlaubt werden. Was sich unterscheidet, steht unter [macOS-Unterstützung](#-macos-unterstützung).

## 🚀 Erste Schritte

Standardkonfiguration – funktioniert in Claude Desktop, Cursor, `.mcp.json` und den meisten anderen MCP-Clients:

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

**Benutzerbezogen** (in allen Projekten verfügbar)
```bash
claude mcp add --scope user word uvx ms-word-mcp
```

**Projektbezogen** (in `.mcp.json` gespeichert und mit Ihrem Team geteilt)
```bash
claude mcp add --scope project word uvx ms-word-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-word-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy13b3JkLW1jcCJdfQ==)

Oder tragen Sie die Standardkonfiguration von oben von Hand in `~/.cursor/mcp.json` ein.

### Claude Desktop

Tragen Sie die Standardkonfiguration von oben in `claude_desktop_config.json` ein. Die Datei liegt unter Windows in `%APPDATA%\Claude\` und unter macOS in `~/Library/Application Support/Claude/`.

### Codex

Bearbeiten Sie `~/.codex/config.toml`:

```toml
[mcp_servers.ms-word-mcp]
command = "uvx"
args = ["ms-word-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"word","command":"uvx","args":["ms-word-mcp"]}'
```

### Aus dem Quellcode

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

## 🛠️ Tool-Kategorien

Dokumente, Lesen, Schreiben, Formatierung, Formatvorlagen, Listen, Tabellen, Bilder, Beschriftungen und Querverweise, die Seite, Formeln, frei schwebende Formen und Bilder, Fuß- und Endnoten, Kommentare, Rechtschreibung und eine Dokumentprüfung, Hyperlinks und Textmarken, Felder und Inhaltsverzeichnisse, die Ansicht, ein Bild einer Seite und Rückgängig.

Die vollständige Liste der Tools, nach Kategorien, steht in [TOOLS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/TOOLS.md). Kommentare sind dort noch nicht aufgeführt.

## 💡 Beispiel-Prompts

Beschreiben Sie einfach in normaler Sprache, was Sie möchten – ohne Code.

**Einfach** – nur das Thema

> *„Schreib ein einseitiges Memo, das den Wechsel zur Vier-Tage-Woche ankündigt.“*

**Mit einem Aussehen** – Thema und Stil

> *„Schreib einen zweiseitigen Vorschlag für eine neue Bürobibliothek. Fließtext mit Serifen, marineblaue Überschriften und eine Tabelle mit den Kosten.“*

**Bestehendes korrigieren** – ein geöffnetes Dokument

> *„Öffne report.docx. Die Überschriften sind nur fetter Text und die Aufzählungszeichen von Hand getippt: Mach daraus echte Überschriften und Listen und füge dann ein Inhaltsverzeichnis ein.“*

**Japanischer Satz**

> *„Setz diesen Aushang vertikal auf Japanisch auf A4, 40 Zeichen mal 30 Zeilen, mit Ruby über den schwierigen Namen.“*

**Mathematik**

> *„Füge die Dichte der Normalverteilung als nummerierte Formel nach dem zweiten Absatz ein und verweise im Text über ihre Nummer darauf.“*

**Hilfreiche Stichwörter:**

| Aspekt | Stichwörter / Formulierungen | Wirkung |
|---|---|---|
| **Struktur** | `echte Überschriften` · `Inhaltsverzeichnis` · `nummerierte Abschnitte` | Nutzt die Formatvorlagen und Felder von Word, sodass Navigation und Seitenzahlen funktionieren |
| **Aussehen** | `Fließtext mit Serifen` · `marineblaue Überschriften` · `Yu Mincho für Japanisch` | Legt das Aussehen auf den Formatvorlagen fest, einmal für das ganze Dokument |
| **Seite** | `A4` · `zwei Spalten` · `40 Zeichen mal 30 Zeilen` · `Seitenzahlen in der Fußzeile` | Legt Papier, Ränder, Spalten und das Dokumentraster fest |
| **Tabellen** | `Tabelle mit den Kosten` · `Kopfzeile verbinden` · `erste Zeile schattieren` | Baut die Tabelle mit allen Zellen auf einmal und formatiert sie dann |
| **Bilder und Formen** | `jede Abbildung beschriften` · `Text darum herum fließen lassen` · `hinter den Text` | Fügt Beschriftungen und Querverweise hinzu oder lässt Bilder und Formen frei schweben |
| **Prüfen** | `prüf, wie jede Seite aussieht` | Lässt das Modell die Seitenbilder ansehen und das Layout korrigieren |

## ⚙️ Erweiterte Konfiguration

Sie werden im `env` des Servers gesetzt.

| Variable | Standard | Wirkung |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` listet drei Werkzeuge (`word_describe`, `word_run`, `word_run_steps`), die alle anderen erreichen, und spart so einen großen Teil des Kontextfensters. `full` listet jedes Werkzeug unter seinem eigenen Namen, für Clients, die Werkzeuge einzeln freigeben oder sperren |
| `WORD_FOLLOW_EDITS` | `on` | `off` lässt das Fenster, wo Sie es hingestellt haben, während das Modell schreibt. Sie können den Assistenten auch jederzeit bitten, den Änderungen nicht mehr zu folgen |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | `on` erlaubt Felder, die über das Dokument hinausreichen, etwa INCLUDETEXT, LINK und DDE |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | `on` erlaubt Dateien auf Netzwerkpfaden |
| `WORD_VBA_BRIDGE` | `on` | Lädt ein paar eigene Makros des Servers in Word. Sie lesen und ersetzen Text viel schneller und erreichen unter macOS, was die Skripte von Word für Mac nicht erreichen. `off` lässt sie weg |
| `WORD_EXTENSIONS` | aus | Lädt Unterstützung für Word-Add-ins von Drittanbietern nach Namen (`mendeley`) oder `all`. Siehe [EXTENSIONS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/EXTENSIONS.md) |
| `WORD_MAC_FILES_DIR` | der Ordner des Dokuments | Unter macOS der Ort, an dem Word kurz das PDF schreibt, aus dem das Bild einer Seite entsteht |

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

### 🔒 Sicherheit

Der Server läuft auf Ihrem Computer mit Ihren Rechten. Er öffnet keinen Port und stellt von sich aus keine Netzwerkanfragen. Eine KI, die ihn nutzt, kann jedes in Word geöffnete Dokument lesen und ändern, und Text in einem Dokument kann versuchen, sie zu lenken, prüfen Sie also, was sie mit Dokumenten von anderen macht. Makros bleiben aus, während ein Dokument geöffnet wird, der Server führt nur seine eigenen Makros aus, und Felder und Netzwerkpfade, die über das Dokument hinausreichen, werden abgelehnt, sofern Sie sie oben nicht erlauben. Ein über den Server geöffnetes Dokument bekommt nicht die Geschützte Ansicht von Word, öffnen Sie also nur Dokumente, die Sie auch selbst öffnen würden. Zum Melden einer Sicherheitslücke siehe [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 Was 1.x beibehält

Werkzeugnamen und ihre Argumente, die Felder, die ein Werkzeug zurückgibt, der Katalogmodus und die Einstellungen oben funktionieren in jedem 1.x-Release weiter. Neues kann hinzukommen. Was wegfallen soll, wird zuerst als veraltet markiert, funktioniert weiter und wird frühestens mit 2.0 entfernt. Der Wortlaut von Meldungen, die Makros selbst und Erweiterungen für Add-ins von Drittanbietern sind nicht abgedeckt.

## 🍎 macOS-Unterstützung

Unter macOS funktionieren dieselben Werkzeuge. Wo die Skripte von Word für Mac nicht hinkommen, etwa bei Inhaltssteuerelementen, Antworten auf Kommentare, dem Gruppieren von Formen oder Absätzen von rechts nach links, springen die Makros des Servers ein, und ohne sie sagt das Werkzeug es.

- Jede Änderung ist ein eigener Rückgängig-Schritt
- Word für Mac läuft in einer Sandbox, daher kann Word beim Speichern außerhalb seines eigenen Ordners um Zugriff bitten, und macOS kann einmal fragen, ob die App des Servers die Daten von Word nutzen darf
- Unter macOS 14 und neuer braucht die App, die den Server ausführt, Festplattenvollzugriff, damit die Makros geladen werden

## 🧩 Schwesterprojekte

Word MCP ist eines von drei Schwesterprojekten, die KI-Agenten Zugriff auf die Office-Apps auf Ihrem eigenen Computer geben. Sie sind alle gleich aufgebaut: Jedes steuert die echte App, die auf Ihrem Desktop geöffnet ist (über COM unter Windows und Apple Events unter macOS), funktioniert auf beiden Plattformen und listet seine Tools im Katalogmodus auf. Zusammen decken sie die ganze Office-Suite ab:

| Projekt | App | Installation | Maintainer |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-word-mcp** (dieses Projekt) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

So kann zum Beispiel ein einziger Agent die Zahlen aus einem Word-Bericht lesen, daraus in PowerPoint Folien bauen und in Outlook einen Entwurf mit der Präsentation im Anhang hinterlassen.

## 🤝 Mitwirken

Pull Requests sind willkommen. Bitte basieren Sie sie auf `develop`, mit einem Thema pro Pull Request und mit Tests.

```bash
uv run pytest -q                    # no Word needed
uv run python scripts/live_check.py # runs every tool on a real Word, in a scratch document
```

Der Live-Check erstellt ein Dokument, führt die Tools darauf aus, gibt für jeden Schritt PASS oder FAIL aus, exportiert ein PDF und schließt das Dokument. Andere Dokumente rührt er nicht an.

Unter Windows kann `uv sync` die Datei `.venv\Scripts\ms-word-mcp.exe` nicht ersetzen, solange ein Client den Server laufen hat; führen Sie die Tests dann mit `uv run --no-sync` aus oder stoppen Sie zuerst den Server.

## 📄 Lizenz

MIT

## 🙏 Danksagung

- [@AlonSoko](https://github.com/AlonSoko) – einer der wichtigsten Mitwirkenden, mit Dutzenden von Pull Requests
- [ppt-mcp](https://github.com/ykuwai/ppt-mcp) – das Design, auf dem dieser Server aufbaut
- [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk) – Framework für MCP-Server
- [pywin32](https://github.com/mhammond/pywin32) – COM-Automatisierung unter Windows
- [appscript](https://github.com/hhas/appscript) – Apple-Event-Brücke für macOS
- [Model Context Protocol](https://modelcontextprotocol.io/) – von Anthropic
