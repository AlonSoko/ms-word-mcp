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
- **Sieht die Seite** – `word_get_page_image` gibt dem Modell ein Bild einer Seite, wie Word sie setzt, ohne Ihren Bildschirm aufzunehmen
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

## 🔍 Funktionen im Detail

### 🎯 Das Zieldokument wählen

`word_activate_document` wählt das Dokument, mit dem jeder spätere Aufruf arbeitet, egal welches Fenster vorne liegt. Die Wahl ist ein einziger Wert für den ganzen Server, und ein Client wie Claude Desktop leitet jede Unterhaltung über einen Server. Geben Sie daher bei jedem Aufruf `document` an, wenn mehrere Unterhaltungen gleichzeitig arbeiten. Es gilt nur für diesen Aufruf und nimmt einen vollständigen Pfad oder einen Dateinamen entgegen. Ein Dokument, das nicht geöffnet ist, ist ein Fehler, nie ein Rückfall auf ein anderes.

### ✍️ Arbeiten neben Ihnen

Schreibvorgänge laufen über Bereiche, sodass Ihr Cursor und Ihre Auswahl bleiben, wo sie sind. Jeder Schreibvorgang scrollt das Fenster des Dokuments zu dem, was er geändert hat; mit einem zweiten Fenster auf dem Dokument (Ansicht > Neues Fenster) folgt das zuletzt geöffnete, und das erste bleibt, wo Sie gerade sind. Damit sich kein Fenster bewegt, bitten Sie den Assistenten, Änderungen nicht mehr zu folgen (er ruft `word_follow_edits` auf), jederzeit in einer Unterhaltung; `WORD_FOLLOW_EDITS=off` startet den Server so. Unter Windows on ARM (Word läuft als x64 in Emulation) wurde beobachtet, dass Word nach solchem Scrollen in einem Dokument mit Abschnittsumbrüchen ab und zu in seinem eigenen Layoutcode abstürzt (#44); auf einem x64-PC trat das in 18 Durchläufen derselben Schritte nicht auf. Wenn Word bei Ihnen so abstürzt, schalten Sie das Folgen aus.

Unter Windows ist jeder Tool-Aufruf ein einziger Rückgängig-Schritt in Word, wenn das Dokument das aktive ist; andernfalls sagt das Ergebnis es unter `undo`.

### ✅ Antworten, auf die Sie sich verlassen können

Jeder Schreibvorgang liest zurück, was Word jetzt enthält. Ein Ergebnis mit `warnings` wurde nur teilweise übernommen, und die Warnungen sagen, was nicht. Ein Ergebnis mit `error` hat nichts geändert, sofern es nichts anderes sagt.

Jedes Member und jede Konstante ist mit der Dokumentation von Microsoft abgeglichen ([docs/reference](https://github.com/ykuwai/ms-word-mcp/tree/main/docs/reference)), und was die Dokumentation offenlässt, wurde an einem echten Word gemessen ([docs/PROBES.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/PROBES.md)).

### 🌏 Jedes Schriftsystem

- **Drei Schriftarten für jeden Text** – Lateinisch, Ostasiatisch und komplexe Schrift werden getrennt festgelegt
- **Ostasiatischer Satz** – Abstände in Rasterzeilen, Einzüge in Zeichenbreiten, Zeilenumbruchregeln, hängende Interpunktion, Betonungszeichen, vertikaler Text, Tate-chu-yoko (Zahlen quer im vertikalen Text, `horizontal_in_vertical` von `word_format_text`) und Ruby (Furigana) mit `word_add_ruby`, das sich mit `word_remove_ruby` wieder entfernen lässt
- **Listennummerierung** – Ziffern in voller Breite, ①, 一, ア, 가, א, α, а und mehr

### 🎨 Formatvorlagen

`word_set_style` legt jede Zeichen- und Absatzeigenschaft auf einer Formatvorlage fest; `word_format_text` und `word_set_paragraph_format` nehmen dieselben Eigenschaften für die Ausnahmen entgegen. Die englischen Namen der integrierten Formatvorlagen ("Normal", "Heading 1", "TOC 1" …) funktionieren in Word in jeder Sprache.

Text von rechts nach links (Hebräisch, Arabisch): `direction: "right_to_left"` auf Absätzen oder auf einer Formatvorlage. Word behält die Ausrichtung eines Absatzes am Anfang oder Ende bei, wenn sich seine Richtung ändert. Geben Sie daher `alignment` im selben Aufruf an, um die Seite zu wählen; das Ergebnis sagt, wenn die Seite gewechselt hat. Die neue Richtung einer Formatvorlage erreicht die Absätze, die nur diese Formatvorlage haben (Word lässt sie, wie sie waren, und schreibt die alte Richtung in jeden; der Server gibt ihnen die neue). Ihre Sprache wird mit `word_set_language` markiert, das für Hebräisch und Arabisch die Sprache für komplexe Schrift in Word setzt; eine Formatvorlage kann keine haben. Ein Absatz, der mit einer Zahl beginnt, kann das Leerzeichen danach verlieren: Ein Rechts-nach-links-Zeichen (U+200F) am Anfang des Textes erhält es.

### 🧮 Formeln

`word_insert_equation` nimmt LaTeX oder UnicodeMath entgegen und lässt den Formel-Editor von Word selbst die Formel bauen. Mit `numbered` steht die Nummer am rechten Rand und ist ein Feld, sodass das Einfügen einer Formel die übrigen neu nummeriert. `word_insert_inline_equation` setzt eine Formel zwischen die Wörter eines Absatzes, an den Anfang oder das Ende seines Textes oder anstelle eines Platzhalters; `word_get_equation` und `word_set_equation` erreichen sie über ihre Position im Absatz (`nth`). Mit `chapter` zählen nummerierte Formeln und Beschriftungen (`word_insert_caption`) innerhalb jedes Kapitels, (2.1) und Abbildung 2.1, wobei die Kapitelnummer von der nummerierten Überschrift davor übernommen wird.

### 🗂️ Inhaltssteuerelemente

`word_list_content_controls`, `word_insert_content_control`, `word_set_content_control` und `word_delete_content_control` lesen und schreiben die markierten Felder, die Vorlagen, Formulare und Add-ins in einem Dokument ablegen: ihren Text, ihr Tag, ihren Titel und ihre Sperren. Ein Tag mit Zehntausenden von Zeichen, wie Add-ins ihre Daten darin ablegen, wird vollständig übertragen. `word_insert_content_control` mit `around` macht Text, der schon im Dokument steht, samt Formatierung zum Inhalt eines Steuerelements. Auf dem Mac laufen sie über die [VBA-Brücke](#die-vba-brücke), da die Skriptschnittstelle von Word für Mac keine Inhaltssteuerelemente kennt.

`word_unlink_fields` wandelt Felder in den Text um, den sie anzeigen, mit seiner Formatierung: die eines Typs (`kind`) oder deren Code einen Text enthält (`contains`), im Haupttext, in den Fußnoten und in den Endnoten.

### 🖼️ Formen und frei schwebende Bilder

`word_insert_shape`, `word_insert_text_box`, `word_insert_line` und `word_insert_floating_picture` fügen Objekte mit Textumbruch, Position, Ebenenreihenfolge, Füllung, Linie und Text ein. `word_set_shape` ändert sie nachträglich, schneidet Bilder zu und blendet sie ab, wandelt ein Bild zwischen frei schwebend und mit Text in Zeile um und verankert eine Form an einem anderen Absatz (`anchor_to`). Mit `header_footer` landen sie stattdessen in einer Kopf- oder Fußzeile, etwa als Logo oder Linie auf jeder Seite (auf dem Mac läuft ein frei schwebendes Bild dort über die [VBA-Brücke](#die-vba-brücke)).

### 📄 Eine Seite sehen

`word_get_page_image` gibt eine Seite so zurück, wie Word sie setzt, damit das Modell ein Layout prüfen kann, das das Zurücklesen des Textes nicht zeigen kann. Unter Windows kommt die Seite direkt aus Word. Unter macOS speichert Word kurz ein PDF, und die Seite wird daraus gezeichnet. Keines von beiden nimmt den Bildschirm auf.

## ⚙️ Erweiterte Konfiguration

| Variable | Standard | Wirkung |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` listet drei Tools auf, über die die übrigen erreichbar sind; `full` listet jedes Tool auf. |
| `WORD_FOLLOW_EDITS` | `on` | Scrollt das Fenster des Dokuments zu jeder Änderung. `word_follow_edits` schaltet das ein oder aus, während der Server läuft. |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | Erlaubt Felder, die über das Dokument hinausgreifen: INCLUDETEXT, INCLUDEPICTURE, INCLUDE, LINK, IMPORT, RD, EMBED, DATABASE, DDE, DDEAUTO, MACROBUTTON, PRINT, ASK, FILLIN. Aus: `word_insert_field` lehnt sie ab, und `word_update_fields` lässt die, die schon in einem Dokument stehen, unverändert. An: Word kann anhalten und Sie in einem eigenen Dialog danach fragen, und das Tool wartet, bis Sie antworten. |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | Erlaubt Dateien mit einem Netzwerkpfad (`\\server\share\...`). Aus: Sie werden abgelehnt, denn Speichern dorthin sendet das Dokument an diesen Server, und schon die Prüfung, ob die Datei existiert, verbindet sich mit Ihren Anmeldedaten dorthin. |
| `WORD_VBA_BRIDGE` | `on` | Lädt die VBA-Brücke des Servers in Word: ein paar Makros, die Absätze lesen und Suchen und Ersetzen in einem Aufruf erledigen und auf dem Mac Kommentaren ihre Antworten und ihren Erledigt-Status geben. Aus: Alles wird wie bisher gelesen, nur langsamer, und auf dem Mac wird das Beantworten oder Erledigen eines Kommentars abgelehnt. Siehe [Die VBA-Brücke](#die-vba-brücke). |
| `WORD_EXTENSIONS` | aus | Lädt Erweiterungen für Word-Add-ins von Drittanbietern, nach Namen (`mendeley`), durch Kommas getrennt, oder `all`. Standardmäßig aus. Siehe [docs/EXTENSIONS.md](../docs/EXTENSIONS.md). |
| `WORD_MAC_FILES_DIR` | der Ordner des Dokuments | macOS: wohin Word kurzzeitig das PDF schreibt, aus dem ein Seitenbild gezeichnet wird. Standardmäßig der Ordner des Dokuments selbst oder, bei einem nie gespeicherten Dokument, der eigene Ordner von Word. |

Setzen Sie sie im `env` des Servers:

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

### Die Tool-Liste: Katalogmodus

Ein Client sendet mit jeder Anfrage die Beschreibung jedes Tools, das er auflistet, und die Beschreibungen dieser Tools ergeben zusammen etwa 180.000 Zeichen. Standardmäßig listet der Server stattdessen drei Tools auf, etwa 2.500 Zeichen, über die das Modell alle anderen erreicht:

| Tool | Wirkung |
|---|---|
| `word_describe` | Ohne Namen die Liste aller Tools, eine Zeile pro Tool. Mit Namen deren vollständige Beschreibung und Argumente. |
| `word_run` | Führt ein Tool aus: `{"tool": "word_insert_paragraphs", "params": {...}}`. |
| `word_run_steps` | Führt mehrere nacheinander in einem Aufruf aus. Ein Schritt kann verwenden, was ein früherer geantwortet hat: `"$prev.key"` ist der `key` des vorigen Schritts, `"$2.inserted.0.index"` der des zweiten. Der erste Schritt, der fehlschlägt, beendet den Lauf und sagt, warum. |

Die Tools selbst sind dieselben. Was der Katalogmodus aufgibt, ist die Steuerung pro Tool im Client: Ein Tool per Name freizugeben oder zu sperren, gilt für die drei Tools oben statt für jedes einzelne. Ein Client, der darauf angewiesen ist, setzt `WORD_TOOL_MODE=full`.

### Wenn Word beschäftigt ist

Aufrufe erreichen Word einer nach dem anderen, in der Reihenfolge, in der sie angefordert wurden. Wenn in Word ein Dialog oder Menü offen ist, wartet ein Aufruf bis zu 15 Sekunden, bis es sich schließt, und antwortet dann, dass Word beschäftigt ist. Ein Aufruf, der nach 45 Sekunden unter Windows oder 69 unter macOS noch läuft, wird aufgegeben, und der Server macht mit dem nächsten weiter. Tools, die länger brauchen können, etwa ein großes Suchen und Ersetzen, hören rechtzeitig auf und antworten `complete: false` mit einer Warnung, damit sie erneut aufgerufen werden können.

Wenn Word nicht läuft, starten `word_create_document` und `word_open_document` es; andere Tools antworten, dass es nicht läuft.

### Die VBA-Brücke

Einen Absatz über COM oder Apple Events zu lesen, fragt Word für jede Eigenschaft einzeln ab, und 200 Absätze dauerten 8 bis 27 Sekunden. Der Server liefert eine Word-Vorlage mit, `ms-word-mcp-bridge.dotm`, deren Makros sie innerhalb von Word in einem Aufruf lesen. Die Makros sind der Quellcode in [`WordMcpBridge.bas`](../src/ms_word_mcp/backend/vba/WordMcpBridge.bas), und ein Test prüft, dass die Vorlage daraus gebaut wurde.

| `word_get_paragraphs`, 200 Absätze | Ohne die Brücke | Mit ihr |
|---|---|---|
| Windows | 8,1 s; 11,7 s mit `detail` | 0,28 s; 0,30 s mit `detail` |
| macOS | 6,9 s; 26,9 s mit `detail` | 0,45 s; 0,53 s mit `detail` |

`word_find_replace` läuft ebenfalls darüber: 3.000 Treffer werden in einem Aufruf ersetzt, in 2,4 s unter Windows und 7,4 s unter macOS, wo ein Aufruf früher 740 bzw. 1.249 davon schaffte. Unter macOS bringt sie außerdem Platzhaltersuchen, und die ganze Ersetzung wird ein einziger Rückgängig-Schritt.

Die Antworten sind dieselben, und auf dem Mac liefert `detail` jetzt dasselbe wie unter Windows (der Fettdruck eines gemischten Absatzes liest sich als gemischt, Design- und automatische Farben als keine). Auf dem Mac erreicht die Brücke außerdem, was der Skriptschnittstelle von Word für Mac fehlt: Antworten und Erledigt-Status von Kommentaren, das Hinzufügen von Tabellenspalten, das Erstellen einer Formatvorlage, Absatzrichtung und Tabstopps, eine Schriftgröße für komplexe Schrift und eine Unterstreichungsfarbe sowie den Alternativtext und die vertikale Verankerung einer Form.

Der erste Aufruf, der die Vorlage braucht, macht sie zu einer globalen Vorlage des Word, mit dem der Server spricht, und der Server nimmt sie wieder heraus, wenn er stoppt, sodass Ihr Word so bleibt, wie es war. Unter Windows wird sie mit `AddIns.Add` aus dem Paket hinzugefügt. Die Skriptschnittstelle von Word für Mac kann keine hinzufügen. Daher wird die Vorlage in den eigenen Ordner von Word kopiert und kurz geöffnet (was ein neues Dokument daraus erstellt), und das Makro dieses Dokuments fügt die Vorlage hinzu und wird geschlossen. Wenn die Brücke nicht verwendet werden kann, etwa weil Makros per Richtlinie ausgeschaltet sind, lesen die Tools wie bisher, und `word_get_app_info` sagt in `vba_bridge`, warum; `vba_bridge_version` gibt die Version der Vorlage an.

Unter macOS 14 und neuer braucht das Schreiben in den Ordner einer anderen App die Erlaubnis des Benutzers: Die App, unter der der Server läuft (ein Terminal für Claude Code, Claude selbst für die Claude-Desktop-App), braucht Festplattenvollzugriff (Systemeinstellungen > Datenschutz & Sicherheit > Festplattenvollzugriff) und danach einen Neustart. Ohne ihn lässt sich die Brücke nicht laden, und `vba_bridge` sagt das und nennt die App.

### 🔒 Sicherheit

Der Server läuft auf Ihrem Computer mit Ihren Berechtigungen und spricht über stdio mit einem einzigen lokalen Client; er öffnet keinen Port und stellt von sich aus keine Netzwerkanfragen.

Eine KI, die diese Tools nutzt, kann jedes in Word geöffnete Dokument lesen und ändern, jede Datei öffnen, die Word öffnen kann, und Dateien überall dort speichern oder einbetten, wo Ihr Konto schreiben oder lesen kann. Text in einem Dokument, einer Webseite oder der Antwort eines anderen Tools kann versuchen, die KI zu lenken. Prüfen Sie also, was sie mit Dokumenten macht, die Sie von anderen erhalten haben, und geben Sie ihre Tool-Aufrufe dort einzeln frei, wo es darauf ankommt.

Was der Server dagegen tut:

- Makros sind deaktiviert, während er ein Dokument öffnet oder eines aus einer Vorlage erstellt. Word würde sie sonst ausführen. Das Dokument bleibt mit ausgeschalteten Makros geöffnet.
- Die einzigen Makros, die er ausführt, sind seine eigenen, aus der Brückenvorlage im Paket, und sie tun nur, was die Tools verlangen: Absätze lesen, suchen und ersetzen, mit Kommentaren arbeiten und auf dem Mac die Formatierung setzen, die seine Skriptschnittstelle nicht erreicht. `WORD_VBA_BRIDGE=off` lässt sie weg.
- Felder, die über das Dokument hinausgreifen, werden abgelehnt und unverändert gelassen, sofern Sie nicht `WORD_ALLOW_ACTIVE_FIELDS` setzen.
- Netzwerkpfade werden abgelehnt, sofern Sie nicht `WORD_ALLOW_NETWORK_PATHS` setzen.
- Ein neuer Link führt zu http, https, mailto oder tel oder zu einem Pfad relativ zum Dokument. Ein Link, den das Dokument schon hat, bleibt, wie er ist.

Was er nicht tut: Ein Dokument, das über diese Tools geöffnet wird, bekommt nicht die Geschützte Ansicht von Word. Öffnen Sie also nur Dokumente, die Sie auch selbst öffnen würden.

Wie Sie eine Sicherheitslücke melden, steht in [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 Was 1.x beibehält

Ab 1.0 funktioniert Folgendes in jedem 1.x-Release weiter:

- **Tool-Namen und ihre Argumente.** Neue Tools und neue optionale Argumente kommen hinzu; keines wird umbenannt, entfernt oder zur Pflicht gemacht.
- **Die Felder dessen, was ein Tool zurückgibt.** Neue Felder können erscheinen; die vorhandenen behalten Namen und Bedeutung.
- **Katalogmodus:** `word_describe`, `word_run` und `word_run_steps`, mit `$prev` und `$N` in Schritten.
- **Die Einstellungen** unter [Erweiterte Konfiguration](#-erweiterte-konfiguration), nach Name, Wert und Standard.

Was wegfallen soll, wird zuerst in seiner Beschreibung und in den Release Notes als veraltet markiert, funktioniert weiter und wird frühestens mit 2.0 entfernt.

Nicht abgedeckt: der Wortlaut von Meldungen und Warnungen, die Makros in der VBA-Brücke (die Einstellung `WORD_VBA_BRIDGE` selbst ist abgedeckt), Erweiterungen für Add-ins von Drittanbietern, die sich nach dem Add-in richten, und was Word selbst von einer Version zur nächsten anders macht.

## 🍎 macOS-Unterstützung

Dieselben Tools, dieselben Argumente, dieselben Antworten. Was sich unterscheidet, ist, was die Skriptschnittstelle von Word für Mac erreicht, und wo sie etwas nicht erreicht, sagt das Tool es.

Nur über die [VBA-Brücke](#die-vba-brücke), da die Skriptschnittstelle von Word für Mac sie nicht erreicht (ohne die Brücke sagen die Tools es):

- `word_insert_table_columns`, das Erstellen einer Formatvorlage und das Verknüpfen einer Formatvorlage mit einer Nummerierung
- Absatzrichtung (von rechts nach links) und Tabstopps
- Die Größe von Text in komplexer Schrift und die Farbe einer Unterstreichung
- `quick_style` und `priority` einer Formatvorlage
- Alternativtext einer frei schwebenden Form und die vertikale Position des Textes darin
- Formen gruppieren und die Gruppierung aufheben (`word_group_shapes`, `word_ungroup_shape`) sowie die `members` einer Gruppe in `word_list_shapes`
- Ein frei schwebendes Bild in einer Kopf- oder Fußzeile
- Inhaltssteuerelemente (`word_list_content_controls` und die übrigen)
- Felder in Fuß- und Endnoten, in ihren Text umgewandelt (`word_unlink_fields`)
- Antworten auf Kommentare und ihr Erledigt-Status, Platzhaltersuchen und Text, der nach einer Formel am Ende des Dokuments eingefügt wird

Kleinere Unterschiede:

- Jede Änderung ist ein eigener Rückgängig-Schritt, da die Skriptschnittstelle von Word für Mac sie nicht gruppieren kann. Die Tools sagen das in ihren Ergebnissen. Eine Ersetzung über die [VBA-Brücke](#die-vba-brücke) ist ein einziger Schritt.
- Beim ersten Laden der [VBA-Brücke](#die-vba-brücke) wird für etwa eine Sekunde ein Dokument aus ihrer Vorlage geöffnet, und die Vorlage und eine Sperrdatei bleiben im eigenen Ordner von Word.
- Word für Mac läuft in einer Sandbox: Es schreibt nur innerhalb von `~/Library/Containers/com.microsoft.Word/Data/Documents` ohne Nachfrage, und Speichern an anderer Stelle kann Word nach Zugriff fragen lassen.
- Word fragt Sie bei jeder Datei außerhalb seines eigenen Ordners. Deshalb legt `word_insert_picture` kurz eine Kopie in den Ordner von Word und liest sie dort. Beim ersten Mal fragt macOS möglicherweise einmal, ob die App, unter der der Server läuft, die Daten von Word verwenden darf.
- `word_get_page_image` lässt Word kurz ein PDF neben dem Dokument speichern. Bei einem nie gespeicherten Dokument landet das PDF im eigenen Ordner von Word, und macOS stellt möglicherweise dieselbe Frage.
- Word für Mac erstellt eine Tabelle nur im aktiven Dokument. Deshalb holt das Einfügen einer Tabelle ihr Dokument kurz nach vorne und gibt danach das zuvor aktive zurück.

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
