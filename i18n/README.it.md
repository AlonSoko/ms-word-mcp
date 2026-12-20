<h1 align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ms-word-mcp/main/assets/word-mcp-logo-letter.svg" alt="Word MCP (ms-word-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <strong>Italiano (it)</strong> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>Microsoft Word controllato in tempo reale su Windows e macOS:<br>un server MCP con <!--tools-->108<!--/tools--> strumenti che lavora nel documento accanto a te.</strong>
</p>

<p align="center">
  🧩 Uno dei tre progetti gemelli per le app di Office: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <strong>Word</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **Non è un prodotto Microsoft.** ms-word-mcp è un progetto indipendente e open source. Non è realizzato, approvato, sponsorizzato né supportato da Microsoft, e non è in alcun modo affiliato a Microsoft. Microsoft, Word, Microsoft 365 e Office sono marchi del gruppo di società Microsoft; compaiono qui solo per indicare il software con cui questo progetto lavora.

Un server MCP (Model Context Protocol) che dà agli agenti di IA il controllo di un Microsoft Word aperto, tramite COM su Windows e Apple Events su macOS. A differenza delle librerie che lavorano sui file, come python-docx, agisce nel Word che hai aperto, e puoi continuare a scrivere mentre lui scrive altrove nello stesso documento.

> **Stato:** stabile (1.x). I nomi degli strumenti, i loro argomenti e le impostazioni continuano a funzionare in ogni release 1.x. Vedi [Cosa garantisce la 1.x](#-cosa-garantisce-la-1x).

## 🎬 Demo

Un agente che scrive una proposta di due pagine in una finestra di Word aperta (velocità 4x):

https://github.com/user-attachments/assets/74cf44dc-807b-4fd1-9a39-36a8a9e1b414

## ✨ Funzionalità principali

- **Lavora accanto a te**: ogni scrittura passa per un intervallo (range), mai per il tuo cursore o la tua selezione. La finestra scorre fino a ciò che è cambiato
- **Rilegge dopo ogni scrittura**: un risultato dice cosa contiene davvero Word adesso, ed elenca sotto `warnings` tutto ciò che non è andato a buon fine
- **Ogni sistema di scrittura**: il testo latino, quello dell'Asia orientale (cinese, giapponese, coreano) e quello a scrittura complessa (arabo, ebraico...) hanno ciascuno il proprio carattere; spaziatura a griglia, ruby, segni di enfasi, testo verticale e numerazione a larghezza intera sono già inclusi
- **Prima gli stili**: ogni proprietà di carattere e di paragrafo si può impostare su uno stile oltre che sul testo, così l'aspetto di un documento si definisce una volta sola
- **Equazioni**: da LaTeX o UnicodeMath, costruite dall'editor di equazioni di Word stesso, numerate (1), (2)... al margine destro con campi che si rinumerano da soli
- **Vede la pagina** — Il modello può guardare un'immagine della pagina come Word la impagina, senza catturare il tuo schermo
- **Sicuro per impostazione predefinita**: le macro restano disattivate mentre si apre un documento, e i campi che raggiungono l'esterno del documento vengono rifiutati a meno che tu non li consenta
- **Windows e macOS**: gli stessi strumenti, argomenti e risposte; quando Word per Mac non può fare qualcosa, lo strumento lo segnala

## 📋 Requisiti

- Windows 10 o 11, oppure macOS
- Microsoft Word (Microsoft 365 oppure 2021 e successivi)
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

Su macOS la prima chiamata a uno strumento fa comparire la richiesta di automazione del sistema, e lì bisogna consentire Word una volta. Vedi [Supporto per macOS](#-supporto-per-macos) per ciò che cambia.

## 🚀 Per iniziare

Configurazione standard, valida per Claude Desktop, Cursor, `.mcp.json` e la maggior parte degli altri client MCP:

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

**Ambito utente** (disponibile in tutti i progetti)
```bash
claude mcp add --scope user word uvx ms-word-mcp
```

**Ambito progetto** (salvato in `.mcp.json`, condiviso con il tuo team)
```bash
claude mcp add --scope project word uvx ms-word-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-word-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy13b3JkLW1jcCJdfQ==)

Oppure aggiungilo a mano in `~/.cursor/mcp.json` con la configurazione standard qui sopra.

### Claude Desktop

Modifica `claude_desktop_config.json` con la configurazione standard qui sopra. Si trova in `%APPDATA%\Claude\` su Windows e in `~/Library/Application Support/Claude/` su macOS.

### Codex

Modifica `~/.codex/config.toml`:

```toml
[mcp_servers.ms-word-mcp]
command = "uvx"
args = ["ms-word-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"word","command":"uvx","args":["ms-word-mcp"]}'
```

### Dal codice sorgente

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

## 🛠️ Categorie di strumenti

Documenti, lettura, scrittura, formattazione, stili, elenchi, tabelle, immagini, didascalie e riferimenti incrociati, la pagina, equazioni, forme e immagini flottanti, note a piè di pagina e note di chiusura, commenti, ortografia e un controllo del documento, collegamenti ipertestuali e segnalibri, campi e sommari, la visualizzazione, l'immagine di una pagina, e l'annullamento.

L'elenco completo degli strumenti, per categoria, si trova in [TOOLS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/TOOLS.md). I commenti non vi compaiono ancora.

## 💡 Esempi di prompt

Basta descrivere ciò che vuoi con parole tue, senza scrivere codice.

**Semplice**: solo l'argomento

> *"Scrivi un promemoria di una pagina che annunci il passaggio alla settimana lavorativa di quattro giorni."*

**Con un aspetto**: argomento e stile

> *"Scrivi una proposta di due pagine per una nuova biblioteca in ufficio. Testo con grazie, titoli blu marino e una tabella dei costi."*

**Sistemare ciò che esiste**: un documento aperto

> *"Apri report.docx. I titoli sono solo testo in grassetto e gli elenchi puntati sono scritti a mano: trasformali in titoli ed elenchi veri, poi aggiungi un sommario."*

**Impaginazione giapponese**

> *"Imposta questo avviso in giapponese verticale su A4, 40 caratteri per 30 righe, con il ruby sui nomi difficili."*

**Matematica**

> *"Aggiungi la densità della distribuzione normale come equazione numerata dopo il secondo paragrafo, e richiamala nel testo con il suo numero."*

**Parole chiave che aiutano:**

| Aspetto | Parole chiave / frasi | Cosa fa |
|---|---|---|
| **Struttura** | `titoli veri` · `sommario` · `sezioni numerate` | Usa gli stili e i campi di Word, così la navigazione e i numeri di pagina funzionano |
| **Aspetto** | `testo con grazie` · `titoli blu marino` · `Yu Mincho per il giapponese` | Definisce l'aspetto sugli stili, una volta per tutto il documento |
| **Pagina** | `A4` · `due colonne` · `40 caratteri per 30 righe` · `numeri di pagina in basso` | Imposta carta, margini, colonne e la griglia del documento |
| **Tabelle** | `tabella dei costi` · `unisci l'intestazione` · `ombreggia la prima riga` | Crea la tabella con tutte le celle in una volta, poi la formatta |
| **Immagini e forme** | `una didascalia per ogni figura` · `testo intorno all'immagine` · `dietro il testo` | Aggiunge didascalie e riferimenti incrociati, oppure rende flottanti immagini e forme |
| **Verifica** | `controlla come appare ogni pagina` | Fa guardare al modello le immagini delle pagine e correggere l'impaginazione |

## ⚙️ Configurazione avanzata

Si impostano nell'`env` del server.

| Variabile | Predefinito | Cosa fa |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` elenca tre strumenti (`word_describe`, `word_run`, `word_run_steps`) che raggiungono tutti gli altri, risparmiando gran parte della finestra di contesto. `full` elenca ogni strumento con il proprio nome, per i client che approvano o bloccano gli strumenti uno per uno |
| `WORD_FOLLOW_EDITS` | `on` | `off` lascia la finestra dove l'hai messa mentre il modello scrive. Puoi anche chiedere all'assistente di smettere di seguire le modifiche in qualsiasi momento |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | `on` consente i campi che raggiungono l'esterno del documento, come INCLUDETEXT, LINK e DDE |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | `on` consente i file su percorsi di rete |
| `WORD_VBA_BRIDGE` | `on` | Carica in Word alcune macro del server stesso. Leggono e sostituiscono il testo molto più in fretta e, su macOS, raggiungono ciò che gli script di Word per Mac non raggiungono. `off` le esclude |
| `WORD_EXTENSIONS` | disattivato | Carica il supporto per componenti aggiuntivi di Word di terze parti per nome (`mendeley`) o `all`. Vedi [EXTENSIONS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/EXTENSIONS.md) |
| `WORD_MAC_FILES_DIR` | la cartella del documento | Su macOS, dove Word scrive per un attimo il PDF da cui si ricava l'immagine di una pagina |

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

### 🔒 Sicurezza

Il server gira sul tuo computer con i tuoi permessi. Non apre porte e non fa richieste di rete di sua iniziativa. Un'IA che lo usa può leggere e modificare qualsiasi documento aperto in Word, e il testo di un documento può cercare di guidarla, quindi controlla cosa fa con i documenti ricevuti da altri. Le macro restano disattivate mentre un documento si apre, le uniche macro che il server esegue sono le sue, e i campi e i percorsi di rete che raggiungono l'esterno del documento vengono rifiutati a meno che tu non li consenta sopra. Un documento aperto tramite il server non riceve la Visualizzazione protetta di Word, quindi apri solo documenti che apriresti tu. Per segnalare una vulnerabilità, vedi [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 Cosa garantisce la 1.x

I nomi degli strumenti e i loro argomenti, i campi che uno strumento restituisce, la modalità catalogo e le impostazioni sopra continuano a funzionare in ogni release 1.x. Possono aggiungersi novità. Ciò che deve sparire viene prima segnato come deprecato, continua a funzionare e non viene rimosso prima della 2.0. Il testo dei messaggi, le macro stesse e le estensioni per componenti aggiuntivi di terze parti non sono coperti.

## 🍎 Supporto per macOS

Gli stessi strumenti funzionano su macOS. Dove gli script di Word per Mac non arrivano, come i controlli contenuto, le risposte ai commenti, il raggruppamento di forme o i paragrafi da destra a sinistra, le macro del server suppliscono, e senza di esse lo strumento lo dice.

- Ogni modifica è un passo di Annulla a sé
- Word per Mac gira in una sandbox, quindi salvare fuori dalla sua cartella può far chiedere a Word l'accesso, e macOS può chiedere una volta se l'app del server può usare i dati di Word
- Su macOS 14 e successivi, l'app che esegue il server ha bisogno dell'Accesso completo al disco per caricare le macro

## 🧩 Progetti gemelli

Word MCP è uno dei tre progetti gemelli che mettono a disposizione degli agenti di IA le app di Office aperte sul tuo computer. Sono costruiti allo stesso modo: ognuno guida l'app vera e propria aperta sul tuo desktop (tramite COM su Windows e Apple Events su macOS), funziona su entrambe le piattaforme ed elenca i propri strumenti in modalità catalogo. Usali insieme per l'intera suite Office:

| Progetto | App | Installazione | Manutentore |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-word-mcp** (questo progetto) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Per esempio, un solo agente può leggere i dati di un report Word, costruirci delle slide in PowerPoint e lasciare in Outlook una bozza con la presentazione allegata.

## 🤝 Contribuire

Le pull request sono benvenute. Basale su `develop`, un argomento ciascuna, con i test.

```bash
uv run pytest -q                    # no Word needed
uv run python scripts/live_check.py # runs every tool on a real Word, in a scratch document
```

Il controllo dal vivo crea un documento, vi esegue gli strumenti, stampa PASS o FAIL per ogni passo, esporta un PDF e chiude il documento. Non tocca nessun altro documento.

Su Windows, mentre un client ha il server in esecuzione, `uv sync` non può sostituire `.venv\Scripts\ms-word-mcp.exe`; esegui i test con `uv run --no-sync`, oppure ferma prima il server.

## 📄 Licenza

MIT

## 🙏 Riconoscimenti

- [@AlonSoko](https://github.com/AlonSoko): uno dei principali contributori, con decine di pull request
- [ppt-mcp](https://github.com/ykuwai/ppt-mcp): il progetto su cui si basa questo server
- [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk): framework per server MCP
- [pywin32](https://github.com/mhammond/pywin32): automazione COM su Windows
- [appscript](https://github.com/hhas/appscript): bridge Apple Event per macOS
- [Model Context Protocol](https://modelcontextprotocol.io/): di Anthropic
