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
- **Vede la pagina**: `word_get_page_image` dà al modello un'immagine di una pagina così come Word la impagina, senza catturare il tuo schermo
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

## 🔍 Funzionalità in dettaglio

### 🎯 Scegliere il documento

`word_activate_document` sceglie il documento su cui lavorano tutte le chiamate successive, qualunque finestra sia in primo piano. La scelta è un unico valore per tutto il server, e un client come Claude Desktop fa passare ogni conversazione per un solo server, quindi passa `document` a ogni chiamata quando più conversazioni lavorano contemporaneamente. Vale solo per quella chiamata e accetta un percorso completo o un nome di file. Un documento che non è aperto è un errore, mai un ripiego su un altro.

### ✍️ Lavorare accanto a te

Le scritture passano per intervalli (range), quindi il tuo cursore e la tua selezione restano dove sono. Ogni scrittura fa scorrere la finestra del documento fino a ciò che ha cambiato; con una seconda finestra sullo stesso documento (Visualizza > Nuova finestra), la segue l'ultima, mentre la prima resta dove sei tu. Per tenere ferme tutte le finestre, chiedi all'assistente di smettere di seguire le modifiche (chiama `word_follow_edits`), in qualsiasi momento di una conversazione; `WORD_FOLLOW_EDITS=off` avvia il server già così. Su Windows on ARM (Word eseguito come x64 in emulazione), si è visto Word chiudersi di tanto in tanto nel proprio codice di impaginazione dopo uno scorrimento di questo tipo in un documento con interruzioni di sezione (#44); non è successo su un PC x64 in 18 ripetizioni degli stessi passaggi. Se a te Word si chiude così, disattiva lo scorrimento automatico.

Su Windows, ogni chiamata a uno strumento è un singolo passo di Annulla in Word quando il documento è quello attivo; altrimenti il risultato lo indica sotto `undo`.

### ✅ Risposte affidabili

Ogni scrittura rilegge ciò che Word contiene adesso. Un risultato con `warnings` è andato a segno solo in parte, e gli avvisi dicono cosa non è riuscito. Un risultato con `error` non ha cambiato nulla, salvo che non dica altrimenti.

Ogni membro e ogni costante sono verificati sulla documentazione di Microsoft ([docs/reference](https://github.com/ykuwai/ms-word-mcp/tree/main/docs/reference)), e ciò che la documentazione non dice viene misurato su un Word reale ([docs/PROBES.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/PROBES.md)).

### 🌏 Ogni sistema di scrittura

- **Tre caratteri su tutto il testo**: latino, Asia orientale e scrittura complessa si impostano separatamente
- **Impaginazione dell'Asia orientale**: spaziatura in righe della griglia, rientri in larghezze di carattere, regole di interruzione di riga, punteggiatura sporgente, segni di enfasi, testo verticale, tate-chu-yoko (numeri disposti in orizzontale nel testo verticale, `horizontal_in_vertical` di `word_format_text`) e ruby (furigana) con `word_add_ruby`, che si toglie di nuovo con `word_remove_ruby`
- **Numerazione degli elenchi**: cifre a larghezza intera, ①, 一, ア, 가, א, α, а e altro

### 🎨 Stili

`word_set_style` definisce su uno stile qualsiasi proprietà di carattere e di paragrafo; `word_format_text` e `word_set_paragraph_format` accettano le stesse proprietà per le eccezioni. I nomi inglesi degli stili predefiniti ("Normal", "Heading 1", "TOC 1"...) funzionano in Word in qualsiasi lingua.

Testo da destra a sinistra (ebraico, arabo): `direction: "right_to_left"` sui paragrafi o su uno stile. Quando cambia la direzione di un paragrafo, Word ne mantiene l'allineamento all'inizio o alla fine, quindi indica `alignment` nella stessa chiamata per scegliere il lato; il risultato segnala quando il lato si è invertito. La nuova direzione di uno stile raggiunge i paragrafi che hanno soltanto quello stile (Word li lascerebbe com'erano, scrivendo su ciascuno la vecchia direzione; il server dà loro quella nuova). La loro lingua si imposta con `word_set_language`, che per ebraico e arabo imposta la lingua della scrittura complessa di Word; uno stile non può averne una. Un paragrafo che inizia con un numero può perdere lo spazio che lo segue: un segno da destra a sinistra (U+200F) all'inizio del testo lo conserva.

### 🧮 Equazioni

`word_insert_equation` accetta LaTeX o UnicodeMath e fa costruire l'equazione all'editor di equazioni di Word stesso. Con `numbered`, il numero si trova al margine destro ed è un campo, così inserire un'equazione rinumera le altre. `word_insert_inline_equation` ne mette una tra le parole di un paragrafo, all'inizio o alla fine del suo testo oppure al posto di un segnaposto; `word_get_equation` e `word_set_equation` la raggiungono in base alla sua posizione nel paragrafo (`nth`). Con `chapter`, le equazioni numerate e le didascalie (`word_insert_caption`) si contano all'interno di ogni capitolo, (2.1) e Figura 2.1, prendendo il numero del capitolo dal titolo numerato che le precede.

### 🗂️ Controlli contenuto

`word_list_content_controls`, `word_insert_content_control`, `word_set_content_control` e `word_delete_content_control` leggono e scrivono i riquadri con tag che modelli, moduli e componenti aggiuntivi conservano in un documento: il loro testo, tag, titolo e blocchi. Un tag di decine di migliaia di caratteri, come quelli in cui i componenti aggiuntivi conservano i propri dati, passa per intero. `word_insert_content_control` con `around` fa diventare di un controllo un testo già presente nel documento, formattazione compresa. Sul Mac passano per il [bridge VBA](#il-bridge-vba), perché gli script di Word per Mac non hanno i controlli contenuto.

`word_unlink_fields` trasforma i campi nel testo che mostrano, con la formattazione che ha: quelli di un tipo (`kind`) o il cui codice contiene un testo (`contains`), nel testo principale, nelle note a piè di pagina e nelle note di chiusura.

### 🖼️ Forme e immagini flottanti

`word_insert_shape`, `word_insert_text_box`, `word_insert_line` e `word_insert_floating_picture` aggiungono oggetti con disposizione del testo, posizione, ordine dei livelli, riempimento, linea e testo. `word_set_shape` li modifica in seguito, ritaglia e sbiadisce le immagini, porta un'immagine da flottante a in linea con il testo e viceversa, e ancora una forma a un altro paragrafo (`anchor_to`). Con `header_footer` vanno invece in un'intestazione o in un piè di pagina, come un logo o una riga su ogni pagina (sul Mac un'immagine flottante lì passa per il [bridge VBA](#il-bridge-vba)).

### 📄 Vedere una pagina

`word_get_page_image` restituisce una pagina così come Word la impagina, in modo che il modello possa controllare un'impaginazione che rileggere il testo non può mostrare. Su Windows la pagina arriva direttamente da Word. Su macOS Word salva per un attimo un PDF e la pagina viene disegnata da quello. In nessuno dei due casi viene catturato lo schermo.

## ⚙️ Configurazione avanzata

| Variabile | Predefinito | Cosa fa |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` elenca tre strumenti che raggiungono tutti gli altri; `full` elenca ogni strumento. |
| `WORD_FOLLOW_EDITS` | `on` | Fa scorrere la finestra del documento fino a ogni modifica. `word_follow_edits` lo attiva o disattiva mentre il server è in esecuzione. |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | Consente i campi che raggiungono l'esterno del documento: INCLUDETEXT, INCLUDEPICTURE, INCLUDE, LINK, IMPORT, RD, EMBED, DATABASE, DDE, DDEAUTO, MACROBUTTON, PRINT, ASK, FILLIN. Se disattivata, `word_insert_field` li rifiuta e `word_update_fields` lascia com'erano quelli già presenti in un documento. Se attivata, Word può fermarsi a chiederti qualcosa su di essi in una propria finestra di dialogo, e lo strumento attende finché non rispondi. |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | Consente i file indicati da un percorso di rete (`\\server\share\...`). Se disattivata, vengono rifiutati: salvare su uno di essi invia il documento a quel server, e perfino controllare se il file esiste vi si collega con le tue credenziali. |
| `WORD_VBA_BRIDGE` | `on` | Carica in Word il bridge VBA del server: poche macro che leggono i paragrafi e trovano e sostituiscono in una sola chiamata, e che sul Mac danno ai commenti le loro risposte e lo stato di risolto. Se disattivata, tutto viene letto come prima, più lentamente, e sul Mac rispondere a un commento o risolverlo viene rifiutato. Vedi [Il bridge VBA](#il-bridge-vba). |
| `WORD_EXTENSIONS` | off | Carica estensioni per componenti aggiuntivi di Word di terze parti, per nome (`mendeley`), separati da virgole, oppure `all`. Disattivata per impostazione predefinita. Vedi [docs/EXTENSIONS.md](../docs/EXTENSIONS.md). |
| `WORD_MAC_FILES_DIR` | la cartella del documento | macOS: dove Word scrive, per un attimo, il PDF da cui viene disegnata l'immagine di una pagina. Per impostazione predefinita la cartella del documento stesso, oppure la cartella di Word per un documento mai salvato. |

Impostale nell'`env` del server:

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

### L'elenco degli strumenti: modalità catalogo

Un client invia la descrizione di ogni strumento che elenca a ogni richiesta, e le descrizioni di questi strumenti arrivano a circa 180.000 caratteri. Per impostazione predefinita il server elenca invece tre strumenti, circa 2.500 caratteri, e il modello raggiunge tutti gli altri attraverso di essi:

| Strumento | Cosa fa |
|---|---|
| `word_describe` | Senza nomi, l'elenco di tutti gli strumenti, una riga ciascuno. Con dei nomi, la loro descrizione completa e i loro argomenti. |
| `word_run` | Esegue uno strumento: `{"tool": "word_insert_paragraphs", "params": {...}}`. |
| `word_run_steps` | Ne esegue diversi in ordine, in una sola chiamata. Un passo può usare ciò che ha risposto uno precedente: `"$prev.key"` è il `key` del passo precedente, `"$2.inserted.0.index"` quello del secondo passo. Il primo passo che fallisce interrompe l'esecuzione e dice perché. |

Gli strumenti in sé sono gli stessi. Ciò a cui la modalità catalogo rinuncia è il controllo per singolo strumento nel client: approvare o bloccare uno strumento per nome vale per i tre strumenti qui sopra anziché per ciascuno. Un client che si basa su questo imposta `WORD_TOOL_MODE=full`.

### Quando Word è occupato

Le chiamate arrivano a Word una alla volta, nell'ordine in cui sono state richieste. Quando Word ha una finestra di dialogo o un menu aperto, una chiamata attende fino a 15 secondi che si chiuda e poi risponde che Word è occupato. Una chiamata ancora in corso dopo 45 secondi su Windows o 69 su macOS viene abbandonata, e il server passa alla successiva. Gli strumenti che possono richiedere più tempo, per esempio un grande trova e sostituisci, si fermano in tempo e rispondono `complete: false` con un avviso, così si possono richiamare.

Se Word non è in esecuzione, `word_create_document` e `word_open_document` lo avviano; gli altri strumenti rispondono che non è in esecuzione.

### Il bridge VBA

Leggere un paragrafo tramite COM o Apple Events interroga Word una volta per ogni proprietà, e 200 paragrafi richiedevano da 8 a 27 secondi. Il server include un modello di Word, `ms-word-mcp-bridge.dotm`, le cui macro li leggono dentro Word in una sola chiamata. Le macro sono il codice sorgente in [`WordMcpBridge.bas`](../src/ms_word_mcp/backend/vba/WordMcpBridge.bas), e un test verifica che il modello sia stato generato da quel file.

| `word_get_paragraphs`, 200 paragrafi | Senza il bridge | Con il bridge |
|---|---|---|
| Windows | 8,1 s; 11,7 s con `detail` | 0,28 s; 0,30 s con `detail` |
| macOS | 6,9 s; 26,9 s con `detail` | 0,45 s; 0,53 s con `detail` |

Anche `word_find_replace` passa per il bridge: 3.000 corrispondenze vengono sostituite in una sola chiamata, in 2,4 s su Windows e 7,4 s su macOS, dove prima una chiamata ne smaltiva 740 e 1.249. Su macOS porta anche le ricerche con caratteri jolly, e l'intera sostituzione diventa un unico passo di Annulla.

Le risposte sono le stesse, e sul Mac `detail` ora dà ciò che dà Windows (il grassetto di un paragrafo misto risulta misto, i colori del tema e automatici risultano assenti). Sul Mac il bridge raggiunge anche ciò che manca agli script di Word per Mac: le risposte ai commenti e il loro stato di risolto, l'aggiunta di colonne a una tabella, la creazione di uno stile, la direzione del paragrafo e le tabulazioni, la dimensione della scrittura complessa e il colore di una sottolineatura, e il testo alternativo e l'ancoraggio verticale di una forma.

La prima chiamata che ha bisogno del modello lo rende un modello globale del Word con cui comunica il server, e il server lo toglie di nuovo quando si arresta, così il tuo Word resta com'era. Su Windows viene aggiunto dal pacchetto con `AddIns.Add`. Gli script di Word per Mac non possono aggiungerne uno, quindi il modello viene copiato nella cartella di Word, aperto per un attimo (il che crea un nuovo documento basato su di esso), e la macro di quel documento aggiunge il modello e poi il documento viene chiuso. Se il bridge non si può usare, per esempio perché i criteri aziendali disattivano le macro, gli strumenti leggono come prima e `word_get_app_info` spiega il motivo in `vba_bridge`; `vba_bridge_version` indica la versione del modello.

Su macOS 14 e successivi, scrivere nella cartella di un'altra app richiede il permesso dell'utente: l'app con cui gira il server (un terminale per Claude Code, Claude stessa per l'app desktop di Claude) ha bisogno dell'Accesso completo al disco (Impostazioni di Sistema > Privacy e sicurezza > Accesso completo al disco), e poi di un riavvio. Senza di esso il bridge non si può caricare, e `vba_bridge` lo segnala e nomina l'app.

### 🔒 Sicurezza

Il server gira sul tuo computer con i tuoi permessi e comunica con un unico client locale tramite stdio; non apre porte e non effettua richieste di rete per conto proprio.

Un'IA che usa questi strumenti può leggere e modificare qualsiasi documento aperto in Word, aprire qualsiasi file che Word può aprire, e salvare o incorporare file ovunque il tuo account possa scrivere o leggere. Il testo contenuto in un documento, in una pagina web o nella risposta di un altro strumento può tentare di manovrare l'IA: controlla quindi cosa fa con i documenti che hai ricevuto da altri, e approva le sue chiamate agli strumenti quando conta.

Cosa fa il server al riguardo:

- Le macro vengono disattivate mentre apre un documento o ne crea uno da un modello. Altrimenti Word le eseguirebbe. Il documento resta aperto con le macro disattivate.
- Le uniche macro che esegue sono le sue, dal modello del bridge incluso nel pacchetto, e fanno solo ciò che chiedono gli strumenti: leggere paragrafi, trovare e sostituire, lavorare con i commenti e, sul Mac, applicare la formattazione che i suoi script non raggiungono. `WORD_VBA_BRIDGE=off` le esclude.
- I campi che raggiungono l'esterno del documento vengono rifiutati e lasciati come sono, a meno che tu non imposti `WORD_ALLOW_ACTIVE_FIELDS`.
- I percorsi di rete vengono rifiutati, a meno che tu non imposti `WORD_ALLOW_NETWORK_PATHS`.
- Un nuovo collegamento punta a http, https, mailto o tel, oppure a un percorso relativo al documento. Un collegamento che il documento ha già viene lasciato com'è.

Cosa non fa: un documento aperto tramite questi strumenti non ottiene la Visualizzazione protetta di Word, quindi apri solo documenti che apriresti tu stesso.

Per segnalare una vulnerabilità, vedi [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 Cosa garantisce la 1.x

Dalla 1.0, questi elementi continuano a funzionare in ogni release 1.x:

- **I nomi degli strumenti e i loro argomenti.** Si aggiungono nuovi strumenti e nuovi argomenti facoltativi; nessuno viene rinominato, rimosso o reso obbligatorio.
- **I campi di ciò che uno strumento restituisce.** Possono comparire nuovi campi; quelli esistenti mantengono nome e significato.
- **La modalità catalogo:** `word_describe`, `word_run` e `word_run_steps`, con `$prev` e `$N` nei passi.
- **Le impostazioni** in [Configurazione avanzata](#-configurazione-avanzata), per nome, valore e valore predefinito.

Tutto ciò che deve sparire viene prima segnato come deprecato nella sua descrizione e nelle note di rilascio, continua a funzionare e viene rimosso non prima della 2.0.

Non sono coperti: la formulazione di messaggi e avvisi, le macro dentro il bridge VBA (l'impostazione `WORD_VBA_BRIDGE` in sé è coperta), le estensioni per componenti aggiuntivi di terze parti, che seguono il componente aggiuntivo, e ciò che Word stesso fa diversamente da una versione all'altra.

## 🍎 Supporto per macOS

Gli stessi strumenti, gli stessi argomenti, le stesse risposte. Ciò che cambia è quanto raggiungono gli script di Word per Mac, e dove non raggiungono qualcosa, lo strumento lo segnala.

Solo tramite il [bridge VBA](#il-bridge-vba), perché gli script di Word per Mac non li raggiungono (senza il bridge gli strumenti lo segnalano):

- `word_insert_table_columns`, la creazione di uno stile e il collegamento di uno stile alla numerazione
- La direzione del paragrafo (da destra a sinistra) e le tabulazioni
- La dimensione del testo a scrittura complessa e il colore di una sottolineatura
- `quick_style` e `priority` di uno stile
- Il testo alternativo di una forma flottante, e la posizione verticale del testo al suo interno
- Raggruppare e separare le forme (`word_group_shapes`, `word_ungroup_shape`), e i `members` di un gruppo in `word_list_shapes`
- Un'immagine flottante in un'intestazione o in un piè di pagina
- I controlli contenuto (`word_list_content_controls` e gli altri)
- I campi nelle note a piè di pagina e nelle note di chiusura, trasformati nel loro testo (`word_unlink_fields`)
- Le risposte ai commenti e il loro stato di risolto, le ricerche con caratteri jolly, e il testo aggiunto dopo un'equazione che chiude il documento

Differenze minori:

- Ogni modifica è un passo di Annulla a sé, perché gli script di Word per Mac non possono raggrupparle. Gli strumenti lo indicano nei risultati. Una sostituzione tramite il [bridge VBA](#il-bridge-vba) è un unico passo.
- Il primo caricamento del [bridge VBA](#il-bridge-vba) apre per circa un secondo un documento creato dal suo modello, e lascia il modello e un file di blocco nella cartella di Word.
- Word per Mac è in sandbox: scrive senza chiedere solo dentro `~/Library/Containers/com.microsoft.Word/Data/Documents`, e salvare altrove può far sì che Word chieda l'accesso.
- Word chiede conferma per ogni file fuori dalla propria cartella, quindi `word_insert_picture` ne mette per un attimo una copia nella cartella di Word e la legge da lì. La prima volta, macOS può chiedere una volta se l'app in cui gira il server può usare i dati di Word.
- `word_get_page_image` fa salvare a Word per un attimo un PDF accanto al documento. Per un documento mai salvato, il PDF va nella cartella di Word, e macOS può fare la stessa domanda.
- Word per Mac crea una tabella solo nel documento attivo, quindi inserire una tabella porta per un attimo in primo piano il suo documento e poi ripristina quello che era attivo prima.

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
