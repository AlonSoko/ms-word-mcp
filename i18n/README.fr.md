<h1 align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ms-word-mcp/main/assets/word-mcp-logo-letter.svg" alt="Word MCP (ms-word-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <strong>Français (fr)</strong> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>Microsoft Word piloté en temps réel sous Windows et macOS —<br>un serveur MCP avec <!--tools-->108<!--/tools--> outils qui travaille dans le document, à côté de vous.</strong>
</p>

<p align="center">
  🧩 L'un des trois projets frères pour les applications Office : <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <strong>Word</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **Ce n'est pas un produit Microsoft.** ms-word-mcp est un projet indépendant et open source. Il n'est ni conçu, ni approuvé, ni parrainé, ni pris en charge par Microsoft, et n'a aucun lien avec Microsoft. Microsoft, Word, Microsoft 365 et Office sont des marques du groupe Microsoft ; elles ne figurent ici que pour désigner les logiciels avec lesquels ce projet fonctionne.

Un serveur MCP (Model Context Protocol) qui donne aux agents IA le contrôle d'un Microsoft Word en cours d'exécution, via COM sous Windows et Apple Events sous macOS. Contrairement aux bibliothèques qui travaillent sur des fichiers, comme python-docx, il agit dans le Word que vous avez ouvert, et vous pouvez continuer à taper pendant qu'il écrit ailleurs dans le même document.

> **Statut :** stable (1.x). Les noms des outils, leurs arguments et les paramètres continuent de fonctionner dans toutes les versions 1.x. Voir [Ce que garantit la 1.x](#-ce-que-garantit-la-1x).

## 🎬 Démo

Un agent qui rédige une proposition de deux pages dans une fenêtre Word ouverte (vitesse x4) :

https://github.com/user-attachments/assets/74cf44dc-807b-4fd1-9a39-36a8a9e1b414

## ✨ Fonctionnalités principales

- **Travaille à côté de vous** — Chaque écriture passe par une plage, jamais par votre curseur ni votre sélection. La fenêtre défile jusqu'à ce qui a changé
- **Relit après chaque écriture** — Un résultat indique ce que Word contient réellement, et liste sous `warnings` tout ce qui n'a pas été appliqué
- **Toutes les écritures** — Le texte latin, celui d'Asie de l'Est (chinois, japonais, coréen) et celui des écritures complexes (arabe, hébreu...) ont chacun leur propre police ; l'espacement sur grille, le ruby, les marques d'emphase, le texte vertical et la numérotation pleine chasse sont intégrés
- **Les styles d'abord** — Chaque propriété de caractère et de paragraphe peut se définir sur un style aussi bien que sur le texte : l'apparence d'un document se définit une seule fois
- **Équations** — À partir de LaTeX ou d'UnicodeMath, construites par l'éditeur d'équations de Word lui-même, numérotées (1), (2)... dans la marge de droite par des champs qui se renumérotent d'eux-mêmes
- **Voit la page** — Le modèle peut regarder une image de la page telle que Word la met en page, sans capturer votre écran
- **Sûr par défaut** — Les macros restent désactivées pendant l'ouverture d'un document, et les champs qui accèdent à l'extérieur du document sont refusés sauf si vous les autorisez
- **Windows et macOS** — Les mêmes outils, arguments et réponses ; quand Word pour Mac ne sait pas faire quelque chose, l'outil le signale

## 📋 Prérequis

- Windows 10 ou 11, ou macOS
- Microsoft Word (Microsoft 365, ou 2021 et ultérieur)
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

Sous macOS, le premier appel d'outil déclenche la demande d'autorisation d'automatisation du système, et il faut y autoriser Word une fois. Voir [Prise en charge de macOS](#-prise-en-charge-de-macos) pour ce qui diffère.

## 🚀 Prise en main

Configuration standard — fonctionne dans Claude Desktop, Cursor, `.mcp.json` et la plupart des autres clients MCP :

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

**Portée utilisateur** (disponible dans tous les projets)
```bash
claude mcp add --scope user word uvx ms-word-mcp
```

**Portée projet** (enregistré dans `.mcp.json`, partagé avec votre équipe)
```bash
claude mcp add --scope project word uvx ms-word-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-word-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy13b3JkLW1jcCJdfQ==)

Ou ajoutez-le à la main dans `~/.cursor/mcp.json` avec la configuration standard ci-dessus.

### Claude Desktop

Modifiez `claude_desktop_config.json` avec la configuration standard ci-dessus. Il se trouve dans `%APPDATA%\Claude\` sous Windows et dans `~/Library/Application Support/Claude/` sous macOS.

### Codex

Modifiez `~/.codex/config.toml` :

```toml
[mcp_servers.ms-word-mcp]
command = "uvx"
args = ["ms-word-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"word","command":"uvx","args":["ms-word-mcp"]}'
```

### Depuis les sources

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

## 🛠️ Catégories d'outils

Documents, lecture, écriture, mise en forme, styles, listes, tableaux, images, légendes et renvois, la page, équations, formes et images flottantes, notes de bas de page et notes de fin, commentaires, orthographe et contrôle de l'état du document, liens hypertexte et signets, champs et tables des matières, l'affichage, l'image d'une page, et l'annulation.

La liste complète des outils, par catégorie, se trouve dans [TOOLS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/TOOLS.md). Les commentaires n'y figurent pas encore.

## 💡 Exemples de requêtes

Décrivez simplement ce que vous voulez, en langage courant — aucun code n'est nécessaire.

**Simple** — le sujet seulement

> *« Rédige une note d'une page annonçant le passage à la semaine de quatre jours. »*

**Avec une apparence** — le sujet et le style

> *« Rédige une proposition de deux pages pour une nouvelle bibliothèque au bureau. Texte avec empattements, titres bleu marine, et un tableau des coûts. »*

**Corriger l'existant** — un document ouvert

> *« Ouvre report.docx. Les titres ne sont que du texte en gras et les puces sont tapées à la main : transforme-les en vrais titres et en vraies listes, puis ajoute une table des matières. »*

**Mise en page japonaise**

> *« Compose cet avis en japonais vertical sur A4, 40 caractères sur 30 lignes, avec du ruby sur les noms difficiles. »*

**Mathématiques**

> *« Ajoute la densité de la loi normale comme équation numérotée après le deuxième paragraphe, et cite-la par son numéro dans le texte. »*

**Mots-clés utiles :**

| Aspect | Mots-clés / expressions | Effet |
|---|---|---|
| **Structure** | `vrais titres` · `table des matières` · `sections numérotées` | Utilise les styles et les champs de Word, pour que la navigation et les numéros de page fonctionnent |
| **Apparence** | `texte avec empattements` · `titres bleu marine` · `Yu Mincho pour le japonais` | Définit l'apparence sur les styles, une fois pour tout le document |
| **Page** | `A4` · `deux colonnes` · `40 caractères sur 30 lignes` · `numéros de page en bas` | Règle le papier, les marges, les colonnes et la grille du document |
| **Tableaux** | `tableau des coûts` · `fusionne l'en-tête` · `ombre la première ligne` | Construit le tableau avec toutes ses cellules d'un coup, puis le met en forme |
| **Images et formes** | `légende chaque figure` · `habille le texte autour` · `derrière le texte` | Ajoute des légendes et des renvois, ou rend flottantes les images et les formes |
| **Vérification** | `vérifie le rendu de chaque page` | Demande au modèle de regarder les images des pages et de corriger la mise en page |

## ⚙️ Configuration avancée

Ils se définissent dans le `env` du serveur.

| Variable | Par défaut | Effet |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` liste trois outils (`word_describe`, `word_run`, `word_run_steps`) qui donnent accès à tous les autres, ce qui économise une grande partie de la fenêtre de contexte. `full` liste chaque outil sous son propre nom, pour les clients qui approuvent ou bloquent les outils un par un |
| `WORD_FOLLOW_EDITS` | `on` | `off` laisse la fenêtre là où vous l'avez mise pendant que le modèle écrit. Vous pouvez aussi demander à l'assistant d'arrêter de suivre les modifications à tout moment |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | `on` autorise les champs qui atteignent l'extérieur du document, comme INCLUDETEXT, LINK et DDE |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | `on` autorise les fichiers sur des chemins réseau |
| `WORD_VBA_BRIDGE` | `on` | Charge dans Word quelques macros propres au serveur. Elles lisent et remplacent le texte bien plus vite et, sur macOS, atteignent ce que les scripts de Word pour Mac n'atteignent pas. `off` les laisse de côté |
| `WORD_EXTENSIONS` | désactivé | Charge la prise en charge de compléments Word tiers par leur nom (`mendeley`) ou `all`. Voir [EXTENSIONS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/EXTENSIONS.md) |
| `WORD_MAC_FILES_DIR` | le dossier du document | Sur macOS, où Word écrit un instant le PDF d'où l'image d'une page est tirée |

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

### 🔒 Sécurité

Le serveur tourne sur votre ordinateur avec vos droits. Il n'ouvre aucun port et ne fait aucune requête réseau de lui-même. Une IA qui l'utilise peut lire et modifier tout document ouvert dans Word, et le texte d'un document peut tenter de l'orienter, donc vérifiez ce qu'elle fait avec les documents reçus d'autres personnes. Les macros restent désactivées pendant l'ouverture d'un document, les seules macros que le serveur exécute sont les siennes, et les champs et chemins réseau qui atteignent l'extérieur du document sont refusés sauf si vous les autorisez ci-dessus. Un document ouvert via le serveur ne passe pas par le Mode protégé de Word, donc n'ouvrez que des documents que vous ouvririez vous-même. Pour signaler une vulnérabilité, voir [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 Ce que garantit la 1.x

Les noms des outils et leurs arguments, les champs qu'un outil renvoie, le mode catalogue et les réglages ci-dessus continuent de fonctionner dans toutes les versions 1.x. Des nouveautés peuvent s'ajouter. Ce qui doit disparaître est d'abord marqué obsolète, continue de fonctionner et n'est retiré qu'à partir de la 2.0. Le texte des messages, les macros elles-mêmes et les extensions pour compléments tiers ne sont pas couverts.

## 🍎 Prise en charge de macOS

Les mêmes outils fonctionnent sur macOS. Là où les scripts de Word pour Mac n'ont pas accès, comme les contrôles de contenu, les réponses aux commentaires, le groupement de formes ou les paragraphes de droite à gauche, les macros du serveur prennent le relais, et sans elles l'outil le dit.

- Chaque modification est sa propre étape d'annulation
- Word pour Mac tourne dans un bac à sable, donc enregistrer hors de son propre dossier peut amener Word à demander l'accès, et macOS peut demander une fois si l'application du serveur peut utiliser les données de Word
- Sur macOS 14 et ultérieur, l'application qui lance le serveur a besoin de l'Accès complet au disque pour charger les macros

## 🧩 Projets frères

Word MCP est l'un des trois projets frères qui donnent aux agents IA accès aux applications Office ouvertes sur votre propre ordinateur. Ils sont conçus de la même façon : chacun pilote la véritable application ouverte sur votre bureau (via COM sous Windows et Apple Events sous macOS), fonctionne sur les deux plateformes et présente ses outils en mode catalogue. Utilisez-les ensemble pour toute la suite Office :

| Projet | Application | Installation | Mainteneur |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-word-mcp** (ce projet) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Par exemple, un même agent peut lire les chiffres d'un rapport Word, en faire des diapositives dans PowerPoint et laisser dans Outlook un brouillon avec la présentation en pièce jointe.

## 🤝 Contribuer

Les pull requests sont les bienvenues. Basez-les sur `develop`, un sujet par pull request, avec des tests.

```bash
uv run pytest -q                    # no Word needed
uv run python scripts/live_check.py # runs every tool on a real Word, in a scratch document
```

La vérification en conditions réelles crée un document, y exécute les outils, affiche PASS ou FAIL pour chaque étape, exporte un PDF et ferme le document. Elle ne touche à aucun autre document.

Sous Windows, tant qu'un client fait tourner le serveur, `uv sync` ne peut pas remplacer `.venv\Scripts\ms-word-mcp.exe` ; lancez les tests avec `uv run --no-sync`, ou arrêtez d'abord le serveur.

## 📄 Licence

MIT

## 🙏 Remerciements

- [@AlonSoko](https://github.com/AlonSoko) — un contributeur majeur, avec des dizaines de pull requests
- [ppt-mcp](https://github.com/ykuwai/ppt-mcp) — la conception sur laquelle repose ce serveur
- [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk) — framework de serveur MCP
- [pywin32](https://github.com/mhammond/pywin32) — automatisation COM sous Windows
- [appscript](https://github.com/hhas/appscript) — pont Apple Events pour macOS
- [Model Context Protocol](https://modelcontextprotocol.io/) — par Anthropic
