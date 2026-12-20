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
- **Voit la page** — `word_get_page_image` donne au modèle une image d'une page telle que Word la met en page, sans capturer votre écran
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

## 🔍 Fonctionnalités en détail

### 🎯 Choix du document

`word_activate_document` choisit le document sur lequel travaillent tous les appels suivants, quelle que soit la fenêtre au premier plan. Ce choix est une seule valeur pour tout le serveur, et un client comme Claude Desktop fait passer toutes ses conversations par un même serveur : passez donc `document` à chaque appel quand plusieurs conversations travaillent en même temps. Il ne s'applique qu'à cet appel et accepte un chemin complet ou un nom de fichier. Un document qui n'est pas ouvert est une erreur, jamais un repli sur un autre.

### ✍️ À côté de vous

Les écritures passent par des plages : votre curseur et votre sélection restent où ils sont. Chaque écriture fait défiler la fenêtre du document jusqu'à ce qu'elle a modifié ; avec une deuxième fenêtre sur le document (Affichage > Nouvelle fenêtre), la dernière suit et la première reste là où vous êtes. Pour qu'aucune fenêtre ne bouge, demandez à l'assistant de ne plus suivre les modifications (il appelle `word_follow_edits`), à tout moment d'une conversation ; `WORD_FOLLOW_EDITS=off` démarre le serveur ainsi. Sous Windows sur ARM (Word exécuté en x64 par émulation), on a vu Word se fermer de temps à autre dans son propre code de mise en page après un tel défilement, dans un document comportant des sauts de section (#44) ; cela ne s'est pas produit sur un PC x64 en 18 séries des mêmes étapes. Si Word se ferme ainsi chez vous, désactivez le suivi.

Sous Windows, chaque appel d'outil constitue une seule étape d'annulation dans Word lorsque le document est le document actif ; sinon, le résultat le signale sous `undo`.

### ✅ Des réponses fiables

Chaque écriture relit ce que Word contient désormais. Un résultat avec `warnings` n'a été appliqué qu'en partie, et les avertissements indiquent ce qui ne l'a pas été. Un résultat avec `error` n'a rien modifié, sauf mention contraire.

Chaque membre et chaque constante sont vérifiés par rapport à la documentation de Microsoft ([docs/reference](https://github.com/ykuwai/ms-word-mcp/tree/main/docs/reference)), et ce que la documentation ne précise pas est mesuré sur un vrai Word ([docs/PROBES.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/PROBES.md)).

### 🌏 Toutes les écritures

- **Trois polices sur tout le texte** — Latin, Asie de l'Est et écritures complexes se règlent séparément
- **Mise en page d'Asie de l'Est** — espacement en lignes de grille, retraits en largeurs de caractère, règles de coupure de ligne, ponctuation en débord, marques d'emphase, texte vertical, tate-chu-yoko (chiffres posés à l'horizontale dans un texte vertical, `horizontal_in_vertical` de `word_format_text`) et ruby (furigana) avec `word_add_ruby`, retiré avec `word_remove_ruby`
- **Numérotation des listes** — chiffres pleine chasse, ①, 一, ア, 가, א, α, а et bien d'autres

### 🎨 Styles

`word_set_style` définit n'importe quelle propriété de caractère et de paragraphe sur un style ; `word_format_text` et `word_set_paragraph_format` acceptent les mêmes propriétés pour les exceptions. Les noms intégrés anglais (« Normal », « Heading 1 », « TOC 1 »...) fonctionnent dans Word quelle que soit sa langue.

Texte de droite à gauche (hébreu, arabe) : `direction: "right_to_left"` sur des paragraphes ou sur un style. Word conserve l'alignement au début ou à la fin d'un paragraphe quand sa direction change : donnez donc `alignment` dans le même appel pour choisir le côté ; le résultat signale quand le côté s'est inversé. La nouvelle direction d'un style atteint les paragraphes qui n'ont que ce style (Word les laisse tels quels en écrivant l'ancienne direction sur chacun ; le serveur leur donne la nouvelle). Leur langue se marque avec `word_set_language`, qui règle la langue d'écriture complexe de Word pour l'hébreu et l'arabe ; un style ne peut pas en avoir. Un paragraphe qui commence par un nombre peut perdre l'espace qui le suit : une marque de droite à gauche (U+200F) au début du texte la conserve.

### 🧮 Équations

`word_insert_equation` accepte du LaTeX ou de l'UnicodeMath et le fait construire par l'éditeur d'équations de Word lui-même. Avec `numbered`, le numéro se place dans la marge de droite et c'est un champ : insérer une équation renumérote donc les suivantes. `word_insert_inline_equation` en place une parmi les mots d'un paragraphe, au début ou à la fin de son texte, ou à la place d'un espace réservé ; `word_get_equation` et `word_set_equation` y accèdent par sa position dans le paragraphe (`nth`). Avec `chapter`, les équations numérotées et les légendes (`word_insert_caption`) sont comptées par chapitre, (2.1) et Figure 2.1, le numéro du chapitre étant pris du titre numéroté qui les précède.

### 🗂️ Contrôles de contenu

`word_list_content_controls`, `word_insert_content_control`, `word_set_content_control` et `word_delete_content_control` lisent et écrivent les zones balisées que les modèles, les formulaires et les compléments conservent dans un document : leur texte, leur balise, leur titre et leurs verrous. Une balise de plusieurs dizaines de milliers de caractères, comme celles où les compléments stockent leurs données, passe en entier. `word_insert_content_control` avec `around` fait d'un texte déjà présent dans le document le contenu d'un contrôle, mise en forme comprise. Sur Mac, ils passent par le [pont VBA](#le-pont-vba), car l'interface de script de Word pour Mac n'a pas de contrôles de contenu.

`word_unlink_fields` transforme des champs en le texte qu'ils affichent, avec sa mise en forme : ceux d'un type donné (`kind`) ou dont le code contient un texte (`contains`), dans le texte principal, les notes de bas de page et les notes de fin.

### 🖼️ Formes et images flottantes

`word_insert_shape`, `word_insert_text_box`, `word_insert_line` et `word_insert_floating_picture` ajoutent des objets avec habillage du texte, position, ordre des plans, remplissage, trait et texte. `word_set_shape` les modifie ensuite, rogne et estompe les images, fait passer une image de flottante à alignée sur le texte et inversement, et ancre une forme à un autre paragraphe (`anchor_to`). Avec `header_footer`, ils vont dans un en-tête ou un pied de page, comme un logo ou un filet sur chaque page (sur Mac, une image flottante à cet endroit passe par le [pont VBA](#le-pont-vba)).

### 📄 Voir une page

`word_get_page_image` renvoie une page telle que Word la met en page, pour que le modèle puisse vérifier une mise en page que la relecture du texte ne peut pas montrer. Sous Windows, la page vient directement de Word. Sous macOS, Word enregistre un PDF pour un instant et la page est dessinée à partir de celui-ci. Aucun des deux ne capture l'écran.

## ⚙️ Configuration avancée

| Variable | Par défaut | Rôle |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` liste trois outils qui donnent accès aux autres ; `full` liste chaque outil. |
| `WORD_FOLLOW_EDITS` | `on` | Fait défiler la fenêtre du document jusqu'à chaque modification. `word_follow_edits` l'active ou le désactive pendant que le serveur tourne. |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | Autorise les champs qui accèdent à l'extérieur du document : INCLUDETEXT, INCLUDEPICTURE, INCLUDE, LINK, IMPORT, RD, EMBED, DATABASE, DDE, DDEAUTO, MACROBUTTON, PRINT, ASK, FILLIN. Désactivé, `word_insert_field` les refuse et `word_update_fields` laisse tels quels ceux qui sont déjà dans un document. Activé, Word peut s'arrêter pour vous poser une question à leur sujet dans une boîte de dialogue qui lui est propre, et l'outil attend votre réponse. |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | Autorise les fichiers désignés par un chemin réseau (`\\server\share\...`). Désactivé, ils sont refusés : enregistrer vers l'un d'eux envoie le document à ce serveur, et même vérifier l'existence du fichier s'y connecte avec vos identifiants. |
| `WORD_VBA_BRIDGE` | `on` | Charge dans Word le pont VBA du serveur : quelques macros qui lisent des paragraphes et font des recherches et remplacements en un seul appel, et qui, sur Mac, donnent aux commentaires leurs réponses et leur état résolu. Désactivé, tout est lu comme avant, plus lentement, et sur Mac répondre à un commentaire ou le marquer comme résolu est refusé. Voir [Le pont VBA](#le-pont-vba). |
| `WORD_EXTENSIONS` | off | Charge des extensions pour des compléments Word tiers, par nom (`mendeley`), séparés par des virgules, ou `all`. Désactivé par défaut. Voir [docs/EXTENSIONS.md](../docs/EXTENSIONS.md). |
| `WORD_MAC_FILES_DIR` | le dossier du document | macOS : l'endroit où Word écrit, pour un instant, le PDF à partir duquel l'image d'une page est dessinée. Par défaut, le dossier du document lui-même, ou le dossier propre à Word pour un document jamais enregistré. |

Définissez-les dans le `env` du serveur :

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

### La liste des outils : mode catalogue

Un client envoie, avec chaque requête, la description de chaque outil qu'il liste, et les descriptions de ces outils atteignent environ 180 000 caractères. Par défaut, le serveur liste plutôt trois outils, soit environ 2 500 caractères, et le modèle accède aux autres par leur intermédiaire :

| Outil | Rôle |
|---|---|
| `word_describe` | Sans noms, la liste de tous les outils, une ligne chacun. Avec des noms, leur description complète et leurs arguments. |
| `word_run` | Exécute un outil : `{"tool": "word_insert_paragraphs", "params": {...}}`. |
| `word_run_steps` | En exécute plusieurs dans l'ordre, en un seul appel. Une étape peut utiliser ce qu'une étape précédente a répondu : `"$prev.key"` est la `key` de l'étape précédente, `"$2.inserted.0.index"` celle de la deuxième étape. La première étape qui échoue met fin à l'exécution et en donne la raison. |

Les outils eux-mêmes sont identiques. Ce que le mode catalogue sacrifie, c'est le contrôle outil par outil dans le client : approuver ou bloquer un outil par son nom s'applique aux trois outils ci-dessus plutôt qu'à chacun. Un client qui en dépend définit `WORD_TOOL_MODE=full`.

### Quand Word est occupé

Les appels atteignent Word un par un, dans l'ordre où ils ont été demandés. Quand Word a une boîte de dialogue ou un menu ouvert, un appel attend jusqu'à 15 secondes qu'il se ferme, puis répond que Word est occupé. Un appel encore en cours après 45 secondes sous Windows ou 69 sous macOS est abandonné, et le serveur passe au suivant. Les outils qui peuvent prendre plus de temps, comme une grande recherche et remplacement, s'arrêtent à temps et répondent `complete: false` avec un avertissement, pour pouvoir être rappelés.

Si Word n'est pas lancé, `word_create_document` et `word_open_document` le démarrent ; les autres outils répondent qu'il n'est pas lancé.

### Le pont VBA

Lire un paragraphe via COM ou Apple Events interroge Word une fois par propriété, et 200 paragraphes prenaient de 8 à 27 secondes. Le serveur fournit un modèle Word, `ms-word-mcp-bridge.dotm`, dont les macros les lisent dans Word en un seul appel. Les macros sont le code source de [`WordMcpBridge.bas`](../src/ms_word_mcp/backend/vba/WordMcpBridge.bas), et un test vérifie que le modèle a bien été construit à partir de celui-ci.

| `word_get_paragraphs`, 200 paragraphes | Sans le pont | Avec le pont |
|---|---|---|
| Windows | 8,1 s ; 11,7 s avec `detail` | 0,28 s ; 0,30 s avec `detail` |
| macOS | 6,9 s ; 26,9 s avec `detail` | 0,45 s ; 0,53 s avec `detail` |

`word_find_replace` passe aussi par lui : 3 000 occurrences sont remplacées en un seul appel, en 2,4 s sous Windows et 7,4 s sous macOS, là où un appel en traitait auparavant 740 et 1 249. Sous macOS, il apporte en plus les recherches avec caractères génériques, et tout le remplacement devient une seule étape d'annulation.

Les réponses sont les mêmes, et sur Mac `detail` donne désormais ce que donne Windows (le gras d'un paragraphe mixte se lit comme mixte, les couleurs du thème et automatiques comme aucune). Sur Mac, le pont atteint aussi ce qui manque à l'interface de script de Word pour Mac : les réponses et l'état résolu des commentaires, l'ajout de colonnes à un tableau, la création d'un style, la direction des paragraphes et les taquets de tabulation, la taille du texte en écriture complexe et la couleur d'un soulignement, ainsi que le texte de remplacement et l'ancrage vertical d'une forme.

Le premier appel qui a besoin du modèle en fait un modèle global du Word avec lequel le serveur communique, et le serveur le retire quand il s'arrête : votre Word est laissé tel qu'il était. Sous Windows, il est ajouté depuis le paquet avec `AddIns.Add`. L'interface de script de Word pour Mac ne peut pas en ajouter : le modèle est donc copié dans le dossier propre à Word, ouvert un instant (ce qui crée un nouveau document à partir de lui), et la macro de ce document ajoute le modèle puis le document est fermé. Si le pont ne peut pas être utilisé, par exemple parce qu'une stratégie désactive les macros, les outils lisent comme avant et `word_get_app_info` en donne la raison dans `vba_bridge` ; `vba_bridge_version` donne la version du modèle.

Sous macOS 14 et ultérieur, écrire dans le dossier d'une autre application demande l'accord de l'utilisateur : l'application sous laquelle tourne le serveur (un terminal pour Claude Code, Claude lui-même pour l'application de bureau Claude) a besoin de l'Accès complet au disque (Réglages Système > Confidentialité et sécurité > Accès complet au disque), puis d'un redémarrage. Sans cela, le pont ne peut pas être chargé, et `vba_bridge` le signale en nommant l'application.

### 🔒 Sécurité

Le serveur s'exécute sur votre ordinateur avec vos droits et dialogue avec un seul client local via stdio ; il n'ouvre aucun port et n'émet aucune requête réseau de lui-même.

Une IA qui utilise ces outils peut lire et modifier n'importe quel document ouvert dans Word, ouvrir n'importe quel fichier que Word sait ouvrir, et enregistrer ou incorporer des fichiers partout où votre compte peut écrire ou lire. Le texte d'un document, d'une page web ou de la réponse d'un autre outil peut tenter d'orienter l'IA : vérifiez donc ce qu'elle fait des documents que vous avez reçus d'autres personnes, et approuvez ses appels d'outils lorsque c'est important.

Ce que fait le serveur à ce sujet :

- Les macros sont désactivées pendant qu'il ouvre un document ou en crée un à partir d'un modèle. Sinon, Word les exécuterait. Le document reste ouvert avec les macros désactivées.
- Les seules macros qu'il exécute sont les siennes, celles du modèle du pont fourni dans le paquet, et elles ne font que ce que demandent les outils : lire des paragraphes, rechercher et remplacer, travailler avec les commentaires et, sur Mac, appliquer la mise en forme que son interface de script ne peut pas atteindre. `WORD_VBA_BRIDGE=off` les écarte.
- Les champs qui accèdent à l'extérieur du document sont refusés et laissés tels quels, sauf si vous définissez `WORD_ALLOW_ACTIVE_FIELDS`.
- Les chemins réseau sont refusés, sauf si vous définissez `WORD_ALLOW_NETWORK_PATHS`.
- Un nouveau lien pointe vers http, https, mailto ou tel, ou vers un chemin relatif au document. Un lien que le document contient déjà est laissé tel quel.

Ce qu'il ne fait pas : un document ouvert par ces outils ne bénéficie pas du Mode protégé de Word ; n'ouvrez donc que des documents que vous ouvririez vous-même.

Pour signaler une vulnérabilité, voir [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 Ce que garantit la 1.x

À partir de la 1.0, les éléments suivants continuent de fonctionner dans toutes les versions 1.x :

- **Les noms des outils et leurs arguments.** De nouveaux outils et de nouveaux arguments facultatifs s'ajoutent ; aucun n'est renommé, supprimé ni rendu obligatoire.
- **Les champs de ce que renvoie un outil.** De nouveaux champs peuvent apparaître ; ceux qui existent gardent leur nom et leur sens.
- **Le mode catalogue :** `word_describe`, `word_run` et `word_run_steps`, avec `$prev` et `$N` dans les étapes.
- **Les paramètres** de [Configuration avancée](#-configuration-avancée), par nom, valeur et valeur par défaut.

Tout ce qui doit disparaître est d'abord marqué comme obsolète dans sa description et dans les notes de version, continue de fonctionner, et n'est pas retiré avant la 2.0.

Non couverts : la formulation des messages et des avertissements, les macros du pont VBA (le paramètre `WORD_VBA_BRIDGE` lui-même est couvert), les extensions pour compléments tiers, qui suivent le complément, et ce que Word lui-même fait différemment d'une version à l'autre.

## 🍎 Prise en charge de macOS

Les mêmes outils, les mêmes arguments, les mêmes réponses. Ce qui diffère, c'est ce que l'interface de script de Word pour Mac peut atteindre, et là où elle ne peut pas atteindre quelque chose, l'outil le signale.

Uniquement via le [pont VBA](#le-pont-vba), car l'interface de script de Word pour Mac ne peut pas les atteindre (sans lui, les outils le signalent) :

- `word_insert_table_columns`, la création d'un style et la liaison d'un style à une numérotation
- La direction des paragraphes (de droite à gauche) et les taquets de tabulation
- La taille du texte en écriture complexe et la couleur d'un soulignement
- `quick_style` et `priority` d'un style
- Le texte de remplacement d'une forme flottante, et la position verticale du texte à l'intérieur
- Grouper et dissocier des formes (`word_group_shapes`, `word_ungroup_shape`), et les `members` d'un groupe dans `word_list_shapes`
- Une image flottante dans un en-tête ou un pied de page
- Les contrôles de contenu (`word_list_content_controls` et les autres)
- Les champs des notes de bas de page et des notes de fin, transformés en leur texte (`word_unlink_fields`)
- Les réponses aux commentaires et leur état résolu, les recherches avec caractères génériques, et le texte ajouté après une équation qui termine le document

Différences mineures :

- Chaque modification est sa propre étape d'annulation, car l'interface de script de Word pour Mac ne peut pas les regrouper. Les outils le signalent dans leurs résultats. Un remplacement via le [pont VBA](#le-pont-vba) est une seule étape.
- Le premier chargement du [pont VBA](#le-pont-vba) ouvre pendant environ une seconde un document créé à partir de son modèle, et laisse le modèle et un fichier de verrouillage dans le dossier propre à Word.
- Word pour Mac est isolé dans un bac à sable : il n'écrit sans demander que dans `~/Library/Containers/com.microsoft.Word/Data/Documents`, et enregistrer ailleurs peut amener Word à demander l'accès.
- Word vous interroge pour chaque fichier situé hors de son propre dossier : `word_insert_picture` en place donc une copie dans le dossier de Word pour un instant et la lit là. La première fois, macOS peut demander une fois si l'application dans laquelle tourne le serveur peut utiliser les données de Word.
- `word_get_page_image` fait enregistrer par Word un PDF à côté du document pour un instant. Pour un document jamais enregistré, le PDF va dans le dossier propre à Word, et macOS peut poser la même question.
- Word pour Mac ne crée un tableau que dans le document actif : insérer un tableau amène donc son document au premier plan pour un instant, puis rend la main au document qui était actif auparavant.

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
