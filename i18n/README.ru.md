<h1 align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ms-word-mcp/main/assets/word-mcp-logo-letter.svg" alt="Word MCP (ms-word-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <strong>Русский (ru)</strong> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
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
  <strong>Управление Microsoft Word в реальном времени в Windows и macOS —<br>MCP-сервер (инструментов: <!--tools-->108<!--/tools-->), который работает в документе рядом с вами.</strong>
</p>

<p align="center">
  🧩 Один из трёх родственных проектов для приложений Office: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <strong>Word</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **Это не продукт Microsoft.** ms-word-mcp — независимый проект с открытым исходным кодом. Microsoft не создаёт, не одобряет, не спонсирует и не поддерживает его и никак с ним не связана. Microsoft, Word, Microsoft 365 и Office — товарные знаки группы компаний Microsoft; здесь они упоминаются только для того, чтобы назвать программы, с которыми работает этот проект.

MCP-сервер (Model Context Protocol), который даёт ИИ-агентам управление запущенным Microsoft Word: через COM в Windows и через Apple Events в macOS. В отличие от библиотек, работающих с файлами, таких как python-docx, он работает в открытом у вас Word, и вы можете продолжать печатать, пока он пишет в другом месте того же документа.

> **Статус:** стабильный (1.x). Имена инструментов, их аргументы и настройки продолжают работать во всех выпусках 1.x. См. [Что сохраняется в 1.x](#-что-сохраняется-в-1x).

## 🎬 Демонстрация

Агент пишет двухстраничное предложение в открытом окне Word (ускорено в 4 раза):

https://github.com/user-attachments/assets/74cf44dc-807b-4fd1-9a39-36a8a9e1b414

## ✨ Основные возможности

- **Работает рядом с вами** — каждая запись идёт через диапазон, а не через ваш курсор или выделение. Окно прокручивается к изменённому месту
- **Проверка после каждой записи** — результат сообщает, что теперь на самом деле содержит Word, и перечисляет в `warnings` всё, что не применилось
- **Любая письменность** — у латиницы, восточноазиатского текста (китайского, японского, корейского) и текста сложных систем письма (арабского, иврита...) свой шрифт; интервалы по сетке, руби, знаки выделения, вертикальный текст и полноширинная нумерация встроены
- **Сначала стили** — любое свойство символов и абзацев можно задать как стилю, так и тексту, поэтому оформление документа определяется один раз
- **Формулы** — из LaTeX или UnicodeMath, их строит собственный редактор формул Word, с номерами (1), (2)... у правого поля, которые ставят поля, перенумеровывающиеся сами
- **Видит страницу** — Модель может посмотреть на изображение страницы в том виде, как её сверстал Word, без снимка вашего экрана
- **Безопасно по умолчанию** — пока документ открывается, макросы выключены, а поля, обращающиеся за пределы документа, отклоняются, если вы их не разрешили
- **Windows и macOS** — те же инструменты, аргументы и ответы; если Word для Mac чего-то не умеет, инструмент так и сообщает

## 📋 Требования

- Windows 10 или 11 либо macOS
- Microsoft Word (Microsoft 365 или 2021 и новее)
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

В macOS при первом вызове инструмента система показывает запрос на автоматизацию, и в нём нужно один раз разрешить Word. Чем отличается работа в macOS, см. в разделе [Поддержка macOS](#-поддержка-macos).

## 🚀 Начало работы

Стандартная конфигурация — подходит для Claude Desktop, Cursor, `.mcp.json` и большинства других MCP-клиентов:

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

**Для пользователя** (доступно во всех проектах)
```bash
claude mcp add --scope user word uvx ms-word-mcp
```

**Для проекта** (хранится в `.mcp.json`, общий для всей команды)
```bash
claude mcp add --scope project word uvx ms-word-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-word-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy13b3JkLW1jcCJdfQ==)

Или добавьте вручную в `~/.cursor/mcp.json` стандартную конфигурацию выше.

### Claude Desktop

Добавьте стандартную конфигурацию выше в `claude_desktop_config.json`. Он находится в `%APPDATA%\Claude\` в Windows и в `~/Library/Application Support/Claude/` в macOS.

### Codex

Отредактируйте `~/.codex/config.toml`:

```toml
[mcp_servers.ms-word-mcp]
command = "uvx"
args = ["ms-word-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"word","command":"uvx","args":["ms-word-mcp"]}'
```

### Из исходного кода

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

## 🛠️ Категории инструментов

Документы, чтение, запись, форматирование, стили, списки, таблицы, рисунки, названия и перекрёстные ссылки, страница, формулы, плавающие фигуры и рисунки, обычные и концевые сноски, примечания, правописание и проверка документа, гиперссылки и закладки, поля и оглавления, режим просмотра, изображение страницы и отмена действий.

Полный список инструментов по категориям — в [TOOLS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/TOOLS.md). Примечаний там пока нет.

## 💡 Примеры запросов

Просто опишите обычными словами, что вам нужно, — код писать не придётся.

**Просто** — только тема

> *«Напиши служебную записку на одну страницу о переходе на четырёхдневную рабочую неделю».*

**С оформлением** — тема и стиль

> *«Напиши двухстраничное предложение о новой библиотеке в офисе. Основной текст шрифтом с засечками, заголовки тёмно-синие и таблица расходов».*

**Исправить то, что есть** — открытый документ

> *«Открой report.docx. Заголовки там — просто полужирный текст, а маркеры набраны вручную: сделай из них настоящие заголовки и списки, а потом добавь оглавление».*

**Японская вёрстка**

> *«Сверстай это объявление вертикальным японским текстом на A4, 40 знаков на 30 строк, с руби над трудными именами».*

**Математика**

> *«Добавь плотность нормального распределения как пронумерованную формулу после второго абзаца и сошлись на неё в тексте по номеру».*

**Полезные ключевые слова:**

| Аспект | Ключевые слова / фразы | Что это даёт |
|---|---|---|
| **Структура** | `настоящие заголовки` · `оглавление` · `нумерованные разделы` | Использует стили и поля Word, поэтому навигация и номера страниц работают |
| **Оформление** | `основной текст с засечками` · `тёмно-синие заголовки` · `Yu Mincho для японского` | Задаёт оформление в стилях, один раз на весь документ |
| **Страница** | `A4` · `две колонки` · `40 знаков на 30 строк` · `номера страниц внизу` | Задаёт бумагу, поля, колонки и сетку документа |
| **Таблицы** | `таблица расходов` · `объедини заголовок` · `залей первую строку` | Создаёт таблицу сразу со всеми ячейками, затем форматирует её |
| **Рисунки и фигуры** | `подпиши каждый рисунок` · `обтекание текстом` · `за текстом` | Добавляет названия и перекрёстные ссылки или делает рисунки и фигуры плавающими |
| **Проверка** | `проверь, как выглядит каждая страница` | Модель смотрит на изображения страниц и исправляет вёрстку |

## ⚙️ Расширенная настройка

Задаются в `env` сервера.

| Переменная | По умолчанию | Что делает |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` показывает три инструмента (`word_describe`, `word_run`, `word_run_steps`), через которые доступны все остальные, что экономит большую часть контекстного окна. `full` показывает каждый инструмент под своим именем, для клиентов, которые разрешают или запрещают инструменты по одному |
| `WORD_FOLLOW_EDITS` | `on` | `off` оставляет окно там, где вы его поставили, пока модель пишет. Можно также в любой момент попросить ассистента перестать следовать за правками |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | `on` разрешает поля, которые выходят за пределы документа, например INCLUDETEXT, LINK и DDE |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | `on` разрешает файлы по сетевым путям |
| `WORD_VBA_BRIDGE` | `on` | Загружает в Word несколько собственных макросов сервера. Они намного быстрее читают и заменяют текст, а в macOS дают доступ к тому, до чего не дотягиваются скрипты Word для Mac. `off` их не загружает |
| `WORD_EXTENSIONS` | выкл. | Загружает поддержку сторонних надстроек Word по имени (`mendeley`) или `all`. См. [EXTENSIONS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/EXTENSIONS.md) |
| `WORD_MAC_FILES_DIR` | папка документа | В macOS место, куда Word ненадолго записывает PDF, из которого рисуется изображение страницы |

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

### 🔒 Безопасность

Сервер работает на вашем компьютере с вашими правами. Он не открывает портов и сам не обращается к сети. ИИ, который его использует, может читать и менять любой документ, открытый в Word, а текст внутри документа может пытаться им управлять, поэтому проверяйте, что он делает с документами, полученными от других. Пока документ открывается, макросы выключены, сервер запускает только свои макросы, а поля и сетевые пути, выходящие за пределы документа, отклоняются, если вы не разрешили их выше. Документ, открытый через сервер, не попадает в режим защищённого просмотра Word, поэтому открывайте только те документы, которые открыли бы сами. Как сообщить об уязвимости, см. [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 Что сохраняется в 1.x

Имена инструментов и их аргументы, поля, которые возвращает инструмент, режим каталога и настройки выше продолжают работать во всех выпусках 1.x. Новое может добавляться. То, что предстоит убрать, сначала помечается как устаревшее, продолжает работать и удаляется не раньше 2.0. Формулировки сообщений, сами макросы и расширения для сторонних надстроек не входят в эти обязательства.

## 🍎 Поддержка macOS

В macOS работают те же инструменты. Там, куда не дотягиваются скрипты Word для Mac, например элементы управления содержимым, ответы на примечания, группировка фигур или абзацы справа налево, помогают макросы сервера, а без них инструмент так и говорит.

- Каждое изменение отменяется отдельным шагом
- Word для Mac работает в песочнице, поэтому при сохранении вне его собственной папки Word может запросить доступ, а macOS может один раз спросить, можно ли приложению сервера пользоваться данными Word
- В macOS 14 и новее приложению, которое запускает сервер, нужен Полный доступ к диску, чтобы загрузить макросы

## 🧩 Родственные проекты

Word MCP — один из трёх родственных проектов, которые дают ИИ-агентам доступ к приложениям Office, открытым на вашем собственном компьютере. Устроены они одинаково: каждый управляет настоящим приложением, открытым на вашем рабочем столе (через COM в Windows и Apple Events в macOS), работает на обеих платформах и публикует свои инструменты в режиме каталога. Используйте их вместе, чтобы охватить весь пакет Office:

| Проект | Приложение | Установка | Сопровождающий |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-word-mcp** (этот проект) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Например, один агент может взять цифры из отчёта в Word, сделать по ним слайды в PowerPoint и оставить в Outlook черновик с приложенной презентацией.

## 🤝 Участие в разработке

Pull requests приветствуются. Создавайте их от `develop`, по одной теме в каждом, с тестами.

```bash
uv run pytest -q                    # no Word needed
uv run python scripts/live_check.py # runs every tool on a real Word, in a scratch document
```

Живая проверка создаёт документ, запускает в нём инструменты, выводит PASS или FAIL для каждого шага, экспортирует PDF и закрывает документ. Других документов она не касается.

В Windows, пока сервер запущен клиентом, `uv sync` не может заменить `.venv\Scripts\ms-word-mcp.exe`; запускайте тесты с `uv run --no-sync` или сначала остановите сервер.

## 📄 Лицензия

MIT

## 🙏 Благодарности

- [@AlonSoko](https://github.com/AlonSoko) — один из основных участников, автор десятков pull requests
- [ppt-mcp](https://github.com/ykuwai/ppt-mcp) — архитектура, на которой построен этот сервер
- [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk) — фреймворк для MCP-серверов
- [pywin32](https://github.com/mhammond/pywin32) — автоматизация COM в Windows
- [appscript](https://github.com/hhas/appscript) — мост Apple Events для macOS
- [Model Context Protocol](https://modelcontextprotocol.io/) — от Anthropic
