<h1 align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ms-word-mcp/main/assets/word-mcp-logo-letter.svg" alt="Word MCP (ms-word-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <strong>עברית (he)</strong> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ar.md">العربية (ar)</a>
</p>

<p align="center">
  <a href="https://pypi.org/project/ms-word-mcp/"><img src="https://img.shields.io/pypi/v/ms-word-mcp.svg" alt="PyPI"></a>
  <a href="https://www.python.org/"><img src="https://img.shields.io/badge/Python-3.10%2B-blue.svg" alt="Python"></a>
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/LICENSE"><img src="https://img.shields.io/badge/License-MIT-green.svg" alt="License"></a>
  <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS-0078d4.svg" alt="Platform">
  <a href="https://pepy.tech/projects/ms-word-mcp"><img src="https://static.pepy.tech/personalized-badge/ms-word-mcp?period=total&units=ABBREVIATION&left_color=BLACK&right_color=GREEN&left_text=downloads" alt="Downloads"></a>
  <a href="https://github.com/ykuwai/ms-word-mcp/stargazers"><img src="https://img.shields.io/github/stars/ykuwai/ms-word-mcp?style=flat" alt="GitHub stars"></a>
</p>

<p align="center" dir="rtl">
  <strong>שליטה ב־Microsoft Word בזמן אמת ב־Windows וב־macOS —<br>שרת MCP עם <!--tools-->108<!--/tools--> כלים שעובד במסמך לצדכם.</strong>
</p>

<p align="center" dir="rtl">
  🧩 אחד משלושה פרויקטים אחים לאפליקציות של Office: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <strong>Word</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **לא מוצר של Microsoft.** הפרויקט ms-word-mcp הוא פרויקט עצמאי בקוד פתוח. הוא לא נוצר, לא מאושר, לא ממומן ולא נתמך על ידי Microsoft, ואין לו שום קשר ל־Microsoft. ‏Microsoft,‏ Word,‏ Microsoft 365 ו־Office הם סימנים מסחריים של קבוצת החברות של Microsoft, והם מופיעים כאן רק כדי לציין את התוכנה שהפרויקט עובד איתה.

<div dir="rtl">

שרת MCP (Model Context Protocol) שנותן לסוכני AI שליטה ב־Microsoft Word פתוח, דרך COM ב־Windows ודרך Apple Events ב־macOS. בניגוד לספריות שעובדות על קבצים, כמו python-docx, השרת הזה פועל ב־Word שפתוח אצלכם, ואפשר להמשיך להקליד בזמן שהוא כותב במקום אחר באותו מסמך.

> **מצב:** גרסה יציבה (1.x). שמות הכלים, הארגומנטים וההגדרות ממשיכים לעבוד לאורך כל גרסאות 1.x. ראו [מה נשמר ב־1.x](#-מה-נשמר-ב1x).

## 🎬 הדגמה

סוכן כותב הצעה של שני עמודים בחלון Word פתוח (פי 4 מהמהירות הרגילה):

https://github.com/user-attachments/assets/74cf44dc-807b-4fd1-9a39-36a8a9e1b414

## ✨ תכונות עיקריות

- **עובד לצדכם** — כל כתיבה עוברת דרך טווח (range), ולעולם לא דרך הסמן או הבחירה שלכם. החלון גולל אל מה שהשתנה
- **קריאה חוזרת אחרי כל כתיבה** — התשובה אומרת מה יש עכשיו בפועל ב־Word, ומונה תחת `warnings` את מה שלא נקלט
- **כל כתב** — לטקסט לטיני, מזרח־אסייתי (סינית, יפנית, קוריאנית) ולטקסט בכתב מורכב (ערבית, עברית...) יש גופן נפרד לכל אחד; ריווח לפי רשת, רובי, סימני הדגשה, טקסט אנכי ומספור ברוחב מלא מובנים בשרת
- **סגנונות קודם** — כל מאפיין של תו ושל פסקה אפשר לקבוע על סגנון, לא רק על טקסט, כך שהמראה של מסמך מוגדר פעם אחת
- **משוואות** — מ־LaTeX או מ־UnicodeMath, נבנות בעורך המשוואות של Word עצמו, וממוספרות (1), (2)... בשוליים הימניים בשדות שמתמספרים מחדש לבד
- **רואה את העמוד** — המודל יכול להסתכל על תמונה של העמוד כפי ש־Word מסדר אותו, בלי לצלם את המסך שלכם
- **בטוח כברירת מחדל** — מאקרו נשארים כבויים בזמן שמסמך נפתח, ושדות שפונים אל מחוץ למסמך נדחים אלא אם התרתם אותם
- **Windows ו־macOS** — אותם כלים, אותם ארגומנטים ואותן תשובות; כש־Word ל־Mac לא יכול לעשות משהו, הכלי אומר זאת

## 📋 דרישות

- Windows 10 או 11, או macOS
- Microsoft Word (Microsoft 365, או 2021 ואילך)
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

ב־macOS הקריאה הראשונה לכלי מעלה את חלון ההרשאה לאוטומציה של המערכת, וצריך לאשר שם את Word פעם אחת. ההבדלים מפורטים ב[תמיכה ב־macOS](#macos-support).

## 🚀 התחלה

ההגדרה הרגילה — עובדת ב־Claude Desktop, ב־Cursor, ב־‎`.mcp.json`‎ וברוב לקוחות ה־MCP האחרים:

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

**ברמת המשתמש** (זמין בכל הפרויקטים)
```bash
claude mcp add --scope user word uvx ms-word-mcp
```

**ברמת הפרויקט** (נשמר ב־‎`.mcp.json`‎ ומשותף עם הצוות)
```bash
claude mcp add --scope project word uvx ms-word-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-word-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy13b3JkLW1jcCJdfQ==)

או הוסיפו ידנית ל־‎`~/.cursor/mcp.json`‎ את ההגדרה הרגילה שלמעלה.

### Claude Desktop

ערכו את `claude_desktop_config.json` עם ההגדרה הרגילה שלמעלה. הוא נמצא ב־‎`%APPDATA%\Claude\`‎ ב־Windows וב־‎`~/Library/Application Support/Claude/`‎ ב־macOS.

### Codex

ערכו את ‎`~/.codex/config.toml`‎:

```toml
[mcp_servers.ms-word-mcp]
command = "uvx"
args = ["ms-word-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"word","command":"uvx","args":["ms-word-mcp"]}'
```

### מקוד המקור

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

## 🛠️ קטגוריות הכלים

מסמכים, קריאה, כתיבה, עיצוב, סגנונות, רשימות, טבלאות, תמונות, כיתובים והפניות, העמוד, משוואות, צורות ותמונות צפות, הערות שוליים והערות סיום, הערות, איות ובדיקת תקינות, קישורים וסימניות, שדות ותוכן עניינים, התצוגה, תמונה של עמוד, וביטול.

הרשימה המלאה של הכלים, לפי קטגוריות, נמצאת ב־[TOOLS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/TOOLS.md) (באנגלית). ההערות עוד לא מופיעות שם.

## 💡 דוגמאות לבקשות

פשוט תארו במילים מה אתם רוצים — אין צורך בקוד.

**פשוטה** — נושא בלבד

> *"כתוב מזכר של עמוד אחד שמודיע על המעבר לשבוע עבודה של ארבעה ימים."*

**עם מראה** — נושא וסגנון

> *"כתוב הצעה של שני עמודים לספרייה חדשה במשרד. גוף טקסט בגופן עם סריפים, כותרות בכחול כהה, וטבלה של העלויות."*

**תיקון של מה שקיים** — מסמך פתוח

> *"פתח את report.docx. הכותרות הן רק טקסט מודגש והתבליטים מוקלדים ביד: הפוך אותם לכותרות ולרשימות אמיתיות, ואז הוסף תוכן עניינים."*

**פריסה יפנית**

> *"סדר את ההודעה הזו ביפנית אנכית על A4, ‏40 תווים על 30 שורות, עם רובי על השמות הקשים."*

**מתמטיקה**

> *"הוסף את פונקציית הצפיפות של ההתפלגות הנורמלית כמשוואה ממוספרת אחרי הפסקה השנייה, והפנה אליה לפי המספר שלה בטקסט."*

**מילים שעוזרות:**

| היבט | מילים וביטויים | מה זה עושה |
|---|---|---|
| **מבנה** | `כותרות אמיתיות` · `תוכן עניינים` · `סעיפים ממוספרים` | משתמש בסגנונות ובשדות של Word, כך שהניווט ומספרי העמודים עובדים |
| **מראה** | `גוף טקסט בגופן עם סריפים` · `כותרות בכחול כהה` · `Yu Mincho ליפנית` | מגדיר את המראה על סגנונות, פעם אחת לכל המסמך |
| **עמוד** | `A4` · `שני טורים` · `40 תווים על 30 שורות` · `מספרי עמודים בתחתית` | קובע נייר, שוליים, טורים ואת רשת המסמך |
| **טבלאות** | `טבלה של העלויות` · `מיזוג שורת הכותרת` · `הצללת השורה הראשונה` | בונה את הטבלה עם כל התאים שלה בבת אחת, ואז מעצב אותה |
| **תמונות וצורות** | `כיתוב לכל איור` · `גלישת הטקסט מסביב` · `מאחורי הטקסט` | מוסיף כיתובים והפניות, או מציף תמונות וצורות |
| **בדיקה** | `בדוק איך כל עמוד נראה` | גורם למודל להסתכל על תמונות העמודים ולתקן את הפריסה |

## ⚙️ הגדרות מתקדמות

מגדירים אותם ב־`env` של השרת.

| משתנה | ברירת מחדל | מה הוא עושה |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` מציג שלושה כלים (`word_describe`, `word_run`, `word_run_steps`) שדרכם מגיעים לכל השאר, וחוסך חלק גדול מחלון ההקשר. `full` מציג כל כלי בשמו, ללקוחות שמאשרים או חוסמים כלים אחד אחד |
| `WORD_FOLLOW_EDITS` | `on` | `off` משאיר את החלון במקום שבו שמתם אותו בזמן שהמודל כותב. אפשר גם לבקש מהעוזר בכל רגע להפסיק לעקוב אחרי העריכות |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | `on` מתיר שדות שמגיעים אל מחוץ למסמך, כמו INCLUDETEXT,‏ LINK ו־DDE |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | `on` מתיר קבצים בנתיבי רשת |
| `WORD_VBA_BRIDGE` | `on` | טוען ל־Word כמה פקודות מאקרו של השרת עצמו. הן קוראות ומחליפות טקסט הרבה יותר מהר, וב־macOS מגיעות למה שהסקריפטים של Word ל־Mac לא מגיעים אליו. `off` משמיט אותן |
| `WORD_EXTENSIONS` | כבוי | טוען תמיכה בתוספות Word של צד שלישי לפי שם (`mendeley`) או `all`. ראו [EXTENSIONS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/EXTENSIONS.md) |
| `WORD_MAC_FILES_DIR` | התיקייה של המסמך | ב־macOS, היכן Word כותב לרגע את קובץ ה־PDF שממנו מצוירת תמונת העמוד |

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

### 🔒 אבטחה

השרת רץ על המחשב שלכם עם ההרשאות שלכם. הוא לא פותח פורט ולא שולח בקשות רשת מיוזמתו. בינה מלאכותית שמשתמשת בו יכולה לקרוא ולשנות כל מסמך פתוח ב־Word, וטקסט בתוך מסמך יכול לנסות להטות אותה, לכן בדקו מה היא עושה במסמכים שקיבלתם ממישהו אחר. פקודות המאקרו נשארות כבויות בזמן שמסמך נפתח, השרת מריץ רק את פקודות המאקרו שלו, ושדות ונתיבי רשת שמגיעים אל מחוץ למסמך נדחים אלא אם התרתם אותם למעלה. מסמך שנפתח דרך השרת לא מקבל את התצוגה המוגנת של Word, לכן פתחו רק מסמכים שהייתם פותחים בעצמכם. לדיווח על פגיעות ראו [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 מה נשמר ב־1.x

שמות הכלים והארגומנטים שלהם, השדות שכלי מחזיר, מצב הקטלוג וההגדרות שלמעלה ממשיכים לעבוד לאורך כל גרסאות 1.x. ייתכנו תוספות. מה שעתיד לרדת מסומן קודם כמיושן, ממשיך לעבוד ומוסר לא לפני 2.0. ניסוח ההודעות, פקודות המאקרו עצמן והרחבות לתוספות של צד שלישי אינם בכלל זה.

<a id="macos-support"></a>

## 🍎 תמיכה ב־macOS

אותם כלים עובדים ב־macOS. במקומות שהסקריפטים של Word ל־Mac לא מגיעים אליהם, כמו פקדי תוכן, תשובות להערות, קיבוץ צורות או פסקאות מימין לשמאל, פקודות המאקרו של השרת משלימות, ובלעדיהן הכלי אומר זאת.

- כל שינוי הוא צעד ביטול נפרד
- Word ל־Mac רץ בארגז חול, ולכן שמירה מחוץ לתיקייה שלו עלולה לגרום ל־Word לבקש גישה, ו־macOS עשוי לשאול פעם אחת אם היישום של השרת רשאי להשתמש בנתונים של Word
- ב־macOS 14 ואילך, היישום שמריץ את השרת צריך הרשאת Full Disk Access כדי לטעון את פקודות המאקרו

## 🧩 פרויקטים אחים

‏Word MCP הוא אחד משלושה פרויקטים אחים שנותנים לסוכני AI את אפליקציות Office הפתוחות במחשב שלכם. כולם בנויים באותה דרך: כל אחד מפעיל את האפליקציה האמיתית שפתוחה אצלכם (דרך COM ב־Windows ודרך Apple Events ב־macOS), עובד בשתי הפלטפורמות ומציג את הכלים שלו במצב קטלוג. השתמשו בהם יחד בשביל כל חבילת Office:

| פרויקט | אפליקציה | התקנה | מתחזק |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-word-mcp** (הפרויקט הזה) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

לדוגמה, סוכן אחד יכול לקרוא את הנתונים מדוח ב־Word, להפוך אותם לשקפים ב־PowerPoint ולהשאיר ב־Outlook טיוטה עם המצגת מצורפת.

## 🤝 תרומה

בקשות משיכה יתקבלו בברכה. בססו אותן על `develop`, נושא אחד בכל אחת, עם בדיקות.

```bash
uv run pytest -q                    # no Word needed
uv run python scripts/live_check.py # runs every tool on a real Word, in a scratch document
```

הבדיקה החיה יוצרת מסמך, מריצה עליו את הכלים, מדפיסה PASS או FAIL לכל צעד, מייצאת PDF וסוגרת את המסמך. היא לא נוגעת באף מסמך אחר.

ב־Windows, כשלקוח מריץ את השרת, `uv sync` לא יכול להחליף את ‎`.venv\Scripts\ms-word-mcp.exe`‎; הריצו את הבדיקות עם `uv run --no-sync`, או עצרו קודם את השרת.

## 📄 רישיון

MIT

## 🙏 תודות

- [@AlonSoko](https://github.com/AlonSoko) — תורם מרכזי, עם עשרות בקשות משיכה
- [ppt-mcp](https://github.com/ykuwai/ppt-mcp) — העיצוב שהשרת הזה בנוי עליו
- [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk) — תשתית לשרתי MCP
- [pywin32](https://github.com/mhammond/pywin32) — אוטומציית COM ב־Windows
- [appscript](https://github.com/hhas/appscript) — גשר Apple Events ב־macOS
- [Model Context Protocol](https://modelcontextprotocol.io/) — מאת Anthropic

</div>
