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
- **רואה את העמוד** — `word_get_page_image` נותן למודל תמונה של עמוד כפי ש־Word פורס אותו, בלי לצלם את המסך שלכם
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

## 🔍 התכונות בפירוט

### 🎯 בחירת מסמך היעד

`word_activate_document` בוחר את המסמך שכל קריאה אחריו פועלת עליו, לא משנה איזה חלון בחזית. הבחירה היא ערך אחד לכל השרת, ולקוח כמו Claude Desktop מעביר את כל השיחות דרך שרת אחד, לכן כשכמה שיחות עובדות באותו זמן, העבירו `document` בכל קריאה. הוא חל על הקריאה הזו בלבד ומקבל נתיב מלא או שם קובץ. מסמך שאינו פתוח הוא שגיאה, ולעולם לא נופלים במקומו למסמך אחר.

### ✍️ עובד לצדכם

הכתיבה עוברת דרך טווחים, כך שהסמן והבחירה שלכם נשארים במקומם. כל כתיבה גוללת את חלון המסמך אל מה שהיא שינתה; כשיש למסמך חלון שני (View > New Window), האחרון עוקב והראשון נשאר איפה שאתם. כדי שאף חלון לא יזוז, בקשו מהעוזר להפסיק לעקוב אחרי העריכות (הוא קורא ל־`word_follow_edits`), בכל שלב בשיחה; `WORD_FOLLOW_EDITS=off` מפעיל את השרת כך מההתחלה. ב־Windows על ARM (כש־Word רץ כ־x64 באמולציה), נראה ש־Word נסגר מדי פעם בתוך קוד הפריסה שלו עצמו אחרי גלילה כזו, במסמך עם מעברי מקטע (#44); זה לא נראה במחשב x64 ב־18 סבבים של אותם צעדים. אם Word נסגר אצלכם כך, כבו את המעקב.

כל קריאה לכלי היא צעד ביטול (Undo) אחד ב־Word ל־Windows כשהמסמך הוא הפעיל; אחרת התשובה אומרת זאת תחת `undo`.

### ✅ תשובות שאפשר לסמוך עליהן

כל כתיבה קוראת בחזרה מה יש עכשיו ב־Word. תשובה עם `warnings` נקלטה רק בחלקה, והאזהרות אומרות מה לא נקלט. תשובה עם `error` לא שינתה דבר, אלא אם היא אומרת אחרת.

כל חבר (member) וכל קבוע נבדקים מול התיעוד של Microsoft ([docs/reference](https://github.com/ykuwai/ms-word-mcp/tree/main/docs/reference)), ומה שהתיעוד לא אומר נמדד על Word אמיתי ([docs/PROBES.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/PROBES.md)).

### 🌏 כל כתב

- **שלושה גופנים לכל טקסט** — לטיני, מזרח־אסייתי וכתב מורכב נקבעים בנפרד
- **פריסה מזרח־אסייתית** — ריווח בשורות רשת, הזחות ברוחב תווים, כללי שבירת שורה, פיסוק תלוי, סימני הדגשה, טקסט אנכי, tate-chu-yoko (מספרים שנכתבים לרוחב בתוך טקסט אנכי, `horizontal_in_vertical` של `word_format_text`) ורובי (furigana) עם `word_add_ruby`, שמוסר שוב עם `word_remove_ruby`
- **מספור רשימות** — ספרות ברוחב מלא, ①, 一, ア, 가, א, α, а ועוד

### 🎨 סגנונות

`word_set_style` מגדיר כל מאפיין של תו ושל פסקה על סגנון; `word_format_text` ו־`word_set_paragraph_format` מקבלים את אותם מאפיינים עבור החריגים. השמות האנגליים של הסגנונות המובנים ("Normal", ‏"Heading 1", ‏"TOC 1"...) עובדים בכל שפה של Word.

טקסט מימין לשמאל (עברית, ערבית): ‎`direction: "right_to_left"`‎ על פסקאות או על סגנון. Word שומר על יישור ההתחלה או הסוף של פסקה כשהכיוון שלה משתנה, לכן תנו `alignment` באותה קריאה כדי לבחור את הצד; התשובה אומרת מתי הצד התהפך. הכיוון החדש של סגנון מגיע לפסקאות שיש להן רק את הסגנון (Word משאיר אותן כפי שהיו וכותב על כל אחת את הכיוון הישן; השרת נותן להן את החדש). השפה שלהן מסומנת עם `word_set_language`, שקובע את שפת הכתב המורכב של Word לעברית ולערבית; לסגנון אי אפשר לקבוע שפה. פסקה שמתחילה במספר עלולה לאבד את הרווח שאחריו: סימן מימין לשמאל (U+200F) בתחילת הטקסט שומר עליו.

### 🧮 משוואות

`word_insert_equation` מקבל LaTeX או UnicodeMath ונותן לעורך המשוואות של Word עצמו לבנות את המשוואה. עם `numbered`, המספר יושב בשוליים הימניים והוא שדה, כך שהוספת משוואה ממספרת מחדש את השאר. `word_insert_inline_equation` מכניס משוואה בין המילים של פסקה, בתחילת הטקסט שלה, בסופו או במקום מציין מיקום; `word_get_equation` ו־`word_set_equation` מגיעים אליה לפי המקום שלה בפסקה (`nth`). עם `chapter`, משוואות ממוספרות וכיתובים (`word_insert_caption`) נספרים בתוך כל פרק, (2.1) ו־Figure 2.1, כשמספר הפרק נלקח מהכותרת הממוספרת שלפניהם.

### 🗂️ פקדי תוכן

`word_list_content_controls`, ‏`word_insert_content_control`, ‏`word_set_content_control` ו־`word_delete_content_control` קוראים וכותבים את התיבות המתויגות שתבניות, טפסים ותוספות שומרים במסמך: הטקסט, התג, הכותרת והנעילות שלהן. תג של עשרות אלפי תווים, כמו שתוספות שומרות בו את הנתונים שלהן, עובר בשלמותו. `word_insert_content_control` עם `around` הופך טקסט שכבר נמצא במסמך לתוכן של פקד, כולל העיצוב. ב־Mac הם עוברים דרך [גשר ה־VBA](#the-vba-bridge), כי למילון הסקריפטים של Word ל־Mac אין פקדי תוכן.

`word_unlink_fields` הופך שדות לטקסט שהם מציגים, בעיצוב שלו: שדות מסוג מסוים (`kind`) או שהקוד שלהם מכיל טקסט מסוים (`contains`), בטקסט הראשי, בהערות השוליים ובהערות הסיום.

### 🖼️ צורות ותמונות צפות

`word_insert_shape`, ‏`word_insert_text_box`, ‏`word_insert_line` ו־`word_insert_floating_picture` מוסיפים אובייקטים עם גלישת טקסט, מיקום, סדר שכבות, מילוי, קו וטקסט. `word_set_shape` משנה אותם אחר כך, חותך תמונות ומעמעם אותן, מעביר תמונה בין צפה לבתוך השורה, ומעגן צורה לפסקה אחרת (`anchor_to`). עם `header_footer` הם נכנסים במקום זאת לכותרת עליונה או תחתונה, כלוגו או כקו בכל עמוד (ב־Mac תמונה צפה שם עוברת דרך [גשר ה־VBA](#the-vba-bridge)).

### 📄 לראות עמוד

`word_get_page_image` מחזיר עמוד כפי ש־Word פורס אותו, כך שהמודל יכול לבדוק פריסה שקריאה חוזרת של הטקסט לא יכולה להראות. ב־Windows העמוד מגיע ישירות מ־Word. ב־macOS ‏Word שומר PDF לרגע והעמוד מצויר ממנו. אף אחת מהדרכים לא מצלמת את המסך.

## ⚙️ הגדרות מתקדמות

| משתנה | ברירת מחדל | מה הוא עושה |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` מציג שלושה כלים שמגיעים אל השאר; `full` מציג כל כלי. |
| `WORD_FOLLOW_EDITS` | `on` | גלילת חלון המסמך אל כל שינוי. `word_follow_edits` מפעיל או מכבה אותה בזמן שהשרת רץ. |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | התרת שדות שפונים אל מחוץ למסמך: INCLUDETEXT, ‏INCLUDEPICTURE, ‏INCLUDE, ‏LINK, ‏IMPORT, ‏RD, ‏EMBED, ‏DATABASE, ‏DDE, ‏DDEAUTO, ‏MACROBUTTON, ‏PRINT, ‏ASK, ‏FILLIN. כשכבוי, `word_insert_field` דוחה אותם ו־`word_update_fields` משאיר את אלה שכבר במסמך כפי שהם. כשפעיל, Word עשוי לעצור ולשאול אתכם עליהם בחלון דו־שיח משלו, והכלי מחכה עד שתענו. |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | התרת קבצים לפי נתיב רשת (‎`\\server\share\...`‎). כשכבוי, הם נדחים: שמירה לנתיב כזה שולחת את המסמך לאותו שרת, ואפילו בדיקה אם הקובץ קיים מתחברת אליו עם פרטי ההזדהות שלכם. |
| `WORD_VBA_BRIDGE` | `on` | טעינת גשר ה־VBA של השרת ל־Word: כמה מאקרו שקוראים פסקאות ומחפשים ומחליפים בקריאה אחת, וב־Mac נותנים להערות את התשובות ואת מצב "בוצע" שלהן. כשכבוי, הכול נקרא כמו קודם, לאט יותר, וב־Mac תשובה להערה או סימון שלה כפתורה נדחים. ראו [גשר ה־VBA](#the-vba-bridge). |
| `WORD_EXTENSIONS` | כבוי | טעינת הרחבות לתוספות Word של צד שלישי, לפי שם (`mendeley`), מופרדות בפסיקים, או `all`. כבוי כברירת מחדל. ראו [docs/EXTENSIONS.md](../docs/EXTENSIONS.md). |
| `WORD_MAC_FILES_DIR` | התיקייה של המסמך | ‏macOS: איפה Word כותב לרגע את ה־PDF שממנו מצוירת תמונת העמוד. כברירת מחדל התיקייה של המסמך עצמו, או התיקייה של Word עצמו למסמך שמעולם לא נשמר. |

קבעו אותם ב־`env` של השרת:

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

### רשימת הכלים: מצב קטלוג

לקוח שולח עם כל בקשה את התיאור של כל כלי שהוא מציג, והתיאורים של הכלים האלה מגיעים לכ־180 אלף תווים. כברירת מחדל השרת מציג במקומם שלושה כלים, כ־2,500 תווים, והמודל מגיע אל השאר דרכם:

| כלי | מה הוא עושה |
|---|---|
| `word_describe` | בלי שמות: רשימת כל הכלים, שורה לכל אחד. עם שמות: התיאור המלא והארגומנטים שלהם. |
| `word_run` | מריץ כלי אחד: ‎`{"tool": "word_insert_paragraphs", "params": {...}}`‎. |
| `word_run_steps` | מריץ כמה כלים לפי הסדר, בקריאה אחת. שלב יכול להשתמש במה ששלב קודם ענה: ‎`"$prev.key"`‎ הוא ה־`key` של השלב הקודם, ו־‎`"$2.inserted.0.index"`‎ של השלב השני. השלב הראשון שנכשל עוצר את הריצה ואומר למה. |

הכלים עצמם זהים. מה שמצב קטלוג מוותר עליו הוא שליטה ברמת הכלי בלקוח: אישור או חסימה של כלי לפי שמו חלים על שלושת הכלים שלמעלה ולא על כל כלי. לקוח שנשען על זה מגדיר `WORD_TOOL_MODE=full`.

### כש־Word עסוק

הקריאות מגיעות ל־Word אחת אחרי השנייה, בסדר שבו התבקשו. כש־Word מציג חלון דו־שיח או תפריט פתוח, קריאה מחכה עד 15 שניות שייסגר, ואז עונה ש־Word עסוק. קריאה שעדיין רצה אחרי 45 שניות ב־Windows או 69 ב־macOS ננטשת, והשרת ממשיך לקריאה הבאה. כלים שעשויים לקחת יותר זמן, למשל חיפוש והחלפה גדולים, עוצרים בזמן ועונים `complete: false` עם אזהרה, כך שאפשר לקרוא להם שוב.

אם Word לא רץ, `word_create_document` ו־`word_open_document` מפעילים אותו; כלים אחרים עונים שהוא לא רץ.

<a id="the-vba-bridge"></a>

### גשר ה־VBA

קריאת פסקה דרך COM או Apple Events שואלת את Word פעם אחת על כל מאפיין, ו־200 פסקאות לקחו 8 עד 27 שניות. השרת מגיע עם תבנית Word, ‏`ms-word-mcp-bridge.dotm`, שהמאקרו שלה קוראים אותן בתוך Word בקריאה אחת. קוד המקור של המאקרו נמצא ב־[`WordMcpBridge.bas`](../src/ms_word_mcp/backend/vba/WordMcpBridge.bas), ובדיקה מוודאת שהתבנית נבנתה ממנו.

| `word_get_paragraphs`, ‏200 פסקאות | בלי הגשר | עם הגשר |
|---|---|---|
| Windows | ‏8.1 שניות; 11.7 שניות עם `detail` | ‏0.28 שניות; 0.30 שניות עם `detail` |
| macOS | ‏6.9 שניות; 26.9 שניות עם `detail` | ‏0.45 שניות; 0.53 שניות עם `detail` |

גם `word_find_replace` עובר דרכו: 3,000 התאמות מוחלפות בקריאה אחת, ב־2.4 שניות ב־Windows וב־7.4 שניות ב־macOS, כשקודם קריאה אחת הספיקה 740 ו־1,249 מהן. ב־macOS הוא מוסיף גם חיפוש עם תווים כלליים, וכל ההחלפה הופכת לצעד ביטול אחד.

התשובות זהות, וב־Mac ‏`detail` נותן עכשיו את מה ש־Windows נותן (הדגשה של פסקה מעורבת נקראת כמעורבת, וצבעי ערכת נושא וצבעים אוטומטיים כאין צבע). ב־Mac הגשר מגיע גם למה שחסר במילון הסקריפטים של Word ל־Mac: התשובות להערות ומצב "בוצע" שלהן, הוספת עמודות לטבלה, יצירת סגנון, כיוון פסקה ועצירות טאב, גודל של כתב מורכב וצבע של קו תחתון, והטקסט החלופי והעיגון האנכי של צורה.

הקריאה הראשונה שצריכה את התבנית הופכת אותה לתבנית גלובלית של ה־Word שהשרת מדבר איתו, והשרת מוציא אותה שוב כשהוא נעצר, כך שה־Word שלכם נשאר כפי שהיה. ב־Windows היא נוספת מהחבילה עם `AddIns.Add`. מילון הסקריפטים של Word ל־Mac לא יכול להוסיף תבנית, ולכן התבנית מועתקת לתיקייה של Word עצמו ונפתחת לרגע (מה שיוצר ממנה מסמך חדש), והמאקרו של המסמך הזה מוסיף את התבנית והמסמך נסגר. אם אי אפשר להשתמש בגשר, למשל כי מדיניות מכבה מאקרו, הכלים קוראים כמו קודם ו־`word_get_app_info` אומר למה ב־`vba_bridge`; ‏`vba_bridge_version` נותן את גרסת התבנית.

ב־macOS 14 ואילך, כתיבה לתיקייה של יישום אחר דורשת את רשות המשתמש: היישום שהשרת רץ תחתיו (טרמינל עבור Claude Code, ו־Claude עצמו עבור אפליקציית הדסקטופ של Claude) צריך הרשאת Full Disk Access (System Settings > Privacy & Security > Full Disk Access), ואחריה הפעלה מחדש. בלעדיה אי אפשר לטעון את הגשר, ו־`vba_bridge` אומר זאת ומציין את שם היישום.

### 🔒 אבטחה

השרת רץ על המחשב שלכם עם ההרשאות שלכם ומדבר עם לקוח מקומי אחד דרך stdio; הוא לא פותח אף פורט ולא שולח אף בקשת רשת משלו.

AI שמשתמש בכלים האלה יכול לקרוא ולשנות כל מסמך שפתוח ב־Word, לפתוח כל קובץ ש־Word יכול לפתוח, ולשמור או להטמיע קבצים בכל מקום שהחשבון שלכם יכול לכתוב אליו או לקרוא ממנו. טקסט בתוך מסמך, בדף אינטרנט או בתשובה של כלי אחר יכול לנסות לכוון את ה־AI, לכן בדקו מה הוא עושה עם מסמכים שקיבלתם ממישהו אחר, ואשרו את הקריאות שלו לכלים כשזה חשוב.

מה השרת עושה בנידון:

- מאקרו מושבתים בזמן שהוא פותח מסמך או יוצר מסמך מתבנית. אחרת Word היה מריץ אותם. המסמך נשאר פתוח עם מאקרו כבויים.
- המאקרו היחידים שהוא מריץ הם שלו, מתבנית הגשר שבחבילה, והם עושים רק את מה שהכלים מבקשים: קריאת פסקאות, חיפוש והחלפה, עבודה עם הערות, וב־Mac קביעת העיצוב שמילון הסקריפטים לא מגיע אליו. `WORD_VBA_BRIDGE=off` משאיר אותם בחוץ.
- שדות שפונים אל מחוץ למסמך נדחים ונשארים כפי שהם, אלא אם קבעתם `WORD_ALLOW_ACTIVE_FIELDS`.
- נתיבי רשת נדחים, אלא אם קבעתם `WORD_ALLOW_NETWORK_PATHS`.
- קישור חדש מוביל ל־http, ‏https, ‏mailto או tel, או לנתיב יחסי למסמך. קישור שכבר יש במסמך נשאר כפי שהוא.

מה הוא לא עושה: מסמך שנפתח דרך הכלים האלה לא מקבל את התצוגה המוגנת (Protected View) של Word, לכן פתחו רק מסמכים שהייתם פותחים בעצמכם.

לדיווח על פגיעות, ראו [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 מה נשמר ב־1.x

החל מ־1.0, הדברים הבאים ממשיכים לעבוד בכל גרסה של 1.x:

- **שמות הכלים והארגומנטים שלהם.** כלים וארגומנטים אופציונליים חדשים עשויים להתווסף; אף אחד לא ישנה שם, לא יוסר ולא יהפוך לחובה.
- **השדות במה שכלי מחזיר.** שדות חדשים עשויים להופיע; הקיימים שומרים על שמם ועל משמעותם.
- **מצב קטלוג:** `word_describe`, `word_run` ו־`word_run_steps`, עם ‎`$prev`‎ ו־‎`$N`‎ בשלבים.
- **ההגדרות** שב[הגדרות מתקדמות](#-הגדרות-מתקדמות), לפי שם, ערך וברירת מחדל.

מה שעומד לצאת מסומן קודם כמיושן בתיאור שלו ובהערות הגרסה, ממשיך לעבוד, ולא יוסר לפני 2.0.

לא כלול: נוסח ההודעות והאזהרות, המאקרו שבתוך גשר ה־VBA (ההגדרה `WORD_VBA_BRIDGE` עצמה כלולה), הרחבות לתוספים של צד שלישי, שמשתנות יחד עם התוסף, ומה ש־Word עצמו עושה אחרת מגרסה לגרסה.

<a id="macos-support"></a>

## 🍎 תמיכה ב־macOS

אותם כלים, אותם ארגומנטים, אותן תשובות. מה שמשתנה הוא מה שמילון הסקריפטים של Word ל־Mac יכול להגיע אליו, וכשהוא לא יכול להגיע למשהו, הכלי אומר זאת.

רק דרך [גשר ה־VBA](#the-vba-bridge), כי מילון הסקריפטים של Word ל־Mac לא מגיע אליהם (בלעדיו הכלים אומרים זאת):

- `word_insert_table_columns`, יצירת סגנון, וקישור סגנון למספור
- כיוון פסקה (מימין לשמאל) ועצירות טאב
- הגודל של טקסט בכתב מורכב והצבע של קו תחתון
- `quick_style` ו־`priority` של סגנון
- טקסט חלופי על צורה צפה, והמיקום האנכי של הטקסט בתוכה
- קיבוץ צורות ופירוק קבוצה (`word_group_shapes`, ‏`word_ungroup_shape`), ו־`members` של קבוצה ב־`word_list_shapes`
- תמונה צפה בכותרת עליונה או תחתונה
- פקדי תוכן (`word_list_content_controls` והשאר)
- שדות בהערות שוליים ובהערות סיום, שהופכים לטקסט שלהם (`word_unlink_fields`)
- תשובות להערות ומצב "בוצע" שלהן, חיפוש עם תווים כלליים, וטקסט שנוסף אחרי משוואה שמסיימת את המסמך

הבדלים קטנים יותר:

- כל שינוי הוא צעד ביטול נפרד, כי מילון הסקריפטים של Word ל־Mac לא יכול לקבץ אותם. הכלים אומרים זאת בתשובות שלהם. החלפה דרך [גשר ה־VBA](#the-vba-bridge) היא צעד אחד.
- טעינת [גשר ה־VBA](#the-vba-bridge) בפעם הראשונה פותחת לשנייה בערך מסמך שנוצר מהתבנית שלו, ומשאירה את התבנית וקובץ נעילה בתיקייה של Word עצמו.
- ‏Word ל־Mac רץ בארגז חול: הוא כותב בלי לשאול רק בתוך ‎`~/Library/Containers/com.microsoft.Word/Data/Documents`‎, ושמירה במקום אחר עלולה לגרום ל־Word לבקש גישה.
- ‏Word שואל אתכם על כל קובץ מחוץ לתיקייה שלו, לכן `word_insert_picture` שם עותק בתיקייה של Word לרגע וקורא אותו משם. בפעם הראשונה macOS עשויה לשאול פעם אחת אם היישום שהשרת רץ בו רשאי להשתמש בנתונים של Word.
- `word_get_page_image` גורם ל־Word לשמור PDF ליד המסמך לרגע. למסמך שמעולם לא נשמר, ה־PDF נשמר בתיקייה של Word עצמו, ו־macOS עשויה לשאול את אותה שאלה.
- ‏Word ל־Mac יוצר טבלה רק במסמך הפעיל, לכן הוספת טבלה מביאה את המסמך שלה לחזית לרגע, ואז מחזירה את זה שהיה פעיל קודם.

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
