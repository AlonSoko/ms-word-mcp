<h1 align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ms-word-mcp/main/assets/word-mcp-logo-letter.svg" alt="Word MCP (ms-word-mcp)" width="400">
</h1>

<p align="center">
  <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/README.md">English (en)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.es.md">Español (es)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.fr.md">Français (fr)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.it.md">Italiano (it)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.de.md">Deutsch (de)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.ru.md">Русский (ru)</a> · <a href="https://github.com/ykuwai/ms-word-mcp/blob/main/i18n/README.he.md">עברית (he)</a> · <strong>العربية (ar)</strong>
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
  <strong>تحكُّم في Microsoft Word في الوقت الفعلي على Windows وmacOS —<br>خادم MCP فيه <!--tools-->108<!--/tools--> أدوات يعمل في المستند بجانبكم.</strong>
</p>

<p align="center" dir="rtl">
  🧩 واحد من ثلاثة مشاريع شقيقة لتطبيقات Office: <a href="https://github.com/ykuwai/ppt-mcp">PowerPoint</a> · <strong>Word</strong> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **ليس منتجًا من Microsoft.** مشروع ms-word-mcp مشروع مستقل مفتوح المصدر. لم تصنعه Microsoft ولا تعتمده ولا ترعاه ولا تدعمه، ولا تربطه بها أي صلة على الإطلاق. ‏Microsoft،‏ Word،‏ Microsoft 365 وOffice علامات تجارية لمجموعة شركات Microsoft، وهي تظهر هنا فقط لتسمية البرامج التي يعمل معها هذا المشروع.

<div dir="rtl">

خادم MCP (Model Context Protocol) يمنح وكلاء الذكاء الاصطناعي التحكم في Microsoft Word المفتوح لديكم، عبر COM على Windows وعبر Apple Events على macOS. وعلى خلاف المكتبات التي تعمل على الملفات مثل python-docx، يعمل الخادم في Word المفتوح أمامكم، ويمكنكم مواصلة الكتابة بينما يكتب هو في موضع آخر من المستند نفسه.

> **الحالة:** مستقر (1.x). أسماء الأدوات ووسائطها والإعدادات تبقى عاملة في كل إصدارات 1.x. راجعوا [ما تضمنه إصدارات 1.x](#-ما-تضمنه-إصدارات-1x).

## 🎬 عرض توضيحي

وكيل يكتب مقترحًا من صفحتين في نافذة Word مفتوحة (بأربعة أضعاف السرعة):

https://github.com/user-attachments/assets/74cf44dc-807b-4fd1-9a39-36a8a9e1b414

## ✨ الميزات الرئيسية

- **يعمل بجانبكم** — كل كتابة تمر عبر نطاق (range)، ولا تمر أبدًا عبر المؤشر أو التحديد لديكم. وتنتقل النافذة إلى ما تغيّر
- **يقرأ النتيجة بعد كل كتابة** — تقول الإجابة ما يحويه Word فعلًا الآن، وتذكر تحت `warnings` كل ما لم يُطبَّق
- **كل أنظمة الكتابة** — للنص اللاتيني، ونص شرق آسيا (الصينية واليابانية والكورية)، والنص المعقد (العربية والعبرية...) خط مستقل لكل منها؛ والتباعد وفق الشبكة، والروبي، وعلامات التوكيد، والنص العمودي، والترقيم بعرض كامل كلها مدمجة
- **الأنماط أولًا** — كل خاصية للأحرف وللفقرات يمكن ضبطها على نمط كما على النص، فيُحدَّد مظهر المستند مرة واحدة
- **المعادلات** — من LaTeX أو UnicodeMath، يبنيها محرر المعادلات في Word نفسه، وتُرقَّم (1)، (2)... عند الهامش الأيمن بحقول تعيد ترقيم نفسها
- **يرى الصفحة** — يستطيع النموذج النظر إلى صورة للصفحة كما يخرجها Word، دون التقاط شاشتكم
- **آمن افتراضيًا** — تبقى وحدات الماكرو معطّلة أثناء فتح المستند، وتُرفض الحقول التي تصل إلى خارج المستند ما لم تسمحوا بها
- ‏**Windows وmacOS** — الأدوات نفسها، والوسائط نفسها، والإجابات نفسها؛ وحين لا يستطيع Word على Mac فعل شيء ما، تقول الأداة ذلك

## 📋 المتطلبات

- ‏Windows 10 أو 11، أو macOS
- ‏Microsoft Word (‏Microsoft 365، أو 2021 وما بعده)
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

على macOS، يُظهر أول استدعاء لأداة نافذة إذن الأتمتة الخاصة بالنظام، ويجب السماح لـWord فيها مرة واحدة. راجعوا [دعم macOS](#-دعم-macos) لمعرفة ما يختلف.

## 🚀 البدء

الإعداد القياسي — يعمل في Claude Desktop وCursor و‎`.mcp.json`‎ ومعظم عملاء MCP الأخرى:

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

**على مستوى المستخدم** (متاح في كل المشاريع)
```bash
claude mcp add --scope user word uvx ms-word-mcp
```

**على مستوى المشروع** (يُحفظ في ‎`.mcp.json`‎ ويُشارَك مع فريقكم)
```bash
claude mcp add --scope project word uvx ms-word-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ms-word-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJtcy13b3JkLW1jcCJdfQ==)

أو أضيفوا الإعداد القياسي أعلاه يدويًا إلى ‎`~/.cursor/mcp.json`‎.

### Claude Desktop

عدّلوا `claude_desktop_config.json` بالإعداد القياسي أعلاه. يوجد في ‎`%APPDATA%\Claude\`‎ على Windows وفي ‎`~/Library/Application Support/Claude/`‎ على macOS.

### Codex

عدّلوا ‎`~/.codex/config.toml`‎:

```toml
[mcp_servers.ms-word-mcp]
command = "uvx"
args = ["ms-word-mcp"]
```

### VS Code

```bash
code --add-mcp '{"name":"word","command":"uvx","args":["ms-word-mcp"]}'
```

### من الشيفرة المصدرية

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

## 🛠️ فئات الأدوات

المستندات، والقراءة، والكتابة، والتنسيق، والأنماط، والقوائم، والجداول، والصور، والتسميات التوضيحية والإسنادات الترافقية، والصفحة، والمعادلات، والأشكال والصور العائمة، والحواشي السفلية والتعليقات الختامية، والتعليقات، والتدقيق الإملائي وفحص سلامة المستند، والارتباطات التشعبية والإشارات المرجعية، والحقول وجداول المحتويات، وطريقة العرض، وصورة الصفحة، والتراجع.

القائمة الكاملة للأدوات، مصنّفة حسب الفئة، موجودة في [TOOLS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/TOOLS.md) (بالإنجليزية). التعليقات ليست فيها بعد.

## 💡 أمثلة على الطلبات

صِفوا ما تريدونه بلغة عادية — لا حاجة إلى أي شيفرة.

**بسيط** — الموضوع فقط

> *"اكتب مذكرة من صفحة واحدة تعلن الانتقال إلى أسبوع عمل من أربعة أيام."*

**مع مظهر** — الموضوع والأسلوب

> *"اكتب مقترحًا من صفحتين لمكتبة جديدة في المكتب. نص أساسي بخط مذيَّل (serif)، وعناوين بالأزرق الداكن، وجدول بالتكاليف."*

**إصلاح ما هو موجود** — مستند مفتوح

> *"افتح report.docx. العناوين مجرد نص غامق، والتعداد النقطي مكتوب باليد: حوِّلها إلى عناوين وقوائم حقيقية، ثم أضف جدول محتويات."*

**تخطيط ياباني**

> *"صُفَّ هذا الإعلان باليابانية العمودية على ورق A4، ‏40 حرفًا في 30 سطرًا، مع روبي على الأسماء الصعبة."*

**الرياضيات**

> *"أضف دالة كثافة التوزيع الطبيعي معادلةً مرقَّمة بعد الفقرة الثانية، وأشر إليها برقمها في النص."*

**كلمات مفيدة:**

| الجانب | كلمات وعبارات | ما تفعله |
|---|---|---|
| **البنية** | `عناوين حقيقية` · `جدول محتويات` · `أقسام مرقمة` | تستخدم أنماط Word وحقوله، فيعمل التنقل وأرقام الصفحات |
| **المظهر** | `نص أساسي بخط مذيل` · `عناوين بالأزرق الداكن` · `Yu Mincho لليابانية` | تحدد المظهر على الأنماط، مرة واحدة للمستند كله |
| **الصفحة** | `A4` · `عمودان` · `40 حرفًا في 30 سطرًا` · `أرقام الصفحات في التذييل` | تضبط الورق والهوامش والأعمدة وشبكة المستند |
| **الجداول** | `جدول بالتكاليف` · `دمج خلايا الرأس` · `تظليل الصف الأول` | تبني الجدول بكل خلاياه دفعة واحدة، ثم تنسقه |
| **الصور والأشكال** | `تسمية توضيحية لكل شكل` · `التفاف النص حوله` · `خلف النص` | تضيف التسميات التوضيحية والإسنادات الترافقية، أو تجعل الصور والأشكال عائمة |
| **الفحص** | `تحقق من شكل كل صفحة` | تجعل النموذج ينظر إلى صور الصفحات ويصحح التخطيط |

## ⚙️ الإعدادات المتقدمة

تُضبط في `env` الخاص بالخادم.

| المتغير | الافتراضي | ما يفعله |
|---|---|---|
| `WORD_TOOL_MODE` | `catalog` | `catalog` يعرض ثلاث أدوات (`word_describe` و`word_run` و`word_run_steps`) تصل إلى كل الأدوات الأخرى، فيوفّر جزءًا كبيرًا من نافذة السياق. `full` يعرض كل أداة باسمها، للعملاء الذين يوافقون على الأدوات أو يحظرونها واحدة واحدة |
| `WORD_FOLLOW_EDITS` | `on` | `off` يُبقي النافذة حيث وضعتموها بينما يكتب النموذج. ويمكنكم أيضًا أن تطلبوا من المساعد في أي وقت التوقف عن تتبع التعديلات |
| `WORD_ALLOW_ACTIVE_FIELDS` | `off` | `on` يسمح بالحقول التي تصل إلى خارج المستند، مثل INCLUDETEXT وLINK وDDE |
| `WORD_ALLOW_NETWORK_PATHS` | `off` | `on` يسمح بالملفات على مسارات الشبكة |
| `WORD_VBA_BRIDGE` | `on` | يحمّل في Word بعض وحدات الماكرو الخاصة بالخادم. تقرأ النص وتستبدله أسرع بكثير، وعلى macOS تصل إلى ما لا تصل إليه نصوص Word لـ Mac البرمجية. `off` يستبعدها |
| `WORD_EXTENSIONS` | معطّل | يحمّل دعم الوظائف الإضافية لـ Word من جهات خارجية بالاسم (`mendeley`) أو `all`. راجعوا [EXTENSIONS.md](https://github.com/ykuwai/ms-word-mcp/blob/main/docs/EXTENSIONS.md) |
| `WORD_MAC_FILES_DIR` | مجلد المستند | على macOS، المكان الذي يكتب فيه Word لحظةً ملف PDF الذي تُرسم منه صورة الصفحة |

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

### 🔒 الأمان

يعمل الخادم على حاسوبكم بصلاحياتكم. لا يفتح أي منفذ ولا يرسل طلبات شبكة من تلقاء نفسه. يستطيع الذكاء الاصطناعي الذي يستخدمه قراءة أي مستند مفتوح في Word وتغييره، وقد يحاول نص داخل مستند توجيهه، لذا راجعوا ما يفعله بالمستندات التي وصلتكم من غيركم. تبقى وحدات الماكرو معطّلة أثناء فتح المستند، ولا يشغّل الخادم إلا وحدات الماكرو الخاصة به، وتُرفض الحقول ومسارات الشبكة التي تصل إلى خارج المستند ما لم تسمحوا بها أعلاه. المستند الذي يُفتح عبر الخادم لا يحصل على العرض المحمي في Word، لذا افتحوا فقط المستندات التي كنتم ستفتحونها بأنفسكم. للإبلاغ عن ثغرة راجعوا [SECURITY.md](https://github.com/ykuwai/ms-word-mcp/blob/main/SECURITY.md).

## 🔒 ما تضمنه إصدارات 1.x

أسماء الأدوات ووسائطها، والحقول التي تعيدها الأداة، ووضع الفهرس، والإعدادات أعلاه تبقى عاملة في كل إصدارات 1.x. قد تُضاف أشياء جديدة. ما سيُزال يُوسم أولًا بأنه مهمل، ويبقى عاملًا، ولا يُحذف قبل 2.0. صياغة الرسائل ووحدات الماكرو نفسها والامتدادات للوظائف الإضافية من جهات خارجية ليست مشمولة.

## 🍎 دعم macOS

تعمل الأدوات نفسها على macOS. وحيث لا تصل نصوص Word لـ Mac البرمجية، مثل عناصر تحكم المحتوى والردود على التعليقات وتجميع الأشكال والفقرات من اليمين إلى اليسار، تكمل وحدات الماكرو الخاصة بالخادم النقص، ومن دونها تقول الأداة ذلك.

- كل تغيير خطوة تراجع مستقلة
- يعمل Word لـ Mac في بيئة معزولة، لذا قد يطلب Word إذنًا عند الحفظ خارج مجلده الخاص، وقد يسأل macOS مرة واحدة إن كان تطبيق الخادم يستطيع استخدام بيانات Word
- على macOS 14 وما بعده يحتاج التطبيق الذي يشغّل الخادم إلى صلاحية Full Disk Access لتحميل وحدات الماكرو

## 🧩 مشاريع شقيقة

‏Word MCP واحد من ثلاثة مشاريع شقيقة تمنح وكلاء الذكاء الاصطناعي تطبيقات Office المفتوحة على حاسوبكم. وكلها مبنية بالطريقة نفسها: كل منها يقود التطبيق الحقيقي المفتوح على سطح مكتبكم (عبر COM على Windows وعبر Apple Events على macOS)، ويعمل على المنصتين، ويعرض أدواته في وضع الفهرس. استخدموها معًا لحزمة Office كاملة:

| المشروع | التطبيق | التثبيت | المشرف |
|---|---|---|---|
| [ppt-mcp](https://github.com/ykuwai/ppt-mcp) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| **ms-word-mcp** (هذا المشروع) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

على سبيل المثال، يستطيع وكيل واحد قراءة الأرقام من تقرير في Word، وبناء شرائح منها في PowerPoint، وترك مسودة في Outlook مرفقًا بها العرض التقديمي.

## 🤝 المساهمة

نرحب بطلبات السحب (pull requests). أسِّسوها على `develop`، موضوعًا واحدًا لكل طلب، مع اختبارات.

```bash
uv run pytest -q                    # no Word needed
uv run python scripts/live_check.py # runs every tool on a real Word, in a scratch document
```

ينشئ الفحص الحي مستندًا، ويشغّل الأدوات عليه، ويطبع PASS أو FAIL لكل خطوة، ويصدّر ملف PDF ويغلق المستند. ولا يلمس أي مستند آخر.

على Windows، وبينما يشغّل عميلٌ الخادم، لا يستطيع `uv sync` استبدال ‎`.venv\Scripts\ms-word-mcp.exe`‎؛ شغّلوا الاختبارات عبر `uv run --no-sync`، أو أوقفوا الخادم أولًا.

## 📄 الترخيص

MIT

## 🙏 شكر وتقدير

- [@AlonSoko](https://github.com/AlonSoko) — مساهم رئيسي، بعشرات طلبات السحب
- [ppt-mcp](https://github.com/ykuwai/ppt-mcp) — التصميم الذي بُني عليه هذا الخادم
- [MCP Python SDK](https://github.com/modelcontextprotocol/python-sdk) — إطار عمل لخوادم MCP
- [pywin32](https://github.com/mhammond/pywin32) — أتمتة COM على Windows
- [appscript](https://github.com/hhas/appscript) — جسر Apple Events على macOS
- [Model Context Protocol](https://modelcontextprotocol.io/) — من Anthropic

</div>
