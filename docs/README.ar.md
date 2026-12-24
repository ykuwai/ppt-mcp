<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.svg" alt="PowerPoint MCP" width="480">
</p>

<p align="center">
  <a href="../README.md">English (en)</a> · <a href="README.ja.md">日本語 (ja)</a> · <a href="README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="README.yue.md">粵語 (yue)</a> · <a href="README.es.md">Español (es)</a> · <a href="README.pt-BR.md">Português (pt-BR)</a> · <a href="README.fr.md">Français (fr)</a> · <a href="README.it.md">Italiano (it)</a> · <a href="README.de.md">Deutsch (de)</a> · <a href="README.ru.md">Русский (ru)</a> · <a href="README.he.md">עברית (he)</a> · <strong>العربية (ar)</strong>
</p>

<p align="center">
  <a href="https://pypi.org/project/ppt-mcp/"><img src="https://img.shields.io/pypi/v/ppt-mcp.svg" alt="PyPI"></a>
  <a href="https://www.python.org/"><img src="https://img.shields.io/badge/Python-3.10%2B-blue.svg" alt="Python"></a>
  <a href="../LICENSE"><img src="https://img.shields.io/badge/License-MIT-green.svg" alt="License"></a>
  <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS-0078d4.svg" alt="Platform">
  <a href="https://pepy.tech/projects/ppt-mcp"><img src="https://static.pepy.tech/personalized-badge/ppt-mcp?period=total&units=ABBREVIATION&left_color=BLACK&right_color=GREEN&left_text=downloads" alt="Downloads"></a>
  <a href="https://github.com/ykuwai/ppt-mcp/stargazers"><img src="https://img.shields.io/github/stars/ykuwai/ppt-mcp?style=flat" alt="GitHub stars"></a>
</p>

<p align="center" dir="rtl">
  <strong>تحكُّم في PowerPoint في الوقت الفعلي على Windows وmacOS —<br>خادم MCP لوكلاء الذكاء الاصطناعي والمطورين، عدد أدواته <!--tools-->160<!--/tools-->.</strong>
</p>

<p align="center" dir="rtl">
  🧩 واحد من ثلاثة مشاريع شقيقة لتطبيقات Office: <strong>PowerPoint</strong> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

<div dir="rtl">

خادم MCP (Model Context Protocol) يمنح وكلاء الذكاء الاصطناعي تحكمًا كاملًا في Microsoft PowerPoint المفتوح، عبر COM على Windows وعبر Apple Events على macOS. وعلى خلاف المكتبات التي تعمل على الملفات مثل python-pptx، يتعامل هذا الخادم مباشرة مع تطبيق PowerPoint قيد التشغيل.

## 🎬 عرض توضيحي

وكيل يبني عرضًا تقديميًا في نافذة PowerPoint مفتوحة (بخمسة عشر ضعف السرعة):

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ الميزات الرئيسية

- **تحكم في الوقت الفعلي** — يعمل في PowerPoint المفتوح لديك. تظهر التغييرات على الشاشة فور حدوثها، وتتبع النافذة كل تعديل
- **تغطية واسعة** — الشرائح والأشكال والنصوص والجداول والمخططات والحركات وSmartArt والوسائط والأشكال الحرة وغيرها
- **دائمًا في الملف الصحيح** — يختار الوكيل عرضًا تقديميًا واحدًا، وكل تغيير يذهب إليه أيًا كانت النافذة في المقدمة
- **أيقونات** — أكثر من 2,500 أيقونة من [Google Material Symbols](https://fonts.google.com/icons)، تُدرج بألوان النسق
- **ألوان النسق** — تأخذ الأشكال والنصوص ألوان النسق، فيعيد نسق جديد أو لوحة ألوان جديدة تلوين العرض كله
- **يراجع عمله بنفسه** — بعد كل تغيير يقيس الخادم الشريحة ويبلغ عن النص الفائض أو المتداخل والتباين الضعيف والأشكال غير المحاذاة وما شابه، مع طريقة الإصلاح
- **أدلة تصميم مرفقة** — دليلان يعلّمان النموذج تخطيط العرض وتنسيق شرائح نظيفة
- **Windows وmacOS** — الأدوات نفسها على النظامين. وحين لا يستطيع PowerPoint لـ Mac فعل شيء، تقول الأداة ذلك

## 📋 المتطلبات

- ‏Windows 11، أو macOS على Apple Silicon أو Intel
- ‏Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

على macOS يطلب أول استدعاء لأداة أن تسمح للتطبيق الذي يشغّل الخادم (Terminal أو محررك أو Claude) بالتحكم في PowerPoint. وتحتاج الصور والأيقونات والقوالب والتصدير أيضًا إلى صلاحية Full Disk Access لهذا التطبيق. الفروق مفصّلة في [دعم macOS](#macos-support).

## 🚀 البدء

الإعداد القياسي — يعمل في Claude Desktop وCursor و‎`.mcp.json`‎ ومعظم عملاء MCP الأخرى:

```json
{
  "mcpServers": {
    "powerpoint": {
      "command": "uvx",
      "args": ["ppt-mcp"]
    }
  }
}
```

### Claude Code

**على مستوى المستخدم** (متاح في كل المشاريع)
```bash
claude mcp add --scope user powerpoint uvx ppt-mcp
```

**على مستوى المشروع** (يُحفظ في ‎`.mcp.json`‎ ويُشارَك مع فريقكم)
```bash
claude mcp add --scope project powerpoint uvx ppt-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ppt-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJwcHQtbWNwIl19)

أو أضيفوا الإعداد القياسي أعلاه يدويًا إلى ‎`~/.cursor/mcp.json`‎.

### Claude Desktop

عدّلوا ‎`%APPDATA%\Claude\claude_desktop_config.json`‎ بالإعداد القياسي أعلاه.

### Codex

عدّلوا ‎`~/.codex/config.toml`‎:

```toml
[mcp_servers.ppt-mcp]
command = "uvx"
args = ["ppt-mcp"]
```

أو استخدموا إعداد JSON القياسي أعلاه في ‎`.codex/config.json`‎.

### VS Code

```bash
code --add-mcp '{"name":"powerpoint","command":"uvx","args":["ppt-mcp"]}'
```

### بدون شبكة

لجهاز بلا شبكة أو بلا uv، نزّل من [صفحة الإصدارات](https://github.com/ykuwai/ppt-mcp/releases) الحزمة المناسبة للعمل دون اتصال: Windows x64 أو Windows على ARM أو macOS على Apple Silicon. تحتوي الحزمة على Python والخادم وكل ما يحتاج إليه، والخطوات موضّحة في ملف `README.txt` داخلها.

### من الشيفرة المصدرية

```bash
git clone https://github.com/ykuwai/ppt-mcp.git
cd ppt-mcp
uv sync
```

```json
{
  "mcpServers": {
    "powerpoint": {
      "command": "uv",
      "args": [
        "--directory",
        "C:\\path\\to\\ppt-mcp",
        "run",
        "mcp",
        "run",
        "src/server.py"
      ]
    }
  }
}
```

## 🛠️ فئات الأدوات

القائمة الكاملة للأدوات، مصنّفة حسب الفئة، موجودة في [TOOLS.md](../TOOLS.md) (بالإنجليزية).

## 💡 أمثلة على الطلبات

صِفوا ما تريدونه بلغة عادية — لا حاجة إلى أي شيفرة.

---

**بسيط** — الموضوع فقط

> *"Create a 3-slide intro deck for a productivity app called Flowly."*

<details>
<summary>عرض الشرائح</summary>
<br>
<img src="../assets/examples/example1/Slide1.png" width="640">
<img src="../assets/examples/example1/Slide2.png" width="640">
<img src="../assets/examples/example1/Slide3.png" width="640">
</details>

---

**مع توجيه للأسلوب** — الموضوع والأسلوب المرئي

> *"Make a 4-slide presentation on the benefits of async work. Dark navy style, add icons for each benefit."*

<details>
<summary>عرض الشرائح</summary>
<br>
<img src="../assets/examples/example2/Slide1.png" width="640">
<img src="../assets/examples/example2/Slide2.png" width="640">
<img src="../assets/examples/example2/Slide3.png" width="640">
<img src="../assets/examples/example2/Slide4.png" width="640">
</details>

---

**مفصَّل** — الموضوع والقصد التصميمي وبنية الشرائح

> *"Build a 5-slide pitch for an AI note-taking app called NoteAI. White background, teal accent. Slides: title, problem, solution, features with icons, closing."*

<details>
<summary>عرض الشرائح</summary>
<br>
<img src="../assets/examples/example3/Slide1.png" width="640">
<img src="../assets/examples/example3/Slide2.png" width="640">
<img src="../assets/examples/example3/Slide3.png" width="640">
<img src="../assets/examples/example3/Slide4.png" width="640">
<img src="../assets/examples/example3/Slide5.png" width="640">
</details>

---

**كلمات تصميم ترفع مستوى النتيجة:**

| الجانب | كلمات وعبارات | ما تفعله |
|---|---|---|
| **الأيقونات** | `add icons` · `icon for each point` · `use icons throughout` | تبحث في Google Material Symbols وتضع أيقونات SVG حادة تلقائيًا |
| **نظام الألوان** | `dark navy` · `white background` · `monochrome` · `light gray` | تحدد لوحة الألوان العامة والجو العام |
| **لون التمييز** | `teal accent` · `blue accent` · `brand color #2563EB` | تطبّق لون تمييز محددًا على العناوين والأيقونات والأشكال |
| **طابع الأسلوب** | `modern minimal` · `bold and vibrant` · `clean and professional` · `playful` | تشير إلى الشخصية المرئية العامة |
| **نوع العرض** | `pitch deck` · `investor presentation` · `workshop slides` · `status report` | توجّه التخطيط وكثافة المحتوى نحو الغرض المقصود |
| **بنية الشرائح** | `Slides: title, problem, solution, features, CTA` · `4 slides` | تحدد مسار السرد وعدد الشرائح مسبقًا |
| **التخطيط** | `card layout` · `two-column` · `centered` · `full-bleed background` | تحدد طريقة ترتيب المحتوى في كل شريحة |
| **كثافة النص** | `minimal text` · `one message per slide` · `bullet points` | تتحكم في مقدار النص وطريقة تنسيقه |
| **الخلفيات** | `gradient background` · `solid dark background` · `soft light background` | تحدد معالجة الخلفية في الشرائح |
| **التأكيد** | `highlight key numbers` · `bold headings` · `accent bar on each slide` | تلفت الانتباه إلى أهم المعلومات |

## 📚 المهارات (Skills)

يأتي الخادم مع دليلين للنموذج. يتناول `slide-design` تخطيط الصفحة والألوان والبطاقات والرسوم التوضيحية والمخططات، ويتناول `deck-storytelling` تخطيط العرض قبل بنائه. العميل الذي يدعم مهارات MCP، مثل Claude Code 2.1.331 أو أحدث، يحمّلهما كمهارات خاصة به، وأي عميل آخر يقرؤهما عبر الخادم. اضبط `PPT_SKILLS=off` لاستبعادهما.

## ⚙️ الإعدادات المتقدمة

تُضبط في `env` الخاص بالخادم.

| الإعداد | الافتراضي | ما يفعله |
|---|---|---|
| `PPT_TOOL_MODE` | `catalog` | `catalog` يعرض ثلاث أدوات (`ppt_describe` و`ppt_run` و`ppt_run_steps`) تصل إلى كل الأدوات الأخرى، فيوفّر جزءًا كبيرًا من نافذة السياق. `full` يعرض كل أداة باسمها، للعملاء الذين يوافقون على الأدوات أو يحظرونها واحدة واحدة |
| `PPT_FOLLOW_EDITS` | `on` | `off` يُبقي النافذة حيث وضعتها بينما يعدّل النموذج، لتعمل في العرض نفسه |
| `PPT_LAYOUT_CHECKS` | `on` | `off` يتخطى الفحص بعد كل تغيير، فيصبح التعديل أسرع |
| `PPT_SKILLS` | `on` | `off` يستبعد أدلة التصميم |
| `PPT_AUTO_DISMISS_DIALOG` | `false` | `true` يغلق مربع حوار مفتوحًا في PowerPoint بدلًا من انتظارك |
| `PPT_MAC_VBA` | `on` | `off` لا يحمّل الوظيفة الإضافية على macOS |
| `PPT_ICON_BASE_URL` | jsDelivr | من أين تُنزّل الأيقونات، مثل موقع مرآة أو نسخة محلية (`file:///...`) في شبكة تحجب مواقع الأيقونات |
| `PPT_ICON_METADATA_URL` | Google Fonts | من أين تأتي قائمة الأيقونات. وتصلح نسخة محفوظة أيضًا |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | عدد ثواني انتظار التنزيل |

```json
{
  "mcpServers": {
    "powerpoint": {
      "command": "uvx",
      "args": ["ppt-mcp"],
      "env": { "PPT_TOOL_MODE": "full" }
    }
  }
}
```

<a id="macos-support"></a>

## 🍎 دعم macOS

تعمل الأدوات نفسها على macOS، مع بعض الحدود حيث لا يصل PowerPoint لـ Mac. يحمّل الخادم وظيفة VBA إضافية صغيرة في PowerPoint تسد معظم هذه الثغرات. معها لا تتوفر 3 أدوات، ومن دونها <!--mac-refusals-->11<!--/mac-refusals-->. يسرد [MACOS_PORT.md](https://github.com/ykuwai/ppt-mcp/blob/main/MACOS_PORT.md) هذه الأدوات وكل الفروق الأخرى.

- شغّل الأدوات واحدة تلو الأخرى، لا عدة أدوات معًا
- بعض تعديلات المخططات والأشكال تمر لحظة عبر الحافظة ثم تعيد ما كان فيها
- احفظ العرض كثيرًا

## 🧩 مشاريع شقيقة

‏PowerPoint MCP واحد من ثلاثة مشاريع شقيقة تمنح وكلاء الذكاء الاصطناعي تطبيقات Office المفتوحة على حاسوبكم. وكلها مبنية بالطريقة نفسها: كل منها يقود التطبيق الحقيقي المفتوح على سطح مكتبكم (عبر COM على Windows وعبر Apple Events على macOS)، ويعمل على المنصتين، ويعرض أدواته في وضع الفهرس. استخدموها معًا لحزمة Office كاملة:

| المشروع | التطبيق | التثبيت | المشرف |
|---|---|---|---|
| **ppt-mcp** (هذا المشروع) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

على سبيل المثال، يستطيع وكيل واحد قراءة الأرقام من تقرير في Word، وبناء شرائح منها في PowerPoint، وترك مسودة في Outlook مرفقًا بها العرض التقديمي.

## 🤝 المساهمة

نرحب بطلبات السحب (pull requests). أسِّسوها على `develop`، موضوعًا واحدًا لكل طلب، مع اختبارات؛ والبقية في [CONTRIBUTING.md](../CONTRIBUTING.md) (بالإنجليزية).

## 📄 الترخيص

‏MIT

## 🙏 شكر وتقدير

- [@AlonSoko](https://github.com/AlonSoko) — مساهم رئيسي، بعشرات طلبات السحب
- [FastMCP](https://github.com/jlowin/fastmcp) — إطار عمل Python لخوادم MCP
- [pywin32](https://github.com/mhammond/pywin32) — أتمتة COM على Windows
- [appscript](https://github.com/hhas/appscript) — جسر Apple Events على macOS
- [Model Context Protocol](https://modelcontextprotocol.io/) — من Anthropic

<sub>ليس منتجًا من Microsoft. ‏Microsoft،‏ PowerPoint،‏ Microsoft 365 وOffice علامات تجارية لمجموعة شركات Microsoft، وهي تظهر هنا فقط لتسمية البرامج التي يعمل معها هذا المشروع.</sub>

</div>
