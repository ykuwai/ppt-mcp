<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.svg" alt="PowerPoint MCP" width="480">
</p>

<p align="center">
  <a href="../README.md">English (en)</a> · <a href="README.ja.md">日本語 (ja)</a> · <a href="README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="README.yue.md">粵語 (yue)</a> · <a href="README.es.md">Español (es)</a> · <a href="README.pt-BR.md">Português (pt-BR)</a> · <a href="README.fr.md">Français (fr)</a> · <a href="README.it.md">Italiano (it)</a> · <a href="README.de.md">Deutsch (de)</a> · <a href="README.ru.md">Русский (ru)</a> · <strong>עברית (he)</strong> · <a href="README.ar.md">العربية (ar)</a>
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
  <strong>שליטה ב־PowerPoint בזמן אמת ב־Windows וב־macOS —<br>שרת MCP עם <!--tools-->160<!--/tools--> כלים לסוכני AI ולמפתחים.</strong>
</p>

<p align="center" dir="rtl">
  🧩 אחד משלושה פרויקטים אחים לאפליקציות של Office: <strong>PowerPoint</strong> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

<div dir="rtl">

שרת MCP (Model Context Protocol) שנותן לסוכני AI שליטה מלאה ב־Microsoft PowerPoint פתוח, דרך COM ב־Windows ודרך Apple Events ב־macOS. בניגוד לספריות שעובדות על קבצים, כמו python-pptx, השרת הזה פועל ישירות מול יישום PowerPoint שרץ.

## 🎬 הדגמה

סוכן בונה מצגת בחלון PowerPoint פתוח (פי 15 מהמהירות הרגילה):

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ תכונות עיקריות

- **שליטה בזמן אמת** — עובד ב־PowerPoint הפתוח אצלכם. השינויים מופיעים על המסך מיד, והחלון עוקב אחרי כל עריכה
- **כיסוי רחב** — שקופיות, צורות, טקסט, טבלאות, תרשימים, הנפשות, SmartArt, מדיה, צורות חופשיות ועוד
- **תמיד בקובץ הנכון** — הסוכן בוחר מצגת אחת, וכל שינוי נכנס אליה, לא משנה איזה חלון בחזית
- **אייקונים** — יותר מ־2,500 [Google Material Symbols](https://fonts.google.com/icons), שנכנסים בצבעי ערכת הנושא
- **צבעי ערכת הנושא** — צורות וטקסט לוקחים את צבעי ערכת הנושא, כך שערכת נושא או ערכת צבעים חדשה צובעת מחדש את כל המצגת
- **בודק את העבודה של עצמו** — אחרי כל שינוי השרת מודד את השקופית ומדווח על טקסט שגולש או חופף, ניגודיות נמוכה, צורות לא מיושרות ובעיות דומות, יחד עם הדרך לתקן
- **מדריכי עיצוב כלולים** — שני מדריכים מלמדים את המודל לתכנן מצגת ולעצב שקופיות נקיות
- **Windows ו־macOS** — אותם כלים בשתיהן. כש־PowerPoint ל־Mac לא יכול לעשות משהו, הכלי אומר זאת

## 📋 דרישות

- Windows 11, או macOS עם Apple Silicon או Intel
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

ב־macOS הקריאה הראשונה לכלי מבקשת לאשר ליישום שמפעיל את השרת (Terminal, העורך שלכם או Claude) לשלוט ב־PowerPoint. תמונות, אייקונים, תבניות וייצוא צריכים גם הרשאת Full Disk Access ליישום הזה. ההבדלים מפורטים ב[תמיכה ב־macOS](#macos-support).

## 🚀 התחלה

ההגדרה הרגילה — עובדת ב־Claude Desktop, ב־Cursor, ב־`.mcp.json` וברוב לקוחות ה־MCP האחרים:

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

**ברמת המשתמש** (זמין בכל הפרויקטים)
```bash
claude mcp add --scope user powerpoint uvx ppt-mcp
```

**ברמת הפרויקט** (נשמר ב־`.mcp.json` ומשותף עם הצוות)
```bash
claude mcp add --scope project powerpoint uvx ppt-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ppt-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJwcHQtbWNwIl19)

או הוסיפו ידנית ל־`~/.cursor/mcp.json` את ההגדרה הרגילה שלמעלה.

### Claude Desktop

ערכו את `%APPDATA%\Claude\claude_desktop_config.json` עם ההגדרה הרגילה שלמעלה.

### Codex

ערכו את `~/.codex/config.toml`:

```toml
[mcp_servers.ppt-mcp]
command = "uvx"
args = ["ppt-mcp"]
```

או השתמשו בהגדרת ה־JSON הרגילה שלמעלה ב־`.codex/config.json`.

### VS Code

```bash
code --add-mcp '{"name":"powerpoint","command":"uvx","args":["ppt-mcp"]}'
```

### בלי רשת

למחשב בלי רשת או בלי uv, מורידים מ[דף הגרסאות](https://github.com/ykuwai/ppt-mcp/releases) את החבילה הלא מקוונת המתאימה: Windows x64,‏ Windows על ARM או macOS על Apple Silicon. יש בה Python, השרת וכל מה שהוא צריך, והשלבים מפורטים בקובץ `README.txt` שבתוכה.

### מקוד המקור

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

## 🛠️ קטגוריות הכלים

הרשימה המלאה של הכלים, לפי קטגוריות, נמצאת ב־[TOOLS.md](../TOOLS.md) (באנגלית).

## 💡 דוגמאות לבקשות

פשוט תארו במילים מה אתם רוצים — אין צורך בקוד.

---

**פשוטה** — נושא בלבד

> *"Create a 3-slide intro deck for a productivity app called Flowly."*

<details>
<summary>הצגת השקופיות</summary>
<br>
<img src="../assets/examples/example1/Slide1.png" width="640">
<img src="../assets/examples/example1/Slide2.png" width="640">
<img src="../assets/examples/example1/Slide3.png" width="640">
</details>

---

**עם כיוון עיצובי** — נושא וסגנון חזותי

> *"Make a 4-slide presentation on the benefits of async work. Dark navy style, add icons for each benefit."*

<details>
<summary>הצגת השקופיות</summary>
<br>
<img src="../assets/examples/example2/Slide1.png" width="640">
<img src="../assets/examples/example2/Slide2.png" width="640">
<img src="../assets/examples/example2/Slide3.png" width="640">
<img src="../assets/examples/example2/Slide4.png" width="640">
</details>

---

**מפורטת** — נושא, כוונה עיצובית ומבנה השקופיות

> *"Build a 5-slide pitch for an AI note-taking app called NoteAI. White background, teal accent. Slides: title, problem, solution, features with icons, closing."*

<details>
<summary>הצגת השקופיות</summary>
<br>
<img src="../assets/examples/example3/Slide1.png" width="640">
<img src="../assets/examples/example3/Slide2.png" width="640">
<img src="../assets/examples/example3/Slide3.png" width="640">
<img src="../assets/examples/example3/Slide4.png" width="640">
<img src="../assets/examples/example3/Slide5.png" width="640">
</details>

---

**מילות עיצוב שמשפרות את התוצאה:**

| היבט | מילים וביטויים | מה זה עושה |
|---|---|---|
| **אייקונים** | `add icons` · `icon for each point` · `use icons throughout` | מחפש ב־Google Material Symbols ומוסיף אייקוני SVG חדים באופן אוטומטי |
| **ערכת צבעים** | `dark navy` · `white background` · `monochrome` · `light gray` | קובע את לוח הצבעים ואת האווירה הכללית |
| **צבע הדגשה** | `teal accent` · `blue accent` · `brand color #2563EB` | מחיל צבע הדגשה מסוים על כותרות, אייקונים וצורות |
| **אופי הסגנון** | `modern minimal` · `bold and vibrant` · `clean and professional` · `playful` | מכוון את האופי החזותי הכללי |
| **סוג המצגת** | `pitch deck` · `investor presentation` · `workshop slides` · `status report` | מכוון את הפריסה ואת צפיפות התוכן למטרה |
| **מבנה השקופיות** | `Slides: title, problem, solution, features, CTA` · `4 slides` | קובע מראש את רצף הסיפור ואת מספר השקופיות |
| **פריסה** | `card layout` · `two-column` · `centered` · `full-bleed background` | קובע איך התוכן מסודר בכל שקופית |
| **כמות טקסט** | `minimal text` · `one message per slide` · `bullet points` | קובע כמה טקסט יופיע ובאיזו צורה |
| **רקעים** | `gradient background` · `solid dark background` · `soft light background` | קובע את הרקע בשקופיות |
| **הדגשה** | `highlight key numbers` · `bold headings` · `accent bar on each slide` | מושך את העין למידע החשוב ביותר |

## 📚 Skills

השרת מגיע עם שני מדריכים למודל. `slide-design` עוסק בפריסת העמוד, צבע, כרטיסים, דיאגרמות ותרשימים, ו־`deck-storytelling` בתכנון מצגת לפני שבונים אותה. לקוח שתומך ב־Skills של MCP, כמו Claude Code 2.1.331 ואילך, טוען אותם כ־Skills משלו, וכל לקוח אחר קורא אותם דרך השרת. הגדירו `PPT_SKILLS=off` כדי להשמיט אותם.

## ⚙️ הגדרות מתקדמות

מגדירים אותם ב־`env` של השרת.

| הגדרה | ברירת מחדל | מה היא עושה |
|---|---|---|
| `PPT_TOOL_MODE` | `catalog` | `catalog` מציג שלושה כלים (`ppt_describe`, `ppt_run`, `ppt_run_steps`) שדרכם מגיעים לכל השאר, וחוסך חלק גדול מחלון ההקשר. `full` מציג כל כלי בשמו, ללקוחות שמאשרים או חוסמים כלים אחד אחד |
| `PPT_FOLLOW_EDITS` | `on` | `off` משאיר את החלון במקום שבו שמתם אותו בזמן שהמודל עורך, כדי שתוכלו לעבוד באותה מצגת |
| `PPT_LAYOUT_CHECKS` | `on` | `off` מדלג על הבדיקה אחרי כל שינוי, וכך העריכה מהירה יותר |
| `PPT_SKILLS` | `on` | `off` משמיט את מדריכי העיצוב |
| `PPT_AUTO_DISMISS_DIALOG` | `false` | `true` סוגר חלון דו־שיח שנשאר פתוח ב־PowerPoint במקום לחכות לכם |
| `PPT_MAC_VBA` | `on` | `off` לא טוען את התוסף ב־macOS |
| `PPT_ICON_BASE_URL` | jsDelivr | מאיפה מורידים את האייקונים, למשל אתר מראה או עותק מקומי (`file:///...`) ברשת שחוסמת את אתרי האייקונים |
| `PPT_ICON_METADATA_URL` | Google Fonts | מאיפה מגיעה רשימת האייקונים. גם עותק שמור מתאים |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | כמה שניות לחכות להורדה |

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

## 🍎 תמיכה ב־macOS

אותם כלים עובדים ב־macOS, עם כמה מגבלות במקומות ש־PowerPoint ל־Mac לא מגיע אליהם. השרת טוען ל־PowerPoint תוסף VBA קטן שסוגר את רוב הפערים. איתו 3 כלים אינם זמינים, ובלעדיו <!--mac-refusals-->11<!--/mac-refusals-->. [MACOS_PORT.md](https://github.com/ykuwai/ppt-mcp/blob/main/MACOS_PORT.md) מפרט אותם ואת כל שאר ההבדלים.

- הפעילו את הכלים אחד אחרי השני, לא כמה בבת אחת
- חלק מעריכות התרשימים והצורות עוברות לרגע דרך הלוח ואז מחזירות את מה שהיה בו
- שמרו את המצגת לעיתים קרובות

## 🧩 פרויקטים אחים

‏PowerPoint MCP הוא אחד משלושה פרויקטים אחים שנותנים לסוכני AI את אפליקציות Office הפתוחות במחשב שלכם. כולם בנויים באותה דרך: כל אחד מפעיל את האפליקציה האמיתית שפתוחה אצלכם (דרך COM ב־Windows ודרך Apple Events ב־macOS), עובד בשתי הפלטפורמות ומציג את הכלים שלו במצב קטלוג. השתמשו בהם יחד בשביל כל חבילת Office:

| פרויקט | אפליקציה | התקנה | מתחזק |
|---|---|---|---|
| **ppt-mcp** (הפרויקט הזה) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

לדוגמה, סוכן אחד יכול לקרוא את הנתונים מדוח ב־Word, להפוך אותם לשקפים ב־PowerPoint ולהשאיר ב־Outlook טיוטה עם המצגת מצורפת.

## 🤝 תרומה

בקשות משיכה יתקבלו בברכה. בססו אותן על `develop`, נושא אחד בכל אחת, עם בדיקות; השאר ב־[CONTRIBUTING.md](../CONTRIBUTING.md) (באנגלית).

## 📄 רישיון

MIT

## 🙏 תודות

- [@AlonSoko](https://github.com/AlonSoko) — תורם מרכזי, עם עשרות בקשות משיכה
- [FastMCP](https://github.com/jlowin/fastmcp) — תשתית Python לשרתי MCP
- [pywin32](https://github.com/mhammond/pywin32) — אוטומציית COM ב־Windows
- [appscript](https://github.com/hhas/appscript) — גשר Apple Events ב־macOS
- [Model Context Protocol](https://modelcontextprotocol.io/) — מאת Anthropic

<sub>לא מוצר של Microsoft. ‏Microsoft,‏ PowerPoint,‏ Microsoft 365 ו־Office הם סימנים מסחריים של קבוצת החברות של Microsoft, והם מופיעים כאן רק כדי לציין את התוכנה שהפרויקט עובד איתה.</sub>

</div>
