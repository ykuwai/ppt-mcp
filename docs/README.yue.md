<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.svg" alt="PowerPoint MCP" width="480">
</p>

<p align="center">
  <a href="../README.md">English (en)</a> · <a href="README.ja.md">日本語 (ja)</a> · <a href="README.zh-CN.md">简体中文 (zh-CN)</a> · <strong>粵語 (yue)</strong> · <a href="README.es.md">Español (es)</a> · <a href="README.pt-BR.md">Português (pt-BR)</a> · <a href="README.fr.md">Français (fr)</a> · <a href="README.it.md">Italiano (it)</a> · <a href="README.de.md">Deutsch (de)</a> · <a href="README.ru.md">Русский (ru)</a> · <a href="README.he.md">עברית (he)</a> · <a href="README.ar.md">العربية (ar)</a>
</p>

<p align="center">
  <a href="https://pypi.org/project/ppt-mcp/"><img src="https://img.shields.io/pypi/v/ppt-mcp.svg" alt="PyPI"></a>
  <a href="https://www.python.org/"><img src="https://img.shields.io/badge/Python-3.10%2B-blue.svg" alt="Python"></a>
  <a href="../LICENSE"><img src="https://img.shields.io/badge/License-MIT-green.svg" alt="License"></a>
  <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS-0078d4.svg" alt="Platform">
  <a href="https://pepy.tech/projects/ppt-mcp"><img src="https://static.pepy.tech/personalized-badge/ppt-mcp?period=total&units=ABBREVIATION&left_color=BLACK&right_color=GREEN&left_text=downloads" alt="Downloads"></a>
  <a href="https://github.com/ykuwai/ppt-mcp/stargazers"><img src="https://img.shields.io/github/stars/ykuwai/ppt-mcp?style=flat" alt="GitHub stars"></a>
</p>

<p align="center">
  <strong>喺 Windows 同 macOS 上面即時操作 PowerPoint —<br>一個有 <!--tools-->160<!--/tools--> 個工具嘅 MCP 伺服器，俾 AI agent 同開發者用。</strong>
</p>

<p align="center">
  🧩 Office 應用程式三個姊妹項目之一： <strong>PowerPoint</strong> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

> [!WARNING]
> **呢個唔係 Microsoft 嘅產品。** ppt-mcp 係一個獨立嘅開源項目，唔係由 Microsoft 開發、認可、贊助或者支援，同 Microsoft 亦冇任何關係。Microsoft、PowerPoint、Microsoft 365 同 Office 係 Microsoft 集團嘅商標，喺度出現只係用嚟講明呢個項目配合邊啲軟件。

呢個係一個 MCP（Model Context Protocol）伺服器，等 AI agent 可以完全控制一個開緊嘅 Microsoft PowerPoint：喺 Windows 透過 COM，喺 macOS 透過 Apple Events。佢同 python-pptx 呢類處理檔案嘅程式庫唔同，係直接同一個行緊嘅 PowerPoint 應用程式打交道。

## 🎬 示範

一個 agent 喺開緊嘅 PowerPoint 視窗入面整一份簡報（15 倍速）：

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ 主要功能

- **即時控制** — 直接操作一個行緊嘅 PowerPoint，改動即刻喺螢幕上面出現
- **涵蓋範圍廣** — 投影片、圖案、文字、表格、圖表、動畫、SmartArt、媒體、手繪路徑等等
- **對 AI agent 夠安全** — `ppt_activate_presentation` 將所有工具鎖定喺一個指定檔案，避免唔小心改錯簡報
- **[Google Material Symbols](https://fonts.google.com/icons) 圖示** — 用關鍵字喺 2,500 幾個圖示入面搜尋，以 SVG 插入，仲用得佈景主題色
- **識得佈景主題色** — 凡係要填滿、線條、陰影、光暈或者文字顏色嘅地方，都可以傳 `accent1`、`accent2` 等等，唔使寫死 RGB 值；佈景主題一改，啲圖案就會跟住變
- **Windows 同 macOS** — 兩邊都係同一套工具、參數同回傳值；Mac 版 PowerPoint 做唔到嘅嘢，工具會直接話你知，而唔係靜雞雞乜都唔做

## 📋 系統要求

- Windows 11，或者用 Apple 晶片或 Intel 嘅 macOS
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

喺 macOS，伺服器係經 Apple Events 而唔係 COM 操作 PowerPoint。第一次呼叫工具嗰陣，系統會彈出自動化權限提示，要喺度容許 PowerPoint 一次。圖片、圖示、範本、佈景主題、預覽同匯出都要經過 PowerPoint 自己嘅資料夾，而 macOS 14 或以上唔俾其他 app 入去，所以啟動伺服器嗰個應用程式（終端機、編輯器、Claude）要有「全磁碟取用權限」先用得呢啲工具。喺終端機行嘅話，macOS 可能唔問就直接拒絕；咁工具會講明要批准啲咩。圖案、文字、表格同圖表就無論點都用得。同 Windows 有咩唔同，睇 [macOS 支援](#-macos-支援)。

## 🚀 開始使用

標準設定 — Claude Desktop、Cursor、`.mcp.json` 同大部分其他 MCP 用戶端都用得：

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

**用戶層面**（所有項目都用得）
```bash
claude mcp add --scope user powerpoint uvx ppt-mcp
```

**項目層面**（存喺 `.mcp.json`，可以同團隊共用）
```bash
claude mcp add --scope project powerpoint uvx ppt-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ppt-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJwcHQtbWNwIl19)

又或者自己將上面嘅標準設定加入 `~/.cursor/mcp.json`。

### Claude Desktop

用上面嘅標準設定改 `%APPDATA%\Claude\claude_desktop_config.json`。

### Codex

改 `~/.codex/config.toml`：

```toml
[mcp_servers.ppt-mcp]
command = "uvx"
args = ["ppt-mcp"]
```

又或者喺 `.codex/config.json` 用上面嘅標準 JSON 設定。

### VS Code

```bash
code --add-mcp '{"name":"powerpoint","command":"uvx","args":["ppt-mcp"]}'
```

### 由原始碼安裝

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

## 🛠️ 工具類別

按類別分好嘅完整工具清單喺 [TOOLS.md](../TOOLS.md)。

## 💡 Prompt 例子

用平時講嘢咁講你想做咩就得，唔使寫程式。

---

**簡單** — 淨係講題目

> *「幫一個叫 Flowly 嘅效率 app 整一份 3 頁嘅介紹簡報。」*

<details>
<summary>睇投影片</summary>
<br>
<img src="../assets/examples/example1/Slide1.png" width="640">
<img src="../assets/examples/example1/Slide2.png" width="640">
<img src="../assets/examples/example1/Slide3.png" width="640">
</details>

---

**講埋風格** — 題目加視覺風格

> *「整一份 4 頁嘅簡報，講非同步工作有咩好處。用深海軍藍風格，每個好處加一個圖示。」*

<details>
<summary>睇投影片</summary>
<br>
<img src="../assets/examples/example2/Slide1.png" width="640">
<img src="../assets/examples/example2/Slide2.png" width="640">
<img src="../assets/examples/example2/Slide3.png" width="640">
<img src="../assets/examples/example2/Slide4.png" width="640">
</details>

---

**詳細** — 題目加設計意圖加投影片結構

> *「幫一個叫 NoteAI 嘅 AI 筆記 app 整一份 5 頁嘅 pitch deck。白色背景，藍綠色做強調色。投影片：標題、問題、解決方案、附圖示嘅功能、結尾。」*

<details>
<summary>睇投影片</summary>
<br>
<img src="../assets/examples/example3/Slide1.png" width="640">
<img src="../assets/examples/example3/Slide2.png" width="640">
<img src="../assets/examples/example3/Slide3.png" width="640">
<img src="../assets/examples/example3/Slide4.png" width="640">
<img src="../assets/examples/example3/Slide5.png" width="640">
</details>

---

**令效果更好嘅設計關鍵字：**

| 方面 | 關鍵字 / 講法 | 作用 |
|---|---|---|
| **圖示** | `加圖示` · `每點配一個圖示` · `成份簡報都用圖示` | 喺 Google Material Symbols 搜尋，自動擺上清晰嘅 SVG 圖示 |
| **配色** | `深海軍藍` · `白色背景` · `單色` · `淺灰` | 定好整體嘅調色盤同氣氛 |
| **強調色** | `藍綠強調色` · `藍色強調色` · `品牌色 #2563EB` | 將一隻指定嘅突出顏色用喺標題、圖示同圖案 |
| **風格** | `現代簡約` · `大膽鮮明` · `簡潔專業` · `活潑` | 表達整體嘅視覺個性 |
| **簡報類型** | `pitch deck` · `投資者簡報` · `工作坊投影片` · `進度報告` | 令版面同內容密度貼近想要嘅用途 |
| **投影片結構** | `投影片：標題、問題、解決方案、功能、CTA` · `4 頁` | 一開始就定好敘事脈絡同頁數 |
| **版面** | `卡片版面` · `兩欄` · `置中` · `滿版背景` | 決定每張投影片嘅內容點樣排 |
| **文字密度** | `少啲字` · `每頁一個訊息` · `項目符號` | 控制有幾多字、點樣排 |
| **背景** | `漸層背景` · `深色純色背景` · `柔和淺色背景` | 指定成份簡報嘅背景處理 |
| **強調** | `突出關鍵數字` · `標題加粗` · `每頁加一條強調色條` | 將注意力引去最重要嘅資訊 |

## 🔍 功能詳解

### 🎯 指定目標簡報

`ppt_activate_presentation` 會為成個工作階段設定一個目標，之後每次工具呼叫都會處理嗰個檔案 — 唔理 PowerPoint 入面邊個視窗喺前面。想轉目標，隨時再呼叫一次就得。

```python
ppt_activate_presentation(presentation_name="report.pptx")
# All tools now operate on report.pptx
ppt_activate_presentation(presentation_name="demo.pptx")
# Switched — all tools now operate on demo.pptx
```

啟用咗嘅簡報係成個伺服器共用一個值，而 Claude Desktop 呢類用戶端會將所有對話都經同一個伺服器行。幾個對話同時處理唔同檔案嗰陣，每次呼叫都要傳 `presentation`。佢只作用喺嗰次呼叫，唔會郁啟用咗嘅簡報，接受完整路徑、檔名，或者唔連副檔名嘅檔名。冇開嘅檔案會報錯，永遠唔會轉頭用另一個。

```python
ppt_add_textbox(params={...}, presentation="report.pptx")
# Lands in report.pptx whatever another conversation has activated
```

### 👥 其他人同時編輯緊嘅檔案（Windows）

由 SharePoint 或者 OneDrive 開嘅簡報，伺服器處理緊嗰陣，其他人都可以同時編輯。冇開自動儲存嘅話，PowerPoint 要等到儲存檔案嗰陣，先會收埋其他人已經儲存咗嘅改動，之前就會一直顯示 "Updates available"；伺服器讀寫嘅就會係舊狀態。對呢類檔案，伺服器會咁處理：

- **工具呼叫之前**，只要呢個副本冇未儲存嘅嘢，佢就會先合併其他人嘅改動，等讀取睇到嘅係而家嘅狀態。如果合併郁咗某個寫入呼叫要處理嘅投影片或者圖案，嗰個呼叫會被拒絕，乜都唔改，因為佢用嘅索引係由舊狀態嚟。
- **結果**會帶 `coauthoring`：`pending_updates`（有改動等緊；`ppt_save_presentation` 會收埋佢哋）、`merged_updates`（啱啱合併咗）、`conflict`。`ppt_open_presentation`、`ppt_activate_presentation` 同 `ppt_get_presentation_info` 一定會報告，連埋 `coauthor_count`；`ppt_list_presentations` 會逐個檔案俾出 `pending_updates`。
- **衝突**（兩邊都改咗同一個物件）會開 PowerPoint 嘅 "Resolve conflict" 對話框，物件模型答唔到佢，所以要留返俾用戶處理。整合方可以代佢答：`utils.coauthoring.set_conflict_resolver(fn)` 會登記一個函式，佢喺 COM 執行緒收到個 Presentation，答完對話框就傳返 `True`；之後結果會喺 `overwritten` 列出每張而家同呢個副本唔同嘅投影片，連埋佢喺呢度原本嘅文字。

### 📁 範本支援

自動偵測你個人嘅 PowerPoint 範本資料夾（登錄檔、OneDrive 或者預設路徑）。用 `ppt_list_templates` 睇有咩範本用，再用 `ppt_create_presentation(template_path=...)` 由任何一個範本開一份新簡報。

### 🎨 Google Material Symbols 圖示

用 `ppt_search_icons(query="...")` 喺 2,500 幾個 [Google Material Symbols](https://fonts.google.com/icons) 圖示入面搜尋，再用 `ppt_add_svg_icon` 以 SVG 插入：
- **3 種風格**：outlined、rounded、sharp
- **實心版本**：設 `filled=True`
- **佈景主題色**：`color="accent1"` 會用簡報嘅強調色
- **自動調整大小**：喺指定範圍入面保持長闊比例

### ⚡ 即時跳轉

每次寫入操作，PowerPoint 都會自動跳去目標投影片。你會即時見到改緊乜 — 唔使自己轉投影片。

### ✍️ 文字格式

- `\n` — 分段（Enter）。每段有自己嘅項目符號／縮排層級。
- `\v` — 換行（Shift+Enter）。留喺同一段入面，格式保持不變。
- 用 `ppt_format_text_range` 逐個字元設定格式
- 自動調整控制：縮細文字遷就文字框、調整圖案大小，或者由佢溢出

### 🎨 佈景主題色預設同自動生成

`ppt_set_theme_colors` 有三種模式：
- **17 個精選預設** — 符合 WCAG AA 無障礙標準嘅調色盤，分 5 類：Classic（`corporate_blue`、`executive`、`consulting`）、Design Systems（`tailwind`、`chakra`、`open_color`、`radix`）、Nature（`ocean`、`forest`、`sunset`、`sage`）、Modern（`nord_light`、`pastel_deep`、`swiss`）、Vibrant（`vivid`、`rainbow`、`neon_safe`）
- **由主色生成** — 畀一隻品牌色（`primary="#2B579A"`），就會用色彩和諧（分割互補 + 類似色）自動生成成套協調嘅調色盤
- **手動** — 逐個色位設定（`accent1`、`accent2` 等等）

幾種模式可以混合用：用一個預設做底，再改指定嘅色位。所有強調色喺白色上面都保證有 3:1 或以上嘅對比度。

### 🔍 排版檢查

`ppt_check_typography` 會偵測常見嘅排版問題，亦可以自動修正：
- **孤行** — 自動換行搞出嚟、得 1 至 3 個字元嘅單獨一行
- **軟換行之後嘅短行** — 人手換行（`\v`）嘅副作用
- **自動縮細咗嘅文字** — 俾 PowerPoint 嘅自動縮細文字功能（shrink to fit）靜雞雞壓細咗嘅文字

自動修正嘅方法包括加闊文字框同插入軟換行。

### 📐 版面檢查

`ppt_check_layout` 會量度一張投影片或者成份簡報，用數字而唔係圖片報告有咩問題，所以無論模型睇唔睇得到圖片都用得：
- **出咗投影片** — 一個圖案或者佢嘅文字超出投影片邊
- **溢出** — 文字需要嘅位多過文字框俾佢嘅
- **重疊** — 文字撞到另一個圖案或者其他文字、文字壓喺表格儲存格上面或者俾蓋喺上面嘅卡片遮住，同埋投影片加上去嘅任何嘢撞到或者橫過範本自己嘅圖形：佢嘅標誌、側邊嘅色帶、頁尾線、標題下面嘅橫線
- **對比度低** — 文字同佢後面嘅嘢對比低過佢字級嘅 WCAG 最低要求，喺漸層上面都計，喺相片上面就同相片喺佢下面嗰部分比
- **文字太迫** — 卡片上面嘅文字貼住卡片其中一邊
- **邊界太窄** — 一個圖案離投影片側邊近過投影片其他嘢所留嘅邊界，或者差唔多頂到上邊或者下邊
- **標題邊** — 標題啲字開始嘅位置同下面內文開始嘅位置差幾點，睇落似兩條差少少嘅邊
- **冇對齊** — 本來要對齊、但相差幾點嘅邊
- **間距唔均** — 一列或者一欄同類圖案之間嘅距離唔一樣
- **大小唔一** — 一列入面同類圖案唔一樣高，或者一欄入面唔一樣闊，同埋一列入面有一張卡片闊咗少少
- **範例文字** — 範本或者草稿留低嘅 lorem ipsum、"Your title here"、"[Company name]" 或者 "XX%"，同埋一個圖表仲係用緊 PowerPoint 新增圖表時放入去嘅資料
- **拉變形嘅圖片** — 圖片或者標誌畫出嚟嘅比例同原圖唔同；修正方法係改返原本比例，或者用 `ppt_crop_picture crop_fit` 將圖片裁剪到啱個框
- **字太細** — 細過 10 pt 嘅文字，一投影出嚟就睇唔清；PowerPoint 縮細咗嚟遷就文字框嘅文字，會按佢實際畫出嚟嘅大小計
- **圖片模糊** — 圖片畫得大過佢啲像素撐得起嘅大小
- **圖表** — 資料標籤互相撞埋，或者圖例或標題壓喺繪圖區上面。只限 Windows：Mac 版 PowerPoint 冇圖表物件俾人讀
- **替代文字** — 螢幕閱讀器描述唔到嘅圖片、圖表或者 SmartArt 圖形。`ppt_update_shape alt_text` 可以設定，`ppt_add_svg_icon alt_text` 就喺擺圖示嗰陣順便加；喺 Mac 兩樣都要 VBA 增益集，冇嘅話替代文字就要人手設
- **字型** — 文字用咗呢部電腦冇嘅字型，PowerPoint 會用另一隻字型頂住；同埋希伯來文或者阿拉伯文用咗唔係指定嘅字型畫出嚟
- **由右至左文字** — 喺希伯來文或者阿拉伯文投影片上面，一行淨係得數字嘅文字（例如 "1948–1967"），PowerPoint 會由左至右畫，讀者就會倒轉嚟讀；同埋其他程式寫嘅檔案入面由左至右嘅段落。`ppt_set_paragraph_format direction='rtl'` 會設定段落方向，並保持佢靠邊嗰邊不變
- **空嘅預留位置**；成份簡報方面，仲有逐張投影片大小、位置、對齊、粗幼、字體或者顏色都唔同嘅**標題**，或者喺一般大小寫嘅標題之間用晒大楷嘅標題，同成份簡報其他內文差一兩個字級嘅**內文**，同埋**冇標題**或者**同另一張標題一樣**嘅投影片，因為螢幕閱讀器同大綱都分唔到佢哋。靠右對齊嘅標題（例如希伯來文或者阿拉伯文簡報）會按右邊嚟比較，而用咗一個冇其他投影片用嘅版面配置嘅標題，就按佢版面配置所擺嘅位置嚟要求

群組同 SmartArt 圖形入面嘅圖案，會檢查佢哋文字講咩同點樣設定：溢出、對比度、範例文字、字型、方向同大小。

投影片係按播放投影片時畫出嚟嘅樣嚟判斷。逐行出現動畫喺同一個位置逐行顯示嘅文字唔算重疊，有移動路徑嘅圖案按佢去到嘅位置判斷，拖咗出投影片嘅聲音圖示當係刻意收埋，喺 Morph 轉場旁邊、擺喺投影片外面等緊嘅圖案就由佢留喺度。隱藏投影片上面嘅問題會講明佢係隱藏咗。

每個問題都會講出係邊啲圖案、點樣修正，附埋工具呼叫同佢嘅值。修正會保持成張投影片協調，而唔只係消除個問題：卡片會連埋佢嘅內距同同一列其他卡片一齊變大，拉返入投影片嘅圖案會保持投影片嘅邊界。新增、複製、移動、調整大小、對齊、分佈或者改文字嘅工具，同埋填預留位置嘅工具，都會檢查佢哋掂過嘅圖案，喺自己結果嘅 `layout_issues` 下面報告問題，所以邊個呼叫搞出嚟嘅問題，就由嗰個呼叫捉到。換新嘅投影片背景，或者喺文字下面換新嘅填滿，會報告佢令邊啲文字難讀；成份簡報嘅改動，例如佈景主題、佈景主題色、字型或者投影片大小，會報告佢整壞咗啲咩之前冇壞嘅嘢。

每項檢查都要讀返張投影片，所以每次寫入都會慢少少，喺 Mac 慢多啲。想淨係留俾 `ppt_check_layout` 檢查，就喺伺服器嘅 `env` 設 `PPT_LAYOUT_CHECKS=off`；咁伺服器嘅指示就會叫模型每做幾個改動就行一次。接受嘅值係 `on`（預設）同 `off`；其他值會被忽略並發出警告，檢查照開。成份簡報嘅改動（佈景主題、佈景主題色、字型、預設字型、投影片大小）會喺之前同之後讀晒每張投影片。簡報超過 300 個圖案嘅話，前後都唔會讀，因為咁會耐過個改動本身，並會喺 `layout_check_skipped` 講明，留返俾 `ppt_check_layout`。段落格式、項目符號、圖片裁剪同格式、組成群組、SmartArt、圖表資料、線條、刪除表格列同欄、分割儲存格同複製投影片，都係咁樣檢查。複製去另一份開咗嘅簡報嘅投影片就唔會：檢查只會讀伺服器處理緊嗰份簡報。

如果簡報係由範本整出嚟，範本都係檢查嘅一部分。佢嘅投影片母片同版面配置畫嘅圖形都會讀，所以大到蓋住標誌嘅圖表、或者壓住機密聲明線嘅註腳都會報告；而範本設計好嘅嘢就當係刻意嘅：仲用緊佈景主題顏色嘅預留位置，或者標題說明版面配置自己較細嘅標題，都唔會要求同其他一樣；用兩套設計嘅簡報，每套設計嘅標題只會同同一套嘅比較。用 `ppt_set_theme_colors` 設定嘅佈景主題色係呼叫者自己揀嘅，所以嗰個呼叫連用緊呢啲顏色嘅預留位置都會判斷；一旦佈景主題自己嘅文字顏色喺佢背景上面唔再睇得清，之後每次檢查都會咁做。Mac 版 PowerPoint 開放母片嘅圖形，但唔開放版面配置自己嘅圖形，亦唔開放群組入面有咩，所以喺 Mac，版面配置嘅圖形、佢標題嘅位置、佈景主題嘅字型同群組入面嘅文字，會由簡報儲存咗嘅檔案讀，前提係個檔案同螢幕上面嘅內容一致。載入咗增益集嘅話，群組入面嘅圖案仲會經佢讀，包括畫喺邊同文字點樣設定，所以就算簡報未儲存，群組入面文字溢出框都會報告。未儲存、或者儲存之後改過嘅簡報，就會經佢嘅預留位置推斷版面配置嘅設計。

### 📚 技能：伺服器附帶嘅指南

伺服器附帶兩個 [Agent Skills](https://agentskills.io)，教模型用好佢，整出值得一睇嘅投影片：

| 技能 | 教咩 |
|---|---|
| `slide-design` | 一個頁面框架（短標題、用一句導語講出訊息、一個證明佢嘅物件區），淺灰頁面上面用一隻強調色，扁平卡片，標籤簡短嘅圖解，日文用字同標點，同埋令投影片睇落似 AI 整嘅習慣。附十四個內容模式、結構頁，同埋圖表同表格，全部有座標 |
| `deck-storytelling` | 整簡報之前先規劃：需求簡介，銷售簡報、提案、報告、研討會、公司介紹或者白皮書嘅頁面次序，每頁一個訊息，一份要先傾掂嘅大綱，講者備忘稿 |

佢哋會用用戶端讀得到嘅方式送到用戶端：
- **作為用戶端自己嘅技能。** 支援 MCP Skills 擴充（`io.modelcontextprotocol/skills`，協定修訂版 2026-07-28）嘅用戶端，會將佢哋列做 `powerpoint:slide-design` 等等，遇到需要嘅任務就載入。Claude Code 2.1.331 或以上就係咁，喺終端機、IDE 同桌面 app 嘅 Code 分頁都得。伺服器要 mcp 2.x 先做到，`uvx ppt-mcp` 會裝；用 mcp 1.x 嘅話，下面兩個方法照樣用得。
- **作為資源**，即係 `skill://<name>/SKILL.md` 同佢連去嘅檔案，俾讀 MCP 資源嘅用戶端用。
- **經工具 `ppt_read_skill`**，俾任何其他用戶端用，包括 Claude Desktop 嘅對話：唔畀參數就列出技能，畀 `name` 就傳返一個技能，畀 `name` 同 `file` 就傳返佢其中一份參考資料。伺服器嘅指示會叫模型用佢。

一個都唔想提供，就喺伺服器嘅 `env` 設 `PPT_SKILLS=off`。咁用戶端就唔會收到任何技能、`skill://` 資源或者 `ppt_read_skill`，伺服器嘅指示亦會拎走跟技能一齊嚟嘅設計建議，等模型照你自己嘅方式整簡報。接受嘅值係 `on`（預設）同 `off`；其他值會被忽略並發出警告，技能照開。

```json
"env": { "PPT_SKILLS": "off" }
```

## ⚙️ 進階設定

### 處理 PowerPoint 嘅強制回應對話框

PowerPoint 開住強制回應對話框嗰陣（例如 SmartArt 版面配置選擇器、儲存對話框、插入對話框），COM 呼叫會傳返 `RPC_E_CALL_REJECTED`。MCP 伺服器會**自動重試最多 15 秒**（重試 5 次 × 3 秒），所以就算有對話框卡住 PowerPoint，伺服器都會保持連線、繼續有回應。

**自動閂對話框（要自己開）：** 預設伺服器會等你自己閂咗個對話框。想伺服器喺第一次重試嗰陣自動送 ESC — 唔使人手就閂咗個對話框 — 就設 `PPT_AUTO_DISMISS_DIALOG=true`：

```json
{
  "mcpServers": {
    "powerpoint": {
      "command": "uvx",
      "args": ["ppt-mcp"],
      "env": {
        "PPT_AUTO_DISMISS_DIALOG": "true"
      }
    }
  }
}
```

ESC 只會取消，唔會確認任何嘢，所以冇破壞性嘅副作用。喺冇人喺度閂對話框嘅自動化流程入面特別有用。

### 由伺服器啟動嘅 PowerPoint

如果有工具需要 PowerPoint（`ppt_create_presentation`、`ppt_open_presentation`、`ppt_connect`）但冇 PowerPoint 行緊，伺服器會幫你開。喺 macOS 佢會喺背景啟動，唔會搶走你用緊嗰個 app 嘅前景。

如果閂咗一份簡報之後，伺服器啟動嘅 PowerPoint 入面一份簡報都冇，`ppt_close_presentation` 會連 PowerPoint 都一齊結束，並會講明（`powerpoint_quit`）。你自己開嘅 PowerPoint 永遠唔會被結束，仲有簡報開住嘅都唔會（喺 Windows，或者有檔案喺保護檢視開住）。傳 `keep_powerpoint_open=true` 就可以保持佢行住，例如想即刻開另一份簡報。直到有工具再啟動 PowerPoint 之前，需要 PowerPoint 嘅工具會回應話 PowerPoint 冇行緊，而唔係報告一個空清單。喺 Windows，喺保護檢視開住嘅檔案會由 `ppt_list_presentations` 列喺 `protected_view` 下面，`ppt_close_presentation` 可以按名閂咗佢，唔會儲存。

### 同模型喺同一份簡報入面做嘢

每次寫入都會將簡報個視窗移去佢處理緊嘅投影片，等你見到模型做緊邊度。想同時自己喺份簡報入面做嘢，而個視窗又唔會跳去其他投影片，就喺伺服器嘅 `env` 設 `PPT_FOLLOW_EDITS=off`。改動照樣會寫入；只係個視窗會留喺你擺低嘅位置。叫 `ppt_goto_slide` 嘅話佢照樣會移。接受嘅值係 `on`（預設）同 `off`；其他值會被忽略並發出警告。你喺文字框打緊字嗰陣，PowerPoint 可能會將模型嘅呼叫卡住一陣，而復原（Ctrl+Z）係共用嘅，所以可能會復原咗模型最後嗰個改動。

```json
"env": { "PPT_FOLLOW_EDITS": "off" }
```

### 喺封鎖咗圖示網站嘅網絡用圖示

`ppt_search_icons` 由 `fonts.google.com` 讀圖示清單，`ppt_add_svg_icon` 由 `cdn.jsdelivr.net` 下載圖示。每次下載（包括用 URL 加嘅圖片）15 秒之後都會放棄，並講明連唔到邊個主機。有三個設定可以改：

| 設定 | 預設 | 作用 |
|---|---|---|
| `PPT_ICON_BASE_URL` | `https://cdn.jsdelivr.net/npm/@material-symbols/svg-400@0.31.3` | 圖示嘅來源。任何同個套件結構一樣（`<base>/outlined/home.svg`）嘅地址都得：例如鏡像 `https://unpkg.com/@material-symbols/svg-400@0.31.3`，或者套件嘅本機副本 `file:///path/to/svg-400`。 |
| `PPT_ICON_METADATA_URL` | `https://fonts.google.com/metadata/icons` | 圖示清單嘅來源。將嗰頁儲存一次，再指去個副本，寫做 `file:///path/to/icons.json`。 |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | 等伺服器回應幾多秒。唔係正數嘅值會被忽略（用 15）。 |

```json
{
  "mcpServers": {
    "powerpoint": {
      "command": "uvx",
      "args": ["ppt-mcp"],
      "env": {
        "PPT_ICON_BASE_URL": "https://unpkg.com/@material-symbols/svg-400@0.31.3"
      }
    }
  }
}
```

### 工具清單：目錄模式

用戶端每次發出請求，都會連埋佢列出嘅每個工具嘅說明一齊送出，而呢個伺服器嘅工具加埋大約有 112k 個 token，未開始做嘢已經用咗 128k 或者 200k 窗口好大部分。伺服器預設改為只列三個工具，大約 700 個 token，模型經佢哋去用其餘嘅工具：

| 工具 | 作用 |
|---|---|
| `ppt_describe` | 唔畀名就傳返所有工具嘅清單，每個一行。畀名就傳返嗰啲工具嘅完整說明同參數。 |
| `ppt_run` | 執行一個工具：`{"tool": "ppt_add_textbox", "params": {...}}`。 |
| `ppt_run_steps` | 一次呼叫入面按次序執行幾個工具。後面嘅步驟可以用前面步驟嘅回應：`"$prev.shape_name"` 係上一步嘅 `shape_name`，`"$2.shape_name"` 係第二步嘅。第一個失敗嘅步驟會結束成個流程並講明原因，附埋 `resume_from`：修正咗嗰一步，將同樣嘅步驟連埋設做佢嘅 `start_from` 再送一次，已經完成咗嘅步驟就唔會行多次。步驟掂過嘅圖案會喺所有步驟之後檢查一次，問題會喺回應自己嘅 `layout_issues` 入面。大部分步驟共用嘅參數，例如 `slide_index` 或者 `font_name`，可以喺 `defaults` 寫一次：工具接受嗰個參數嘅步驟都會用到，除非步驟自己畀咗。 |

啲工具本身完全一樣，參數、檢查同回應都一樣，`presentation` 亦係同樣咁傳。模型第一次用一個工具之前會先問 `ppt_describe`，即係多一次呼叫。用 Claude Code 整同一份 12 頁簡報，目錄模式下 context 最高去到 136k 個 token，列晒所有工具就係 206k，成次執行嘅費用少咗三分之一。

目錄模式犧牲咗嘅，係喺用戶端逐個工具控制嘅能力：按名批准或者封鎖某個工具，同埋工具嘅唯讀提示，只會作用喺上面三個工具，而唔係每個工具。靠呢種控制嘅用戶端，可以喺伺服器嘅 `env` 設 `PPT_TOOL_MODE=full`，咁每個工具都會用自己個名列出，好似下面咁；預設係 `PPT_TOOL_MODE=catalog`。`catalog` 同 `full` 以外嘅值會被忽略並發出警告，照用目錄模式。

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

## 🍎 macOS 支援

**有 VBA 增益集（預設開）嘅話，macOS 上面有 3 個工具會拒絕執行；冇嘅話就有 <!--mac-refusals-->11<!--/mac-refusals--> 個。其餘全部用得。** 呢 <!--mac-refusals-->11<!--/mac-refusals--> 個工具嘅名喺
[MACOS_PORT.md](../MACOS_PORT.md) 第 6.1 節逐個列出，有測試確保張清單準確。

同一套工具、同一套參數、同一樣嘅回應。唔同嘅地方係 Mac 版 PowerPoint 嘅 script 字典掂得到啲咩；掂唔到嘅，工具會直接話你知，而唔係做出意料之外嘅嘢。

**Mac 版 PowerPoint 嘅 VBA 掂得更遠。** 伺服器會將一個細小嘅增益集 `ppt-mcp-bridge` 載入 PowerPoint，script 字典冇得講嘅嘢，就經佢行 Windows 嘅程式碼：標籤、`ppt_select_shapes`、`ppt_set_table_style`、移除同複製單一個動畫、手繪節點嘅編輯類型、圖表嘅格式、座標軸、數列、類型同資料工具（資料經圖表嘅 Excel 活頁簿處理，會喺 Excel 開一陣，同 Windows 一樣）、手繪節點工具同組成群組、群組入面嘅文字、按名搵範本嘅版面配置、再製同複製投影片、編輯 SmartArt（佢嘅文字、節點、顏色同樣式），同埋 Mac 本來會拒絕嘅參數（螢幕提示、喺指定位置加表格列或者欄、由另一個圖案觸發嘅點擊、倒影大小、文字嘅光暈、陰影同倒影、壓縮文字以適合、音量、靜音、修剪同淡入淡出、圖表樣式同圖例同標題嘅位置）。呢啲都係原地修改圖案，所以佢會保留動畫，亦唔會掂剪貼簿。增益集只係轉交呢啲呼叫；佢嘅原始碼喺 `src/backend/vba`。PowerPoint 載入佢唔會彈提示，一直保留到 PowerPoint 結束；檔案嘅一個副本會留喺 PowerPoint 自己嘅資料夾。載入咗嗰陣，其他獲准控制 PowerPoint 嘅程式都可以呼叫佢，但只限 PowerPoint 嘅物件模型入面，而且佢會拒絕行巨集、結束 PowerPoint 或者掂其他增益集。如果載入唔到，例如原則閂咗巨集，工具就會照下面講嘅方式運作。macOS 可能會問行伺服器嘅 app 可唔可以存取其他 app 嘅資料；揀容許，因為增益集係經 PowerPoint 嘅資料夾回應。未回應或者拒絕咗嘅話，工具會等兩秒，然後照下面講嘅方式運作。佢預設係開；喺伺服器嘅 `env` 設 `PPT_MAC_VBA=off` 就會閂咗佢。咁本來由增益集處理嘅呼叫，會喺 `hint` 或者 `warnings` 講明，同載入唔到增益集嗰陣一樣。

macOS 上面用唔到：

- **`ppt_execute_mso`**；冇增益集嘅話，仲有**手繪節點嘅編輯類型**（改為移動節點嘅控點）、**標籤、`ppt_select_shapes`、`ppt_set_table_style` 同移除單一個動畫**（清除成張投影片嘅動畫就得）。字典入面冇嘢掂得到佢哋。

細啲嘅分別：

- **工具要一個接一個咁呼叫，唔好喺同一輪呼叫幾個。** 每次只有一個請求去到 PowerPoint，其餘嘅會喺後面排隊，按到達次序出嚟。等得太耐嘅呼叫會被收回並講明，乜都冇改。
- 冇增益集嘅話，有幾個工具接受一啲喺 Mac 冇對應嘅參數，例如超連結嘅螢幕提示。呢啲會拒絕並講明係邊個參數，拎走佢再試就得。
- **影片同音訊一律嵌入，唔會連結**，八個播放設定入面只有循環播放同隱藏影格存在；有增益集嘅話仲有音量、靜音、修剪同淡入淡出。已經有動畫嘅投影片會拒絕隱藏影格，因為寫入佢會改寫啲動畫。
- 匯出會先放喺 PowerPoint 自己嘅容器，再搬出嚟，因為個應用程式喺沙盒入面，唔可以寫入任意資料夾。
- **冇增益集嘅話，範本自己嘅版面配置係按名喺簡報儲存咗嘅檔案入面搵**，所以叫 `ppt_add_slide` 按名用一個版面配置之前，要先儲存新簡報。Mac 版 PowerPoint 唔會將版面配置嘅名話俾 script 知，所以張投影片會連佢嘅版面配置一齊貼入去，大約要一秒。有增益集嘅話，版面配置喺開住嘅簡報度搵，儲存咗與否都得。
- 投影片圖片係由 PDF 畫出嚟，而唔係匯出做 PNG。兩個平台嘅預覽都係每點 2 像素。
- 自動化權限屬於啟動伺服器嗰個應用程式，所以喺另一個終端機或者編輯器行，會再彈一次提示。
- 早啲儲存簡報，每停一停都儲存一次。咁做冇成本，而且曾經見過 script 背後彈出沙盒提示嗰陣，PowerPoint 閂晒所有開住嘅文件然後結束（[#191](https://github.com/ykuwai/ppt-mcp/issues/191)）。
- **加圖表要經剪貼簿**，冇增益集嘅話，其他圖表工具、手繪路徑同組成群組都係。操作會暫時佔用剪貼簿，之後放返原本嘅內容。佢哋就係咁樣去掂一本冇得講佢哋嘅字典。Mac 版 PowerPoint 會貼去前面嗰個視窗，所以開住兩份簡報嘅話，呢啲工具會處理前面嗰份；如果要處理另一份，工具會講明並乜都唔改，`ppt_activate_presentation` 會將佢擺上前。
- **冇增益集嘅話，改現有嘅圖表或者路徑會重新建立個圖案**；有增益集嘅話，設定泡泡圖嘅大小都仲係咁。工具會複製個圖案、改寫，再貼返，然後刪除原本嗰個。名、位置同圖層次序會保留；圖案上面嘅動畫就唔會，結果會講明冇咗幾多個。冇增益集嘅話，有幾個要靠圖表畫出嚟嘅大小嘅格式參數（`chart_style`、圖例同標題嘅座標、8 個方向嘅圖例預設）會按名拒絕。
- **群組入面嘅文字**用成員嘅名，或者佢嘅路徑（`"Group 4/TextBox 3"`），經 `ppt_set_text`（成段文字，或者一行入面嘅一部分）同 `ppt_format_text` 去掂。有增益集嘅話會原地編輯成員。冇嘅話就會複製成個群組、改寫成員再貼返：成員會保留名，群組就會冇咗動畫，同上面一樣。
- 圖示插入之前會用 `sips` 點陣化，因為 Mac 版 PowerPoint 讀唔到 SVG。呢個要 macOS 13 或以上；舊啲嘅系統會收到講明原因嘅拒絕，而唔係一個空白框。

## 🧩 姊妹項目

PowerPoint MCP 係三個姊妹項目之一，佢哋等 AI agent 可以用你自己部電腦上面開緊嘅 Office 應用程式。三個嘅做法一樣：操作你桌面上真正開緊嘅 app（Windows 經 COM，macOS 經 Apple Events），兩個平台都用得，仲會用目錄模式列出工具。三個一齊用，成套 Office 都搞掂：

| 項目 | 應用程式 | 安裝 | 維護者 |
|---|---|---|---|
| **ppt-mcp**（呢個項目） | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

例如一個 agent 可以由 Word 報告讀出啲數字，喺 PowerPoint 整成簡報，再喺 Outlook 留低一封夾附住份簡報嘅草稿。

## 🤝 參與貢獻

歡迎開 pull request。請以 `develop` 為基礎，每個一個主題，附埋測試；其餘嘅喺 [CONTRIBUTING.md](../CONTRIBUTING.md)。

## 📄 授權

MIT

## 🙏 鳴謝

- [@AlonSoko](https://github.com/AlonSoko) — 主要貢獻者之一，提交咗幾十個 pull request
- [FastMCP](https://github.com/jlowin/fastmcp) — Pythonic 嘅 MCP 伺服器框架
- [pywin32](https://github.com/mhammond/pywin32) — Windows COM 自動化
- [appscript](https://github.com/hhas/appscript) — macOS Apple Event 橋接
- [Model Context Protocol](https://modelcontextprotocol.io/) — 由 Anthropic 開發
