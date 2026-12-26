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

呢個係一個 MCP（Model Context Protocol）伺服器，等 AI agent 可以完全控制一個開緊嘅 Microsoft PowerPoint：喺 Windows 透過 COM，喺 macOS 透過 Apple Events。佢同 python-pptx 呢類處理檔案嘅程式庫唔同，係直接同一個行緊嘅 PowerPoint 應用程式打交道。

## 🎬 示範

一個 agent 喺開緊嘅 PowerPoint 視窗入面整一份簡報（15 倍速）：

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ 主要功能

- **即時操作** — 直接操作你打開咗嘅 PowerPoint。改動即刻喺畫面出現，視窗亦會跟住每次編輯
- **覆蓋廣** — 投影片、圖案、文字、表格、圖表、動畫、SmartArt、媒體、自由形狀等等
- **鎖定目標檔案** — 代理揀定一份簡報之後，無論邊個視窗喺前面，所有改動都會落喺嗰份
- **圖示** — 2,500 幾個 [Google Material Symbols](https://fonts.google.com/icons) 圖示，用佈景主題嘅顏色插入
- **佈景主題顏色** — 圖案同文字用佈景主題嘅顏色，換佈景主題或者配色預設就成份簡報一齊轉色
- **自己檢查成果** — 每次改動之後伺服器會量度投影片，報告文字爆框或者重疊、對比度唔夠、圖案冇對齊等問題，連埋點樣修正
- **附設計指南** — 兩份指南教模型規劃簡報同整出清爽嘅投影片
- **Windows 同 macOS** — 兩邊工具一樣。Mac 版 PowerPoint 做唔到嘅嘢，工具會直接講

## 📋 系統要求

- Windows 11，或者用 Apple 晶片或 Intel 嘅 macOS
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

喺 macOS，第一次呼叫工具嗰陣，系統會叫你容許啟動伺服器嘅 app（終端機、編輯器或者 Claude）控制 PowerPoint。圖片、圖示、範本同匯出仲要俾嗰個 app「全磁碟取用權限」。同 Windows 有咩唔同，睇 [macOS 支援](#-macos-支援)。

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

### 離線使用

如果部電腦冇網絡或者冇 uv，可以喺[發佈頁面](https://github.com/ykuwai/ppt-mcp/releases)下載啱用嘅離線套件：Windows x64、Windows on ARM 或者 macOS（Apple Silicon）。入面有齊 Python、伺服器同埋所需嘅一切，安裝步驟喺套件入面嘅 `README.txt`。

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

## 📚 技能

伺服器附帶兩份俾模型嘅指南。`slide-design` 講版面、顏色、卡片、圖解同圖表，`deck-storytelling` 講動手之前點樣規劃簡報。支援 MCP 技能嘅客戶端（例如 Claude Code 2.1.331 或以上）會當自己嘅技能載入，其他客戶端就經伺服器讀。設定 `PPT_SKILLS=off` 就唔提供。

## ⚙️ 進階設定

喺伺服器嘅 `env` 設定。

| 設定 | 預設值 | 作用 |
|---|---|---|
| `PPT_TOOL_MODE` | `catalog` | `catalog` 只列出三個可以用到其他所有工具嘅工具（`ppt_describe`、`ppt_run`、`ppt_run_steps`），慳返好多上下文。`full` 逐個工具用名列出，啱逐個批准或者封鎖工具嘅客戶端 |
| `PPT_FOLLOW_EDITS` | `on` | `off` 嘅話模型編輯期間視窗唔會郁，你可以喺同一份簡報一齊做嘢 |
| `PPT_LAYOUT_CHECKS` | `on` | `off` 嘅話唔做每次改動後嘅檢查，編輯快啲 |
| `PPT_SKILLS` | `on` | `off` 嘅話唔提供設計指南 |
| `PPT_AUTO_DISMISS_DIALOG` | `false` | `true` 嘅話直接閂咗 PowerPoint 入面開住嘅對話框，唔使等你 |
| `PPT_MAC_VBA` | `on` | `off` 嘅話喺 macOS 唔載入增益集 |
| `PPT_ICON_BASE_URL` | jsDelivr | 圖示從邊度下載，例如鏡像，或者喺封鎖圖示網站嘅網絡用本機副本（`file:///...`） |
| `PPT_ICON_METADATA_URL` | Google Fonts | 圖示清單從邊度嚟。用儲存咗嘅副本都得 |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | 等下載嘅秒數 |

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

喺 macOS 都用得同一套工具，只係 Mac 版 PowerPoint 掂唔到嘅地方有少少限制。伺服器會將一個細細嘅 VBA 增益集載入 PowerPoint，補返大部分缺口。有佢嘅話只有 3 個工具用唔到，冇佢就係 <!--mac-refusals-->11<!--/mac-refusals--> 個。呢啲工具同其他分別睇 [MACOS_PORT.md](https://github.com/ykuwai/ppt-mcp/blob/main/MACOS_PORT.md)。

- 逐個呼叫工具，唔好同一時間叫幾個
- 有啲圖表同圖案嘅編輯會借用剪貼簿一陣，之後放返原本嘅內容
- 記得經常儲存簡報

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

<sub>呢個唔係 Microsoft 嘅產品。Microsoft、PowerPoint、Microsoft 365 同 Office 係 Microsoft 集團嘅商標，喺度出現只係用嚟講明呢個項目配合邊啲軟件。</sub>
