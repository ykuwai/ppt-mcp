<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.svg" alt="PowerPoint MCP" width="480">
</p>

<p align="center">
  <a href="../README.md">English (en)</a> · <a href="README.ja.md">日本語 (ja)</a> · <strong>简体中文 (zh-CN)</strong> · <a href="README.yue.md">粵語 (yue)</a> · <a href="README.es.md">Español (es)</a> · <a href="README.pt-BR.md">Português (pt-BR)</a> · <a href="README.fr.md">Français (fr)</a> · <a href="README.it.md">Italiano (it)</a> · <a href="README.de.md">Deutsch (de)</a> · <a href="README.ru.md">Русский (ru)</a> · <a href="README.he.md">עברית (he)</a> · <a href="README.ar.md">العربية (ar)</a>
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
  <strong>在 Windows 和 macOS 上实时控制 PowerPoint —<br>为 AI 智能体和开发者打造、提供 <!--tools-->160<!--/tools--> 个工具的 MCP 服务器。</strong>
</p>

<p align="center">
  🧩 面向 Office 应用的三个姊妹项目之一： <strong>PowerPoint</strong> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

这是一个 MCP（Model Context Protocol）服务器，让 AI 智能体能够完全控制正在运行的 Microsoft PowerPoint：在 Windows 上通过 COM，在 macOS 上通过 Apple Events。与 python-pptx 这类基于文件的库不同，它直接与运行中的 PowerPoint 应用程序交互。

## 🎬 演示

智能体在打开的 PowerPoint 窗口中制作演示文稿（15 倍速）：

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ 主要特性

- **实时控制** — 直接操作你打开的 PowerPoint。修改会立即显示在屏幕上，窗口也会跟随每次编辑
- **覆盖广泛** — 幻灯片、形状、文本、表格、图表、动画、SmartArt、媒体、任意多边形等
- **锁定目标文件** — 代理选定一个演示文稿后，无论哪个窗口在前，所有修改都落在它上面
- **图标** — 2,500 多个 [Google Material Symbols](https://fonts.google.com/icons) 图标，按主题颜色插入
- **主题颜色** — 形状和文字使用主题颜色，换主题或配色预设即可为整套幻灯片重新着色
- **自行检查结果** — 每次修改后服务器会测量幻灯片，报告文字溢出或重叠、对比度不足、形状未对齐等问题，并给出修复方法
- **附带设计指南** — 两份指南教模型规划演示文稿、做出整洁的幻灯片
- **Windows 和 macOS** — 两边工具相同。Mac 版 PowerPoint 做不到的事，工具会直接说明

## 📋 环境要求

- Windows 11，或搭载 Apple Silicon / Intel 芯片的 macOS
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

在 macOS 上，第一次调用工具时，系统会请你允许启动服务器的应用（终端、编辑器或 Claude）控制 PowerPoint。图片、图标、模板和导出还需要为该应用开启完全磁盘访问权限。差异请参阅 [macOS 支持](#-macos-支持)。

## 🚀 快速开始

标准配置 — 适用于 Claude Desktop、Cursor、`.mcp.json` 以及大多数其他 MCP 客户端：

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

**用户级**（所有项目可用）
```bash
claude mcp add --scope user powerpoint uvx ppt-mcp
```

**项目级**（保存在 `.mcp.json` 中，可与团队共享）
```bash
claude mcp add --scope project powerpoint uvx ppt-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ppt-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJwcHQtbWNwIl19)

也可以手动把上面的标准配置加到 `~/.cursor/mcp.json` 中。

### Claude Desktop

用上面的标准配置编辑 `%APPDATA%\Claude\claude_desktop_config.json`。

### Codex

编辑 `~/.codex/config.toml`：

```toml
[mcp_servers.ppt-mcp]
command = "uvx"
args = ["ppt-mcp"]
```

也可以在 `.codex/config.json` 中使用上面的标准 JSON 配置。

### VS Code

```bash
code --add-mcp '{"name":"powerpoint","command":"uvx","args":["ppt-mcp"]}'
```

### 离线使用

如果电脑无法联网或没有 uv，请从[发布页面](https://github.com/ykuwai/ppt-mcp/releases)下载对应的离线包：Windows x64、Windows on ARM 或 macOS（Apple Silicon）。其中包含 Python、服务器及其所需的一切，安装步骤见包内的 `README.txt`。

### 从源码运行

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

## 🛠️ 工具类别

全部工具按类别列在 [TOOLS.md](../TOOLS.md)（英文）中。

## 💡 提示词示例

用平常的话描述你想要什么就行，不需要写代码。

---

**简单** — 只给主题

> *“为一款名叫 Flowly 的效率应用做一份 3 页的介绍演示文稿。”*

<details>
<summary>查看幻灯片</summary>
<br>
<img src="../assets/examples/example1/Slide1.png" width="640">
<img src="../assets/examples/example1/Slide2.png" width="640">
<img src="../assets/examples/example1/Slide3.png" width="640">
</details>

---

**指定风格** — 主题 + 视觉风格

> *“做一份 4 页的演示文稿，讲异步工作的好处。深海军蓝风格，每个好处配一个图标。”*

<details>
<summary>查看幻灯片</summary>
<br>
<img src="../assets/examples/example2/Slide1.png" width="640">
<img src="../assets/examples/example2/Slide2.png" width="640">
<img src="../assets/examples/example2/Slide3.png" width="640">
<img src="../assets/examples/example2/Slide4.png" width="640">
</details>

---

**详细** — 主题 + 设计意图 + 幻灯片结构

> *“为一款名叫 NoteAI 的 AI 笔记应用做一份 5 页的路演稿。白色背景，青绿色强调色。幻灯片依次为：标题、问题、解决方案、带图标的功能介绍、结尾。”*

<details>
<summary>查看幻灯片</summary>
<br>
<img src="../assets/examples/example3/Slide1.png" width="640">
<img src="../assets/examples/example3/Slide2.png" width="640">
<img src="../assets/examples/example3/Slide3.png" width="640">
<img src="../assets/examples/example3/Slide4.png" width="640">
<img src="../assets/examples/example3/Slide5.png" width="640">
</details>

---

**能让效果更好的设计关键词：**

| 方面 | 关键词 / 说法 | 作用 |
|---|---|---|
| **图标** | `加上图标` · `每个要点配一个图标` · `全篇使用图标` | 搜索 Google Material Symbols，自动放置清晰的 SVG 图标 |
| **配色** | `深海军蓝` · `白色背景` · `单色` · `浅灰色` | 设定整体调色板和氛围 |
| **强调色** | `青绿色强调` · `蓝色强调` · `品牌色 #2563EB` | 为标题、图标和形状指定一种突出颜色 |
| **风格基调** | `现代简约` · `大胆鲜明` · `简洁专业` · `活泼` | 表明整体的视觉个性 |
| **演示文稿类型** | `路演稿` · `投资人演示` · `工作坊幻灯片` · `进度汇报` | 让版式和内容密度贴合用途 |
| **幻灯片结构** | `幻灯片：标题、问题、解决方案、功能、行动号召` · `4 页` | 事先确定叙事脉络和页数 |
| **版式** | `卡片式布局` · `两栏` · `居中` · `全出血背景` | 决定每页内容如何排布 |
| **文字密度** | `尽量少的文字` · `每页一个要点` · `项目符号` | 控制文字的多少和呈现方式 |
| **背景** | `渐变背景` · `纯深色背景` · `柔和的浅色背景` | 指定各页背景的处理方式 |
| **强调** | `突出关键数字` · `标题加粗` · `每页加一条强调色条` | 把注意力引向最重要的信息 |

## 📚 技能

服务器附带两份给模型的指南。`slide-design` 讲页面布局、颜色、卡片、图示和图表，`deck-storytelling` 讲动手之前如何规划演示文稿。支持 MCP 技能的客户端（如 Claude Code 2.1.331 及以上）会把它们作为自己的技能加载，其他客户端则通过服务器读取。设置 `PPT_SKILLS=off` 可不提供它们。

## ⚙️ 高级配置

在服务器的 `env` 中设置。

| 设置 | 默认值 | 作用 |
|---|---|---|
| `PPT_TOOL_MODE` | `catalog` | `catalog` 只列出三个可调用其余所有工具的工具（`ppt_describe`、`ppt_run`、`ppt_run_steps`），可节省大量上下文。`full` 按名称列出每个工具，适合逐个批准或禁止工具的客户端 |
| `PPT_FOLLOW_EDITS` | `on` | `off` 时模型编辑期间窗口保持不动，你可以在同一份演示文稿里同时工作 |
| `PPT_LAYOUT_CHECKS` | `on` | `off` 时跳过每次修改后的检查，编辑更快 |
| `PPT_SKILLS` | `on` | `off` 时不提供设计指南 |
| `PPT_AUTO_DISMISS_DIALOG` | `false` | `true` 时直接关闭 PowerPoint 中打开的对话框，不等你处理 |
| `PPT_MAC_VBA` | `on` | `off` 时在 macOS 上不加载加载项 |
| `PPT_ICON_BASE_URL` | jsDelivr | 图标的下载来源，例如镜像，或在屏蔽图标网站的网络中使用本地副本（`file:///...`） |
| `PPT_ICON_METADATA_URL` | Google Fonts | 图标列表的来源。也可以用保存下来的副本 |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | 等待下载的秒数 |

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

## 🍎 macOS 支持

在 macOS 上可以使用相同的工具，只是在 Mac 版 PowerPoint 够不到的地方有少量限制。服务器会把一个小型 VBA 加载项载入 PowerPoint，补上大部分缺口。有它时只有 3 个工具不可用，没有它时为 <!--mac-refusals-->11<!--/mac-refusals--> 个。这些工具及其他差异见 [MACOS_PORT.md](https://github.com/ykuwai/ppt-mcp/blob/main/MACOS_PORT.md)。

- 请逐个调用工具，不要同时调用多个
- 部分图表和形状的编辑会短暂使用剪贴板，之后恢复原内容
- 请经常保存演示文稿

## 🧩 姊妹项目

PowerPoint MCP 是三个姊妹项目之一，它们让 AI 智能体使用你电脑上打开的 Office 应用。三者的做法相同：操作你桌面上打开的真实应用（Windows 上通过 COM，macOS 上通过 Apple Events），两个平台都能用，并以目录模式列出工具。把它们一起用，就能覆盖整个 Office 套件：

| 项目 | 应用 | 安装 | 维护者 |
|---|---|---|---|
| **ppt-mcp** （本项目） | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

例如，一个智能体可以从 Word 报告中读出数字，在 PowerPoint 里做成幻灯片，再在 Outlook 里留下一封附上这份幻灯片的草稿。

## 🤝 参与贡献

欢迎提交拉取请求。请基于 `develop` 分支，每个请求只涉及一个主题，并附带测试；其余说明见 [CONTRIBUTING.md](../CONTRIBUTING.md)。

## 📄 许可证

MIT

## 🙏 致谢

- [@AlonSoko](https://github.com/AlonSoko) — 主要贡献者，提交了数十个拉取请求
- [FastMCP](https://github.com/jlowin/fastmcp) — Pythonic 风格的 MCP 服务器框架
- [pywin32](https://github.com/mhammond/pywin32) — Windows COM 自动化
- [appscript](https://github.com/hhas/appscript) — macOS Apple Event 桥接
- [Model Context Protocol](https://modelcontextprotocol.io/) — 由 Anthropic 推出

<sub>这不是 Microsoft 的产品。Microsoft、PowerPoint、Microsoft 365 和 Office 是 Microsoft 集团的商标，此处仅用于说明本项目所配合的软件。</sub>
