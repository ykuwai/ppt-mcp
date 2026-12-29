<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.svg" alt="PowerPoint MCP" width="480">
</p>

<p align="center">
  <strong>English (en)</strong> · <a href="https://github.com/ykuwai/ppt-mcp/blob/main/docs/README.ja.md">日本語 (ja)</a> · <a href="https://github.com/ykuwai/ppt-mcp/blob/main/docs/README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="https://github.com/ykuwai/ppt-mcp/blob/main/docs/README.yue.md">粵語 (yue)</a> · <a href="https://github.com/ykuwai/ppt-mcp/blob/main/docs/README.es.md">Español (es)</a> · <a href="https://github.com/ykuwai/ppt-mcp/blob/main/docs/README.pt-BR.md">Português (pt-BR)</a> · <a href="https://github.com/ykuwai/ppt-mcp/blob/main/docs/README.fr.md">Français (fr)</a> · <a href="https://github.com/ykuwai/ppt-mcp/blob/main/docs/README.it.md">Italiano (it)</a> · <a href="https://github.com/ykuwai/ppt-mcp/blob/main/docs/README.de.md">Deutsch (de)</a> · <a href="https://github.com/ykuwai/ppt-mcp/blob/main/docs/README.ru.md">Русский (ru)</a> · <a href="https://github.com/ykuwai/ppt-mcp/blob/main/docs/README.he.md">עברית (he)</a> · <a href="https://github.com/ykuwai/ppt-mcp/blob/main/docs/README.ar.md">العربية (ar)</a>
</p>

<p align="center">
  <a href="https://pypi.org/project/ppt-mcp/"><img src="https://img.shields.io/pypi/v/ppt-mcp.svg" alt="PyPI"></a>
  <a href="https://www.python.org/"><img src="https://img.shields.io/badge/Python-3.10%2B-blue.svg" alt="Python"></a>
  <a href="https://github.com/ykuwai/ppt-mcp/blob/main/LICENSE"><img src="https://img.shields.io/badge/License-MIT-green.svg" alt="License"></a>
  <img src="https://img.shields.io/badge/Platform-Windows%20%7C%20macOS-0078d4.svg" alt="Platform">
  <a href="https://pepy.tech/projects/ppt-mcp"><img src="https://static.pepy.tech/personalized-badge/ppt-mcp?period=total&units=ABBREVIATION&left_color=BLACK&right_color=GREEN&left_text=downloads" alt="Downloads"></a>
  <a href="https://github.com/ykuwai/ppt-mcp/stargazers"><img src="https://img.shields.io/github/stars/ykuwai/ppt-mcp?style=flat" alt="GitHub stars"></a>
</p>

<p align="center">
  <strong>Real-time PowerPoint control on Windows and macOS —<br>an MCP server with <!--tools-->160<!--/tools--> tools for AI agents and developers.</strong>
</p>

<p align="center">
  🧩 One of three sister projects for the Office apps: <strong>PowerPoint</strong> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

An MCP (Model Context Protocol) server that gives AI agents full control over a live Microsoft PowerPoint instance, over COM on Windows and Apple Events on macOS. Unlike file-based libraries like python-pptx, this server interacts directly with a running PowerPoint application.

## 🎬 Demo

An agent building a deck in a live PowerPoint window (15x speed):

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ Key Features

- **Real-time control** — Works in the PowerPoint you have open. Changes appear on screen as they are made, and the window follows each edit
- **Broad coverage** — Slides, shapes, text, tables, charts, animations, SmartArt, media, freeform paths and more
- **Stays on the right file** — The agent picks one presentation, and every change lands there whichever window is in front
- **Icons** — 2,500+ [Google Material Symbols](https://fonts.google.com/icons), inserted in the theme's colors
- **Theme colors** — Shapes and text take the theme's colors, so a new theme or color preset recolors the whole deck
- **Checks its own work** — After each change the server measures the slide and reports overflowing or overlapping text, low contrast, misaligned shapes and similar problems, with how to fix them
- **Design guides included** — Two guides teach the model to plan a deck and lay out clean slides
- **Windows and macOS** — The same tools on both. Where PowerPoint for Mac cannot do something, the tool says so

## 📋 Requirements

- Windows 11, or macOS with Apple Silicon or Intel
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

On macOS the first tool call asks you to let the app that runs the server
(Terminal, your editor or Claude) control PowerPoint. Pictures, icons,
templates and exports also need Full Disk Access for that app. See
[macOS support](#-macos-support) for what differs.

## 🚀 Getting Started

Standard config — works in Claude Desktop, Cursor, `.mcp.json`, and most other MCP clients:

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

**User-scoped** (available in all projects)
```bash
claude mcp add --scope user powerpoint uvx ppt-mcp
```

**Project-scoped** (stored in `.mcp.json`, shared with your team)
```bash
claude mcp add --scope project powerpoint uvx ppt-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ppt-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJwcHQtbWNwIl19)

Or add manually to `~/.cursor/mcp.json` using the standard config above.

### Claude Desktop

Edit `%APPDATA%\Claude\claude_desktop_config.json` using the standard config above.

### Codex

Edit `~/.codex/config.toml`:

```toml
[mcp_servers.ppt-mcp]
command = "uvx"
args = ["ppt-mcp"]
```

Or use the standard JSON config above in `.codex/config.json`.

### VS Code

```bash
code --add-mcp '{"name":"powerpoint","command":"uvx","args":["ppt-mcp"]}'
```

### Without a network

For a computer without a network or uv, download the offline bundle for it from the [releases](https://github.com/ykuwai/ppt-mcp/releases): Windows x64, Windows on ARM, or macOS on Apple Silicon. It holds Python, the server and everything it needs, and its `README.txt` has the steps.

### From source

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

## 🛠️ Tool Categories

The full list of tools, by category, is in [TOOLS.md](https://github.com/ykuwai/ppt-mcp/blob/main/TOOLS.md).

## 💡 Example Prompts

Just describe what you want in plain language — no code required.

---

**Simple** — topic only

> *"Create a 3-slide intro deck for a productivity app called Flowly."*

<details>
<summary>View slides</summary>
<br>
<img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/examples/example1/Slide1.png" width="640">
<img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/examples/example1/Slide2.png" width="640">
<img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/examples/example1/Slide3.png" width="640">
</details>

---

**With style direction** — topic + visual style

> *"Make a 4-slide presentation on the benefits of async work. Dark navy style, add icons for each benefit."*

<details>
<summary>View slides</summary>
<br>
<img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/examples/example2/Slide1.png" width="640">
<img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/examples/example2/Slide2.png" width="640">
<img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/examples/example2/Slide3.png" width="640">
<img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/examples/example2/Slide4.png" width="640">
</details>

---

**Detailed** — topic + design intent + slide structure

> *"Build a 5-slide pitch for an AI note-taking app called NoteAI. White background, teal accent. Slides: title, problem, solution, features with icons, closing."*

<details>
<summary>View slides</summary>
<br>
<img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/examples/example3/Slide1.png" width="640">
<img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/examples/example3/Slide2.png" width="640">
<img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/examples/example3/Slide3.png" width="640">
<img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/examples/example3/Slide4.png" width="640">
<img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/examples/example3/Slide5.png" width="640">
</details>

---

**Design keywords that elevate results:**

| Aspect | Keywords / Phrases | What it does |
|---|---|---|
| **Icons** | `add icons` · `icon for each point` · `use icons throughout` | Searches Google Material Symbols and places crisp SVG icons automatically |
| **Color scheme** | `dark navy` · `white background` · `monochrome` · `light gray` | Sets the overall color palette and mood |
| **Accent color** | `teal accent` · `blue accent` · `brand color #2563EB` | Applies a specific highlight color to headings, icons, and shapes |
| **Style tone** | `modern minimal` · `bold and vibrant` · `clean and professional` · `playful` | Signals the overall visual personality |
| **Deck type** | `pitch deck` · `investor presentation` · `workshop slides` · `status report` | Guides layout and content density toward the intended purpose |
| **Slide structure** | `Slides: title, problem, solution, features, CTA` · `4 slides` | Defines the narrative arc and slide count up front |
| **Layout** | `card layout` · `two-column` · `centered` · `full-bleed background` | Shapes how content is arranged on each slide |
| **Text density** | `minimal text` · `one message per slide` · `bullet points` | Controls how much text appears and how it's formatted |
| **Backgrounds** | `gradient background` · `solid dark background` · `soft light background` | Specifies the background treatment across slides |
| **Emphasis** | `highlight key numbers` · `bold headings` · `accent bar on each slide` | Draws attention to the most important information |

## 📚 Skills

The server comes with two guides for the model. `slide-design` covers page layout, color, cards, diagrams and charts, and `deck-storytelling` covers planning a deck before building it. A client that supports MCP skills, such as Claude Code 2.1.331 or later, loads them as its own skills, and any other client reads them through the server. Set `PPT_SKILLS=off` to leave them out.

## ⚙️ Advanced Configuration

Set these in the server's `env`.

| Setting | Default | What it does |
|---|---|---|
| `PPT_TOOL_MODE` | `catalog` | `catalog` lists three tools (`ppt_describe`, `ppt_run`, `ppt_run_steps`) that reach all the others, which saves a large part of the context window. `full` lists every tool by its own name, for clients that approve or block tools one by one |
| `PPT_FOLLOW_EDITS` | `on` | `off` leaves the window where you put it while the model edits, so you can work in the same deck |
| `PPT_LAYOUT_CHECKS` | `on` | `off` skips the check after each change, which makes edits faster |
| `PPT_SKILLS` | `on` | `off` leaves out the design guides |
| `PPT_AUTO_DISMISS_DIALOG` | `false` | `true` closes a dialog left open in PowerPoint instead of waiting for you |
| `PPT_MAC_VBA` | `on` | `off` does not load the add-in on macOS |
| `PPT_ICON_BASE_URL` | jsDelivr | Where icons are downloaded from, such as a mirror or a local copy (`file:///...`) on a network that blocks the icon sites |
| `PPT_ICON_METADATA_URL` | Google Fonts | Where the icon list comes from. A saved copy works too |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | Seconds to wait for a download |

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

## 🍎 macOS support

The same tools work on macOS, with a few limits where PowerPoint for Mac cannot reach something. The server loads a small VBA add-in into PowerPoint that fills most of those gaps. With it 3 tools are unavailable, and without it <!--mac-refusals-->11<!--/mac-refusals-->. [MACOS_PORT.md](https://github.com/ykuwai/ppt-mcp/blob/main/MACOS_PORT.md) lists them and every other difference.

- Let the tools run one at a time rather than several at once
- Some chart and shape edits pass through the clipboard for a moment, then put back what was there
- Save the deck often

## 🧩 Sister Projects

PowerPoint MCP is one of three sister projects that give AI agents the Office apps open on your own computer. They are built the same way: each drives the real app that is open on your desktop (over COM on Windows and Apple Events on macOS), works on both platforms, and lists its tools in catalog mode. Use them together for the whole Office suite:

| Project | App | Install | Maintainer |
|---|---|---|---|
| **ppt-mcp** (this project) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

For example, one agent can read the figures from a Word report, build slides from them in PowerPoint, and leave a draft in Outlook with the deck attached.

## 🤝 Contributing

Pull requests are welcome. Base them on `develop`, one topic each, with tests; [CONTRIBUTING.md](https://github.com/ykuwai/ppt-mcp/blob/main/CONTRIBUTING.md) has the rest.

## 📄 License

MIT

## 🙏 Credits

- [@AlonSoko](https://github.com/AlonSoko) — a major contributor, with dozens of pull requests
- [FastMCP](https://github.com/jlowin/fastmcp) — Pythonic MCP server framework
- [pywin32](https://github.com/mhammond/pywin32) — Windows COM automation
- [appscript](https://github.com/hhas/appscript) — macOS Apple Event bridge
- [Model Context Protocol](https://modelcontextprotocol.io/) — by Anthropic

<sub>Not a Microsoft product. Microsoft, PowerPoint, Microsoft 365 and Office are trademarks of the Microsoft group of companies; they appear here only to name the software this project works with.</sub>
