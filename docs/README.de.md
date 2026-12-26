<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.svg" alt="PowerPoint MCP" width="480">
</p>

<p align="center">
  <a href="../README.md">English (en)</a> · <a href="README.ja.md">日本語 (ja)</a> · <a href="README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="README.yue.md">粵語 (yue)</a> · <a href="README.es.md">Español (es)</a> · <a href="README.pt-BR.md">Português (pt-BR)</a> · <a href="README.fr.md">Français (fr)</a> · <a href="README.it.md">Italiano (it)</a> · <strong>Deutsch (de)</strong> · <a href="README.ru.md">Русский (ru)</a> · <a href="README.he.md">עברית (he)</a> · <a href="README.ar.md">العربية (ar)</a>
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
  <strong>PowerPoint in Echtzeit steuern, unter Windows und macOS –<br>ein MCP-Server mit <!--tools-->160<!--/tools--> Tools für KI-Agenten und Entwickler.</strong>
</p>

<p align="center">
  🧩 Eines von drei Schwesterprojekten für die Office-Apps: <strong>PowerPoint</strong> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

Ein MCP-Server (Model Context Protocol), der KI-Agenten die volle Kontrolle über ein laufendes Microsoft PowerPoint gibt, über COM unter Windows und Apple Events unter macOS. Anders als dateibasierte Bibliotheken wie python-pptx arbeitet dieser Server direkt mit der geöffneten PowerPoint-Anwendung.

## 🎬 Demo

Ein Agent baut eine Präsentation in einem geöffneten PowerPoint-Fenster (15-fache Geschwindigkeit):

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ Wichtigste Funktionen

- **Steuerung in Echtzeit** — Arbeitet in dem PowerPoint, das Sie geöffnet haben. Änderungen erscheinen sofort auf dem Bildschirm, und das Fenster folgt jeder Bearbeitung
- **Breiter Umfang** — Folien, Formen, Text, Tabellen, Diagramme, Animationen, SmartArt, Medien, Freihandformen und mehr
- **Immer in der richtigen Datei** — Der Agent wählt eine Präsentation, und jede Änderung landet dort, egal welches Fenster vorne ist
- **Symbole** — Über 2.500 [Google Material Symbols](https://fonts.google.com/icons), eingefügt in den Farben des Designs
- **Designfarben** — Formen und Text verwenden die Farben des Designs, sodass ein neues Design oder eine neue Farbvorlage die ganze Präsentation umfärbt
- **Prüft die eigene Arbeit** — Nach jeder Änderung vermisst der Server die Folie und meldet überlaufenden oder überlappenden Text, zu geringen Kontrast, schief ausgerichtete Formen und ähnliche Probleme, samt Weg zur Behebung
- **Design-Leitfäden inklusive** — Zwei Leitfäden bringen dem Modell bei, eine Präsentation zu planen und saubere Folien zu gestalten
- **Windows und macOS** — Auf beiden dieselben Werkzeuge. Wo PowerPoint für Mac etwas nicht kann, sagt das Werkzeug es

## 📋 Voraussetzungen

- Windows 11 oder macOS mit Apple Silicon oder Intel
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

Unter macOS fragt der erste Werkzeugaufruf, ob die App, die den Server startet (Terminal, Ihr Editor oder Claude), PowerPoint steuern darf. Bilder, Symbole, Vorlagen und Exporte brauchen für diese App außerdem Festplattenvollzugriff. Was sich unterscheidet, steht unter [macOS-Unterstützung](#-macos-unterstützung).

## 🚀 Erste Schritte

Standardkonfiguration – funktioniert in Claude Desktop, Cursor, `.mcp.json` und den meisten anderen MCP-Clients:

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

**Benutzerbezogen** (in allen Projekten verfügbar)
```bash
claude mcp add --scope user powerpoint uvx ppt-mcp
```

**Projektbezogen** (in `.mcp.json` gespeichert und mit Ihrem Team geteilt)
```bash
claude mcp add --scope project powerpoint uvx ppt-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ppt-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJwcHQtbWNwIl19)

Oder tragen Sie die Standardkonfiguration von oben von Hand in `~/.cursor/mcp.json` ein.

### Claude Desktop

Tragen Sie die Standardkonfiguration von oben in `%APPDATA%\Claude\claude_desktop_config.json` ein.

### Codex

Bearbeiten Sie `~/.codex/config.toml`:

```toml
[mcp_servers.ppt-mcp]
command = "uvx"
args = ["ppt-mcp"]
```

Oder verwenden Sie die JSON-Standardkonfiguration von oben in `.codex/config.json`.

### VS Code

```bash
code --add-mcp '{"name":"powerpoint","command":"uvx","args":["ppt-mcp"]}'
```

### Ohne Netzwerk

Für einen Computer ohne Netzwerk oder ohne uv laden Sie das passende Offline-Paket von den [Releases](https://github.com/ykuwai/ppt-mcp/releases) herunter: Windows x64, Windows auf ARM oder macOS auf Apple Silicon. Es enthält Python, den Server und alles, was er braucht; die Schritte stehen in der beiliegenden `README.txt`.

### Aus dem Quellcode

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

## 🛠️ Tool-Kategorien

Die vollständige Liste der Tools, nach Kategorien, steht in [TOOLS.md](../TOOLS.md) (auf Englisch).

## 💡 Beispiel-Prompts

Beschreiben Sie einfach in normaler Sprache, was Sie möchten – ohne Code.

---

**Einfach** – nur das Thema

> *"Create a 3-slide intro deck for a productivity app called Flowly."*

<details>
<summary>Folien ansehen</summary>
<br>
<img src="../assets/examples/example1/Slide1.png" width="640">
<img src="../assets/examples/example1/Slide2.png" width="640">
<img src="../assets/examples/example1/Slide3.png" width="640">
</details>

---

**Mit Stilvorgaben** – Thema und visueller Stil

> *"Make a 4-slide presentation on the benefits of async work. Dark navy style, add icons for each benefit."*

<details>
<summary>Folien ansehen</summary>
<br>
<img src="../assets/examples/example2/Slide1.png" width="640">
<img src="../assets/examples/example2/Slide2.png" width="640">
<img src="../assets/examples/example2/Slide3.png" width="640">
<img src="../assets/examples/example2/Slide4.png" width="640">
</details>

---

**Ausführlich** – Thema, Gestaltungsabsicht und Folienaufbau

> *"Build a 5-slide pitch for an AI note-taking app called NoteAI. White background, teal accent. Slides: title, problem, solution, features with icons, closing."*

<details>
<summary>Folien ansehen</summary>
<br>
<img src="../assets/examples/example3/Slide1.png" width="640">
<img src="../assets/examples/example3/Slide2.png" width="640">
<img src="../assets/examples/example3/Slide3.png" width="640">
<img src="../assets/examples/example3/Slide4.png" width="640">
<img src="../assets/examples/example3/Slide5.png" width="640">
</details>

---

**Gestaltungs-Stichwörter, die das Ergebnis verbessern:**

| Aspekt | Stichwörter / Formulierungen | Wirkung |
|---|---|---|
| **Symbole** | `add icons` · `icon for each point` · `use icons throughout` | Durchsucht Google Material Symbols und platziert automatisch scharfe SVG-Symbole |
| **Farbschema** | `dark navy` · `white background` · `monochrome` · `light gray` | Legt die Gesamtpalette und die Stimmung fest |
| **Akzentfarbe** | `teal accent` · `blue accent` · `brand color #2563EB` | Setzt eine bestimmte Hervorhebungsfarbe für Überschriften, Symbole und Formen |
| **Stilrichtung** | `modern minimal` · `bold and vibrant` · `clean and professional` · `playful` | Gibt die visuelle Persönlichkeit insgesamt vor |
| **Art der Präsentation** | `pitch deck` · `investor presentation` · `workshop slides` · `status report` | Richtet Layout und Inhaltsdichte auf den gewünschten Zweck aus |
| **Folienaufbau** | `Slides: title, problem, solution, features, CTA` · `4 slides` | Legt den roten Faden und die Folienanzahl im Voraus fest |
| **Layout** | `card layout` · `two-column` · `centered` · `full-bleed background` | Bestimmt, wie der Inhalt auf jeder Folie angeordnet wird |
| **Textmenge** | `minimal text` · `one message per slide` · `bullet points` | Steuert, wie viel Text erscheint und wie er formatiert ist |
| **Hintergründe** | `gradient background` · `solid dark background` · `soft light background` | Legt die Gestaltung des Hintergrunds über alle Folien fest |
| **Betonung** | `highlight key numbers` · `bold headings` · `accent bar on each slide` | Lenkt die Aufmerksamkeit auf die wichtigsten Informationen |

## 📚 Skills

Der Server bringt zwei Leitfäden für das Modell mit. `slide-design` behandelt Seitenaufbau, Farbe, Karten, Schaubilder und Diagramme, `deck-storytelling` die Planung einer Präsentation, bevor sie gebaut wird. Ein Client, der MCP-Skills unterstützt, etwa Claude Code 2.1.331 oder neuer, lädt sie als eigene Skills, und jeder andere Client liest sie über den Server. Mit `PPT_SKILLS=off` werden sie weggelassen.

## ⚙️ Erweiterte Konfiguration

Sie werden im `env` des Servers gesetzt.

| Einstellung | Standard | Wirkung |
|---|---|---|
| `PPT_TOOL_MODE` | `catalog` | `catalog` listet drei Werkzeuge (`ppt_describe`, `ppt_run`, `ppt_run_steps`), die alle anderen erreichen, und spart so einen großen Teil des Kontextfensters. `full` listet jedes Werkzeug unter seinem eigenen Namen, für Clients, die Werkzeuge einzeln freigeben oder sperren |
| `PPT_FOLLOW_EDITS` | `on` | `off` lässt das Fenster, wo Sie es hingestellt haben, während das Modell bearbeitet, sodass Sie in derselben Präsentation arbeiten können |
| `PPT_LAYOUT_CHECKS` | `on` | `off` überspringt die Prüfung nach jeder Änderung, was Bearbeitungen schneller macht |
| `PPT_SKILLS` | `on` | `off` lässt die Design-Leitfäden weg |
| `PPT_AUTO_DISMISS_DIALOG` | `false` | `true` schließt ein in PowerPoint offenes Dialogfeld, statt auf Sie zu warten |
| `PPT_MAC_VBA` | `on` | `off` lädt das Add-in unter macOS nicht |
| `PPT_ICON_BASE_URL` | jsDelivr | Woher Symbole geladen werden, etwa von einem Spiegel oder einer lokalen Kopie (`file:///...`) in einem Netz, das die Symbol-Seiten sperrt |
| `PPT_ICON_METADATA_URL` | Google Fonts | Woher die Symbolliste kommt. Eine gespeicherte Kopie geht auch |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | Sekunden, die auf einen Download gewartet wird |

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

## 🍎 macOS-Unterstützung

Unter macOS funktionieren dieselben Werkzeuge, mit einigen Grenzen dort, wo PowerPoint für Mac nicht hinkommt. Der Server lädt ein kleines VBA-Add-in in PowerPoint, das die meisten dieser Lücken schließt. Mit ihm sind 3 Werkzeuge nicht verfügbar, ohne es <!--mac-refusals-->11<!--/mac-refusals-->. [MACOS_PORT.md](https://github.com/ykuwai/ppt-mcp/blob/main/MACOS_PORT.md) nennt sie und alle anderen Unterschiede.

- Lassen Sie die Werkzeuge nacheinander laufen, nicht mehrere gleichzeitig
- Manche Bearbeitungen von Diagrammen und Formen nutzen kurz die Zwischenablage und stellen danach den alten Inhalt wieder her
- Speichern Sie die Präsentation oft

## 🧩 Schwesterprojekte

PowerPoint MCP ist eines von drei Schwesterprojekten, die KI-Agenten Zugriff auf die Office-Apps auf Ihrem eigenen Computer geben. Sie sind alle gleich aufgebaut: Jedes steuert die echte App, die auf Ihrem Desktop geöffnet ist (über COM unter Windows und Apple Events unter macOS), funktioniert auf beiden Plattformen und listet seine Tools im Katalogmodus auf. Zusammen decken sie die ganze Office-Suite ab:

| Projekt | App | Installation | Maintainer |
|---|---|---|---|
| **ppt-mcp** (dieses Projekt) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

So kann zum Beispiel ein einziger Agent die Zahlen aus einem Word-Bericht lesen, daraus in PowerPoint Folien bauen und in Outlook einen Entwurf mit der Präsentation im Anhang hinterlassen.

## 🤝 Mitwirken

Pull Requests sind willkommen. Bitte basieren Sie sie auf `develop`, mit einem Thema pro Pull Request und mit Tests; alles Weitere steht in [CONTRIBUTING.md](../CONTRIBUTING.md).

## 📄 Lizenz

MIT

## 🙏 Danksagung

- [@AlonSoko](https://github.com/AlonSoko) – einer der wichtigsten Mitwirkenden, mit Dutzenden von Pull Requests
- [FastMCP](https://github.com/jlowin/fastmcp) – Python-Framework für MCP-Server
- [pywin32](https://github.com/mhammond/pywin32) – COM-Automatisierung unter Windows
- [appscript](https://github.com/hhas/appscript) – Apple-Event-Brücke für macOS
- [Model Context Protocol](https://modelcontextprotocol.io/) – von Anthropic

<sub>Kein Microsoft-Produkt. Microsoft, PowerPoint, Microsoft 365 und Office sind Marken der Microsoft-Unternehmensgruppe; sie werden hier nur genannt, um die Software zu bezeichnen, mit der dieses Projekt arbeitet.</sub>
