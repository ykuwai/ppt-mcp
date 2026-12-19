<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.png" alt="PowerPoint MCP" width="480">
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

> [!WARNING]
> **Kein Microsoft-Produkt.** ppt-mcp ist ein unabhängiges Open-Source-Projekt. Es wird nicht von Microsoft entwickelt, empfohlen, gesponsert oder unterstützt und steht in keinerlei Verbindung zu Microsoft. Microsoft, PowerPoint, Microsoft 365 und Office sind Marken der Microsoft-Unternehmensgruppe; sie werden hier nur genannt, um die Software zu bezeichnen, mit der dieses Projekt arbeitet.

Ein MCP-Server (Model Context Protocol), der KI-Agenten die volle Kontrolle über ein laufendes Microsoft PowerPoint gibt, über COM unter Windows und Apple Events unter macOS. Anders als dateibasierte Bibliotheken wie python-pptx arbeitet dieser Server direkt mit der geöffneten PowerPoint-Anwendung.

## 🎬 Demo

Ein Agent baut eine Präsentation in einem geöffneten PowerPoint-Fenster (15-fache Geschwindigkeit):

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ Wichtigste Funktionen

- **Steuerung in Echtzeit** – Arbeitet direkt in einem laufenden PowerPoint; Änderungen erscheinen sofort auf dem Bildschirm
- **Großer Funktionsumfang** – Folien, Formen, Text, Tabellen, Diagramme, Animationen, SmartArt, Medien, Freihandformen und mehr
- **Sicher für KI-Agenten** – `ppt_activate_presentation` bindet alle Tools an eine bestimmte Datei, damit nicht versehentlich die falsche Präsentation bearbeitet wird
- **Symbole aus [Google Material Symbols](https://fonts.google.com/icons)** – Über 2.500 Symbole per Stichwort durchsuchen und als SVG in Designfarben einfügen
- **Designfarben** – Überall, wo eine Füll-, Linien-, Schatten-, Leucht- oder Textfarbe angegeben wird, nehmen die Tools `accent1`, `accent2` usw. statt fest codierter RGB-Werte entgegen; die Formen folgen dem Design, wenn es sich ändert
- **Windows und macOS** – Dieselben Tools, Argumente und Rückgabewerte auf beiden; wo PowerPoint für Mac etwas nicht kann, sagt das Tool es, statt stillschweigend nichts zu tun

## 📋 Voraussetzungen

- Windows 11 oder macOS mit Apple Silicon oder Intel
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

Unter macOS steuert der Server PowerPoint über Apple Events statt über COM. Der
erste Tool-Aufruf löst die Automatisierungsabfrage des Systems aus, und
PowerPoint muss dort einmal erlaubt werden. Bilder, Symbole, Vorlagen, Designs,
Vorschauen und Exporte laufen über den eigenen Ordner von PowerPoint, den
macOS 14 und neuer vor anderen Apps verschließt. Die Anwendung, die den Server
startet (Terminal, ein Editor, Claude), braucht für diese Tools daher
Festplattenvollzugriff. Aus einem Terminal gestartet, kann macOS den Zugriff
ohne Nachfrage verweigern; die Tools sagen dann, was freizugeben ist. Formen,
Text, Tabellen und Diagramme funktionieren in jedem Fall. Was sich
unterscheidet, steht unter [macOS-Unterstützung](#-macos-unterstützung).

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

## 🔍 Funktionen im Detail

### 🎯 Die Zielpräsentation wählen

`ppt_activate_presentation` legt ein Ziel für die Sitzung fest, sodass jeder spätere Tool-Aufruf mit genau dieser Datei arbeitet – egal welches Fenster in PowerPoint aktiv ist. Ein erneuter Aufruf wechselt das Ziel jederzeit.

```python
ppt_activate_presentation(presentation_name="report.pptx")
# All tools now operate on report.pptx
ppt_activate_presentation(presentation_name="demo.pptx")
# Switched — all tools now operate on demo.pptx
```

Die aktivierte Präsentation ist ein einziger Wert für den ganzen Server, und ein Client wie Claude Desktop leitet jede Unterhaltung über einen Server. Geben Sie daher bei jedem Aufruf `presentation` an, wenn mehrere Unterhaltungen gleichzeitig an verschiedenen Dateien arbeiten. Es gilt nur für diesen Aufruf, lässt die aktivierte Präsentation unverändert und nimmt einen vollständigen Pfad, einen Dateinamen oder einen Dateinamen ohne Endung entgegen. Eine Datei, die nicht geöffnet ist, ist ein Fehler, nie ein Rückfall auf eine andere.

```python
ppt_add_textbox(params={...}, presentation="report.pptx")
# Lands in report.pptx whatever another conversation has activated
```

### 👥 Dateien, die andere gleichzeitig bearbeiten (Windows)

Eine aus SharePoint oder OneDrive geöffnete Präsentation können andere Personen bearbeiten, während der Server damit arbeitet. Ohne automatisches Speichern übernimmt PowerPoint, was die anderen gespeichert haben, erst beim Speichern der Datei und zeigt bis dahin „Updates verfügbar“; der Server würde den älteren Stand lesen und schreiben. Bei einer solchen Datei kümmert sich der Server darum:

- **Vor einem Tool-Aufruf** führt er die Änderungen der anderen zusammen, sofern in dieser Kopie nichts ungespeichert ist, damit ein Lesezugriff den aktuellen Stand sieht. Ein schreibender Aufruf, dessen Folien oder Formen durch das Zusammenführen verschoben wurden, wird ohne Änderungen abgelehnt, da seine Indizes aus dem älteren Stand stammen.
- **Ergebnisse** enthalten `coauthoring`: `pending_updates` (Änderungen warten; `ppt_save_presentation` übernimmt sie), `merged_updates` (sie wurden gerade zusammengeführt), `conflict`. `ppt_open_presentation`, `ppt_activate_presentation` und `ppt_get_presentation_info` melden es immer, zusammen mit `coauthor_count`; `ppt_list_presentations` gibt `pending_updates` pro Datei an.
- **Ein Konflikt** (beide Seiten haben dasselbe Objekt geändert) öffnet den PowerPoint-Dialog „Konflikt lösen“, den das Objektmodell nicht beantworten kann; er bleibt also beim Benutzer. Eine Integration kann ihn stattdessen beantworten: `utils.coauthoring.set_conflict_resolver(fn)` registriert eine Funktion, die die Presentation im COM-Thread erhält und `True` zurückgibt, sobald der Dialog beantwortet ist; das Ergebnis listet dann unter `overwritten` jede Folie auf, die jetzt von der Version dieser Kopie abweicht, mit dem Text, den sie hier hatte.

### 📁 Vorlagen

Findet Ihren persönlichen PowerPoint-Vorlagenordner automatisch (Registrierung, OneDrive oder Standardpfade). Mit `ppt_list_templates` sehen Sie die verfügbaren Vorlagen, mit `ppt_create_presentation(template_path=...)` erstellen Sie aus einer beliebigen Vorlage eine neue Präsentation.

### 🎨 Symbole aus Google Material Symbols

Durchsuchen Sie über 2.500 Symbole aus [Google Material Symbols](https://fonts.google.com/icons) mit `ppt_search_icons(query="...")` und fügen Sie sie mit `ppt_add_svg_icon` als SVG ein:
- **3 Stile**: outlined, rounded, sharp
- **Gefüllte Varianten**: `filled=True` setzen
- **Designfarben**: `color="accent1"` verwendet die Akzentfarbe der Präsentation
- **Automatische Einpassung**: behält das Seitenverhältnis innerhalb des angegebenen Bereichs bei

### ⚡ Navigation in Echtzeit

Jeder Schreibvorgang springt in PowerPoint automatisch zur betroffenen Folie. Sie sehen die Änderungen in Echtzeit entstehen – ohne selbst die Folie wechseln zu müssen.

### ✍️ Textformatierung

- `\n` – Absatzumbruch (Eingabetaste). Jeder Absatz erhält seine eigene Aufzählungs-/Einzugsebene.
- `\v` – Zeilenumbruch (Umschalt+Eingabetaste). Bleibt im selben Absatz und behält die Formatierung bei.
- Formatierung einzelner Zeichen mit `ppt_format_text_range`
- Steuerung der automatischen Anpassung: Text verkleinern, Form anpassen oder überlaufen lassen

### 🎨 Farbvorlagen und automatisch erzeugte Designfarben

`ppt_set_theme_colors` kennt drei Modi:
- **17 kuratierte Vorlagen** – barrierefreie Paletten nach WCAG AA in 5 Kategorien: Classic (`corporate_blue`, `executive`, `consulting`), Design Systems (`tailwind`, `chakra`, `open_color`, `radix`), Nature (`ocean`, `forest`, `sunset`, `sage`), Modern (`nord_light`, `pastel_deep`, `swiss`), Vibrant (`vivid`, `rainbow`, `neon_safe`)
- **Aus einer Primärfarbe erzeugt** – eine einzige Markenfarbe angeben (`primary="#2B579A"`), um per Farbharmonie (split-komplementär + analog) automatisch eine vollständige, stimmige Palette zu erzeugen
- **Manuell** – einzelne Farbplätze setzen (`accent1`, `accent2` usw.)

Die Modi lassen sich kombinieren: eine Vorlage als Grundlage verwenden und einzelne Plätze überschreiben. Alle Akzentfarben haben garantiert einen Kontrast von mindestens 3:1 auf Weiß.

### 🔍 Typografie-Prüfung

`ppt_check_typography` erkennt häufige typografische Probleme und behebt sie auf Wunsch automatisch:
- **Kurze Restzeilen** – einzelne Zeilen mit 1 bis 3 Zeichen, die durch den Zeilenumbruch entstehen
- **Kurze Zeilen nach manuellen Umbrüchen** – Nebenwirkungen manueller Zeilenumbrüche (`\v`)
- **Automatisch verkleinerter Text** – Text, den die Funktion „Text bei Überlauf verkleinern“ von PowerPoint stillschweigend gestaucht hat

Zu den automatischen Korrekturen gehören das Verbreitern von Textfeldern und das Einfügen manueller Zeilenumbrüche.

### 📐 Layout-Prüfung

`ppt_check_layout` vermisst eine Folie oder die ganze Präsentation und meldet, was nicht stimmt, als Zahlen statt als Bild. Es funktioniert also unabhängig davon, ob das Modell Bilder lesen kann:
- **Außerhalb der Folie** – eine Form oder ihr Text ragt über einen Folienrand hinaus
- **Überlauf** – Text braucht mehr Platz, als sein Feld ihm gibt
- **Überlappung** – Text läuft in eine andere Form oder in anderen Text, Text liegt über den Zellen einer Tabelle oder verschwindet unter einer darübergelegten Karte, und alles, was eine Folie hinzufügt, läuft in oder über die eigenen Grafiken der Vorlage: ihr Logo, einen seitlichen Balken, eine Fußzeilenlinie, die Linie unter dem Titel
- **Geringer Kontrast** – Text vor seinem Hintergrund unter dem WCAG-Mindestwert für seine Größe, auch auf einem Farbverlauf und auf einem Foto gegenüber dem Teil des Fotos darunter
- **Gedrängter Text** – Text auf einer Karte, der an einem ihrer Ränder klebt
- **Schmaler Rand** – eine Form näher am Folienrand als der Abstand, den der Rest der Folie einhält, oder fast bis an den oberen oder unteren Rand gezogen
- **Titelkante** – ein Titel, dessen Wörter wenige Punkt neben der Stelle beginnen, an der der Textkörper darunter beginnt, was wie zwei knapp versetzte Kanten wirkt
- **Nicht ausgerichtet** – Kanten wenige Punkt auseinander, die bündig sein sollten
- **Ungleiche Abstände** – eine Zeile oder Spalte gleichartiger Formen mit ungleichen Lücken
- **Ungleiche Größen** – gleichartige Formen in einer Zeile mit unterschiedlicher Höhe oder in einer Spalte mit unterschiedlicher Breite, und eine Zeile mit einer Karte, die etwas breiter ist als die übrigen
- **Beispieltext** – lorem ipsum, "Your title here", "[Company name]" oder "XX%", von einer Vorlage oder einem Entwurf zurückgelassen, und ein Diagramm, das noch die Daten enthält, die PowerPoint in ein neues setzt
- **Verzerrte Bilder** – ein Bild oder Logo in anderen Proportionen als sein Original; die Korrektur stellt sie wieder her oder schneidet das Bild mit `ppt_crop_picture crop_fit` auf sein Feld zu
- **Kleiner Text** – Text unter 10 pt, der auf einer projizierten Folie untergeht, gemessen in der Größe, in der PowerPoint verkleinerten Text tatsächlich zeichnet
- **Unscharfe Bilder** – ein Bild, das größer dargestellt wird, als seine Pixel hergeben
- **Diagramme** – Datenbeschriftungen, die ineinanderlaufen, oder eine Legende oder ein Titel auf der Zeichnungsfläche. Nur unter Windows: PowerPoint für Mac bietet kein lesbares Diagrammobjekt
- **Alternativtext** – ein Bild, Diagramm oder SmartArt-Grafik, die ein Bildschirmleser nicht beschreiben kann. `ppt_update_shape alt_text` setzt ihn, und `ppt_add_svg_icon alt_text` gibt einem Symbol beim Einfügen einen; auf dem Mac brauchen beide das VBA-Add-in, ohne es wird Alternativtext von Hand gesetzt
- **Schriftarten** – Text in einer Schriftart, die auf diesem Computer fehlt, sodass PowerPoint eine Ersatzschrift verwendet, und Hebräisch oder Arabisch in einer anderen Schriftart als der verlangten
- **Text von rechts nach links** – auf einer hebräischen oder arabischen Folie eine Zeile nur aus Zahlen, etwa „1948–1967“, die PowerPoint von links nach rechts zeichnet und ein Leser rückwärts liest, sowie ein Absatz von links nach rechts in einer Datei, die ein anderes Programm geschrieben hat. `ppt_set_paragraph_format direction='rtl'` setzt die Richtung eines Absatzes und behält die Seite bei, an der er ausgerichtet ist
- **Leere Platzhalter**, und für die ganze Präsentation **Titel**, die von Folie zu Folie Größe, Position, Ausrichtung, Stärke, Schriftart oder Farbe wechseln oder zwischen Titeln in normaler Schreibung in Großbuchstaben stehen, **Fließtext**, der ein oder zwei Größen vom Rest der Präsentation abweicht, sowie Folien **ohne Titel** oder **mit demselben Titel** wie eine andere, die ein Bildschirmleser und die Gliederung nicht unterscheiden können. Ein rechtsbündiger Titel, wie in einer hebräischen oder arabischen Präsentation, wird an seiner rechten Kante verglichen, und ein Titel auf einem Layout, das keine andere Folie verwendet, wird an der Stelle gemessen, an die sein Layout ihn setzt

Formen in Gruppen und SmartArt-Grafiken werden darauf geprüft, was ihr Text sagt und wie er gesetzt ist: Überlauf, Kontrast, Beispieltext, Schriftarten, Richtung und Größe.

Eine Folie wird so beurteilt, wie die Bildschirmpräsentation sie zeichnet. Zeilen, die eine Aufbauanimation nacheinander an derselben Stelle zeigt, überlappen nicht, eine Form auf einem Animationspfad wird dort beurteilt, wo sie hinläuft, das Symbol eines Sounds, das von der Folie gezogen wurde, ist absichtlich verborgen, und eine Form, die neben einem Morphen-Übergang außerhalb der Folie wartet, bleibt dort. Ein Befund auf einer ausgeblendeten Folie sagt, dass sie ausgeblendet ist.

Jedes Problem nennt die Formen und sagt, wie es zu beheben ist, mit dem Tool-Aufruf und seinen Werten. Eine Korrektur hält die Folie zusammen, statt nur das Problem zu beseitigen: Eine Karte wächst mit ihrem Innenabstand und dem Rest ihrer Zeile, und eine auf die Folie zurückgeholte Form hält den Rand der Folie ein. Die Tools, die eine Form hinzufügen, kopieren, verschieben, in der Größe ändern, ausrichten, verteilen oder neu beschriften oder einen Platzhalter füllen, prüfen außerdem die Form, die sie berührt haben, und melden jedes Problem in ihrem eigenen Ergebnis unter `layout_issues`, sodass es der Aufruf erfasst, der es verursacht hat. Ein neuer Folienhintergrund oder eine neue Füllung unter Text meldet den Text, den sie schwer lesbar gemacht haben, und eine Änderung an der ganzen Präsentation – an Design, Designfarben, Schriftarten oder Foliengröße – meldet, was sie kaputt gemacht hat, das vorher heil war.

Jede dieser Prüfungen liest die Folie zurück, was jeden Schreibvorgang einen Moment verlängert, auf dem Mac mehr. Um die Prüfung allein `ppt_check_layout` zu überlassen, setzen Sie `PPT_LAYOUT_CHECKS=off` im `env` des Servers; die Anweisungen des Servers sagen dem Modell dann, es nach jeweils einigen Änderungen auszuführen. Zulässige Werte sind `on` (der Standard) und `off`; alles andere wird mit einer Warnung ignoriert, und die Prüfungen bleiben an. Eine Änderung an der ganzen Präsentation (Design, Designfarben, Schriftart, Standardschriftarten, Foliengröße) liest jede Folie davor und danach. Bei einer Präsentation mit mehr als 300 Formen liest sie keine von beiden, da das länger dauern würde als die Änderung selbst, sagt das unter `layout_check_skipped` und überlässt die Präsentation `ppt_check_layout`. Absatzformatierung, Aufzählungszeichen, Zuschneiden und Formatieren von Bildern, Gruppieren, SmartArt, Diagrammdaten, Linien, das Löschen von Tabellenzeilen und -spalten, das Teilen von Zellen und das Kopieren von Folien werden genauso geprüft. Eine in eine andere geöffnete Präsentation kopierte Folie nicht: Die Prüfung liest die Präsentation, mit der der Server arbeitet.

Bei einer Präsentation aus einer Vorlage gehört die Vorlage zur Prüfung. Die Grafiken, die ihr Folienmaster und ihre Layouts zeichnen, werden gelesen, sodass ein Diagramm, das über das Logo reicht, oder eine Fußnote auf der Vertraulichkeitszeile gemeldet wird, und was die Vorlage gestaltet hat, gilt als beabsichtigt: Ein Platzhalter, der noch in den Farben des Designs steht, oder der eigene, kleinere Titel eines Beschriftungslayouts wird nicht am Rest gemessen, und in einer Präsentation mit zwei Designs werden die Titel jedes Designs nur untereinander verglichen. Mit `ppt_set_theme_colors` gesetzte Designfarben stammen vom Aufrufer; dieser Aufruf beurteilt daher auch die Platzhalter darin, und ebenso jede spätere Prüfung, sobald die eigene Textfarbe des Designs auf seinem Hintergrund nicht mehr lesbar ist. PowerPoint für Mac legt die Grafiken des Masters offen, aber weder die eigenen eines Layouts noch den Inhalt einer Gruppe. Dort werden die Grafiken des Layouts, die Position seines Titels, die Schriftarten des Designs und der Text in Gruppen daher aus der gespeicherten Datei der Präsentation gelesen, solange sie dem Stand auf dem Bildschirm entspricht. Mit geladenem Add-in werden die Formen in Gruppen außerdem darüber gelesen, wo sie gezeichnet werden und wie ihr Text gesetzt ist, sodass Text, der in einer Gruppe aus einem Feld läuft, auch in einer noch nicht gespeicherten Präsentation gemeldet wird. Bei einer Präsentation, die noch nicht gespeichert oder seitdem geändert wurde, wird das Design eines Layouts über seine Platzhalter berücksichtigt.

### 📚 Skills: Leitfäden, die mit dem Server kommen

Der Server liefert zwei [Agent Skills](https://agentskills.io) mit, die einem Modell beibringen, ihn gut zu nutzen und Folien zu bauen, die sich sehen lassen können:

| Skill | Was er vermittelt |
|---|---|
| `slide-design` | Einen Seitenrahmen (ein kurzer Titel, die Botschaft in einem Leitsatz, ein Objektbereich, der sie belegt), eine Akzentfarbe auf einer hellgrauen Seite, flache Karten, Diagramme mit kurzen Beschriftungen, japanische Formulierung und Interpunktion und die Gewohnheiten, durch die Folien nach KI aussehen. Mit vierzehn Inhaltsmustern, den Strukturseiten sowie Diagrammen und Tabellen, alles in Koordinaten |
| `deck-storytelling` | Eine Präsentation planen, bevor sie gebaut wird: das Briefing, die Reihenfolge der Seiten für eine Vertriebspräsentation, ein Angebot, einen Bericht, ein Seminar, eine Unternehmensvorstellung oder ein Whitepaper, eine Botschaft pro Seite, eine abzustimmende Gliederung, Sprechernotizen |

Sie erreichen einen Client auf dem Weg, auf dem er sie liest:
- **Als eigene Skills des Clients.** Ein Client, der die MCP-Skills-Erweiterung unterstützt (`io.modelcontextprotocol/skills`, ab Protokollrevision 2026-07-28), listet sie als `powerpoint:slide-design` usw. auf und lädt einen, wenn eine Aufgabe ihn braucht. Claude Code ab 2.1.331 tut das, im Terminal, in den IDEs und im Code-Tab der Desktop-App. Der Server braucht dafür mcp 2.x, das `uvx ppt-mcp` installiert; mit mcp 1.x funktionieren die beiden Wege unten weiterhin.
- **Als Ressourcen**, `skill://<name>/SKILL.md` und die Dateien, auf die es verweist, für einen Client, der MCP-Ressourcen liest.
- **Über das Tool `ppt_read_skill`**, für jeden anderen Client, darunter der Chat in Claude Desktop: Ohne Argumente listet es die Skills auf, mit `name` gibt es einen zurück, mit `name` und `file` eine seiner Referenzen. Die Anweisungen des Servers weisen das Modell darauf hin.

Um keinen davon anzubieten, setzen Sie `PPT_SKILLS=off` im `env` des Servers. Dem Client werden dann kein Skill, keine `skill://`-Ressource und kein `ppt_read_skill` angeboten, und die Anweisungen des Servers lassen die Gestaltungshinweise weg, die mit den Skills kommen, sodass das Modell Präsentationen auf Ihre eigene Weise baut. Zulässige Werte sind `on` (der Standard) und `off`; alles andere wird mit einer Warnung ignoriert, und die Skills bleiben an.

```json
"env": { "PPT_SKILLS": "off" }
```

## ⚙️ Erweiterte Konfiguration

### Modale Dialoge in PowerPoint

Wenn in PowerPoint ein modaler Dialog offen ist (z. B. die SmartArt-Layoutauswahl, der Speichern- oder ein Einfügen-Dialog), geben COM-Aufrufe `RPC_E_CALL_REJECTED` zurück. Der MCP-Server **wiederholt den Aufruf automatisch bis zu 15 Sekunden lang** (5 Versuche × 3 s), sodass er verbunden und ansprechbar bleibt, auch wenn ein Dialog PowerPoint blockiert.

**Automatisch schließen (Opt-in):** Standardmäßig wartet der Server, bis Sie den Dialog von Hand schließen. Damit der Server beim ersten Wiederholungsversuch automatisch ESC sendet und den Dialog ohne Ihr Zutun schließt, setzen Sie `PPT_AUTO_DISMISS_DIALOG=true`:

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

ESC bricht ab, ohne etwas zu übernehmen, und hat daher keine zerstörerischen Nebenwirkungen. Das ist vor allem in automatisierten Abläufen nützlich, in denen niemand da ist, um Dialoge zu schließen.

### Ein vom Server gestartetes PowerPoint

Läuft kein PowerPoint, wenn ein Tool eines braucht (`ppt_create_presentation`, `ppt_open_presentation`, `ppt_connect`), startet der Server es. Unter macOS startet es im Hintergrund und drängt sich nicht vor die App, in der Sie gerade arbeiten.

Bleibt nach dem Schließen in einem vom Server gestarteten PowerPoint keine Präsentation offen, beendet `ppt_close_presentation` auch PowerPoint und sagt das (`powerpoint_quit`). Ein PowerPoint, das Sie selbst gestartet haben, wird nie beendet, ebenso wenig eines, in dem noch eine Präsentation offen ist (unter Windows auch eine Datei in der Geschützten Ansicht). Mit `keep_powerpoint_open=true` läuft es weiter, etwa um gleich danach eine andere Präsentation zu öffnen. Bis ein Tool PowerPoint wieder startet, antworten Tools, die es brauchen, dass PowerPoint nicht läuft, wo sie sonst eine leere Liste gemeldet hätten. Unter Windows führt `ppt_list_presentations` eine in der Geschützten Ansicht geöffnete Datei unter `protected_view` auf, und `ppt_close_presentation` schließt sie über ihren Namen, ohne zu speichern.

### In derselben Präsentation arbeiten wie das Modell

Jeder Schreibvorgang bringt das Fenster der Präsentation zu der Folie, an der er arbeitet, sodass Sie sehen, wo das Modell gerade ist. Um gleichzeitig selbst in der Präsentation zu arbeiten, ohne dass das Fenster zu einer anderen Folie springt, setzen Sie `PPT_FOLLOW_EDITS=off` im `env` des Servers. Die Änderungen landen genauso; nur das Fenster bleibt, wo Sie es gelassen haben. `ppt_goto_slide` bewegt es weiterhin, wenn es darum gebeten wird. Zulässige Werte sind `on` (der Standard) und `off`; alles andere wird mit einer Warnung ignoriert. Während Sie in einem Textfeld tippen, kann PowerPoint den Aufruf des Modells kurz zurückhalten, und Rückgängig (Strg+Z) ist gemeinsam, kann also die letzte Änderung des Modells zurücknehmen.

```json
"env": { "PPT_FOLLOW_EDITS": "off" }
```

### Symbole in einem Netzwerk, das die Symbol-Websites sperrt

`ppt_search_icons` liest seine Symbolliste von `fonts.google.com`, und `ppt_add_svg_icon` lädt Symbole von `cdn.jsdelivr.net` herunter. Jeder Download, auch Bilder per URL, gibt nach 15 Sekunden auf und nennt den Host, den er nicht erreichen konnte. Drei Einstellungen ändern das:

| Einstellung | Standard | Wirkung |
|---|---|---|
| `PPT_ICON_BASE_URL` | `https://cdn.jsdelivr.net/npm/@material-symbols/svg-400@0.31.3` | Woher die Symbole kommen. Jede Adresse mit dem Aufbau des Pakets (`<base>/outlined/home.svg`) funktioniert: ein Spiegel wie `https://unpkg.com/@material-symbols/svg-400@0.31.3` oder eine lokale Kopie des Pakets als `file:///path/to/svg-400`. |
| `PPT_ICON_METADATA_URL` | `https://fonts.google.com/metadata/icons` | Woher die Symbolliste kommt. Speichern Sie diese Seite einmal und lassen Sie die Einstellung auf die Kopie zeigen, als `file:///path/to/icons.json`. |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | Wie viele Sekunden auf die Antwort eines Servers gewartet wird. Ein Wert, der keine positive Zahl ist, wird ignoriert (dann gilt 15). |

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

### Die Tool-Liste: Katalogmodus

Ein Client sendet mit jeder Anfrage die Beschreibung jedes Tools, das er auflistet, und die Tools dieses Servers ergeben zusammen etwa 112.000 Tokens – ein großer Teil eines Kontextfensters von 128.000 oder 200.000 Tokens, bevor die Arbeit beginnt. Standardmäßig listet der Server stattdessen drei Tools auf, etwa 700 Tokens, über die das Modell alle anderen erreicht:

| Tool | Wirkung |
|---|---|
| `ppt_describe` | Ohne Namen die Liste aller Tools, eine Zeile pro Tool. Mit Namen deren vollständige Beschreibung und Argumente. |
| `ppt_run` | Führt ein Tool aus: `{"tool": "ppt_add_textbox", "params": {...}}`. |
| `ppt_run_steps` | Führt mehrere nacheinander in einem Aufruf aus. Ein Schritt kann verwenden, was ein früherer geantwortet hat: `"$prev.shape_name"` ist der `shape_name` des vorigen Schritts, `"$2.shape_name"` der des zweiten. Der erste Schritt, der fehlschlägt, beendet den Lauf und sagt, warum, mit `resume_from`: Senden Sie dieselben Schritte erneut, den fehlerhaften korrigiert, mit `start_from` auf ihn gesetzt, und die bereits ausgeführten Schritte laufen nicht doppelt. Die Formen, die die Schritte berühren, werden einmal nach den Schritten geprüft, und was nicht stimmt, steht im eigenen `layout_issues` der Antwort. Parameter, die die meisten Schritte teilen, etwa `slide_index` oder `font_name`, lassen sich einmal in `defaults` angeben: Jeder Schritt, dessen Tool einen solchen Parameter nimmt, erhält ihn, sofern er keinen eigenen angibt. |

Die Tools selbst sind dieselben, mit denselben Argumenten, Prüfungen und Antworten, und `presentation` wird genauso übergeben. Das Modell fragt `ppt_describe`, bevor es ein Tool zum ersten Mal verwendet, was einen Aufruf kostet. Beim Bau derselben Präsentation mit 12 Folien über Claude Code erreichte der Kontext im Katalogmodus höchstens 136.000 Tokens gegenüber 206.000 mit allen aufgelisteten Tools, und der Lauf kostete ein Drittel weniger.

Was der Katalogmodus aufgibt, ist die Steuerung pro Tool im Client: Ein Tool per Name freizugeben oder zu sperren und sein Nur-Lesen-Hinweis gelten für die drei Tools oben statt für jedes einzelne. Ein Client, der darauf angewiesen ist, setzt `PPT_TOOL_MODE=full` im `env` des Servers, und jedes Tool wird unter seinem eigenen Namen aufgelistet, wie unten; `PPT_TOOL_MODE=catalog` ist der Standard. Ein anderer Wert als `catalog` oder `full` wird mit einer Warnung ignoriert, und es gilt der Katalogmodus.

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

**Mit dem VBA-Add-in, das standardmäßig aktiv ist, lehnen unter macOS 3 Tools ab, ohne es <!--mac-refusals-->11<!--/mac-refusals-->. Der Rest funktioniert.** Die ablehnenden Tools (<!--mac-refusals-->11<!--/mac-refusals--> ohne Add-in) stehen namentlich in
Abschnitt 6.1 von [MACOS_PORT.md](../MACOS_PORT.md), und ein Test sorgt dafür, dass diese Liste stimmt.

Dieselben Tools, dieselben Argumente, dieselben Antworten. Was sich unterscheidet,
ist, was das Skriptverzeichnis von PowerPoint für Mac erreicht, und wo es etwas
nicht erreicht, sagt das Tool es, statt etwas Unerwartetes zu tun.

**Das VBA von PowerPoint für Mac reicht weiter.** Der Server lädt ein kleines
Add-in, `ppt-mcp-bridge`, in PowerPoint und führt darüber den Windows-Code für
das aus, wofür das Skriptverzeichnis keine Worte hat: Tags, `ppt_select_shapes`,
`ppt_set_table_style`, das Entfernen und Kopieren einer einzelnen Animation, den
Bearbeitungstyp eines Freihandknotens, die Tools für Formatierung, Achsen, Reihen,
Typ und Daten von Diagrammen (die Daten über die Excel-Arbeitsmappe des
Diagramms, die sich kurz in Excel öffnet, wie unter Windows), die Tools für
Freihandknoten und das Gruppieren, Text in einer Gruppe, die Layouts einer
Vorlage nach Namen, das Duplizieren und Kopieren von Folien, das Bearbeiten
einer SmartArt-Grafik (Text, Knoten, Farben und Formatvorlage) und die Argumente,
die der Mac sonst ablehnt (eine QuickInfo, eine Tabellenzeile oder -spalte an
einer bestimmten Position, ein Klick-Auslöser auf einer anderen Form,
Spiegelungsgrößen, Leuchten, Schatten und Spiegelung auf Text, Text bei Überlauf
verkleinern, Lautstärke, Stummschaltung, Kürzen und Ein-/Ausblenden, eine
Diagrammformatvorlage sowie die Platzierung von Legende und Titel). Diese
bearbeiten die Form an Ort und Stelle, sodass sie ihre Animationen behält, und
die Zwischenablage wird nicht angerührt. Das Add-in reicht diese Aufrufe nur
weiter; sein Quellcode liegt in `src/backend/vba`. PowerPoint lädt es ohne
Nachfrage und behält es, bis PowerPoint beendet wird; eine Kopie der Datei
bleibt im eigenen Ordner von PowerPoint. Solange es geladen ist, können auch
andere Programme, die PowerPoint steuern dürfen, es aufrufen, aber nur innerhalb
des Objektmodells von PowerPoint, und es weigert sich, Makros auszuführen,
PowerPoint zu beenden oder auf Add-ins zuzugreifen. Wo es sich nicht laden lässt,
etwa weil Makros per Richtlinie ausgeschaltet sind, funktionieren die Tools wie
unten beschrieben. macOS fragt möglicherweise, ob die App, unter der der Server
läuft, auf Daten anderer Apps zugreifen darf; erlauben Sie es, denn das Add-in
antwortet über den Ordner von PowerPoint. Bis die Frage beantwortet ist, oder
wenn sie abgelehnt wird, funktionieren die Tools nach einer Wartezeit von zwei
Sekunden wie unten beschrieben. Das Add-in ist standardmäßig aktiv;
`PPT_MAC_VBA=off` im `env` des Servers schaltet es aus. Ein Aufruf, den das
Add-in übernommen hätte, sagt das dann in seinem `hint` oder seinen `warnings`,
so wie wenn sich das Add-in nicht laden lässt.

Unter macOS nicht verfügbar:

- **`ppt_execute_mso`** und ohne das Add-in außerdem **der Bearbeitungstyp eines
  Freihandknotens** (verschieben Sie stattdessen die Ziehpunkte des Knotens),
  **Tags, `ppt_select_shapes`, `ppt_set_table_style` und das Entfernen einer
  einzelnen Animation** (alle Animationen einer Folie zu löschen funktioniert).
  Nichts im Skriptverzeichnis erreicht sie.

Kleinere Unterschiede:

- **Rufen Sie die Tools nacheinander auf, nicht mehrere im selben Zug.** Nur
  eine Anfrage auf einmal erreicht PowerPoint, die übrigen reihen sich dahinter
  ein und kommen in der Reihenfolge heraus, in der sie eingetroffen sind. Ein
  Aufruf, der zu lange wartet, wird zurückgenommen und sagt das, ohne etwas
  geändert zu haben.
- Ohne das Add-in nehmen einige Tools ein Argument an, das keine Entsprechung
  hat, etwa eine QuickInfo auf einem Hyperlink. Diese lehnen mit einer Meldung
  ab, die das Argument nennt; ein erneuter Versuch ohne dieses Argument
  funktioniert also.
- **Video und Audio werden eingebettet, nie verknüpft**, und von den acht
  Wiedergabeeinstellungen gibt es nur Endlosschleife und das Ausblenden des
  Rahmens, mit dem Add-in außerdem Lautstärke, Stummschaltung, Kürzen und
  Ein-/Ausblenden. Das Ausblenden des Rahmens wird auf einer Folie abgelehnt, die
  bereits Animationen hat, da das Schreiben sie neu schreibt.
- Exporte werden über den eigenen Container von PowerPoint bereitgestellt und
  dann herausverschoben, da die Anwendung in einer Sandbox läuft und nicht in
  beliebige Ordner schreiben kann.
- **Ohne das Add-in werden die eigenen Layouts einer Vorlage nach Namen in der
  gespeicherten Datei der Präsentation gesucht.** Speichern Sie eine neue
  Präsentation also, bevor Sie `ppt_add_slide` nach einem Layout per Name
  fragen. PowerPoint für Mac nennt einem Skript keine Layouts, daher wird die
  Folie auf ihrem Layout eingefügt, was etwa eine Sekunde dauert. Mit dem Add-in
  wird das Layout in der geöffneten Präsentation gefunden, gespeichert oder nicht.
- Folienbilder werden aus einem PDF gerendert, statt als PNG exportiert zu
  werden. Eine Vorschau hat auf beiden Plattformen 2 Pixel pro Punkt.
- Die Automatisierungszustimmung gehört zu der Anwendung, die den Server
  gestartet hat. Wird er aus einem anderen Terminal oder Editor gestartet,
  erscheint die Abfrage erneut.
- Speichern Sie die Präsentation früh und bei jeder Pause. Das kostet nichts,
  und es wurde beobachtet, dass PowerPoint jedes geöffnete Dokument schloss und
  sich dann beendete, als hinter einem Skript eine Sandbox-Abfrage erschien
  ([#191](https://github.com/ykuwai/ppt-mcp/issues/191)).
- **Das Hinzufügen eines Diagramms läuft über die Zwischenablage**, und ohne das
  Add-in auch die übrigen Diagramm-Tools, Freihandformen und das Gruppieren.
  Der Vorgang nimmt die Zwischenablage kurz in Beschlag und stellt danach wieder
  her, was darin war. So erreichen sie ein Skriptverzeichnis, das keine Worte
  für sie hat. PowerPoint für Mac fügt in sein vorderstes Fenster ein; bei zwei
  geöffneten Präsentationen arbeiten diese Tools also mit der vorderen. Für die
  andere sagt das Tool das und ändert nichts, und `ppt_activate_presentation`
  holt sie nach vorne.
- **Ohne das Add-in erstellt das Bearbeiten eines vorhandenen Diagramms oder
  Pfads die Form neu**, und mit dem Add-in gilt das weiterhin für das Setzen der
  Größen eines Blasendiagramms. Das Tool kopiert die Form, schreibt sie um, fügt
  sie wieder ein und löscht dann das Original. Name, Position und Z-Reihenfolge
  bleiben erhalten; Animationen auf der Form nicht, und das Ergebnis sagt, wie
  viele verloren gingen. Ohne das Add-in werden einige Formatierungsargumente,
  die von der gerenderten Größe des Diagramms abhängen (`chart_style`,
  Koordinaten von Legende und Titel, die Legendenvorgaben für 8 Richtungen),
  namentlich abgelehnt.
- **Text in einer Gruppe** wird über den Namen des Elements oder über seinen
  Pfad (`"Group 4/TextBox 3"`) erreicht, mit `ppt_set_text` (der ganze Text
  oder ein Abschnitt innerhalb einer Zeile) und `ppt_format_text`. Mit dem
  Add-in wird das Element an Ort und Stelle bearbeitet. Ohne es wird die Gruppe
  kopiert, das Element umgeschrieben und die Gruppe wieder eingefügt: Die
  Elemente behalten ihre Namen, und die Gruppe verliert ihre Animationen, wie
  oben.
- Symbole werden vor dem Einfügen mit `sips` gerastert, da PowerPoint für Mac
  kein SVG lesen kann. Das erfordert macOS 13 oder neuer; ältere Systeme
  erhalten eine Ablehnung mit dem Grund statt eines leeren Felds.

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
