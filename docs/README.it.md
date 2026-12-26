<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.svg" alt="PowerPoint MCP" width="480">
</p>

<p align="center">
  <a href="../README.md">English (en)</a> · <a href="README.ja.md">日本語 (ja)</a> · <a href="README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="README.yue.md">粵語 (yue)</a> · <a href="README.es.md">Español (es)</a> · <a href="README.pt-BR.md">Português (pt-BR)</a> · <a href="README.fr.md">Français (fr)</a> · <strong>Italiano (it)</strong> · <a href="README.de.md">Deutsch (de)</a> · <a href="README.ru.md">Русский (ru)</a> · <a href="README.he.md">עברית (he)</a> · <a href="README.ar.md">العربية (ar)</a>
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
  <strong>PowerPoint controllato in tempo reale su Windows e macOS:<br>un server MCP con <!--tools-->160<!--/tools--> strumenti per agenti di IA e sviluppatori.</strong>
</p>

<p align="center">
  🧩 Uno dei tre progetti gemelli per le app di Office: <strong>PowerPoint</strong> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

Un server MCP (Model Context Protocol) che dà agli agenti di IA il pieno controllo di un'istanza di Microsoft PowerPoint aperta, tramite COM su Windows e Apple Events su macOS. A differenza delle librerie che lavorano sui file, come python-pptx, questo server agisce direttamente sull'applicazione PowerPoint in esecuzione.

## 🎬 Demo

Un agente che costruisce una presentazione in una finestra di PowerPoint aperta (velocità 15x):

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ Funzionalità principali

- **Controllo in tempo reale** — Lavora nel PowerPoint che hai aperto. Le modifiche compaiono sullo schermo mentre vengono fatte e la finestra segue ogni intervento
- **Ampia copertura** — Diapositive, forme, testo, tabelle, grafici, animazioni, SmartArt, contenuti multimediali, figure a mano libera e altro
- **Sempre sul file giusto** — L'agente sceglie una presentazione e ogni modifica finisce lì, qualunque finestra sia in primo piano
- **Icone** — Oltre 2.500 [Google Material Symbols](https://fonts.google.com/icons), inserite nei colori del tema
- **Colori del tema** — Forme e testo usano i colori del tema, quindi un nuovo tema o una nuova palette ricolora l'intera presentazione
- **Controlla il proprio lavoro** — Dopo ogni modifica il server misura la diapositiva e segnala testo che trabocca o si sovrappone, contrasto basso, forme non allineate e problemi simili, con il modo di correggerli
- **Guide di design incluse** — Due guide insegnano al modello a pianificare una presentazione e a impaginare diapositive pulite
- **Windows e macOS** — Gli stessi strumenti su entrambi. Dove PowerPoint per Mac non può fare qualcosa, lo strumento lo dice

## 📋 Requisiti

- Windows 11, oppure macOS con Apple Silicon o Intel
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

Su macOS la prima chiamata a uno strumento chiede di consentire all'app che avvia il server (Terminale, il tuo editor o Claude) di controllare PowerPoint. Immagini, icone, modelli ed esportazioni richiedono anche l'Accesso completo al disco per quell'app. Vedi [Supporto per macOS](#-supporto-per-macos) per le differenze.

## 🚀 Per iniziare

Configurazione standard, valida per Claude Desktop, Cursor, `.mcp.json` e la maggior parte degli altri client MCP:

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

**Ambito utente** (disponibile in tutti i progetti)
```bash
claude mcp add --scope user powerpoint uvx ppt-mcp
```

**Ambito progetto** (salvato in `.mcp.json`, condiviso con il tuo team)
```bash
claude mcp add --scope project powerpoint uvx ppt-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ppt-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJwcHQtbWNwIl19)

Oppure aggiungilo a mano in `~/.cursor/mcp.json` con la configurazione standard qui sopra.

### Claude Desktop

Modifica `%APPDATA%\Claude\claude_desktop_config.json` con la configurazione standard qui sopra.

### Codex

Modifica `~/.codex/config.toml`:

```toml
[mcp_servers.ppt-mcp]
command = "uvx"
args = ["ppt-mcp"]
```

Oppure usa la configurazione JSON standard qui sopra in `.codex/config.json`.

### VS Code

```bash
code --add-mcp '{"name":"powerpoint","command":"uvx","args":["ppt-mcp"]}'
```

### Senza rete

Per un computer senza rete o senza uv, scarica dalle [versioni pubblicate](https://github.com/ykuwai/ppt-mcp/releases) il pacchetto offline adatto: Windows x64, Windows su ARM o macOS su Apple Silicon. Contiene Python, il server e tutto il necessario, e i passaggi sono nel suo `README.txt`.

### Dal codice sorgente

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

## 🛠️ Categorie di strumenti

L'elenco completo degli strumenti, per categoria, si trova in [TOOLS.md](../TOOLS.md) (in inglese).

## 💡 Esempi di prompt

Basta descrivere ciò che vuoi con parole tue, senza scrivere codice.

---

**Semplice**: solo l'argomento

> *"Create a 3-slide intro deck for a productivity app called Flowly."*

<details>
<summary>Mostra le diapositive</summary>
<br>
<img src="../assets/examples/example1/Slide1.png" width="640">
<img src="../assets/examples/example1/Slide2.png" width="640">
<img src="../assets/examples/example1/Slide3.png" width="640">
</details>

---

**Con indicazioni di stile**: argomento + stile visivo

> *"Make a 4-slide presentation on the benefits of async work. Dark navy style, add icons for each benefit."*

<details>
<summary>Mostra le diapositive</summary>
<br>
<img src="../assets/examples/example2/Slide1.png" width="640">
<img src="../assets/examples/example2/Slide2.png" width="640">
<img src="../assets/examples/example2/Slide3.png" width="640">
<img src="../assets/examples/example2/Slide4.png" width="640">
</details>

---

**Dettagliato**: argomento + intento grafico + struttura delle diapositive

> *"Build a 5-slide pitch for an AI note-taking app called NoteAI. White background, teal accent. Slides: title, problem, solution, features with icons, closing."*

<details>
<summary>Mostra le diapositive</summary>
<br>
<img src="../assets/examples/example3/Slide1.png" width="640">
<img src="../assets/examples/example3/Slide2.png" width="640">
<img src="../assets/examples/example3/Slide3.png" width="640">
<img src="../assets/examples/example3/Slide4.png" width="640">
<img src="../assets/examples/example3/Slide5.png" width="640">
</details>

---

**Parole chiave di design che migliorano il risultato:**

| Aspetto | Parole chiave / frasi | Cosa fa |
|---|---|---|
| **Icone** | `add icons` · `icon for each point` · `use icons throughout` | Cerca in Google Material Symbols e posiziona da solo icone SVG nitide |
| **Combinazione di colori** | `dark navy` · `white background` · `monochrome` · `light gray` | Definisce la palette generale e l'atmosfera |
| **Colore d'accento** | `teal accent` · `blue accent` · `brand color #2563EB` | Applica un colore di risalto preciso a titoli, icone e forme |
| **Tono dello stile** | `modern minimal` · `bold and vibrant` · `clean and professional` · `playful` | Indica la personalità visiva complessiva |
| **Tipo di presentazione** | `pitch deck` · `investor presentation` · `workshop slides` · `status report` | Orienta layout e densità dei contenuti verso lo scopo voluto |
| **Struttura delle diapositive** | `Slides: title, problem, solution, features, CTA` · `4 slides` | Fissa in anticipo il filo narrativo e il numero di diapositive |
| **Layout** | `card layout` · `two-column` · `centered` · `full-bleed background` | Determina come si dispone il contenuto su ogni diapositiva |
| **Densità del testo** | `minimal text` · `one message per slide` · `bullet points` | Controlla quanto testo compare e come è formattato |
| **Sfondi** | `gradient background` · `solid dark background` · `soft light background` | Indica il trattamento dello sfondo in tutte le diapositive |
| **Enfasi** | `highlight key numbers` · `bold headings` · `accent bar on each slide` | Attira l'attenzione sulle informazioni più importanti |

## 📚 Skill

Il server include due guide per il modello. `slide-design` tratta impaginazione, colore, schede, diagrammi e grafici, e `deck-storytelling` la pianificazione di una presentazione prima di costruirla. Un client che supporta le skill MCP, come Claude Code 2.1.331 o successivo, le carica come skill proprie, e qualsiasi altro client le legge tramite il server. Imposta `PPT_SKILLS=off` per escluderle.

## ⚙️ Configurazione avanzata

Si impostano nell'`env` del server.

| Impostazione | Predefinito | Cosa fa |
|---|---|---|
| `PPT_TOOL_MODE` | `catalog` | `catalog` elenca tre strumenti (`ppt_describe`, `ppt_run`, `ppt_run_steps`) che raggiungono tutti gli altri, risparmiando gran parte della finestra di contesto. `full` elenca ogni strumento con il proprio nome, per i client che approvano o bloccano gli strumenti uno per uno |
| `PPT_FOLLOW_EDITS` | `on` | `off` lascia la finestra dove l'hai messa mentre il modello modifica, così puoi lavorare nella stessa presentazione |
| `PPT_LAYOUT_CHECKS` | `on` | `off` salta il controllo dopo ogni modifica, rendendo le modifiche più veloci |
| `PPT_SKILLS` | `on` | `off` esclude le guide di design |
| `PPT_AUTO_DISMISS_DIALOG` | `false` | `true` chiude una finestra di dialogo rimasta aperta in PowerPoint invece di aspettarti |
| `PPT_MAC_VBA` | `on` | `off` non carica il componente aggiuntivo su macOS |
| `PPT_ICON_BASE_URL` | jsDelivr | Da dove vengono scaricate le icone, come un mirror o una copia locale (`file:///...`) su una rete che blocca i siti delle icone |
| `PPT_ICON_METADATA_URL` | Google Fonts | Da dove arriva l'elenco delle icone. Va bene anche una copia salvata |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | Secondi di attesa per un download |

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

## 🍎 Supporto per macOS

Gli stessi strumenti funzionano su macOS, con alcuni limiti dove PowerPoint per Mac non arriva. Il server carica in PowerPoint un piccolo componente aggiuntivo VBA che colma gran parte di queste lacune. Con esso 3 strumenti non sono disponibili, senza <!--mac-refusals-->11<!--/mac-refusals-->. [MACOS_PORT.md](https://github.com/ykuwai/ppt-mcp/blob/main/MACOS_PORT.md) li elenca insieme a tutte le altre differenze.

- Lascia che gli strumenti girino uno alla volta, non diversi insieme
- Alcune modifiche a grafici e forme passano per un attimo dagli appunti, poi rimettono ciò che c'era
- Salva spesso la presentazione

## 🧩 Progetti gemelli

PowerPoint MCP è uno dei tre progetti gemelli che mettono a disposizione degli agenti di IA le app di Office aperte sul tuo computer. Sono costruiti allo stesso modo: ognuno guida l'app vera e propria aperta sul tuo desktop (tramite COM su Windows e Apple Events su macOS), funziona su entrambe le piattaforme ed elenca i propri strumenti in modalità catalogo. Usali insieme per l'intera suite Office:

| Progetto | App | Installazione | Manutentore |
|---|---|---|---|
| **ppt-mcp** (questo progetto) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Per esempio, un solo agente può leggere i dati di un report Word, costruirci delle slide in PowerPoint e lasciare in Outlook una bozza con la presentazione allegata.

## 🤝 Contribuire

Le pull request sono benvenute. Basale su `develop`, un argomento ciascuna, con i test; il resto si trova in [CONTRIBUTING.md](../CONTRIBUTING.md).

## 📄 Licenza

MIT

## 🙏 Riconoscimenti

- [@AlonSoko](https://github.com/AlonSoko): uno dei principali contributori, con decine di pull request
- [FastMCP](https://github.com/jlowin/fastmcp): framework pythonico per server MCP
- [pywin32](https://github.com/mhammond/pywin32): automazione COM su Windows
- [appscript](https://github.com/hhas/appscript): bridge Apple Event per macOS
- [Model Context Protocol](https://modelcontextprotocol.io/): di Anthropic

<sub>Non è un prodotto Microsoft. Microsoft, PowerPoint, Microsoft 365 e Office sono marchi del gruppo di società Microsoft; compaiono qui solo per indicare il software con cui questo progetto lavora.</sub>
