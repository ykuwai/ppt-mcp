<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.png" alt="PowerPoint MCP" width="480">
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

> [!WARNING]
> **Non è un prodotto Microsoft.** ppt-mcp è un progetto indipendente e open source. Non è realizzato, approvato, sponsorizzato né supportato da Microsoft, e non è in alcun modo affiliato a Microsoft. Microsoft, PowerPoint, Microsoft 365 e Office sono marchi del gruppo di società Microsoft; compaiono qui solo per indicare il software con cui questo progetto lavora.

Un server MCP (Model Context Protocol) che dà agli agenti di IA il pieno controllo di un'istanza di Microsoft PowerPoint aperta, tramite COM su Windows e Apple Events su macOS. A differenza delle librerie che lavorano sui file, come python-pptx, questo server agisce direttamente sull'applicazione PowerPoint in esecuzione.

## 🎬 Demo

Un agente che costruisce una presentazione in una finestra di PowerPoint aperta (velocità 15x):

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ Funzionalità principali

- **Controllo in tempo reale**: agisce direttamente su un'istanza di PowerPoint in esecuzione; le modifiche compaiono subito sullo schermo
- **Ampia copertura**: diapositive, forme, testo, tabelle, grafici, animazioni, SmartArt, contenuti multimediali, figure a mano libera e altro ancora
- **Sicuro per gli agenti di IA**: `ppt_activate_presentation` vincola tutti gli strumenti a un file preciso, evitando modifiche per errore alla presentazione sbagliata
- **Icone [Google Material Symbols](https://fonts.google.com/icons)**: cerca tra oltre 2.500 icone per parola chiave e le inserisce come SVG con i colori del tema
- **Colori del tema**: passa `accent1`, `accent2` e così via ovunque si indichi un colore di riempimento, linea, ombra, alone o testo, invece di valori RGB fissi; le forme seguono il tema quando cambia
- **Windows e macOS**: gli stessi strumenti, argomenti e valori restituiti su entrambi; quando PowerPoint per Mac non può fare qualcosa, lo strumento lo segnala invece di non fare nulla in silenzio

## 📋 Requisiti

- Windows 11, oppure macOS con Apple Silicon o Intel
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

Su macOS il server guida PowerPoint tramite Apple Events invece di COM. La
prima chiamata a uno strumento fa comparire la richiesta di automazione del
sistema, e lì bisogna consentire PowerPoint una volta. Immagini, icone, modelli,
temi, anteprime ed esportazioni passano per la cartella di PowerPoint, da cui
macOS 14 e successivi tengono fuori le altre app, quindi l'applicazione che
avvia il server (Terminale, un editor, Claude) ha bisogno dell'Accesso completo
al disco per quegli strumenti. Se il server viene eseguito da un terminale,
macOS può rifiutare senza chiedere; gli strumenti dicono allora quale permesso
concedere. Forme, testo, tabelle e grafici funzionano comunque. Vedi
[Supporto per macOS](#-supporto-per-macos) per ciò che cambia.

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

## 🔍 Funzionalità in dettaglio

### 🎯 Scegliere la presentazione

`ppt_activate_presentation` imposta una destinazione per la sessione, così ogni chiamata successiva lavora su quel file preciso, qualunque finestra sia attiva in PowerPoint. Per cambiare destinazione basta richiamarlo in qualsiasi momento.

```python
ppt_activate_presentation(presentation_name="report.pptx")
# All tools now operate on report.pptx
ppt_activate_presentation(presentation_name="demo.pptx")
# Switched — all tools now operate on demo.pptx
```

La presentazione attivata è un unico valore per tutto il server, e un client come Claude Desktop fa passare ogni conversazione per un solo server. Quando più conversazioni lavorano contemporaneamente su file diversi, passa `presentation` a ogni chiamata. Vale solo per quella chiamata, lascia invariata la presentazione attivata e accetta un percorso completo, un nome di file o un nome di file senza estensione. Un file che non è aperto è un errore, mai un ripiego su un altro.

```python
ppt_add_textbox(params={...}, presentation="report.pptx")
# Lands in report.pptx whatever another conversation has activated
```

### 👥 File modificati da altri nello stesso momento (Windows)

Una presentazione aperta da SharePoint o OneDrive può essere modificata da altre persone mentre il server ci lavora. Senza il Salvataggio automatico, PowerPoint recepisce ciò che gli altri hanno salvato solo quando il file viene salvato, e fino ad allora mostra "Aggiornamenti disponibili"; il server leggerebbe e scriverebbe sullo stato precedente. Per un file del genere il server se ne occupa:

- **Prima di una chiamata** unisce le modifiche degli altri, purché in questa copia non ci sia nulla di non salvato, così una lettura vede lo stato attuale. Una chiamata di scrittura le cui diapositive o forme sono state spostate dall'unione viene rifiutata senza modifiche, perché i suoi indici venivano dallo stato precedente.
- **I risultati** riportano `coauthoring`: `pending_updates` (ci sono modifiche in attesa; `ppt_save_presentation` le recepisce), `merged_updates` (sono appena state unite), `conflict`. `ppt_open_presentation`, `ppt_activate_presentation` e `ppt_get_presentation_info` lo riportano sempre, insieme a `coauthor_count`; `ppt_list_presentations` dà `pending_updates` per ogni file.
- **Un conflitto** (entrambe le parti hanno modificato lo stesso oggetto) apre la finestra di dialogo "Risolvi conflitto" di PowerPoint, a cui il modello a oggetti non può rispondere, quindi resta all'utente. Un'integrazione può invece rispondere al suo posto: `utils.coauthoring.set_conflict_resolver(fn)` registra una funzione che riceve la Presentation sul thread COM e restituisce `True` una volta risposto alla finestra; il risultato elenca allora in `overwritten` ogni diapositiva che ora differisce dalla versione di questa copia, con il testo che aveva qui.

### 📁 Supporto per i modelli

Rileva automaticamente la tua cartella personale dei modelli di PowerPoint (Registro di sistema, OneDrive o percorsi predefiniti). Usa `ppt_list_templates` per scoprire i modelli disponibili, poi `ppt_create_presentation(template_path=...)` per creare una nuova presentazione da uno qualsiasi di essi.

### 🎨 Icone Google Material Symbols

Cerca tra oltre 2.500 icone [Google Material Symbols](https://fonts.google.com/icons) con `ppt_search_icons(query="...")` e inseriscile come SVG con `ppt_add_svg_icon`:
- **3 stili**: outlined, rounded, sharp
- **Varianti piene**: imposta `filled=True`
- **Colori del tema**: `color="accent1"` usa il colore d'accento della presentazione
- **Adattamento automatico**: mantiene le proporzioni entro l'area indicata

### ⚡ Navigazione in tempo reale

Ogni operazione di scrittura porta automaticamente PowerPoint alla diapositiva di destinazione. Vedi le modifiche mentre avvengono, senza dover cambiare diapositiva a mano.

### ✍️ Formattazione del testo

- `\n`: interruzione di paragrafo (Invio). Ogni paragrafo ha il proprio punto elenco e livello di rientro.
- `\v`: interruzione di riga (Maiusc+Invio). Resta nello stesso paragrafo e ne conserva la formattazione.
- Formattazione per singolo carattere con `ppt_format_text_range`
- Controllo dell'adattamento automatico: ridurre il testo per farlo stare, ridimensionare la forma, oppure lasciarlo uscire

### 🎨 Palette predefinite e generazione automatica dei colori del tema

`ppt_set_theme_colors` offre tre modalità:
- **17 palette selezionate**: palette accessibili secondo WCAG AA in 5 categorie: Classic (`corporate_blue`, `executive`, `consulting`), Design Systems (`tailwind`, `chakra`, `open_color`, `radix`), Nature (`ocean`, `forest`, `sunset`, `sage`), Modern (`nord_light`, `pastel_deep`, `swiss`), Vibrant (`vivid`, `rainbow`, `neon_safe`)
- **Generazione da un colore principale**: indica un solo colore del marchio (`primary="#2B579A"`) per generare in automatico una palette completa e armoniosa con l'armonia dei colori (complementari divisi + analoghi)
- **Manuale**: imposta i singoli slot di colore (`accent1`, `accent2` e così via)

Le modalità si possono combinare: usa una palette predefinita come base e sovrascrivi slot specifici. Tutti i colori d'accento hanno un contrasto garantito di almeno 3:1 sul bianco.

### 🔍 Controllo tipografico

`ppt_check_typography` rileva e, se richiesto, corregge in automatico i problemi tipografici più comuni:
- **Righe vedove**: righe isolate di 1-3 caratteri prodotte dall'andata a capo automatica
- **Righe corte dopo un a capo manuale**: effetti collaterali delle interruzioni di riga manuali (`\v`)
- **Testo ridotto in automatico**: testo compresso senza avviso dalla funzione di PowerPoint che riduce il testo per adattarlo

Le correzioni automatiche comprendono l'allargamento delle caselle di testo e l'inserimento di interruzioni di riga manuali.

### 📐 Controllo del layout

`ppt_check_layout` misura una diapositiva, o l'intera presentazione, e riporta ciò che non va con dei numeri anziché con un'immagine, quindi funziona sia che il modello sappia leggere le immagini sia che non sappia:
- **Fuori dalla diapositiva**: una forma, o il suo testo, che oltrepassa un bordo della diapositiva
- **Testo eccedente**: testo che ha bisogno di più spazio di quanto gliene dia la sua casella
- **Sovrapposizione**: testo che finisce su un'altra forma o su altro testo, testo sopra le celle di una tabella o nascosto sotto una scheda posata sopra, e qualsiasi cosa aggiunta da una diapositiva che finisce sopra o attraverso la grafica propria del modello: il suo logo, una fascia laterale, una linea a piè di pagina, il filetto sotto il titolo
- **Contrasto basso**: testo che, rispetto a ciò che ha dietro, scende sotto il minimo WCAG per la sua dimensione, anche su una sfumatura, e su una foto rispetto alla parte della foto che ha sotto
- **Testo compresso**: testo su una scheda schiacciato contro uno dei suoi bordi
- **Margine stretto**: una forma più vicina al lato della diapositiva del margine che mantiene il resto della diapositiva, o portata quasi fino al bordo superiore o inferiore
- **Bordo del titolo**: un titolo le cui parole iniziano a pochi punti da dove inizia il corpo sotto di esso, che si legge come due bordi leggermente sfalsati
- **Disallineamento**: bordi a pochi punti di distanza che dovevano essere allineati
- **Spaziatura irregolare**: una riga o una colonna di forme simili con distanze diverse tra loro
- **Dimensioni irregolari**: forme simili in una riga che non hanno la stessa altezza, o in una colonna la stessa larghezza, e una riga con una scheda appena più larga delle altre
- **Testo di esempio**: lorem ipsum, "Your title here", "[Company name]" o "XX%" lasciati da un modello o da una bozza, e un grafico che contiene ancora i dati che PowerPoint mette in uno nuovo
- **Immagini deformate**: un'immagine o un logo disegnati con proporzioni diverse da quelle dell'originale; la correzione le ripristina, oppure ritaglia l'immagine sulla sua casella con `ppt_crop_picture crop_fit`
- **Testo piccolo**: testo sotto i 10 pt, che si perde in una diapositiva proiettata, misurato alla dimensione con cui PowerPoint disegna il testo che riduce per adattarlo
- **Immagini sfocate**: un'immagine disegnata più grande di quanto consentano i suoi pixel
- **Grafici**: etichette dati che si sovrappongono, oppure una legenda o un titolo posati sull'area del tracciato. Solo su Windows: PowerPoint per Mac non ha un oggetto grafico da leggere
- **Testo alternativo**: un'immagine, un grafico o un elemento SmartArt che un'utilità per la lettura dello schermo non può descrivere. `ppt_update_shape alt_text` lo imposta, e `ppt_add_svg_icon alt_text` lo assegna a un'icona mentre viene inserita; sul Mac entrambi richiedono il componente aggiuntivo VBA, e senza di esso il testo alternativo si imposta a mano
- **Caratteri**: testo in un carattere che questo computer non ha, quindi PowerPoint lo disegna con un sostituto, ed ebraico o arabo disegnati in un carattere diverso da quello richiesto
- **Testo da destra a sinistra**: su una diapositiva in ebraico o arabo, una riga di soli numeri, come "1948–1967", che PowerPoint disegna da sinistra a destra e che un lettore legge al contrario, e un paragrafo da sinistra a destra in un file scritto da un altro programma. `ppt_set_paragraph_format direction='rtl'` imposta la direzione di un paragrafo e mantiene il lato su cui è allineato
- **Segnaposto vuoti** e, per l'intera presentazione, **titoli** che cambiano dimensione, posizione, allineamento, spessore, tipo di carattere o colore da una diapositiva all'altra, o sono scritti in maiuscolo tra titoli in caratteri normali, **testo del corpo** di uno o due punti diverso dal resto della presentazione, e diapositive **senza titolo** o con **lo stesso titolo** di un'altra, che un'utilità per la lettura dello schermo e la struttura non sanno distinguere. Un titolo allineato a destra, come in una presentazione in ebraico o arabo, viene confrontato sul suo bordo destro, e un titolo su un layout che nessun'altra diapositiva usa viene confrontato con la posizione che gli assegna il suo layout

Le forme all'interno di gruppi e gli elementi SmartArt vengono controllati per ciò che dice il loro testo e per come è impostato: testo eccedente, contrasto, testo di esempio, caratteri, direzione e dimensione.

Una diapositiva viene giudicata come la disegna la presentazione in modalità Presentazione. Le righe che un'animazione mostra una alla volta nello stesso punto non si sovrappongono, una forma spostata da un percorso animazione viene giudicata dove arriva, l'icona di un suono trascinata fuori dalla diapositiva è nascosta di proposito, e una forma in attesa fuori da una diapositiva accanto a una transizione Morph (Trasformazione) viene lasciata lì. Un rilievo su una diapositiva nascosta indica che è nascosta.

Ogni problema nomina le forme e dice come correggerlo, con la chiamata allo strumento e i suoi valori. Una correzione mantiene coerente la diapositiva invece di limitarsi a eliminare il problema: una scheda cresce insieme alla sua spaziatura interna e al resto della sua riga, e una forma riportata sulla diapositiva rispetta il margine della diapositiva. Anche gli strumenti che aggiungono, copiano, spostano, ridimensionano, allineano, distribuiscono o cambiano il testo di una forma, o riempiono un segnaposto, controllano la forma che hanno toccato e riportano ogni problema nel proprio risultato, sotto `layout_issues`, così viene rilevato dalla chiamata stessa che lo ha causato. Un nuovo sfondo della diapositiva, o un nuovo riempimento sotto un testo, segnala il testo che ha reso difficile da leggere, e una modifica all'intera presentazione (tema, colori del tema, caratteri o dimensioni della diapositiva) segnala ciò che ha rotto e che prima non era rotto.

Ognuno di questi controlli rilegge la diapositiva, il che aggiunge un attimo a ogni scrittura, di più sul Mac. Per lasciare il controllo soltanto a `ppt_check_layout`, imposta `PPT_LAYOUT_CHECKS=off` nell'`env` del server; le istruzioni del server dicono allora al modello di eseguirlo ogni poche modifiche. I valori accettati sono `on` (il predefinito) e `off`; qualsiasi altro valore viene ignorato con un avviso e i controlli restano attivi. Una modifica all'intera presentazione (tema, colori del tema, carattere, caratteri predefiniti, dimensioni della diapositiva) legge ogni diapositiva prima e dopo. Su una presentazione con più di 300 forme non legge né prima né dopo, perché richiederebbe più tempo della modifica stessa, e lo segnala sotto `layout_check_skipped`, lasciando la presentazione a `ppt_check_layout`. La formattazione dei paragrafi, gli elenchi puntati, i ritagli e i formati delle immagini, il raggruppamento, gli SmartArt, i dati dei grafici, le linee, l'eliminazione di righe e colonne di tabella, la divisione delle celle e la copia delle diapositive vengono controllati allo stesso modo. Una diapositiva copiata in un'altra presentazione aperta no: il controllo legge la presentazione su cui lavora il server.

In una presentazione creata da un modello, il modello fa parte del controllo. Viene letta la grafica disegnata dal suo schema diapositiva e dai suoi layout, quindi un grafico ridimensionato sopra il logo o una nota a piè di pagina sulla riga di riservatezza vengono segnalati, e ciò che il modello ha progettato viene considerato voluto: un segnaposto ancora nei colori del tema, o il titolo più piccolo proprio di un layout per didascalie, non viene confrontato con il resto, e in una presentazione con due temi i titoli di ciascun tema vengono confrontati solo tra loro. I colori del tema impostati con `ppt_set_theme_colors` sono una scelta di chi chiama, quindi quella chiamata giudica anche i segnaposto che li usano, e così fa ogni controllo successivo una volta che il colore del testo del tema non si legge più sul suo sfondo. PowerPoint per Mac espone la grafica dello schema ma non quella di un layout, né ciò che c'è dentro un gruppo, quindi lì la grafica del layout, la posizione del suo titolo, i caratteri del tema e il testo dentro i gruppi vengono letti dal file salvato della presentazione, finché questo corrisponde a ciò che è sullo schermo. Con il componente aggiuntivo caricato, anche le forme dentro i gruppi vengono lette attraverso di esso, dove sono disegnate e come è impostato il loro testo, quindi il testo che esce da una casella in un gruppo viene segnalato anche in una presentazione non ancora salvata. In una presentazione non ancora salvata, o modificata dopo il salvataggio, il design di un layout viene considerato attraverso i suoi segnaposto.

### 📚 Skill: guide incluse nel server

Il server include due [Agent Skills](https://agentskills.io) che insegnano a un modello a usarlo bene e a creare diapositive che valga la pena guardare:

| Skill | Cosa insegna |
|---|---|
| `slide-design` | Una struttura di pagina (un titolo breve, il messaggio in una frase d'apertura, un'area oggetti che lo dimostra), un solo colore d'accento su una pagina grigio chiaro, schede piatte, diagrammi con etichette brevi, la formulazione e la punteggiatura giapponesi, e le abitudini che fanno sembrare le diapositive fatte da un'IA. Con quattordici schemi di contenuto, le pagine strutturali, e grafici e tabelle, tutto in coordinate |
| `deck-storytelling` | Pianificare una presentazione prima di costruirla: il brief, l'ordine delle pagine per una presentazione commerciale, una proposta, un report, un seminario, una presentazione aziendale o un white paper, un messaggio per pagina, una scaletta da concordare, le note del relatore |

Arrivano a un client nel modo in cui il client sa leggerle:
- **Come skill proprie del client.** Un client che supporta l'estensione MCP Skills (`io.modelcontextprotocol/skills`, nella revisione 2026-07-28 del protocollo) le elenca come `powerpoint:slide-design` e così via, e ne carica una quando un'attività lo richiede. Claude Code 2.1.331 e successivi lo fanno, nel terminale, negli IDE e nella scheda Code dell'app desktop. Per questo il server ha bisogno di mcp 2.x, che `uvx ppt-mcp` installa; con mcp 1.x le due vie seguenti continuano a funzionare.
- **Come risorse**, `skill://<name>/SKILL.md` e i file a cui rimanda, per un client che legge le risorse MCP.
- **Tramite lo strumento `ppt_read_skill`**, per qualsiasi altro client, tra cui la chat di Claude Desktop: senza argomenti elenca le skill, con `name` ne restituisce una, con `name` e `file` uno dei suoi riferimenti. Le istruzioni del server indirizzano il modello a questo strumento.

Per non offrirne nessuna, imposta `PPT_SKILLS=off` nell'`env` del server. Al client non vengono allora offerte né skill, né risorse `skill://`, né `ppt_read_skill`, e le istruzioni del server omettono i consigli di design che accompagnano le skill, così il modello costruisce le presentazioni a modo tuo. I valori accettati sono `on` (il predefinito) e `off`; qualsiasi altro valore viene ignorato con un avviso e le skill restano attive.

```json
"env": { "PPT_SKILLS": "off" }
```

## ⚙️ Configurazione avanzata

### Finestre di dialogo modali di PowerPoint

Quando PowerPoint ha una finestra di dialogo modale aperta (per esempio il selettore di layout SmartArt, la finestra Salva o la finestra Inserisci), le chiamate COM restituiscono `RPC_E_CALL_REJECTED`. Il server MCP **riprova automaticamente per un massimo di 15 secondi** (5 tentativi × 3 s), così resta connesso e reattivo anche quando una finestra di dialogo blocca PowerPoint.

**Chiusura automatica (facoltativa):** per impostazione predefinita, il server attende che tu chiuda la finestra di dialogo a mano. Per fare in modo che il server invii ESC automaticamente al primo tentativo, chiudendo la finestra senza intervento dell'utente, imposta `PPT_AUTO_DISMISS_DIALOG=true`:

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

ESC annulla senza confermare nulla, quindi non ci sono effetti collaterali distruttivi. È particolarmente utile nei flussi automatizzati in cui non c'è nessuno a chiudere le finestre di dialogo.

### PowerPoint avviato dal server

Se nessun PowerPoint è in esecuzione quando uno strumento ne ha bisogno (`ppt_create_presentation`, `ppt_open_presentation`, `ppt_connect`), il server lo avvia. Su macOS si avvia in background e non toglie il primo piano all'app in cui stai lavorando.

Quando una chiusura non lascia nessuna presentazione aperta in un PowerPoint avviato dal server, `ppt_close_presentation` chiude anche PowerPoint e lo segnala (`powerpoint_quit`). Un PowerPoint avviato da te non viene mai chiuso, e nemmeno uno che ha ancora una presentazione aperta (su Windows, anche un file aperto in Visualizzazione protetta). Passa `keep_powerpoint_open=true` per lasciarlo in esecuzione, per esempio per aprire subito un'altra presentazione. Finché uno strumento non avvia di nuovo PowerPoint, gli strumenti che ne hanno bisogno rispondono che PowerPoint non è in esecuzione, dove altrimenti avrebbero restituito un elenco vuoto. Su Windows, un file aperto in Visualizzazione protetta compare in `ppt_list_presentations` sotto `protected_view`, e `ppt_close_presentation` lo chiude per nome, senza salvarlo.

### Lavorare nella stessa presentazione del modello

Ogni scrittura porta la finestra della presentazione alla diapositiva su cui lavora, così vedi dove si trova il modello. Per lavorare tu stesso nella presentazione nello stesso momento, senza che la finestra salti a un'altra diapositiva, imposta `PPT_FOLLOW_EDITS=off` nell'`env` del server. Le modifiche vengono applicate allo stesso modo; solo la finestra resta dove l'hai lasciata. `ppt_goto_slide` la sposta comunque quando richiesto. I valori accettati sono `on` (il predefinito) e `off`; qualsiasi altro valore viene ignorato con un avviso. Mentre scrivi in una casella di testo PowerPoint può trattenere per un attimo la chiamata del modello, e l'annullamento (Ctrl+Z) è condiviso, quindi può annullare l'ultima modifica del modello.

```json
"env": { "PPT_FOLLOW_EDITS": "off" }
```

### Icone su una rete che blocca i siti delle icone

`ppt_search_icons` legge l'elenco delle icone da `fonts.google.com`, e `ppt_add_svg_icon` scarica le icone da `cdn.jsdelivr.net`. Ogni download, comprese le immagini da URL, si interrompe dopo 15 secondi e indica quale host non è riuscito a raggiungere. Tre impostazioni cambiano questo comportamento:

| Impostazione | Predefinito | Cosa fa |
|---|---|---|
| `PPT_ICON_BASE_URL` | `https://cdn.jsdelivr.net/npm/@material-symbols/svg-400@0.31.3` | Da dove arrivano le icone. Va bene qualsiasi indirizzo con la struttura del pacchetto (`<base>/outlined/home.svg`): un mirror come `https://unpkg.com/@material-symbols/svg-400@0.31.3`, o una copia locale del pacchetto come `file:///path/to/svg-400`. |
| `PPT_ICON_METADATA_URL` | `https://fonts.google.com/metadata/icons` | Da dove arriva l'elenco delle icone. Salva quella pagina una volta e fai puntare questa impostazione alla copia, come `file:///path/to/icons.json`. |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | Secondi di attesa della risposta di un server. Un valore che non sia un numero positivo viene ignorato (si usa 15). |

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

### L'elenco degli strumenti: modalità catalogo

Un client invia la descrizione di ogni strumento che elenca a ogni richiesta, e gli strumenti di questo server arrivano a circa 112k token, una buona parte di una finestra da 128k o 200k prima ancora di cominciare a lavorare. Per impostazione predefinita il server elenca invece tre strumenti, circa 700 token, e il modello raggiunge tutti gli altri attraverso di essi:

| Strumento | Cosa fa |
|---|---|
| `ppt_describe` | Senza nomi, l'elenco di tutti gli strumenti, una riga ciascuno. Con dei nomi, la loro descrizione completa e i loro argomenti. |
| `ppt_run` | Esegue uno strumento: `{"tool": "ppt_add_textbox", "params": {...}}`. |
| `ppt_run_steps` | Ne esegue diversi in ordine, in una sola chiamata. Un passo può usare ciò che ha risposto uno precedente: `"$prev.shape_name"` è lo `shape_name` del passo precedente, `"$2.shape_name"` quello del secondo passo. Il primo passo che fallisce interrompe l'esecuzione e dice perché, con `resume_from`: invia di nuovo gli stessi passi, con quello corretto e `start_from` impostato su di esso, e i passi già andati a segno non vengono eseguiti due volte. Le forme toccate dai passi vengono controllate una sola volta, dopo i passi, e ciò che non va si trova nel `layout_issues` della risposta stessa. I parametri condivisi dalla maggior parte dei passi, come `slide_index` o `font_name`, si possono indicare una volta sola in `defaults`: ogni passo il cui strumento li accetta li riceve, a meno che il passo non indichi un valore proprio. |

Gli strumenti in sé sono gli stessi, con gli stessi argomenti, controlli e risposte, e `presentation` si passa allo stesso modo. Il modello consulta `ppt_describe` prima di usare uno strumento per la prima volta, il che costa una chiamata. Costruendo la stessa presentazione di 12 diapositive con Claude Code, il contesto ha raggiunto un massimo di 136k token in modalità catalogo contro 206k con tutti gli strumenti elencati, e l'esecuzione è costata un terzo in meno.

Ciò a cui la modalità catalogo rinuncia è il controllo per singolo strumento nel client: approvare o bloccare uno strumento per nome, e la sua indicazione di sola lettura, valgono per i tre strumenti qui sopra anziché per ciascuno. Un client che si basa su questo imposta `PPT_TOOL_MODE=full` nell'`env` del server, e ogni strumento viene elencato con il proprio nome, come qui sotto; `PPT_TOOL_MODE=catalog` è il predefinito. Un valore diverso da `catalog` o `full` viene ignorato con un avviso, e si usa la modalità catalogo.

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

**Con il componente aggiuntivo VBA, attivo per impostazione predefinita, su macOS 3 strumenti rifiutano di funzionare; senza di esso, il numero sale a <!--mac-refusals-->11<!--/mac-refusals-->. Gli altri funzionano.** L'elenco di questi strumenti (<!--mac-refusals-->11<!--/mac-refusals-->) per nome si trova nella
sezione 6.1 di [MACOS_PORT.md](../MACOS_PORT.md), e un test garantisce che quell'elenco resti esatto.

Gli stessi strumenti, gli stessi argomenti, le stesse risposte. Ciò che cambia è
quanto raggiunge il dizionario di scripting di PowerPoint per Mac, e dove non
raggiunge qualcosa, lo strumento lo segnala invece di fare qualcosa di inatteso.

**Il VBA di PowerPoint per Mac arriva più lontano.** Il
server carica in PowerPoint un piccolo componente aggiuntivo, `ppt-mcp-bridge`,
ed esegue attraverso di esso il codice di Windows per ciò per cui il dizionario
di scripting non ha parole: i tag, `ppt_select_shapes`, `ppt_set_table_style`,
la rimozione e la copia di una singola animazione, il tipo di modifica di un
nodo di una figura a mano libera, gli strumenti per formattazione, assi, serie,
tipo e dati dei grafici (i dati tramite la cartella di lavoro Excel del grafico,
che si apre in Excel per un attimo, come su Windows), gli strumenti per i nodi
delle figure a mano libera e il raggruppamento, il testo dentro un gruppo, i
layout di un modello per nome, la duplicazione e la copia di diapositive, la
modifica di uno SmartArt (il testo, i nodi, i colori e lo stile), e gli
argomenti che altrimenti il Mac rifiuta (la descrizione comando di un
collegamento, una riga o colonna di tabella in una posizione precisa, un
trigger al clic su un'altra forma, le dimensioni del riflesso, alone, ombra e
riflesso sul testo, la riduzione del testo per adattarlo, volume, disattivazione
dell'audio, taglio e dissolvenze, uno stile di grafico e la posizione di legenda
e titolo). Questi modificano la forma sul posto, quindi conserva le sue
animazioni, e gli Appunti non vengono toccati. Il componente aggiuntivo si
limita a inoltrare quelle chiamate; il suo codice sorgente si trova in
`src/backend/vba`. PowerPoint lo carica senza chiedere e lo mantiene finché
PowerPoint non viene chiuso; una copia del file resta nella cartella di
PowerPoint. Mentre è caricato, anche altri programmi autorizzati a controllare
PowerPoint possono chiamarlo, ma solo entro il modello a oggetti di PowerPoint,
e si rifiuta di eseguire macro, chiudere PowerPoint o raggiungere componenti
aggiuntivi. Dove non può essere caricato, per esempio quando le macro sono
disattivate dai criteri aziendali, gli strumenti funzionano come descritto più
sotto. macOS può chiedere se l'app che esegue il server può accedere ai dati di
altre app; consentilo, perché il componente aggiuntivo risponde attraverso la
cartella di PowerPoint. Finché non si risponde, o se si rifiuta, gli strumenti
funzionano come descritto più sotto dopo un'attesa di due secondi. È attivo per
impostazione predefinita; `PPT_MAC_VBA=off` nell'`env` del server lo disattiva.
Una chiamata che il componente aggiuntivo avrebbe gestito lo segnala allora nel
suo `hint` o nei suoi `warnings`, come quando il componente aggiuntivo non può
essere caricato.

Non disponibile su macOS:

- **`ppt_execute_mso`**, e senza il componente aggiuntivo anche **il tipo di
  modifica di un nodo di una figura a mano libera** (sposta invece le maniglie
  del nodo), **i tag, `ppt_select_shapes`, `ppt_set_table_style` e la rimozione
  di una singola animazione** (cancellare tutte le animazioni di una diapositiva
  funziona). Niente nel dizionario li raggiunge.

Differenze minori:

- **Chiama gli strumenti uno dopo l'altro, non diversi nello stesso turno.** A
  PowerPoint arriva una sola richiesta alla volta, quindi le altre si mettono in
  coda dietro di essa ed escono nell'ordine in cui sono arrivate, qualunque esso
  sia. Una chiamata lasciata in attesa troppo a lungo viene ritirata e lo
  segnala, senza aver cambiato nulla.
- Senza il componente aggiuntivo, alcuni strumenti accettano un argomento che
  non ha un equivalente, per esempio la descrizione comando di un collegamento
  ipertestuale. Questi rifiutano con un messaggio che nomina l'argomento, quindi
  basta toglierlo e riprovare.
- **Video e audio vengono inseriti incorporati, mai collegati**, e delle otto
  impostazioni di riproduzione esistono solo la riproduzione a ciclo continuo e
  l'occultamento del fotogramma, e con il componente aggiuntivo volume,
  disattivazione dell'audio, taglio e dissolvenze. Nascondere il fotogramma
  viene rifiutato su una diapositiva che ha già delle animazioni, perché
  scriverlo le riscrive.
- Le esportazioni passano per il contenitore di PowerPoint e vengono poi
  spostate fuori, perché l'applicazione è in sandbox e non può scrivere in
  cartelle arbitrarie.
- **Senza il componente aggiuntivo, i layout propri di un modello vengono
  cercati per nome nel file salvato della presentazione**, quindi salva una
  nuova presentazione prima di chiedere un layout per nome a `ppt_add_slide`.
  PowerPoint per Mac non fornisce a uno script il nome di alcun layout, quindi
  la diapositiva viene incollata con il suo layout, il che richiede circa un
  secondo. Con il componente aggiuntivo il layout viene trovato nella
  presentazione aperta, salvata o meno.
- Le immagini delle diapositive vengono generate da un PDF invece di essere
  esportate come PNG. Un'anteprima ha 2 pixel per punto su entrambe le
  piattaforme.
- Il consenso all'automazione appartiene all'applicazione che ha avviato il
  server, quindi eseguirlo da un altro terminale o editor fa ricomparire la
  richiesta.
- Salva la presentazione presto e a ogni pausa. Non costa nulla, e si è visto
  PowerPoint chiudere tutti i documenti aperti e poi uscire quando una richiesta
  della sandbox è comparsa dietro uno script
  ([#191](https://github.com/ykuwai/ppt-mcp/issues/191)).
- **L'aggiunta di un grafico passa per gli Appunti**, e senza il componente
  aggiuntivo anche gli altri strumenti per i grafici, le figure a mano libera e
  il raggruppamento. L'operazione occupa gli Appunti per un attimo e poi
  ripristina ciò che c'era. È così che raggiungono un dizionario che non ha
  parole per loro. PowerPoint per Mac incolla nella finestra in primo piano,
  quindi con due presentazioni aperte questi strumenti lavorano su quella in
  primo piano; per l'altra, lo strumento lo segnala e non cambia nulla, e
  `ppt_activate_presentation` la porta in primo piano.
- **Senza il componente aggiuntivo, modificare un grafico o una figura a mano
  libera esistente ricrea la forma**, e con esso lo fa ancora l'impostazione
  delle dimensioni delle bolle di un grafico a bolle. Lo strumento copia la
  forma, la riscrive, la incolla di nuovo e poi elimina l'originale. Il nome, la
  posizione e l'ordine z vengono mantenuti; le animazioni della forma no, e il
  risultato indica quante ne sono andate perse. Senza il componente aggiuntivo,
  alcuni argomenti di formattazione che dipendono dalle dimensioni con cui il
  grafico viene disegnato (`chart_style`, le coordinate di legenda e titolo, le
  posizioni predefinite della legenda in 8 direzioni) vengono rifiutati per nome.
- **Il testo dentro un gruppo** si raggiunge con il nome del membro, oppure con
  il suo percorso (`"Group 4/TextBox 3"`), tramite `ppt_set_text` (il testo
  intero, o una porzione dentro una riga) e `ppt_format_text`. Con il componente
  aggiuntivo il membro viene modificato sul posto. Senza di esso il gruppo viene
  copiato, il membro riscritto e il gruppo incollato di nuovo: i membri
  conservano i loro nomi, e il gruppo perde le sue animazioni, come sopra.
- Le icone vengono rasterizzate con `sips` prima di essere inserite, perché
  PowerPoint per Mac non sa leggere un SVG. Questo richiede macOS 13 o
  successivo; i sistemi più vecchi ricevono un rifiuto che ne indica il motivo
  invece di una casella vuota.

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
