<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.svg" alt="PowerPoint MCP" width="480">
</p>

<p align="center">
  <a href="../README.md">English (en)</a> · <a href="README.ja.md">日本語 (ja)</a> · <a href="README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="README.yue.md">粵語 (yue)</a> · <a href="README.es.md">Español (es)</a> · <a href="README.pt-BR.md">Português (pt-BR)</a> · <strong>Français (fr)</strong> · <a href="README.it.md">Italiano (it)</a> · <a href="README.de.md">Deutsch (de)</a> · <a href="README.ru.md">Русский (ru)</a> · <a href="README.he.md">עברית (he)</a> · <a href="README.ar.md">العربية (ar)</a>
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
  <strong>PowerPoint piloté en temps réel sous Windows et macOS —<br>un serveur MCP avec <!--tools-->160<!--/tools--> outils pour les agents IA et les développeurs.</strong>
</p>

<p align="center">
  🧩 L'un des trois projets frères pour les applications Office : <strong>PowerPoint</strong> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

Un serveur MCP (Model Context Protocol) qui donne aux agents IA le contrôle complet d'un Microsoft PowerPoint en cours d'exécution, via COM sous Windows et Apple Events sous macOS. Contrairement aux bibliothèques qui travaillent sur des fichiers, comme python-pptx, ce serveur agit directement dans l'application PowerPoint ouverte.

## 🎬 Démo

Un agent qui construit une présentation dans une fenêtre PowerPoint ouverte (vitesse x15) :

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ Fonctionnalités principales

- **Contrôle en temps réel** — Travaille dans le PowerPoint que vous avez ouvert. Les modifications apparaissent à l'écran au fur et à mesure et la fenêtre suit chaque édition
- **Large couverture** — Diapositives, formes, texte, tableaux, graphiques, animations, SmartArt, médias, formes libres et plus
- **Toujours sur le bon fichier** — L'agent choisit une présentation et chaque modification y arrive, quelle que soit la fenêtre au premier plan
- **Icônes** — Plus de 2 500 [Google Material Symbols](https://fonts.google.com/icons), insérées aux couleurs du thème
- **Couleurs du thème** — Formes et texte prennent les couleurs du thème, si bien qu'un nouveau thème ou une nouvelle palette recolore toute la présentation
- **Vérifie son propre travail** — Après chaque modification, le serveur mesure la diapositive et signale le texte qui déborde ou se chevauche, le contraste insuffisant, les formes mal alignées et autres problèmes du même genre, avec la manière de les corriger
- **Guides de conception inclus** — Deux guides apprennent au modèle à planifier une présentation et à composer des diapositives nettes
- **Windows et macOS** — Les mêmes outils sur les deux. Quand PowerPoint pour Mac ne peut pas faire quelque chose, l'outil le dit

## 📋 Prérequis

- Windows 11, ou macOS sur Apple Silicon ou Intel
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

Sur macOS, le premier appel d'outil vous demande d'autoriser l'application qui lance le serveur (Terminal, votre éditeur ou Claude) à contrôler PowerPoint. Les images, icônes, modèles et exportations demandent aussi l'Accès complet au disque pour cette application. Voir [Prise en charge de macOS](#-prise-en-charge-de-macos) pour les différences.

## 🚀 Prise en main

Configuration standard — fonctionne dans Claude Desktop, Cursor, `.mcp.json` et la plupart des autres clients MCP :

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

**Portée utilisateur** (disponible dans tous les projets)
```bash
claude mcp add --scope user powerpoint uvx ppt-mcp
```

**Portée projet** (enregistré dans `.mcp.json`, partagé avec votre équipe)
```bash
claude mcp add --scope project powerpoint uvx ppt-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ppt-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJwcHQtbWNwIl19)

Ou ajoutez-le à la main dans `~/.cursor/mcp.json` avec la configuration standard ci-dessus.

### Claude Desktop

Modifiez `%APPDATA%\Claude\claude_desktop_config.json` avec la configuration standard ci-dessus.

### Codex

Modifiez `~/.codex/config.toml` :

```toml
[mcp_servers.ppt-mcp]
command = "uvx"
args = ["ppt-mcp"]
```

Ou utilisez la configuration JSON standard ci-dessus dans `.codex/config.json`.

### VS Code

```bash
code --add-mcp '{"name":"powerpoint","command":"uvx","args":["ppt-mcp"]}'
```

### Sans réseau

Pour un ordinateur sans réseau ou sans uv, téléchargez depuis les [versions publiées](https://github.com/ykuwai/ppt-mcp/releases) le paquet hors ligne qui lui correspond : Windows x64, Windows sur ARM ou macOS sur Apple Silicon. Il contient Python, le serveur et tout ce dont il a besoin, et son `README.txt` indique la marche à suivre.

### Depuis les sources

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

## 🛠️ Catégories d'outils

La liste complète des outils, par catégorie, se trouve dans [TOOLS.md](../TOOLS.md) (en anglais).

## 💡 Exemples de requêtes

Décrivez simplement ce que vous voulez, en langage courant — aucun code n'est nécessaire.

---

**Simple** — le sujet seulement

> *« Crée une présentation d'introduction de 3 diapositives pour une application de productivité appelée Flowly. »*

<details>
<summary>Voir les diapositives</summary>
<br>
<img src="../assets/examples/example1/Slide1.png" width="640">
<img src="../assets/examples/example1/Slide2.png" width="640">
<img src="../assets/examples/example1/Slide3.png" width="640">
</details>

---

**Avec une direction de style** — le sujet et le style visuel

> *« Fais une présentation de 4 diapositives sur les avantages du travail asynchrone. Style bleu marine foncé, avec une icône pour chaque avantage. »*

<details>
<summary>Voir les diapositives</summary>
<br>
<img src="../assets/examples/example2/Slide1.png" width="640">
<img src="../assets/examples/example2/Slide2.png" width="640">
<img src="../assets/examples/example2/Slide3.png" width="640">
<img src="../assets/examples/example2/Slide4.png" width="640">
</details>

---

**Détaillé** — le sujet, l'intention graphique et la structure des diapositives

> *« Construis un pitch de 5 diapositives pour une application de prise de notes par IA appelée NoteAI. Fond blanc, accent bleu-vert. Diapositives : titre, problème, solution, fonctionnalités avec icônes, conclusion. »*

<details>
<summary>Voir les diapositives</summary>
<br>
<img src="../assets/examples/example3/Slide1.png" width="640">
<img src="../assets/examples/example3/Slide2.png" width="640">
<img src="../assets/examples/example3/Slide3.png" width="640">
<img src="../assets/examples/example3/Slide4.png" width="640">
<img src="../assets/examples/example3/Slide5.png" width="640">
</details>

---

**Mots-clés de conception qui améliorent le résultat :**

| Aspect | Mots-clés / expressions | Effet |
|---|---|---|
| **Icônes** | `add icons` · `icon for each point` · `use icons throughout` | Recherche dans Google Material Symbols et place automatiquement des icônes SVG nettes |
| **Jeu de couleurs** | `dark navy` · `white background` · `monochrome` · `light gray` | Définit la palette générale et l'ambiance |
| **Couleur d'accent** | `teal accent` · `blue accent` · `brand color #2563EB` | Applique une couleur de mise en valeur précise aux titres, aux icônes et aux formes |
| **Ton du style** | `modern minimal` · `bold and vibrant` · `clean and professional` · `playful` | Donne la personnalité visuelle d'ensemble |
| **Type de présentation** | `pitch deck` · `investor presentation` · `workshop slides` · `status report` | Oriente la mise en page et la densité du contenu vers l'usage visé |
| **Structure** | `Slides: title, problem, solution, features, CTA` · `4 slides` | Fixe d'emblée le fil narratif et le nombre de diapositives |
| **Mise en page** | `card layout` · `two-column` · `centered` · `full-bleed background` | Détermine l'agencement du contenu sur chaque diapositive |
| **Densité du texte** | `minimal text` · `one message per slide` · `bullet points` | Règle la quantité de texte et sa mise en forme |
| **Arrière-plans** | `gradient background` · `solid dark background` · `soft light background` | Précise le traitement de l'arrière-plan sur toutes les diapositives |
| **Mise en avant** | `highlight key numbers` · `bold headings` · `accent bar on each slide` | Attire l'attention sur les informations les plus importantes |

## 📚 Skills

Le serveur est livré avec deux guides pour le modèle. `slide-design` traite de la mise en page, de la couleur, des cartes, des schémas et des graphiques, et `deck-storytelling` de la préparation d'une présentation avant de la construire. Un client qui prend en charge les skills MCP, comme Claude Code 2.1.331 ou ultérieur, les charge comme ses propres skills, et tout autre client les lit via le serveur. Définissez `PPT_SKILLS=off` pour les retirer.

## ⚙️ Configuration avancée

Ils se définissent dans le `env` du serveur.

| Réglage | Par défaut | Effet |
|---|---|---|
| `PPT_TOOL_MODE` | `catalog` | `catalog` liste trois outils (`ppt_describe`, `ppt_run`, `ppt_run_steps`) qui donnent accès à tous les autres, ce qui économise une grande partie de la fenêtre de contexte. `full` liste chaque outil sous son propre nom, pour les clients qui approuvent ou bloquent les outils un par un |
| `PPT_FOLLOW_EDITS` | `on` | `off` laisse la fenêtre là où vous l'avez mise pendant que le modèle édite, pour travailler dans la même présentation |
| `PPT_LAYOUT_CHECKS` | `on` | `off` saute la vérification après chaque modification, ce qui accélère les éditions |
| `PPT_SKILLS` | `on` | `off` retire les guides de conception |
| `PPT_AUTO_DISMISS_DIALOG` | `false` | `true` ferme une boîte de dialogue restée ouverte dans PowerPoint au lieu de vous attendre |
| `PPT_MAC_VBA` | `on` | `off` ne charge pas le complément sur macOS |
| `PPT_ICON_BASE_URL` | jsDelivr | Où les icônes sont téléchargées, par exemple un miroir ou une copie locale (`file:///...`) sur un réseau qui bloque les sites d'icônes |
| `PPT_ICON_METADATA_URL` | Google Fonts | D'où vient la liste des icônes. Une copie enregistrée convient aussi |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | Secondes d'attente d'un téléchargement |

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

## 🍎 Prise en charge de macOS

Les mêmes outils fonctionnent sur macOS, avec quelques limites là où PowerPoint pour Mac n'a pas accès. Le serveur charge dans PowerPoint un petit complément VBA qui comble la plupart de ces manques. Avec lui, 3 outils ne sont pas disponibles, et sans lui <!--mac-refusals-->11<!--/mac-refusals-->. [MACOS_PORT.md](https://github.com/ykuwai/ppt-mcp/blob/main/MACOS_PORT.md) les énumère avec toutes les autres différences.

- Laissez les outils s'exécuter un par un plutôt que plusieurs à la fois
- Certaines modifications de graphiques et de formes passent un instant par le presse-papiers, puis remettent ce qui s'y trouvait
- Enregistrez souvent la présentation

## 🧩 Projets frères

PowerPoint MCP est l'un des trois projets frères qui donnent aux agents IA accès aux applications Office ouvertes sur votre propre ordinateur. Ils sont conçus de la même façon : chacun pilote la véritable application ouverte sur votre bureau (via COM sous Windows et Apple Events sous macOS), fonctionne sur les deux plateformes et présente ses outils en mode catalogue. Utilisez-les ensemble pour toute la suite Office :

| Projet | Application | Installation | Mainteneur |
|---|---|---|---|
| **ppt-mcp** (ce projet) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Par exemple, un même agent peut lire les chiffres d'un rapport Word, en faire des diapositives dans PowerPoint et laisser dans Outlook un brouillon avec la présentation en pièce jointe.

## 🤝 Contribuer

Les pull requests sont les bienvenues. Basez-les sur `develop`, un sujet par pull request, avec des tests ; [CONTRIBUTING.md](../CONTRIBUTING.md) donne le reste.

## 📄 Licence

MIT

## 🙏 Remerciements

- [@AlonSoko](https://github.com/AlonSoko) — un contributeur majeur, avec des dizaines de pull requests
- [FastMCP](https://github.com/jlowin/fastmcp) — framework pythonique de serveur MCP
- [pywin32](https://github.com/mhammond/pywin32) — automatisation COM sous Windows
- [appscript](https://github.com/hhas/appscript) — pont Apple Events pour macOS
- [Model Context Protocol](https://modelcontextprotocol.io/) — par Anthropic

<sub>Ce n'est pas un produit Microsoft. Microsoft, PowerPoint, Microsoft 365 et Office sont des marques du groupe Microsoft ; elles ne figurent ici que pour désigner les logiciels avec lesquels ce projet fonctionne.</sub>
