<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.png" alt="PowerPoint MCP" width="480">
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

> [!WARNING]
> **Ce n'est pas un produit Microsoft.** ppt-mcp est un projet indépendant et open source. Il n'est ni conçu, ni approuvé, ni parrainé, ni pris en charge par Microsoft, et n'a aucun lien avec Microsoft. Microsoft, PowerPoint, Microsoft 365 et Office sont des marques du groupe Microsoft ; elles ne figurent ici que pour désigner les logiciels avec lesquels ce projet fonctionne.

Un serveur MCP (Model Context Protocol) qui donne aux agents IA le contrôle complet d'un Microsoft PowerPoint en cours d'exécution, via COM sous Windows et Apple Events sous macOS. Contrairement aux bibliothèques qui travaillent sur des fichiers, comme python-pptx, ce serveur agit directement dans l'application PowerPoint ouverte.

## 🎬 Démo

Un agent qui construit une présentation dans une fenêtre PowerPoint ouverte (vitesse x15) :

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ Fonctionnalités principales

- **Contrôle en temps réel** — Agit directement sur un PowerPoint en cours d'exécution ; les modifications apparaissent aussitôt à l'écran
- **Large couverture** — Diapositives, formes, texte, tableaux, graphiques, animations, SmartArt, médias, formes libres, et bien plus
- **Sûr pour les agents IA** — `ppt_activate_presentation` verrouille tous les outils sur un fichier précis, ce qui évite de modifier par erreur la mauvaise présentation
- **Icônes [Google Material Symbols](https://fonts.google.com/icons)** — Plus de 2 500 icônes à rechercher par mot-clé et à insérer en SVG aux couleurs du thème
- **Couleurs du thème** — Passez `accent1`, `accent2`, etc. partout où une couleur de remplissage, de trait, d'ombre, de lumière ou de texte est acceptée, au lieu de valeurs RVB figées ; les formes suivent le thème quand il change
- **Windows et macOS** — Les mêmes outils, arguments et réponses sur les deux ; quand PowerPoint pour Mac ne sait pas faire quelque chose, l'outil le signale au lieu de ne rien faire en silence

## 📋 Prérequis

- Windows 11, ou macOS sur Apple Silicon ou Intel
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

Sous macOS, le serveur pilote PowerPoint via Apple Events au lieu de COM. Le
premier appel d'outil déclenche la demande d'autorisation d'automatisation du
système, et il faut y autoriser PowerPoint une fois. Les images, icônes,
modèles, thèmes, aperçus et exportations passent par le dossier propre à
PowerPoint, dont macOS 14 et ultérieur tient les autres applications à l'écart :
l'application qui lance le serveur (Terminal, un éditeur, Claude) a donc besoin
de l'Accès complet au disque pour ces outils. Lancé depuis un terminal, macOS
peut refuser sans demander ; les outils indiquent alors quoi autoriser. Les
formes, le texte, les tableaux et les graphiques fonctionnent dans tous les cas.
Voir [Prise en charge de macOS](#-prise-en-charge-de-macos) pour ce qui diffère.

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

## 🔍 Fonctionnalités en détail

### 🎯 Choix de la présentation

`ppt_activate_presentation` fixe une cible pour la session : tous les appels d'outils suivants travaillent sur ce fichier, quelle que soit la fenêtre active dans PowerPoint. Rappelez-le à tout moment pour changer de cible.

```python
ppt_activate_presentation(presentation_name="report.pptx")
# All tools now operate on report.pptx
ppt_activate_presentation(presentation_name="demo.pptx")
# Switched — all tools now operate on demo.pptx
```

La présentation activée est une seule valeur pour tout le serveur, et un client comme Claude Desktop fait passer toutes ses conversations par un même serveur. Quand plusieurs conversations travaillent en même temps sur des fichiers différents, passez `presentation` à chaque appel. Il ne s'applique qu'à cet appel, laisse la présentation activée telle quelle, et accepte un chemin complet, un nom de fichier ou un nom de fichier sans extension. Un fichier qui n'est pas ouvert est une erreur, jamais un repli sur un autre.

```python
ppt_add_textbox(params={...}, presentation="report.pptx")
# Lands in report.pptx whatever another conversation has activated
```

### 👥 Fichiers modifiés par d'autres en même temps (Windows)

Une présentation ouverte depuis SharePoint ou OneDrive peut être modifiée par d'autres personnes pendant que le serveur y travaille. Sans l'enregistrement automatique, PowerPoint n'intègre ce qu'elles ont enregistré qu'au moment où le fichier est enregistré, et affiche « Mises à jour disponibles » jusque-là ; le serveur lirait et écrirait alors l'état précédent. Pour un tel fichier, le serveur s'en charge :

- **Avant un appel d'outil**, il fusionne les modifications des autres, à condition que rien ne soit non enregistré dans cette copie, pour qu'une lecture voie l'état actuel. Un appel d'écriture dont la fusion a déplacé les diapositives ou les formes est refusé sans rien modifier, car ses indices venaient de l'état précédent.
- **Les résultats** contiennent `coauthoring` : `pending_updates` (des modifications attendent ; `ppt_save_presentation` les intègre), `merged_updates` (elles viennent d'être fusionnées), `conflict`. `ppt_open_presentation`, `ppt_activate_presentation` et `ppt_get_presentation_info` l'indiquent toujours, avec `coauthor_count` ; `ppt_list_presentations` donne `pending_updates` pour chaque fichier.
- **Un conflit** (les deux côtés ont modifié le même objet) ouvre la boîte de dialogue de résolution des conflits de PowerPoint, à laquelle le modèle objet ne peut pas répondre : elle reste donc à l'utilisateur. Une intégration peut y répondre à sa place : `utils.coauthoring.set_conflict_resolver(fn)` enregistre une fonction qui reçoit la Presentation sur le thread COM et renvoie `True` une fois la boîte de dialogue traitée ; le résultat liste alors dans `overwritten` chaque diapositive qui diffère désormais de la version de cette copie, avec le texte qu'elle avait ici.

### 📁 Prise en charge des modèles

Détecte automatiquement votre dossier personnel de modèles PowerPoint (registre, OneDrive ou chemins par défaut). Utilisez `ppt_list_templates` pour découvrir les modèles disponibles, puis `ppt_create_presentation(template_path=...)` pour créer une nouvelle présentation à partir de n'importe lequel d'entre eux.

### 🎨 Icônes Google Material Symbols

Recherchez parmi plus de 2 500 icônes [Google Material Symbols](https://fonts.google.com/icons) avec `ppt_search_icons(query="...")` et insérez-les en SVG avec `ppt_add_svg_icon` :
- **3 styles** : outlined, rounded, sharp
- **Variantes pleines** : indiquez `filled=True`
- **Couleurs du thème** : `color="accent1"` utilise la couleur d'accent de la présentation
- **Ajustement automatique** : conserve les proportions dans la zone indiquée

### ⚡ Navigation en temps réel

Chaque opération d'écriture amène automatiquement PowerPoint sur la diapositive visée. Vous voyez les modifications se faire en temps réel — inutile de changer de diapositive à la main.

### ✍️ Mise en forme du texte

- `\n` — Saut de paragraphe (Entrée). Chaque paragraphe a sa propre puce et son propre niveau de retrait.
- `\v` — Saut de ligne (Maj+Entrée). Reste dans le même paragraphe et conserve la mise en forme.
- Mise en forme caractère par caractère avec `ppt_format_text_range`
- Contrôle de l'ajustement automatique : réduire le texte pour qu'il tienne, redimensionner la forme, ou laisser déborder

### 🎨 Palettes prédéfinies et génération automatique des couleurs du thème

`ppt_set_theme_colors` propose trois modes :
- **17 palettes sélectionnées** — des palettes accessibles WCAG AA réparties en 5 catégories : Classic (`corporate_blue`, `executive`, `consulting`), Design Systems (`tailwind`, `chakra`, `open_color`, `radix`), Nature (`ocean`, `forest`, `sunset`, `sage`), Modern (`nord_light`, `pastel_deep`, `swiss`), Vibrant (`vivid`, `rainbow`, `neon_safe`)
- **Génération à partir d'une couleur principale** — donnez une seule couleur de marque (`primary="#2B579A"`) pour générer automatiquement une palette complète et harmonieuse selon l'harmonie des couleurs (complémentaires adjacentes + analogues)
- **Manuel** — définissez chaque emplacement de couleur séparément (`accent1`, `accent2`, etc.)

Les modes se combinent : partez d'une palette prédéfinie et remplacez certains emplacements. Toutes les couleurs d'accent ont un contraste garanti d'au moins 3:1 sur blanc.

### 🔍 Vérification typographique

`ppt_check_typography` détecte, et corrige automatiquement sur demande, les problèmes typographiques courants :
- **Lignes veuves** — lignes isolées de 1 à 3 caractères dues au retour à la ligne automatique
- **Lignes courtes après un saut de ligne manuel** — effets de bord des sauts de ligne manuels (`\v`)
- **Texte réduit automatiquement** — texte compressé sans prévenir par la fonction de réduction automatique de PowerPoint

Les corrections automatiques élargissent les zones de texte ou insèrent des sauts de ligne manuels.

### 📐 Vérification de la mise en page

`ppt_check_layout` mesure une diapositive, ou toute la présentation, et indique ce qui ne va pas sous forme de nombres plutôt que d'image : elle fonctionne donc que le modèle sache lire les images ou non :
- **Hors de la diapositive** — une forme, ou son texte, qui dépasse un bord de la diapositive
- **Débordement** — un texte qui demande plus de place que sa zone ne lui en donne
- **Chevauchement** — un texte qui empiète sur une autre forme ou sur un autre texte, un texte posé sur les cellules d'un tableau ou caché sous une carte placée par-dessus, et tout ce qu'ajoute une diapositive qui empiète sur les graphismes propres au modèle ou les traverse : son logo, un bandeau sur le côté, une ligne de pied de page, le filet sous le titre
- **Contraste insuffisant** — un texte, par rapport à ce qui se trouve derrière lui, en dessous du minimum WCAG pour sa taille, y compris sur un dégradé, et sur une photo par rapport à la partie de la photo située dessous
- **Texte à l'étroit** — un texte de carte collé à l'un de ses bords
- **Marge trop étroite** — une forme plus proche du côté de la diapositive que la marge que respecte le reste de la diapositive, ou qui va presque jusqu'en haut ou en bas
- **Bord du titre** — un titre dont les mots commencent à quelques points de l'endroit où commence le corps en dessous, ce qui se lit comme deux bords légèrement décalés
- **Mauvais alignement** — des bords à quelques points l'un de l'autre qui devaient être alignés
- **Espacement irrégulier** — une ligne ou une colonne de formes semblables aux écarts inégaux
- **Tailles irrégulières** — des formes semblables sur une ligne qui n'ont pas toutes la même hauteur, ou dans une colonne pas toutes la même largeur, et une ligne où une carte est un peu plus large que les autres
- **Texte d'exemple** — lorem ipsum, « Your title here », « [Company name] » ou « XX% » laissés par un modèle ou un brouillon, et un graphique qui contient encore les données que PowerPoint place dans un nouveau graphique
- **Images déformées** — une image ou un logo dessiné dans d'autres proportions que son image d'origine ; la correction les rétablit, ou rogne l'image à sa zone avec `ppt_crop_picture crop_fit`
- **Texte trop petit** — un texte de moins de 10 pt, qu'une diapositive projetée rend illisible, mesuré à la taille à laquelle PowerPoint dessine le texte qu'il réduit pour l'ajuster
- **Images floues** — une image affichée plus grande que ses pixels ne le permettent
- **Graphiques** — des étiquettes de données qui se chevauchent, ou une légende ou un titre posé sur la zone de traçage. Windows uniquement : PowerPoint pour Mac n'offre aucun objet graphique à lire
- **Texte de remplacement** — une image, un graphique ou un graphique SmartArt qu'un lecteur d'écran ne peut pas décrire. `ppt_update_shape alt_text` le définit, et `ppt_add_svg_icon alt_text` en donne un à une icône au moment de la placer ; sur Mac, les deux ont besoin du complément VBA, et sans lui le texte de remplacement se saisit à la main
- **Polices** — un texte dans une police absente de cet ordinateur, que PowerPoint dessine donc avec une police de substitution, et de l'hébreu ou de l'arabe dessiné dans une autre police que celle demandée
- **Texte de droite à gauche** — sur une diapositive en hébreu ou en arabe, une ligne composée uniquement de nombres, comme « 1948–1967 », que PowerPoint dessine de gauche à droite et qu'un lecteur lit à l'envers, et un paragraphe de gauche à droite dans un fichier écrit par un autre programme. `ppt_set_paragraph_format direction='rtl'` définit la direction d'un paragraphe et conserve le côté auquel il est aligné
- **Espaces réservés vides** et, pour toute la présentation, des **titres** qui changent de taille, de position, d'alignement, de graisse, de police ou de couleur d'une diapositive à l'autre, ou qui sont tapés en majuscules au milieu de titres en casse normale, un **corps de texte** d'une ou deux tailles différent du reste de la présentation, et des diapositives **sans titre** ou avec **le même titre** qu'une autre, qu'un lecteur d'écran et le mode Plan ne peuvent pas distinguer. Un titre aligné à droite, comme dans une présentation en hébreu ou en arabe, est comparé sur son bord droit, et un titre sur une disposition qu'aucune autre diapositive n'utilise est jugé par rapport à l'emplacement que lui donne sa disposition

Les formes à l'intérieur des groupes et des graphiques SmartArt sont vérifiées pour ce que dit leur texte et la façon dont il est composé : débordement, contraste, texte d'exemple, polices, direction et taille.

Une diapositive est jugée telle que le diaporama la dessine. Des lignes qu'une animation fait apparaître l'une après l'autre au même endroit ne se chevauchent pas, une forme déplacée par une trajectoire est jugée là où elle arrive, l'icône d'un son glissée hors de la diapositive est cachée exprès, et une forme qui attend hors d'une diapositive à côté d'une transition Morphose est laissée là. Un constat sur une diapositive masquée indique qu'elle est masquée.

Chaque problème nomme les formes et indique comment le corriger, avec l'appel d'outil et ses valeurs. Une correction garde la diapositive cohérente au lieu de seulement faire disparaître le problème : une carte grandit avec ses marges intérieures et le reste de sa ligne, et une forme ramenée sur la diapositive respecte la marge de la diapositive. Les outils qui ajoutent, copient, déplacent, redimensionnent, alignent, répartissent ou modifient le texte d'une forme, ou remplissent un espace réservé, vérifient aussi la forme qu'ils ont touchée et signalent tout problème dans leur propre résultat, sous `layout_issues`, pour qu'il soit repéré par l'appel qui l'a causé. Un nouvel arrière-plan de diapositive, ou un nouveau remplissage sous un texte, signale le texte devenu difficile à lire, et une modification de toute la présentation (son thème, les couleurs du thème, les polices ou la taille des diapositives) signale ce qu'elle a cassé qui ne l'était pas avant.

Chacune de ces vérifications relit la diapositive, ce qui ajoute un instant à chaque écriture, davantage sur Mac. Pour laisser la vérification au seul `ppt_check_layout`, définissez `PPT_LAYOUT_CHECKS=off` dans le `env` du serveur ; les instructions du serveur demandent alors au modèle de l'exécuter toutes les quelques modifications. Les valeurs acceptées sont `on` (par défaut) et `off` ; toute autre valeur est ignorée avec un avertissement, et les vérifications restent actives. Une modification de toute la présentation (thème, couleurs du thème, police, polices par défaut, taille des diapositives) lit chaque diapositive avant et après. Sur une présentation de plus de 300 formes, elle ne lit ni l'un ni l'autre, car cela prendrait plus de temps que la modification elle-même, et le signale sous `layout_check_skipped`, en laissant la présentation à `ppt_check_layout`. La mise en forme des paragraphes, les puces, le rognage et la mise en forme des images, le regroupement, SmartArt, les données des graphiques, les lignes, la suppression de lignes et de colonnes de tableau, le fractionnement de cellules et la copie de diapositives sont vérifiés de la même façon. Une diapositive copiée dans une autre présentation ouverte ne l'est pas : la vérification lit la présentation sur laquelle travaille le serveur.

Sur une présentation créée à partir d'un modèle, le modèle fait partie de la vérification. Les graphismes que dessinent son masque des diapositives et ses dispositions sont lus : un graphique dimensionné par-dessus le logo ou une note de bas de page sur la ligne de confidentialité est donc signalé, et ce que le modèle a conçu est considéré comme voulu : un espace réservé encore aux couleurs du thème, ou le titre plus petit propre à une disposition de légende, n'est pas comparé au reste, et dans une présentation à deux conceptions, les titres de chaque conception ne sont comparés qu'entre eux. Les couleurs du thème définies avec `ppt_set_theme_colors` sont le choix de l'appelant : cet appel juge donc aussi les espaces réservés qui les utilisent, tout comme chaque vérification ultérieure dès que la couleur de texte propre au thème ne se lit plus sur son arrière-plan. PowerPoint pour Mac expose les graphismes du masque mais pas ceux propres à une disposition, ni ce que contient un groupe : sur Mac, les graphismes de la disposition, l'emplacement de son titre, les polices du thème et le texte à l'intérieur des groupes sont donc lus dans le fichier enregistré de la présentation, tant qu'il correspond à ce qui est à l'écran. Avec le complément chargé, les formes à l'intérieur des groupes sont aussi lues par son intermédiaire, là où elles sont dessinées et avec la composition de leur texte : un texte qui déborde d'une zone dans un groupe est donc signalé, même sur une présentation pas encore enregistrée. Sur une présentation pas encore enregistrée, ou modifiée depuis, la conception d'une disposition est prise en compte par ses espaces réservés.

### 📚 Skills : des guides fournis avec le serveur

Le serveur fournit deux [Agent Skills](https://agentskills.io) qui apprennent à un modèle à bien l'utiliser et à faire des diapositives qui valent la peine d'être regardées :

| Skill | Ce qu'elle enseigne |
|---|---|
| `slide-design` | Un cadre de page (un titre court, le message dans une phrase d'accroche, une zone d'objets qui le prouve), une seule couleur d'accent sur une page gris pâle, des cartes à plat, des schémas aux libellés courts, la formulation et la ponctuation japonaises, et les habitudes qui donnent aux diapositives un air fait par une IA. Avec quatorze modèles de contenu, les pages de structure, ainsi que graphiques et tableaux, le tout en coordonnées |
| `deck-storytelling` | Préparer une présentation avant de la construire : le brief, l'ordre des pages pour une présentation commerciale, une proposition, un rapport, un séminaire, une présentation d'entreprise ou un livre blanc, un message par page, un plan à valider, les notes du présentateur |

Elles parviennent à un client par la voie qu'il sait lire :
- **Comme skills propres au client.** Un client qui prend en charge l'extension MCP Skills (`io.modelcontextprotocol/skills`, sur la révision 2026-07-28 du protocole) les liste sous les noms `powerpoint:slide-design`, etc., et en charge une quand une tâche le demande. C'est le cas de Claude Code 2.1.331 ou ultérieur, dans le terminal, les IDE et l'onglet Code de l'application de bureau. Le serveur a besoin pour cela de mcp 2.x, que `uvx ppt-mcp` installe ; avec mcp 1.x, les deux voies ci-dessous fonctionnent toujours.
- **Comme ressources**, `skill://<name>/SKILL.md` et les fichiers vers lesquels il renvoie, pour un client qui lit les ressources MCP.
- **Par l'outil `ppt_read_skill`**, pour tout autre client, dont le chat de Claude Desktop : sans arguments, il liste les skills ; avec `name`, il en renvoie une ; avec `name` et `file`, l'une de ses références. Les instructions du serveur orientent le modèle vers lui.

Pour n'en servir aucune, définissez `PPT_SKILLS=off` dans le `env` du serveur. Le client ne se voit alors proposer aucune skill, aucune ressource `skill://` ni `ppt_read_skill`, et les instructions du serveur omettent les conseils de conception qui accompagnent les skills : le modèle construit les présentations à votre façon. Les valeurs acceptées sont `on` (par défaut) et `off` ; toute autre valeur est ignorée avec un avertissement, et les skills restent actives.

```json
"env": { "PPT_SKILLS": "off" }
```

## ⚙️ Configuration avancée

### Boîtes de dialogue modales de PowerPoint

Quand PowerPoint a une boîte de dialogue modale ouverte (par exemple le choix d'une disposition SmartArt, la boîte Enregistrer ou une boîte Insérer), les appels COM renvoient `RPC_E_CALL_REJECTED`. Le serveur MCP **réessaie automatiquement pendant 15 secondes au maximum** (5 tentatives × 3 s) : il reste connecté et réactif même quand une boîte de dialogue bloque PowerPoint.

**Fermeture automatique (facultative) :** par défaut, le serveur attend que vous fermiez la boîte de dialogue vous-même. Pour que le serveur envoie automatiquement Échap à la première nouvelle tentative — ce qui ferme la boîte de dialogue sans intervention de l'utilisateur —, définissez `PPT_AUTO_DISMISS_DIALOG=true` :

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

Échap annule sans rien valider : il n'y a donc aucun effet de bord destructeur. C'est particulièrement utile dans les flux automatisés où personne n'est là pour fermer les boîtes de dialogue.

### Un PowerPoint démarré par le serveur

Si aucun PowerPoint n'est lancé quand un outil en a besoin (`ppt_create_presentation`, `ppt_open_presentation`, `ppt_connect`), le serveur le démarre. Sous macOS, il démarre en arrière-plan et ne prend pas le premier plan à l'application dans laquelle vous travaillez.

Quand une fermeture ne laisse plus aucune présentation ouverte dans un PowerPoint que le serveur a démarré, `ppt_close_presentation` quitte aussi PowerPoint et le signale (`powerpoint_quit`). Un PowerPoint que vous avez démarré vous-même n'est jamais quitté, pas plus qu'un PowerPoint qui a encore une présentation ouverte (sous Windows, ou un fichier ouvert en Mode protégé). Passez `keep_powerpoint_open=true` pour le garder lancé, par exemple pour ouvrir aussitôt une autre présentation. Tant qu'aucun outil n'a redémarré PowerPoint, les outils qui en ont besoin répondent que PowerPoint n'est pas lancé, là où ils auraient sinon renvoyé une liste vide. Sous Windows, un fichier ouvert en Mode protégé figure dans `ppt_list_presentations` sous `protected_view`, et `ppt_close_presentation` le ferme par son nom, sans l'enregistrer.

### Travailler dans la même présentation que le modèle

Chaque écriture amène la fenêtre de la présentation sur la diapositive où elle travaille, pour que vous voyiez où en est le modèle. Pour travailler vous-même dans la présentation en même temps, sans que la fenêtre saute vers une autre diapositive, définissez `PPT_FOLLOW_EDITS=off` dans le `env` du serveur. Les modifications se font de la même façon ; seule la fenêtre reste là où vous l'avez laissée. `ppt_goto_slide` la déplace toujours quand on le lui demande. Les valeurs acceptées sont `on` (par défaut) et `off` ; toute autre valeur est ignorée avec un avertissement. Pendant que vous tapez dans une zone de texte, PowerPoint peut retenir un instant l'appel du modèle, et l'annulation (Ctrl+Z) est partagée : elle peut donc reprendre la dernière modification du modèle.

```json
"env": { "PPT_FOLLOW_EDITS": "off" }
```

### Icônes sur un réseau qui bloque les sites d'icônes

`ppt_search_icons` lit sa liste d'icônes sur `fonts.google.com`, et `ppt_add_svg_icon` télécharge les icônes depuis `cdn.jsdelivr.net`. Chaque téléchargement, images par URL comprises, abandonne au bout de 15 secondes et indique quel hôte il n'a pas pu joindre. Trois paramètres changent cela :

| Paramètre | Par défaut | Rôle |
|---|---|---|
| `PPT_ICON_BASE_URL` | `https://cdn.jsdelivr.net/npm/@material-symbols/svg-400@0.31.3` | D'où viennent les icônes. Toute adresse qui reprend l'arborescence du paquet (`<base>/outlined/home.svg`) convient : un miroir comme `https://unpkg.com/@material-symbols/svg-400@0.31.3`, ou une copie locale du paquet sous la forme `file:///path/to/svg-400`. |
| `PPT_ICON_METADATA_URL` | `https://fonts.google.com/metadata/icons` | D'où vient la liste des icônes. Enregistrez cette page une fois et faites pointer ce paramètre vers la copie, sous la forme `file:///path/to/icons.json`. |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | Nombre de secondes d'attente de la réponse d'un serveur. Une valeur qui n'est pas un nombre positif est ignorée (15 est utilisé). |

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

### La liste des outils : mode catalogue

Un client envoie, avec chaque requête, la description de chaque outil qu'il liste, et les outils de ce serveur représentent environ 112k tokens, une bonne partie d'une fenêtre de 128k ou 200k avant tout travail. Par défaut, le serveur liste plutôt trois outils, soit environ 700 tokens, et le modèle accède aux autres par leur intermédiaire :

| Outil | Rôle |
|---|---|
| `ppt_describe` | Sans noms, la liste de tous les outils, une ligne chacun. Avec des noms, leur description complète et leurs arguments. |
| `ppt_run` | Exécute un outil : `{"tool": "ppt_add_textbox", "params": {...}}`. |
| `ppt_run_steps` | En exécute plusieurs dans l'ordre, en un seul appel. Une étape peut utiliser ce qu'une étape précédente a répondu : `"$prev.shape_name"` est le `shape_name` de l'étape précédente, `"$2.shape_name"` celui de la deuxième étape. La première étape qui échoue met fin à l'exécution et en donne la raison, avec `resume_from` : renvoyez les mêmes étapes, celle-ci corrigée, avec `start_from` réglé sur elle, et les étapes déjà appliquées ne sont pas exécutées deux fois. Les formes que touchent les étapes sont vérifiées une seule fois, après les étapes, et ce qui ne va pas figure dans le `layout_issues` de la réponse elle-même. Les paramètres que partagent la plupart des étapes, comme `slide_index` ou `font_name`, peuvent être donnés une seule fois dans `defaults` : chaque étape dont l'outil les accepte les reçoit, sauf si l'étape donne les siens. |

Les outils eux-mêmes sont identiques, avec les mêmes arguments, vérifications et réponses, et `presentation` se passe de la même façon. Le modèle consulte `ppt_describe` avant d'utiliser un outil pour la première fois, ce qui coûte un appel. En construisant la même présentation de 12 diapositives avec Claude Code, le contexte a culminé à 136k tokens en mode catalogue contre 206k avec tous les outils listés, et l'exécution a coûté un tiers de moins.

Ce que le mode catalogue sacrifie, c'est le contrôle outil par outil dans le client : approuver ou bloquer un outil par son nom, ainsi que son indication de lecture seule, s'appliquent aux trois outils ci-dessus plutôt qu'à chacun. Un client qui en dépend définit `PPT_TOOL_MODE=full` dans le `env` du serveur, et chaque outil est listé sous son propre nom, comme ci-dessous ; `PPT_TOOL_MODE=catalog` est la valeur par défaut. Une valeur autre que `catalog` ou `full` est ignorée avec un avertissement, et le mode catalogue est utilisé.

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

**Avec le complément VBA, actif par défaut, 3 outils refusent de s'exécuter sous macOS ; sans lui, <!--mac-refusals-->11<!--/mac-refusals-->. Tous les autres fonctionnent.** La liste nominative de ces <!--mac-refusals-->11<!--/mac-refusals--> outils figure dans la section 6.1 de
[MACOS_PORT.md](../MACOS_PORT.md), et un test veille à ce qu'elle reste exacte.

Les mêmes outils, les mêmes arguments, les mêmes réponses. Ce qui diffère, c'est
ce que le dictionnaire de script de PowerPoint pour Mac peut atteindre, et là où
il ne peut pas atteindre quelque chose, l'outil le signale au lieu de faire
quelque chose d'inattendu.

**Le VBA de PowerPoint pour Mac va plus loin.** Le serveur charge dans
PowerPoint un petit complément, `ppt-mcp-bridge`, et exécute par son
intermédiaire le code Windows pour ce que le dictionnaire de script ne sait pas
exprimer : les balises, `ppt_select_shapes`, `ppt_set_table_style`, la
suppression et la copie d'une seule animation, le type de modification d'un
point de forme libre, les outils de mise en forme, d'axes, de séries, de type
et de données des graphiques (les données passant par le classeur Excel du
graphique, qui s'ouvre un instant dans Excel, comme sous Windows), les outils
de points de forme libre et le regroupement, le texte à l'intérieur d'un
groupe, les dispositions d'un modèle par leur nom, la duplication et la copie
de diapositives, la modification d'un SmartArt (son texte, ses nœuds, ses
couleurs et son style), et les arguments que le Mac refuse sinon (une
info-bulle, une ligne ou une colonne de tableau à une position donnée, un
déclencheur au clic sur une autre forme, les tailles de réflexion, la lumière,
l'ombre et la réflexion sur le texte, la réduction du texte pour qu'il tienne,
le volume, la coupure du son, le découpage et les fondus, un style de graphique
et la position de la légende et du titre). Ces outils modifient la forme sur
place : elle conserve donc ses animations, et le presse-papiers n'est pas
touché. Le complément ne fait que transmettre ces appels ; son code source se
trouve dans `src/backend/vba`. PowerPoint le charge sans demander et le garde
jusqu'à ce que PowerPoint quitte ; une copie du fichier reste dans le dossier
propre à PowerPoint. Tant qu'il est chargé, d'autres programmes autorisés à
contrôler PowerPoint peuvent aussi l'appeler, mais seulement dans le modèle
objet de PowerPoint, et il refuse d'exécuter des macros, de quitter
PowerPoint ou d'accéder aux compléments. Là où il ne peut pas être chargé, par
exemple quand une stratégie désactive les macros, les outils fonctionnent comme
décrit ci-dessous. macOS peut demander si l'application qui exécute le serveur
peut accéder aux données d'autres applications ; autorisez-la, car le
complément répond par le dossier de PowerPoint. Tant qu'il n'y a pas de
réponse, ou en cas de refus, les outils fonctionnent comme décrit ci-dessous
après une attente de deux secondes. Il est actif par défaut ; `PPT_MAC_VBA=off`
dans le `env` du serveur le désactive. Un appel que le complément aurait pris
en charge le signale alors, dans son `hint` ou ses `warnings`, comme lorsque le
complément ne peut pas être chargé.

Non disponible sous macOS :

- **`ppt_execute_mso`**, et sans le complément aussi **le type de modification
  d'un point de forme libre** (déplacez plutôt les poignées du point), **les
  balises, `ppt_select_shapes`, `ppt_set_table_style` et la suppression d'une
  seule animation** (effacer toutes les animations d'une diapositive
  fonctionne). Rien dans le dictionnaire ne les atteint.

Différences mineures :

- **Appelez les outils l'un après l'autre, pas plusieurs dans le même tour.**
  Une seule requête à la fois atteint PowerPoint : les autres font la queue
  derrière elle et sortent dans l'ordre, quel qu'il soit, où elles sont
  arrivées. Un appel qui attend trop longtemps est retiré et le signale, sans
  avoir rien modifié.
- Sans le complément, quelques outils acceptent un argument qui n'a pas
  d'équivalent, par exemple l'info-bulle d'un lien hypertexte. Ceux-ci refusent
  avec un message qui nomme l'argument : il suffit donc de le retirer et de
  réessayer.
- **La vidéo et l'audio sont insérés incorporés, jamais liés**, et des huit
  paramètres de lecture, seuls la lecture en boucle et le masquage de l'image
  existent, plus, avec le complément, le volume, la coupure du son, le découpage
  et les fondus. Le masquage de l'image est refusé sur une diapositive qui a
  déjà des animations, car l'écrire les réécrit.
- Les exportations passent par le conteneur propre à PowerPoint puis en sont
  déplacées, car l'application est isolée dans un bac à sable et ne peut pas
  écrire dans n'importe quel dossier.
- **Sans le complément, les dispositions propres à un modèle sont cherchées par
  leur nom dans le fichier enregistré de la présentation** : enregistrez donc
  une nouvelle présentation avant de demander l'une d'elles par son nom à
  `ppt_add_slide`. PowerPoint pour Mac ne donne le nom d'aucune disposition à un
  script : la diapositive est donc collée avec sa disposition, ce qui prend
  environ une seconde. Avec le complément, la disposition est trouvée dans la
  présentation ouverte, enregistrée ou non.
- Les images des diapositives sont produites à partir d'un PDF au lieu d'être
  exportées en PNG. Un aperçu fait 2 pixels par point sur les deux plateformes.
- L'autorisation d'automatisation appartient à l'application qui a lancé le
  serveur : le lancer depuis un autre terminal ou un autre éditeur fait donc
  réapparaître la demande.
- Enregistrez la présentation tôt et à chaque pause. Cela ne coûte rien, et on
  a vu PowerPoint fermer tous les documents ouverts puis quitter quand une
  demande du bac à sable s'affichait derrière un script
  ([#191](https://github.com/ykuwai/ppt-mcp/issues/191)).
- **L'ajout d'un graphique passe par le presse-papiers**, et sans le complément
  aussi les autres outils de graphiques, les formes libres et le regroupement.
  L'opération occupe le presse-papiers un instant puis y remet ce qui s'y
  trouvait. C'est ainsi qu'ils atteignent un dictionnaire qui ne sait pas les
  exprimer. PowerPoint pour Mac colle dans sa fenêtre au premier plan : avec
  deux présentations ouvertes, ces outils travaillent donc sur celle du premier
  plan ; pour l'autre, l'outil le signale et ne modifie rien, et
  `ppt_activate_presentation` la ramène au premier plan.
- **Sans le complément, modifier un graphique ou une forme libre existants
  recrée la forme**, et avec lui, définir les tailles d'un graphique en bulles
  le fait encore. L'outil copie la forme, la réécrit, la recolle, puis supprime
  l'originale. Le nom, la position et l'ordre de superposition sont conservés ;
  les animations de la forme ne le sont pas, et le résultat indique combien ont
  été perdues. Sans le complément, quelques arguments de mise en forme qui
  dépendent de la taille affichée du graphique (`chart_style`, les coordonnées
  de la légende et du titre, les positions prédéfinies de la légende dans
  8 directions) sont refusés en les nommant.
- **Le texte à l'intérieur d'un groupe** s'atteint par le nom du membre, ou par
  son chemin (`"Group 4/TextBox 3"`), avec `ppt_set_text` (le texte entier, ou
  un passage à l'intérieur d'une ligne) et `ppt_format_text`. Avec le
  complément, le membre est modifié sur place. Sans lui, le groupe est copié, le
  membre réécrit et le groupe recollé : les membres gardent leur nom, et le
  groupe perd ses animations, comme ci-dessus.
- Les icônes sont converties en image matricielle avec `sips` avant d'être
  insérées, car PowerPoint pour Mac ne sait pas lire un SVG. Cela nécessite
  macOS 13 ou ultérieur ; les systèmes plus anciens reçoivent un refus qui en
  donne la raison plutôt qu'une zone vide.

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
