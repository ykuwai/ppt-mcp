<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.svg" alt="PowerPoint MCP" width="480">
</p>

<p align="center">
  <a href="../README.md">English (en)</a> · <a href="README.ja.md">日本語 (ja)</a> · <a href="README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="README.yue.md">粵語 (yue)</a> · <strong>Español (es)</strong> · <a href="README.pt-BR.md">Português (pt-BR)</a> · <a href="README.fr.md">Français (fr)</a> · <a href="README.it.md">Italiano (it)</a> · <a href="README.de.md">Deutsch (de)</a> · <a href="README.ru.md">Русский (ru)</a> · <a href="README.he.md">עברית (he)</a> · <a href="README.ar.md">العربية (ar)</a>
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
  <strong>Control de PowerPoint en tiempo real en Windows y macOS:<br>un servidor MCP con <!--tools-->160<!--/tools--> herramientas para agentes de IA y desarrolladores.</strong>
</p>

<p align="center">
  🧩 Uno de los tres proyectos hermanos para las apps de Office: <strong>PowerPoint</strong> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

Un servidor MCP (Model Context Protocol) que da a los agentes de IA control total sobre una instancia de Microsoft PowerPoint en ejecución, mediante COM en Windows y Apple Events en macOS. A diferencia de las bibliotecas que trabajan con archivos, como python-pptx, este servidor interactúa directamente con la aplicación PowerPoint abierta.

## 🎬 Demostración

Un agente creando una presentación en una ventana de PowerPoint abierta (a 15x):

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ Características principales

- **Control en tiempo real** — Trabaja en el PowerPoint que tienes abierto. Los cambios aparecen en pantalla al hacerse y la ventana sigue cada edición
- **Amplia cobertura** — Diapositivas, formas, texto, tablas, gráficos, animaciones, SmartArt, multimedia, formas libres y más
- **Siempre en el archivo correcto** — El agente elige una presentación y cada cambio va a ella, sea cual sea la ventana que esté delante
- **Iconos** — Más de 2.500 [Google Material Symbols](https://fonts.google.com/icons), insertados con los colores del tema
- **Colores del tema** — Formas y texto usan los colores del tema, así que un tema o paleta nuevos recolorean toda la presentación
- **Revisa su propio trabajo** — Tras cada cambio el servidor mide la diapositiva e informa de texto que desborda o se solapa, poco contraste, formas desalineadas y problemas parecidos, con la forma de arreglarlos
- **Guías de diseño incluidas** — Dos guías enseñan al modelo a planificar una presentación y a maquetar diapositivas limpias
- **Windows y macOS** — Las mismas herramientas en ambos. Cuando PowerPoint para Mac no puede hacer algo, la herramienta lo dice

## 📋 Requisitos

- Windows 11, o macOS con Apple Silicon o Intel
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

En macOS, la primera llamada a una herramienta pide permitir que la aplicación que inicia el servidor (Terminal, tu editor o Claude) controle PowerPoint. Las imágenes, los iconos, las plantillas y las exportaciones también necesitan Acceso total al disco para esa aplicación. Consulta [Compatibilidad con macOS](#-compatibilidad-con-macos) para ver qué cambia.

## 🚀 Primeros pasos

Configuración estándar; funciona en Claude Desktop, Cursor, `.mcp.json` y la mayoría de los demás clientes MCP:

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

**Ámbito de usuario** (disponible en todos los proyectos)
```bash
claude mcp add --scope user powerpoint uvx ppt-mcp
```

**Ámbito de proyecto** (se guarda en `.mcp.json` y se comparte con tu equipo)
```bash
claude mcp add --scope project powerpoint uvx ppt-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ppt-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJwcHQtbWNwIl19)

O añádelo a mano en `~/.cursor/mcp.json` con la configuración estándar de arriba.

### Claude Desktop

Edita `%APPDATA%\Claude\claude_desktop_config.json` con la configuración estándar de arriba.

### Codex

Edita `~/.codex/config.toml`:

```toml
[mcp_servers.ppt-mcp]
command = "uvx"
args = ["ppt-mcp"]
```

O usa la configuración JSON estándar de arriba en `.codex/config.json`.

### VS Code

```bash
code --add-mcp '{"name":"powerpoint","command":"uvx","args":["ppt-mcp"]}'
```

### Sin conexión a la red

Para un equipo sin red o sin uv, descarga de las [versiones publicadas](https://github.com/ykuwai/ppt-mcp/releases) el paquete sin conexión que le corresponda: Windows x64, Windows en ARM o macOS con Apple Silicon. Incluye Python, el servidor y todo lo que necesita, y los pasos están en su `README.txt`.

### Desde el código fuente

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

## 🛠️ Categorías de herramientas

La lista completa de herramientas, por categoría, está en [TOOLS.md](../TOOLS.md) (en inglés).

## 💡 Ejemplos de instrucciones

Describe lo que quieres con tus propias palabras; no hace falta escribir código.

---

**Sencillo**: solo el tema

> *"Create a 3-slide intro deck for a productivity app called Flowly."*

<details>
<summary>Ver diapositivas</summary>
<br>
<img src="../assets/examples/example1/Slide1.png" width="640">
<img src="../assets/examples/example1/Slide2.png" width="640">
<img src="../assets/examples/example1/Slide3.png" width="640">
</details>

---

**Con indicaciones de estilo**: tema + estilo visual

> *"Make a 4-slide presentation on the benefits of async work. Dark navy style, add icons for each benefit."*

<details>
<summary>Ver diapositivas</summary>
<br>
<img src="../assets/examples/example2/Slide1.png" width="640">
<img src="../assets/examples/example2/Slide2.png" width="640">
<img src="../assets/examples/example2/Slide3.png" width="640">
<img src="../assets/examples/example2/Slide4.png" width="640">
</details>

---

**Detallado**: tema + intención de diseño + estructura de diapositivas

> *"Build a 5-slide pitch for an AI note-taking app called NoteAI. White background, teal accent. Slides: title, problem, solution, features with icons, closing."*

<details>
<summary>Ver diapositivas</summary>
<br>
<img src="../assets/examples/example3/Slide1.png" width="640">
<img src="../assets/examples/example3/Slide2.png" width="640">
<img src="../assets/examples/example3/Slide3.png" width="640">
<img src="../assets/examples/example3/Slide4.png" width="640">
<img src="../assets/examples/example3/Slide5.png" width="640">
</details>

---

**Palabras clave de diseño que mejoran el resultado:**

| Aspecto | Palabras clave / frases | Qué hace |
|---|---|---|
| **Iconos** | `add icons` · `icon for each point` · `use icons throughout` | Busca en Google Material Symbols y coloca iconos SVG nítidos automáticamente |
| **Esquema de color** | `dark navy` · `white background` · `monochrome` · `light gray` | Define la paleta general y el ambiente |
| **Color de acento** | `teal accent` · `blue accent` · `brand color #2563EB` | Aplica un color de realce concreto a títulos, iconos y formas |
| **Tono del estilo** | `modern minimal` · `bold and vibrant` · `clean and professional` · `playful` | Marca la personalidad visual general |
| **Tipo de presentación** | `pitch deck` · `investor presentation` · `workshop slides` · `status report` | Orienta el diseño y la densidad de contenido hacia el propósito buscado |
| **Estructura** | `Slides: title, problem, solution, features, CTA` · `4 slides` | Define de antemano el hilo narrativo y el número de diapositivas |
| **Diseño** | `card layout` · `two-column` · `centered` · `full-bleed background` | Determina cómo se organiza el contenido en cada diapositiva |
| **Densidad de texto** | `minimal text` · `one message per slide` · `bullet points` | Controla cuánto texto aparece y con qué formato |
| **Fondos** | `gradient background` · `solid dark background` · `soft light background` | Indica el tratamiento del fondo en todas las diapositivas |
| **Énfasis** | `highlight key numbers` · `bold headings` · `accent bar on each slide` | Llama la atención sobre la información más importante |

## 📚 Skills

El servidor incluye dos guías para el modelo. `slide-design` trata la maquetación, el color, las tarjetas, los diagramas y los gráficos, y `deck-storytelling` la planificación de una presentación antes de construirla. Un cliente compatible con las skills de MCP, como Claude Code 2.1.331 o posterior, las carga como propias, y cualquier otro cliente las lee a través del servidor. Pon `PPT_SKILLS=off` para quitarlas.

## ⚙️ Configuración avanzada

Se configuran en el `env` del servidor.

| Ajuste | Predeterminado | Qué hace |
|---|---|---|
| `PPT_TOOL_MODE` | `catalog` | `catalog` lista tres herramientas (`ppt_describe`, `ppt_run`, `ppt_run_steps`) que dan acceso a todas las demás, lo que ahorra gran parte de la ventana de contexto. `full` lista cada herramienta con su propio nombre, para clientes que aprueban o bloquean herramientas una a una |
| `PPT_FOLLOW_EDITS` | `on` | `off` deja la ventana donde la pusiste mientras el modelo edita, para que puedas trabajar en la misma presentación |
| `PPT_LAYOUT_CHECKS` | `on` | `off` omite la revisión tras cada cambio, lo que agiliza las ediciones |
| `PPT_SKILLS` | `on` | `off` quita las guías de diseño |
| `PPT_AUTO_DISMISS_DIALOG` | `false` | `true` cierra un cuadro de diálogo abierto en PowerPoint en lugar de esperarte |
| `PPT_MAC_VBA` | `on` | `off` no carga el complemento en macOS |
| `PPT_ICON_BASE_URL` | jsDelivr | De dónde se descargan los iconos, como un espejo o una copia local (`file:///...`) en una red que bloquea los sitios de iconos |
| `PPT_ICON_METADATA_URL` | Google Fonts | De dónde sale la lista de iconos. También sirve una copia guardada |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | Segundos de espera de una descarga |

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

## 🍎 Compatibilidad con macOS

Las mismas herramientas funcionan en macOS, con algunos límites donde PowerPoint para Mac no llega. El servidor carga en PowerPoint un pequeño complemento VBA que cubre la mayoría de esos huecos. Con él no están disponibles 3 herramientas, y sin él <!--mac-refusals-->11<!--/mac-refusals-->. [MACOS_PORT.md](https://github.com/ykuwai/ppt-mcp/blob/main/MACOS_PORT.md) las enumera junto con todas las demás diferencias.

- Deja que las herramientas se ejecuten de una en una, no varias a la vez
- Algunas ediciones de gráficos y formas pasan un momento por el portapapeles y luego restauran lo que había
- Guarda la presentación a menudo

## 🧩 Proyectos hermanos

PowerPoint MCP es uno de los tres proyectos hermanos que dan a los agentes de IA las apps de Office abiertas en tu propio equipo. Están hechos de la misma manera: cada uno controla la app real abierta en tu escritorio (por COM en Windows y por Apple Events en macOS), funciona en las dos plataformas y presenta sus herramientas en modo catálogo. Úsalos juntos para toda la suite de Office:

| Proyecto | App | Instalación | Mantenedor |
|---|---|---|---|
| **ppt-mcp** (este proyecto) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Por ejemplo, un mismo agente puede leer las cifras de un informe de Word, convertirlas en diapositivas en PowerPoint y dejar en Outlook un borrador con la presentación adjunta.

## 🤝 Contribuir

Las pull requests son bienvenidas. Deben partir de `develop`, tratar un solo tema e incluir pruebas; [CONTRIBUTING.md](../CONTRIBUTING.md) explica el resto.

## 📄 Licencia

MIT

## 🙏 Créditos

- [@AlonSoko](https://github.com/AlonSoko): uno de los principales colaboradores, con decenas de pull requests
- [FastMCP](https://github.com/jlowin/fastmcp): framework pythónico para servidores MCP
- [pywin32](https://github.com/mhammond/pywin32): automatización COM en Windows
- [appscript](https://github.com/hhas/appscript): puente de Apple Events para macOS
- [Model Context Protocol](https://modelcontextprotocol.io/): de Anthropic

<sub>No es un producto de Microsoft. Microsoft, PowerPoint, Microsoft 365 y Office son marcas comerciales del grupo de empresas Microsoft; aparecen aquí solo para nombrar el software con el que trabaja este proyecto.</sub>
