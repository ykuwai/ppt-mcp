<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.svg" alt="PowerPoint MCP" width="480">
</p>

<p align="center">
  <a href="../README.md">English (en)</a> · <a href="README.ja.md">日本語 (ja)</a> · <a href="README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="README.yue.md">粵語 (yue)</a> · <a href="README.es.md">Español (es)</a> · <strong>Português (pt-BR)</strong> · <a href="README.fr.md">Français (fr)</a> · <a href="README.it.md">Italiano (it)</a> · <a href="README.de.md">Deutsch (de)</a> · <a href="README.ru.md">Русский (ru)</a> · <a href="README.he.md">עברית (he)</a> · <a href="README.ar.md">العربية (ar)</a>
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
  <strong>Controle do PowerPoint em tempo real no Windows e no macOS:<br>um servidor MCP com <!--tools-->160<!--/tools--> ferramentas para agentes de IA e desenvolvedores.</strong>
</p>

<p align="center">
  🧩 Um dos três projetos irmãos para os apps do Office: <strong>PowerPoint</strong> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

Um servidor MCP (Model Context Protocol) que dá a agentes de IA controle total sobre uma instância aberta do Microsoft PowerPoint, via COM no Windows e via Apple Events no macOS. Ao contrário de bibliotecas que trabalham com arquivos, como a python-pptx, este servidor conversa diretamente com o PowerPoint em execução.

## 🎬 Demonstração

Um agente montando uma apresentação numa janela do PowerPoint aberta (velocidade 15x):

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ Principais recursos

- **Controle em tempo real** — Trabalha no PowerPoint que você tem aberto. As alterações aparecem na tela na hora e a janela acompanha cada edição
- **Ampla cobertura** — Slides, formas, texto, tabelas, gráficos, animações, SmartArt, mídia, formas livres e mais
- **Sempre no arquivo certo** — O agente escolhe uma apresentação e toda alteração vai para ela, qualquer que seja a janela em primeiro plano
- **Ícones** — Mais de 2.500 [Google Material Symbols](https://fonts.google.com/icons), inseridos nas cores do tema
- **Cores do tema** — Formas e texto usam as cores do tema, então um tema ou paleta novos recolorem a apresentação inteira
- **Confere o próprio trabalho** — Após cada alteração o servidor mede o slide e aponta texto transbordando ou sobreposto, baixo contraste, formas desalinhadas e problemas parecidos, com o jeito de corrigir
- **Guias de design incluídos** — Dois guias ensinam o modelo a planejar uma apresentação e montar slides limpos
- **Windows e macOS** — As mesmas ferramentas nos dois. Quando o PowerPoint para Mac não consegue fazer algo, a ferramenta avisa

## 📋 Requisitos

- Windows 11, ou macOS com Apple Silicon ou Intel
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

No macOS, a primeira chamada de ferramenta pede que você permita que o app que inicia o servidor (Terminal, seu editor ou o Claude) controle o PowerPoint. Imagens, ícones, modelos e exportações também precisam de Acesso Total ao Disco para esse app. Veja [Suporte ao macOS](#-suporte-ao-macos) para o que muda.

## 🚀 Primeiros passos

Configuração padrão, que funciona no Claude Desktop, no Cursor, em `.mcp.json` e na maioria dos outros clientes MCP:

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

**Escopo de usuário** (disponível em todos os projetos)
```bash
claude mcp add --scope user powerpoint uvx ppt-mcp
```

**Escopo de projeto** (salvo em `.mcp.json` e compartilhado com o time)
```bash
claude mcp add --scope project powerpoint uvx ppt-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ppt-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJwcHQtbWNwIl19)

Ou adicione manualmente em `~/.cursor/mcp.json` usando a configuração padrão acima.

### Claude Desktop

Edite `%APPDATA%\Claude\claude_desktop_config.json` usando a configuração padrão acima.

### Codex

Edite `~/.codex/config.toml`:

```toml
[mcp_servers.ppt-mcp]
command = "uvx"
args = ["ppt-mcp"]
```

Ou use a configuração JSON padrão acima em `.codex/config.json`.

### VS Code

```bash
code --add-mcp '{"name":"powerpoint","command":"uvx","args":["ppt-mcp"]}'
```

### Sem acesso à rede

Para um computador sem rede ou sem uv, baixe nas [versões publicadas](https://github.com/ykuwai/ppt-mcp/releases) o pacote offline correspondente: Windows x64, Windows em ARM ou macOS com Apple Silicon. Ele traz o Python, o servidor e tudo o que é necessário, e os passos estão no `README.txt` incluído.

### A partir do código-fonte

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

## 🛠️ Categorias de ferramentas

A lista completa de ferramentas, por categoria, está em [TOOLS.md](../TOOLS.md) (em inglês).

## 💡 Exemplos de prompts

Basta descrever o que você quer em linguagem comum, sem precisar de código.

---

**Simples**: só o tema

> *"Create a 3-slide intro deck for a productivity app called Flowly."*

<details>
<summary>Ver slides</summary>
<br>
<img src="../assets/examples/example1/Slide1.png" width="640">
<img src="../assets/examples/example1/Slide2.png" width="640">
<img src="../assets/examples/example1/Slide3.png" width="640">
</details>

---

**Com direção de estilo**: tema + estilo visual

> *"Make a 4-slide presentation on the benefits of async work. Dark navy style, add icons for each benefit."*

<details>
<summary>Ver slides</summary>
<br>
<img src="../assets/examples/example2/Slide1.png" width="640">
<img src="../assets/examples/example2/Slide2.png" width="640">
<img src="../assets/examples/example2/Slide3.png" width="640">
<img src="../assets/examples/example2/Slide4.png" width="640">
</details>

---

**Detalhado**: tema + intenção de design + estrutura dos slides

> *"Build a 5-slide pitch for an AI note-taking app called NoteAI. White background, teal accent. Slides: title, problem, solution, features with icons, closing."*

<details>
<summary>Ver slides</summary>
<br>
<img src="../assets/examples/example3/Slide1.png" width="640">
<img src="../assets/examples/example3/Slide2.png" width="640">
<img src="../assets/examples/example3/Slide3.png" width="640">
<img src="../assets/examples/example3/Slide4.png" width="640">
<img src="../assets/examples/example3/Slide5.png" width="640">
</details>

---

**Palavras-chave de design que melhoram o resultado:**

| Aspecto | Palavras-chave / expressões | O que faz |
|---|---|---|
| **Ícones** | `add icons` · `icon for each point` · `use icons throughout` | Busca no Google Material Symbols e posiciona ícones SVG nítidos automaticamente |
| **Esquema de cores** | `dark navy` · `white background` · `monochrome` · `light gray` | Define a paleta geral e o clima da apresentação |
| **Cor de destaque** | `teal accent` · `blue accent` · `brand color #2563EB` | Aplica uma cor de destaque específica a títulos, ícones e formas |
| **Tom do estilo** | `modern minimal` · `bold and vibrant` · `clean and professional` · `playful` | Indica a personalidade visual geral |
| **Tipo de apresentação** | `pitch deck` · `investor presentation` · `workshop slides` · `status report` | Orienta o layout e a densidade de conteúdo para o objetivo pretendido |
| **Estrutura dos slides** | `Slides: title, problem, solution, features, CTA` · `4 slides` | Define de antemão o arco da narrativa e o número de slides |
| **Layout** | `card layout` · `two-column` · `centered` · `full-bleed background` | Determina como o conteúdo é organizado em cada slide |
| **Densidade de texto** | `minimal text` · `one message per slide` · `bullet points` | Controla quanto texto aparece e como ele é formatado |
| **Planos de fundo** | `gradient background` · `solid dark background` · `soft light background` | Especifica o tratamento do fundo nos slides |
| **Ênfase** | `highlight key numbers` · `bold headings` · `accent bar on each slide` | Chama atenção para as informações mais importantes |

## 📚 Skills

O servidor traz dois guias para o modelo. `slide-design` trata de layout, cor, cartões, diagramas e gráficos, e `deck-storytelling` do planejamento de uma apresentação antes de montá-la. Um cliente com suporte a skills do MCP, como o Claude Code 2.1.331 ou posterior, carrega os dois como skills próprias, e qualquer outro cliente os lê pelo servidor. Defina `PPT_SKILLS=off` para deixá-los de fora.

## ⚙️ Configuração avançada

Defina no `env` do servidor.

| Configuração | Padrão | O que faz |
|---|---|---|
| `PPT_TOOL_MODE` | `catalog` | `catalog` lista três ferramentas (`ppt_describe`, `ppt_run`, `ppt_run_steps`) que alcançam todas as outras, o que economiza boa parte da janela de contexto. `full` lista cada ferramenta pelo próprio nome, para clientes que aprovam ou bloqueiam ferramentas uma a uma |
| `PPT_FOLLOW_EDITS` | `on` | `off` deixa a janela onde você a colocou enquanto o modelo edita, para você trabalhar na mesma apresentação |
| `PPT_LAYOUT_CHECKS` | `on` | `off` pula a verificação após cada alteração, o que deixa as edições mais rápidas |
| `PPT_SKILLS` | `on` | `off` deixa os guias de design de fora |
| `PPT_AUTO_DISMISS_DIALOG` | `false` | `true` fecha uma caixa de diálogo aberta no PowerPoint em vez de esperar por você |
| `PPT_MAC_VBA` | `on` | `off` não carrega o suplemento no macOS |
| `PPT_ICON_BASE_URL` | jsDelivr | De onde os ícones são baixados, como um espelho ou uma cópia local (`file:///...`) em uma rede que bloqueia os sites de ícones |
| `PPT_ICON_METADATA_URL` | Google Fonts | De onde vem a lista de ícones. Uma cópia salva também serve |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | Segundos de espera por um download |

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

## 🍎 Suporte ao macOS

As mesmas ferramentas funcionam no macOS, com alguns limites onde o PowerPoint para Mac não alcança. O servidor carrega no PowerPoint um pequeno suplemento VBA que cobre a maior parte dessas lacunas. Com ele 3 ferramentas ficam indisponíveis, e sem ele <!--mac-refusals-->11<!--/mac-refusals-->. [MACOS_PORT.md](https://github.com/ykuwai/ppt-mcp/blob/main/MACOS_PORT.md) lista essas e todas as outras diferenças.

- Deixe as ferramentas rodarem uma de cada vez, não várias ao mesmo tempo
- Algumas edições de gráficos e formas passam um instante pela área de transferência e depois devolvem o que havia lá
- Salve a apresentação com frequência

## 🧩 Projetos irmãos

O PowerPoint MCP é um dos três projetos irmãos que dão aos agentes de IA os apps do Office abertos no seu próprio computador. Eles são feitos da mesma forma: cada um controla o app de verdade aberto na sua área de trabalho (por COM no Windows e por Apple Events no macOS), funciona nas duas plataformas e lista as ferramentas em modo catálogo. Use-os juntos para todo o pacote Office:

| Projeto | App | Instalação | Mantenedor |
|---|---|---|---|
| **ppt-mcp** (este projeto) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Por exemplo, um mesmo agente pode ler os números de um relatório do Word, transformá-los em slides no PowerPoint e deixar no Outlook um rascunho com a apresentação anexada.

## 🤝 Como contribuir

Pull requests são bem-vindos. Baseie-os em `develop`, um assunto por PR, com testes; o [CONTRIBUTING.md](../CONTRIBUTING.md) traz o resto.

## 📄 Licença

MIT

## 🙏 Créditos

- [@AlonSoko](https://github.com/AlonSoko): um dos principais colaboradores, com dezenas de pull requests
- [FastMCP](https://github.com/jlowin/fastmcp): framework de servidor MCP em Python
- [pywin32](https://github.com/mhammond/pywin32): automação COM no Windows
- [appscript](https://github.com/hhas/appscript): ponte de Apple Events para macOS
- [Model Context Protocol](https://modelcontextprotocol.io/): da Anthropic

<sub>Não é um produto da Microsoft. Microsoft, PowerPoint, Microsoft 365 e Office são marcas comerciais do grupo de empresas Microsoft; aparecem aqui apenas para nomear o software com que este projeto trabalha.</sub>
