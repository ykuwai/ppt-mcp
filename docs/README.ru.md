<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.svg" alt="PowerPoint MCP" width="480">
</p>

<p align="center">
  <a href="../README.md">English (en)</a> · <a href="README.ja.md">日本語 (ja)</a> · <a href="README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="README.yue.md">粵語 (yue)</a> · <a href="README.es.md">Español (es)</a> · <a href="README.pt-BR.md">Português (pt-BR)</a> · <a href="README.fr.md">Français (fr)</a> · <a href="README.it.md">Italiano (it)</a> · <a href="README.de.md">Deutsch (de)</a> · <strong>Русский (ru)</strong> · <a href="README.he.md">עברית (he)</a> · <a href="README.ar.md">العربية (ar)</a>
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
  <strong>Управление PowerPoint в реальном времени в Windows и macOS —<br>MCP-сервер для ИИ-агентов и разработчиков (инструментов: <!--tools-->160<!--/tools-->).</strong>
</p>

<p align="center">
  🧩 Один из трёх родственных проектов для приложений Office: <strong>PowerPoint</strong> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

MCP-сервер (Model Context Protocol), который даёт ИИ-агентам полное управление запущенным Microsoft PowerPoint: через COM в Windows и через Apple Events в macOS. В отличие от библиотек, работающих с файлами, таких как python-pptx, этот сервер взаимодействует непосредственно с открытым приложением PowerPoint.

## 🎬 Демонстрация

Агент создаёт презентацию в открытом окне PowerPoint (ускорено в 15 раз):

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ Основные возможности

- **Управление в реальном времени** — Работает в открытом у вас PowerPoint. Изменения появляются на экране сразу, а окно следует за каждой правкой
- **Широкий охват** — Слайды, фигуры, текст, таблицы, диаграммы, анимации, SmartArt, медиа, полилинии и многое другое
- **Всегда в нужном файле** — Агент выбирает одну презентацию, и все изменения попадают в неё, какое бы окно ни было впереди
- **Значки** — Более 2 500 [Google Material Symbols](https://fonts.google.com/icons), вставляемых в цветах темы
- **Цвета темы** — Фигуры и текст берут цвета темы, поэтому новая тема или цветовая схема перекрашивает всю презентацию
- **Проверяет свою работу** — После каждого изменения сервер измеряет слайд и сообщает о выходящем за границы или перекрывающемся тексте, низком контрасте, невыровненных фигурах и похожих проблемах, вместе со способом исправления
- **Руководства по дизайну в комплекте** — Два руководства учат модель планировать презентацию и верстать аккуратные слайды
- **Windows и macOS** — Одни и те же инструменты на обеих. Если PowerPoint для Mac чего-то не умеет, инструмент так и говорит

## 📋 Требования

- Windows 11 либо macOS на Apple Silicon или Intel
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

В macOS первый вызов инструмента попросит разрешить приложению, которое запускает сервер (Терминал, ваш редактор или Claude), управлять PowerPoint. Для картинок, значков, шаблонов и экспорта этому приложению нужен также Полный доступ к диску. Отличия описаны в разделе [Поддержка macOS](#-поддержка-macos).

## 🚀 Начало работы

Стандартная конфигурация — подходит для Claude Desktop, Cursor, `.mcp.json` и большинства других MCP-клиентов:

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

**Для пользователя** (доступно во всех проектах)
```bash
claude mcp add --scope user powerpoint uvx ppt-mcp
```

**Для проекта** (хранится в `.mcp.json`, общий для всей команды)
```bash
claude mcp add --scope project powerpoint uvx ppt-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ppt-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJwcHQtbWNwIl19)

Или добавьте вручную в `~/.cursor/mcp.json` стандартную конфигурацию выше.

### Claude Desktop

Добавьте стандартную конфигурацию выше в `%APPDATA%\Claude\claude_desktop_config.json`.

### Codex

Отредактируйте `~/.codex/config.toml`:

```toml
[mcp_servers.ppt-mcp]
command = "uvx"
args = ["ppt-mcp"]
```

Или используйте стандартную конфигурацию JSON выше в `.codex/config.json`.

### VS Code

```bash
code --add-mcp '{"name":"powerpoint","command":"uvx","args":["ppt-mcp"]}'
```

### Без доступа к сети

Для компьютера без сети или без uv скачайте подходящий автономный пакет со [страницы релизов](https://github.com/ykuwai/ppt-mcp/releases): Windows x64, Windows на ARM или macOS на Apple Silicon. В нём есть Python, сервер и всё необходимое, а порядок установки описан в файле `README.txt` внутри пакета.

### Из исходного кода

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

## 🛠️ Категории инструментов

Полный список инструментов по категориям — в [TOOLS.md](../TOOLS.md) (на английском).

## 💡 Примеры запросов

Просто опишите обычными словами, что вам нужно, — код писать не придётся.

---

**Просто** — только тема

> *"Create a 3-slide intro deck for a productivity app called Flowly."*

<details>
<summary>Показать слайды</summary>
<br>
<img src="../assets/examples/example1/Slide1.png" width="640">
<img src="../assets/examples/example1/Slide2.png" width="640">
<img src="../assets/examples/example1/Slide3.png" width="640">
</details>

---

**С указаниями по стилю** — тема и визуальный стиль

> *"Make a 4-slide presentation on the benefits of async work. Dark navy style, add icons for each benefit."*

<details>
<summary>Показать слайды</summary>
<br>
<img src="../assets/examples/example2/Slide1.png" width="640">
<img src="../assets/examples/example2/Slide2.png" width="640">
<img src="../assets/examples/example2/Slide3.png" width="640">
<img src="../assets/examples/example2/Slide4.png" width="640">
</details>

---

**Подробно** — тема, замысел оформления и структура слайдов

> *"Build a 5-slide pitch for an AI note-taking app called NoteAI. White background, teal accent. Slides: title, problem, solution, features with icons, closing."*

<details>
<summary>Показать слайды</summary>
<br>
<img src="../assets/examples/example3/Slide1.png" width="640">
<img src="../assets/examples/example3/Slide2.png" width="640">
<img src="../assets/examples/example3/Slide3.png" width="640">
<img src="../assets/examples/example3/Slide4.png" width="640">
<img src="../assets/examples/example3/Slide5.png" width="640">
</details>

---

**Ключевые слова оформления, которые улучшают результат:**

| Аспект | Ключевые слова / фразы | Что это даёт |
|---|---|---|
| **Значки** | `add icons` · `icon for each point` · `use icons throughout` | Ищет в Google Material Symbols и сам расставляет чёткие значки SVG |
| **Цветовая схема** | `dark navy` · `white background` · `monochrome` · `light gray` | Задаёт общую палитру и настроение |
| **Цвет акцента** | `teal accent` · `blue accent` · `brand color #2563EB` | Выделяет определённым цветом заголовки, значки и фигуры |
| **Тон стиля** | `modern minimal` · `bold and vibrant` · `clean and professional` · `playful` | Задаёт общий визуальный характер |
| **Тип презентации** | `pitch deck` · `investor presentation` · `workshop slides` · `status report` | Подстраивает макет и плотность содержимого под назначение |
| **Структура слайдов** | `Slides: title, problem, solution, features, CTA` · `4 slides` | Заранее определяет ход повествования и число слайдов |
| **Макет** | `card layout` · `two-column` · `centered` · `full-bleed background` | Определяет, как содержимое располагается на каждом слайде |
| **Плотность текста** | `minimal text` · `one message per slide` · `bullet points` | Определяет, сколько текста будет на слайде и как он оформлен |
| **Фон** | `gradient background` · `solid dark background` · `soft light background` | Задаёт оформление фона на всех слайдах |
| **Акценты** | `highlight key numbers` · `bold headings` · `accent bar on each slide` | Привлекает внимание к самому важному |

## 📚 Навыки

Сервер поставляется с двумя руководствами для модели. `slide-design` посвящено вёрстке, цвету, карточкам, схемам и диаграммам, а `deck-storytelling` планированию презентации до её создания. Клиент с поддержкой навыков MCP, например Claude Code 2.1.331 или новее, загружает их как свои навыки, а любой другой клиент читает их через сервер. Чтобы убрать их, задайте `PPT_SKILLS=off`.

## ⚙️ Расширенная настройка

Задаются в `env` сервера.

| Параметр | По умолчанию | Что делает |
|---|---|---|
| `PPT_TOOL_MODE` | `catalog` | `catalog` показывает три инструмента (`ppt_describe`, `ppt_run`, `ppt_run_steps`), через которые доступны все остальные, что экономит большую часть контекстного окна. `full` показывает каждый инструмент под своим именем, для клиентов, которые разрешают или запрещают инструменты по одному |
| `PPT_FOLLOW_EDITS` | `on` | `off` оставляет окно там, где вы его поставили, пока модель вносит правки, чтобы вы могли работать в той же презентации |
| `PPT_LAYOUT_CHECKS` | `on` | `off` пропускает проверку после каждого изменения, что ускоряет правки |
| `PPT_SKILLS` | `on` | `off` убирает руководства по дизайну |
| `PPT_AUTO_DISMISS_DIALOG` | `false` | `true` закрывает открытое в PowerPoint диалоговое окно, не дожидаясь вас |
| `PPT_MAC_VBA` | `on` | `off` не загружает надстройку в macOS |
| `PPT_ICON_BASE_URL` | jsDelivr | Откуда скачиваются значки, например зеркало или локальная копия (`file:///...`) в сети, где сайты значков заблокированы |
| `PPT_ICON_METADATA_URL` | Google Fonts | Откуда берётся список значков. Подойдёт и сохранённая копия |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | Сколько секунд ждать загрузку |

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

## 🍎 Поддержка macOS

В macOS работают те же инструменты, с небольшими ограничениями там, куда PowerPoint для Mac не дотягивается. Сервер загружает в PowerPoint небольшую надстройку VBA, которая закрывает большую часть этих пробелов. С ней недоступны 3 инструмента, без неё <!--mac-refusals-->11<!--/mac-refusals-->. [MACOS_PORT.md](https://github.com/ykuwai/ppt-mcp/blob/main/MACOS_PORT.md) перечисляет их и все остальные отличия.

- Вызывайте инструменты по одному, а не несколько сразу
- Некоторые правки диаграмм и фигур ненадолго используют буфер обмена, а затем возвращают его прежнее содержимое
- Почаще сохраняйте презентацию

## 🧩 Родственные проекты

PowerPoint MCP — один из трёх родственных проектов, которые дают ИИ-агентам доступ к приложениям Office, открытым на вашем собственном компьютере. Устроены они одинаково: каждый управляет настоящим приложением, открытым на вашем рабочем столе (через COM в Windows и Apple Events в macOS), работает на обеих платформах и публикует свои инструменты в режиме каталога. Используйте их вместе, чтобы охватить весь пакет Office:

| Проект | Приложение | Установка | Сопровождающий |
|---|---|---|---|
| **ppt-mcp** (этот проект) | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

Например, один агент может взять цифры из отчёта в Word, сделать по ним слайды в PowerPoint и оставить в Outlook черновик с приложенной презентацией.

## 🤝 Участие в разработке

Pull requests приветствуются. Создавайте их от `develop`, по одной теме в каждом, с тестами; остальное описано в [CONTRIBUTING.md](../CONTRIBUTING.md).

## 📄 Лицензия

MIT

## 🙏 Благодарности

- [@AlonSoko](https://github.com/AlonSoko) — один из основных участников, автор десятков pull requests
- [FastMCP](https://github.com/jlowin/fastmcp) — фреймворк для MCP-серверов в духе Python
- [pywin32](https://github.com/mhammond/pywin32) — автоматизация COM в Windows
- [appscript](https://github.com/hhas/appscript) — мост Apple Events для macOS
- [Model Context Protocol](https://modelcontextprotocol.io/) — от Anthropic

<sub>Это не продукт Microsoft. Microsoft, PowerPoint, Microsoft 365 и Office — товарные знаки группы компаний Microsoft; здесь они упоминаются только для того, чтобы назвать программы, с которыми работает этот проект.</sub>
