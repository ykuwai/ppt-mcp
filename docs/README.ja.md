<p align="center">
  <img src="https://raw.githubusercontent.com/ykuwai/ppt-mcp/main/assets/ppt-mcp-logo-letter.svg" alt="PowerPoint MCP" width="480">
</p>

<p align="center">
  <a href="../README.md">English (en)</a> · <strong>日本語 (ja)</strong> · <a href="README.zh-CN.md">简体中文 (zh-CN)</a> · <a href="README.yue.md">粵語 (yue)</a> · <a href="README.es.md">Español (es)</a> · <a href="README.pt-BR.md">Português (pt-BR)</a> · <a href="README.fr.md">Français (fr)</a> · <a href="README.it.md">Italiano (it)</a> · <a href="README.de.md">Deutsch (de)</a> · <a href="README.ru.md">Русский (ru)</a> · <a href="README.he.md">עברית (he)</a> · <a href="README.ar.md">العربية (ar)</a>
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
  <strong>WindowsとmacOSで動くPowerPointのリアルタイム制御 —<br>AIエージェントと開発者のための<!--tools-->160<!--/tools-->ツールを備えたMCPサーバー</strong>
</p>

<p align="center">
  🧩 Office アプリのための 3 つの姉妹プロジェクトのひとつ： <strong>PowerPoint</strong> · <a href="https://github.com/ykuwai/ms-word-mcp">Word</a> · <a href="https://github.com/AlonSoko/ms-outlook-mcp">Outlook</a>
</p>

---

起動中のPowerPointを完全に制御するMCP（Model Context Protocol）サーバーです。WindowsではCOM、macOSではApple Events経由で操作します。python-pptxのようなファイルベースのライブラリとは異なり、起動中のPowerPointアプリケーションと直接やり取りします。

## 🎬 デモ

エージェントが実際の PowerPoint ウィンドウでスライドを作成する様子（15倍速）:

https://github.com/user-attachments/assets/178b9b5b-624d-4de0-a1dd-619dc13d4bd7

## ✨ 主な特徴

- **リアルタイム操作** — 開いている PowerPoint をそのまま操作します。変更はその場で画面に現れ、ウィンドウも編集箇所に追従します
- **幅広い対応範囲** — スライド、図形、テキスト、表、グラフ、アニメーション、SmartArt、メディア、フリーフォームなど
- **対象ファイルを固定** — エージェントが選んだ 1 つのプレゼンテーションに、どのウィンドウが前面にあっても変更が入ります
- **アイコン** — 2,500 以上の [Google Material Symbols](https://fonts.google.com/icons) をテーマの色で挿入できます
- **テーマの色** — 図形や文字にテーマの色を使うので、テーマや配色プリセットを変えるとデッキ全体の色が変わります
- **自分で仕上がりを確かめる** — 変更のたびにスライドを測り、文字のはみ出しや重なり、コントラスト不足、図形のずれなどを直し方と一緒に返します
- **デザインのガイド付き** — デッキの構成と見やすいスライドの作り方をモデルに教える 2 つのガイドが付いています
- **Windows と macOS** — どちらでも同じツールが使えます。Mac 版 PowerPoint でできないことは、ツールがそう返します

## 📋 動作環境

- Windows 11、または macOS（Apple Silicon と Intel のどちらも可）
- Microsoft PowerPoint
- [uv](https://docs.astral.sh/uv/getting-started/installation/)

macOS では最初のツール呼び出しで、サーバーを起動するアプリ（ターミナル、エディター、Claude など）に PowerPoint の操作を許可するよう求められます。画像、アイコン、テンプレート、エクスポートには、そのアプリへのフルディスクアクセスも必要です。違いは [macOS 対応](#-macos-対応) にまとめてあります。

## 🚀 はじめかた

ほとんどの MCP クライアント（Claude Desktop、Cursor、`.mcp.json` など）で使える標準設定：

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

**ユーザースコープ**（全プロジェクトで利用可能）
```bash
claude mcp add --scope user powerpoint uvx ppt-mcp
```

**プロジェクトスコープ**（`.mcp.json` に保存、チームで共有可能）
```bash
claude mcp add --scope project powerpoint uvx ppt-mcp
```

### Cursor

[![Install in Cursor](https://cursor.com/deeplink/mcp-install-dark.svg)](https://cursor.com/install-mcp?name=ppt-mcp&config=eyJ0eXBlIjoic3RkaW8iLCJjb21tYW5kIjoidXZ4IiwiYXJncyI6WyJwcHQtbWNwIl19)

または `~/.cursor/mcp.json` に上記の標準設定を追加。

### Claude Desktop

`%APPDATA%\Claude\claude_desktop_config.json` に上記の標準設定を追加。

### Codex

`~/.codex/config.toml` を編集：

```toml
[mcp_servers.ppt-mcp]
command = "uvx"
args = ["ppt-mcp"]
```

または上記の標準設定を `.codex/config.json` に記述しても動作します。

### VS Code

```bash
code --add-mcp '{"name":"powerpoint","command":"uvx","args":["ppt-mcp"]}'
```

### オフラインで使う

ネットワークや uv が使えないパソコンでは、[リリースページ](https://github.com/ykuwai/ppt-mcp/releases)からオフライン版をダウンロードしてください。Windows x64、Windows on ARM、macOS（Apple Silicon）用があります。Python、サーバー、必要なものがすべて入っていて、手順は同梱の `README.txt` にあります。

### ソースから実行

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

## 🛠️ ツール一覧

ツールの全一覧は、カテゴリごとに [TOOLS.md](../TOOLS.md)（英語）にまとめています。

## 💡 プロンプト例

日本語でそのまま伝えるだけ — コードは不要です。

---

**シンプル** — テーマだけ指定

> *「Flowlyというアプリの紹介スライドを3枚作って。」*

<details>
<summary>スライドを見る</summary>
<br>
<img src="../assets/examples/example1/Slide1.png" width="640">
<img src="../assets/examples/example1/Slide2.png" width="640">
<img src="../assets/examples/example1/Slide3.png" width="640">
</details>

---

**スタイル指定あり** — テーマ＋ビジュアルの方向性

> *「非同期ワークのメリットについて4枚スライドを作って。ダークネイビースタイルで、各メリットにアイコンを入れて。」*

<details>
<summary>スライドを見る</summary>
<br>
<img src="../assets/examples/example2/Slide1.png" width="640">
<img src="../assets/examples/example2/Slide2.png" width="640">
<img src="../assets/examples/example2/Slide3.png" width="640">
<img src="../assets/examples/example2/Slide4.png" width="640">
</details>

---

**詳細指定** — テーマ＋デザインイメージ＋スライド構成

> *「NoteAIというAIメモアプリの5枚ピッチを作って。白背景・ティールアクセント。スライド構成：タイトル・課題・解決策・機能（アイコン付き）・クロージング。」*

<details>
<summary>スライドを見る</summary>
<br>
<img src="../assets/examples/example3/Slide1.png" width="640">
<img src="../assets/examples/example3/Slide2.png" width="640">
<img src="../assets/examples/example3/Slide3.png" width="640">
<img src="../assets/examples/example3/Slide4.png" width="640">
<img src="../assets/examples/example3/Slide5.png" width="640">
</details>

---

**クオリティを上げるデザインキーワード：**

| 観点 | 単語やフレーズ例 | 詳細 |
|---|---|---|
| **アイコン** | `アイコンを入れて` · `各ポイントにアイコン` · `全スライドにアイコン` | Google Material Symbols を自動検索してSVGアイコンを配置 |
| **カラースキーム** | `ダークネイビー` · `白背景` · `モノクロ` · `ライトグレー` | 全体のカラーパレットと雰囲気を設定 |
| **アクセントカラー** | `ティールアクセント` · `ブルーアクセント` · `ブランドカラーは #2563EB` | 見出しやアイコン、図形に適用する強調色を指定 |
| **スタイル・トーン** | `モダンでミニマル` · `ビビッドでインパクト重視` · `クリーンでプロフェッショナル` · `カジュアル` | デザイン全体のテイストを指定 |
| **用途・目的** | `ピッチデッキ` · `投資家向けプレゼン` · `ワークショップ資料` · `進捗報告` | 目的に応じたレイアウトとコンテンツ密度に誘導 |
| **スライド構成** | `構成：タイトル・課題・解決策・機能・CTA` · `4枚で` | 構成とスライド数を最初に明示 |
| **レイアウト** | `カードレイアウト` · `2カラム` · `センタリング` · `全面背景` | 各スライドのコンテンツ配置を指定 |
| **テキスト量** | `テキストは最小限` · `1スライド1メッセージ` · `箇条書き` | 情報量とテキストスタイルを制御 |
| **背景** | `グラデーション背景` · `ダーク単色背景` · `ソフトな明るい背景` | 背景の処理を全体に指定 |
| **強調** | `数字を強調` · `太い見出し` · `各スライドにアクセントバー` | 重要な情報への視線の誘導を指定 |

## 📚 スキル

サーバーにはモデル向けのガイドが 2 つ付いています。`slide-design` はページの組み方、色、カード、図、グラフを、`deck-storytelling` は作る前のデッキの構成を扱います。Claude Code 2.1.331 以降など MCP のスキルに対応したクライアントは自分のスキルとして読み込み、それ以外のクライアントはサーバー経由で読みます。外すには `PPT_SKILLS=off` を設定します。

## ⚙️ 詳細設定

サーバーの `env` に設定します。

| 設定 | 既定値 | 内容 |
|---|---|---|
| `PPT_TOOL_MODE` | `catalog` | `catalog` は他のすべてのツールに届く 3 つのツール（`ppt_describe`、`ppt_run`、`ppt_run_steps`）だけを並べ、コンテキストを大きく節約します。`full` はすべてのツールを名前ごとに並べます。ツールを 1 つずつ許可、禁止するクライアント向けです |
| `PPT_FOLLOW_EDITS` | `on` | `off` にするとモデルが編集している間もウィンドウが動かず、同じデッキで並行して作業できます |
| `PPT_LAYOUT_CHECKS` | `on` | `off` にすると変更ごとのチェックを省き、編集が速くなります |
| `PPT_SKILLS` | `on` | `off` にするとデザインのガイドを外します |
| `PPT_AUTO_DISMISS_DIALOG` | `false` | `true` にすると PowerPoint に開いたままのダイアログを、待たずに閉じます |
| `PPT_MAC_VBA` | `on` | `off` にすると macOS でアドインを読み込みません |
| `PPT_ICON_BASE_URL` | jsDelivr | アイコンの取得元。アイコンのサイトがブロックされたネットワークでは、ミラーやローカルのコピー（`file:///...`）を指定します |
| `PPT_ICON_METADATA_URL` | Google Fonts | アイコン一覧の取得元。保存したコピーも使えます |
| `PPT_DOWNLOAD_TIMEOUT` | `15` | ダウンロードを待つ秒数 |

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

## 🍎 macOS 対応

macOS でも同じツールが使えますが、Mac 版 PowerPoint が届かないところに少し制限があります。サーバーは小さな VBA アドインを PowerPoint に読み込み、その大半を埋めます。アドインがあれば使えないツールは 3 つ、なければ <!--mac-refusals-->11<!--/mac-refusals--> です。それらのツールと他の違いは [MACOS_PORT.md](https://github.com/ykuwai/ppt-mcp/blob/main/MACOS_PORT.md) にあります。

- ツールは同時に複数ではなく、1 つずつ呼んでください
- グラフや図形の一部の編集は一瞬クリップボードを使い、元の中身を戻します
- デッキはこまめに保存してください

## 🧩 姉妹プロジェクト

PowerPoint MCP は、あなたのコンピューターで開いている Office アプリを AI エージェントが使えるようにする 3 つの姉妹プロジェクトのひとつです。どれも同じ作りです。デスクトップで開いている本物のアプリを操作し（Windows では COM、macOS では Apple Events）、両方のプラットフォームで動き、ツールをカタログモードで一覧します。組み合わせれば Office 全体を使えます。

| プロジェクト | アプリ | インストール | メンテナー |
|---|---|---|---|
| **ppt-mcp** （このプロジェクト） | PowerPoint | `uvx ppt-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-word-mcp](https://github.com/ykuwai/ms-word-mcp) | Word | `uvx ms-word-mcp` | [@ykuwai](https://github.com/ykuwai) |
| [ms-outlook-mcp](https://github.com/AlonSoko/ms-outlook-mcp) | Outlook | `uvx ms-outlook-mcp` | [@AlonSoko](https://github.com/AlonSoko) |

たとえば 1 つのエージェントが、Word の報告書から数字を読み取り、PowerPoint でスライドにまとめ、そのスライドを添付した下書きを Outlook に残せます。

## 🤝 コントリビュート

プルリクエストを歓迎します。`develop` 向けに、1つの話題ごとに、テストを添えて出してください。詳しくは [CONTRIBUTING.md](../CONTRIBUTING.md)（英語）にあります。

## 📄 ライセンス

MIT

## 🙏 クレジット

- [@AlonSoko](https://github.com/AlonSoko) — 数十件のプルリクエストを寄せた主要なコントリビューター
- [FastMCP](https://github.com/jlowin/fastmcp) — Python MCPサーバーフレームワーク
- [pywin32](https://github.com/mhammond/pywin32) — Windows COM自動化
- [appscript](https://github.com/hhas/appscript) — macOS Apple Event ブリッジ
- [Model Context Protocol](https://modelcontextprotocol.io/) — by Anthropic

<sub>Microsoft の製品ではありません。Microsoft、PowerPoint、Microsoft 365、Office は Microsoft グループの商標で、このプロジェクトが連携するソフトウェアを示すためだけに記載しています。</sub>
