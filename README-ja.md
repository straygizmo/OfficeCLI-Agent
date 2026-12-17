# officecli-agent

[English](README.md) | 日本語

Word / Excel / PowerPoint（Windows デスクトップ版）に組み込む、オープンソースの AI エージェント **VSTO アドイン**です。

![Word のタスクペインで文書の要点をまとめ、タイトルを書き換えている画面](docs/images/word-ja.png)

*Word での使用例: 開いている文書の要点をチャットにまとめ、文書のタイトルを書き換えています。*

- **エージェント**: [GitHub Copilot SDK](https://github.com/microsoft/copilot-sdk)（Copilot CLI のエージェントランタイム）。Copilot のサブスクリプション（CLI ログイン）か、**BYOK**（OpenAI / Azure OpenAI / Anthropic / Ollama などの自前キー）のどちらでも動きます。OAuth の独自実装はありません。
- **文書編集**: [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI) をホスト側のツールとして接続（ホストが CLI を直接実行）。ピボット、変更履歴、アニメーション、数式、Mermaid 図、テンプレート差し込み、問題診断、スクリーンショットなど OOXML レベルの編集を高精度に行えます。
- **ライブ編集**: Office の COM オブジェクトモデルで「いま開いている文書」を直接読み書き（Undo 可）。
- **他ファイルの取り込み**: PC 上の `.docx` / `.xlsx` / `.pptx` をエージェントが読み、開いている文書へ差し込みます（Word: 本文/選択範囲へ挿入、PowerPoint: スライド挿入、Excel: シート追加）。
- **画像の生成**: タスクペインで画像生成プロバイダー（OpenAI `gpt-image-2.6-flare`、Google Gemini「Nano Banana 2」、Azure OpenAI、または OpenAI Images API 互換のサーバー）を設定すると、「〜の画像を生成してここに挿入して」という依頼でエージェントが画像を生成し（`office_generate_image`）、開いている文書へ挿入します。[画像生成](#画像生成) を参照。
- **画像の挿入**: `office_insert_image` で PNG / JPEG / GIF / BMP / TIFF / SVG / EMF / WMF を開いている文書へ挿入します（Word: 選択位置、Excel: 指定セル、PowerPoint: スライド上）。

タスクペインとリボンの表示言語は Office の UI 言語に合わせて切り替わります（日本語環境では日本語、それ以外は英語）。

## インストール

1. [最新のリリース](https://github.com/straygizmo/OfficeCLI-Agent/releases/latest) から `OfficeCliAgent-Setup-<version>.exe` をダウンロードして実行します。管理者権限は不要で、`%LOCALAPPDATA%\Programs\OfficeCliAgent` に展開し、Word / Excel / PowerPoint のアドインを登録します。実行前に Office を終了してください。
2. インストーラはコード署名していないため、Windows SmartScreen の「Windows によって PC が保護されました」が表示されます。**詳細情報** → **実行** をクリックしてください。アドイン自体はインストーラがユーザー単位で信頼登録するので、Office 側で追加の確認は出ません。
3. インストーラに同梱されないもの（[前提](#前提-windows) を参照）を用意します: Node.js、OfficeCLI、そして Copilot のサインインか BYOK のキーのどちらか。
4. Word / Excel / PowerPoint を開き、ホーム タブ右端の **OfficeCLI** グループの **Agent** をクリックします。

アンインストールは「設定 → アプリ」から行えます。`%LOCALAPPDATA%\OfficeCliAgent` と `%USERPROFILE%\.officecli-agent` にある設定とログは残ります。

## 仕組み

```
┌─ Office (Word / Excel / PowerPoint) ─────────────────────────────────┐
│  VSTO アドイン (vsto/)                                                │
│   ├ リボン: ホームタブ「エージェント」トグル                           │
│   ├ タスクペイン: WebView2 に React チャット UI (packages/ui) を表示    │
│   ├ HostRelay: UI ⇄ ホストの WebSocket 中継                            │
│   └ *Ops.cs: office.request を COM で実行 (取得/書込/エクスポート/取込) │
└───────────────────────────┬──────────────────────────────────────────┘
                            │ ws://127.0.0.1:4320 (自動起動)
┌─ ローカルホスト (packages/host, Node) ─────────────────────────────────┐
│  GitHub Copilot SDK → Copilot CLI (エージェントループ, Copilot または BYOK) │
│   ├ カスタムツール: office_get_document_context / office_export_document │
│   │                 / office_import_file / word_* / excel_* / ppt_*     │
│   │                 / office_insert_image                               │
│   ├ officecli ツール: CLI を直接実行 (読み取りは自動承認、書き込みは確認) │
│   └ 組み込み: ファイル閲覧/検索/編集, シェル (タスクペインで承認)         │
└──────────────────────────────────────────────────────────────────────┘
```

OfficeCLI はディスク上のファイルしか扱えないため、「開いている文書」はアドインがコピーを書き出し、OfficeCLI で編集し、アドインが取り込み直す（ラウンドトリップ）ことでライブに反映します。

| やりたいこと | エージェントが使う経路 |
|---|---|
| セルの書き込み、文章の挿入・置換、スライドのテキスト | `excel_set_range` / `word_insert_text` / `ppt_set_shape_text` など（COM、即時反映・Undo 可） |
| 他の Office ファイルの内容を取り込む | `officecli view/get` で確認 → `office_import_file` |
| 同じアプリで開いている別のファイルを参照する（設定「開いている他のファイルも参照する」を有効にした新しいチャットから） | `office_list_open_documents` → `office_export_document(documentName)` → `officecli view/get`（読み取りのみ。編集できるのはアクティブな文書だけ） |
| ピボット・変更履歴・アニメーション・数式・図など | `office_export_document` → `officecli` で編集 → `office_import_file` |
| 文書の問題診断・見た目の確認 | `office_export_document` → `officecli view … issues / screenshot` |

Excel だけは既存シートを差し替えず「シート追加」または「officecli で計算した結果を `excel_set_range` でセルに適用」に限定し、参照の破壊と Undo 不能を避けています。

## 前提 (Windows)

インストール版を使うには:

- Windows 10/11 **x64**、Windows 版 Microsoft 365 / Office 2021 以降
- Microsoft Edge WebView2 ランタイム（Windows 11 / Microsoft 365 環境なら通常入っています）
- [Node.js](https://nodejs.org/) 20.19 以上（20 系）または 22.12 以上の **x64** 版（`node` が PATH にある）。無い場合はインストーラが警告します
- [OfficeCLI](https://github.com/iOfficeAI/OfficeCLI)（`officecli` が PATH にある。`irm https://raw.githubusercontent.com/iOfficeAI/OfficeCLI/main/install.ps1 | iex`）。任意ですが推奨: 無いと高度な文書編集ツールが無効になります
- 使うモデルを次のどちらかで用意:
  - **BYOK**（動作確認済み）: OpenAI / Azure OpenAI / Anthropic / Ollama などの自前キーやローカルモデルをタスクペインから登録します。[BYOK](#byok自前の-api-キー--ローカルモデル) を参照
  - **GitHub Copilot のサブスクリプション**: Copilot のランタイム自体はインストーラに同梱されているので、単体の CLI はサインインにだけ使います。`npm install -g @github/copilot` のあと `copilot login` を一度実行してください。この経路はまだクリーンな PC で検証できていません。タスクペインに認証エラーが出る場合は BYOK を使い、issue で知らせてください

ソースからビルドする（インストーラを作る）には:

- Visual Studio 2022 + 「Office/SharePoint 開発」ワークロード
- pnpm 9
- Inno Setup 6（`winget install --id JRSoftware.InnoSetup -e`）

## セットアップ（ソースから）

```powershell
pnpm install
pnpm build          # protocol → host → ui
```

次に `vsto\OfficeCliAgent.<App>\OfficeCliAgent.<App>.sln` を Visual Studio で開いて F5 で起動します（詳細は [vsto/README.md](vsto/README.md)）。マニフェスト署名用の証明書（`*_TemporaryKey.pfx`）はリポジトリに含めていないため、初回はプロジェクトのプロパティ →「署名」→「テスト証明書の作成...」で作成してください。ホスト（Node）はアドインが自動起動するので、別途立ち上げる必要はありません。

ホストだけを手動で動かしてブラウザからチャット UI を試すこともできます。

```powershell
pnpm start          # http://localhost:4320/taskpane.html?hostApp=Word （Office 操作は失敗します）
```

URL に `&lang=ja` / `&lang=en` を付けると表示言語を固定できます（省略時はブラウザの言語）。

## 設定

### ホスト: `%USERPROFILE%\.officecli-agent\config.json`（初回起動時に生成）

```json
{
  "port": 4320,
  "defaultProvider": "copilot",
  "model": "claude-sonnet-4.5",
  "providers": [],
  "allowedDirectories": ["C:\\Users\\you\\Documents"],
  "officecliPath": "officecli",
  "autoApproveReadOnly": true,
  "permissionTimeoutSeconds": 180
}
```

- `allowedDirectories`: 作業フォルダのほかにエージェントが扱えるフォルダ（サブフォルダを含む）。ここにあるファイルの読み取りは、下の `autoApproveReadOnly` の設定にかかわらず確認なしで行います。書き込みはこれまでどおり確認します。ここ以外のファイルを `office_import_file` で読む場合はタスクペインに承認プロンプトが出ます。タスクペインの「設定 → 許可フォルダ」からも追加・削除でき、変更は「新しいチャット」から有効になります（ホストの再起動は不要）。登録できるのは 5 つまでで、ドライブのルート（`C:\` や `\\server\share`）は登録できません（`config.json` に書いた場合も、ルートと 6 つ目以降は無視されます）。
- `autoApproveReadOnly`: 読み取り専用のツール呼び出し（ファイル閲覧、OfficeCLI の読み取り系コマンド view/get/query/help/validate）を自動承認（オフにしても、作業フォルダと `allowedDirectories` の中のファイル閲覧は確認しません）。シェル実行・ファイル書き換え・URL アクセスは常にタスクペインで承認を求めます。
- 「OfficeCLI の実行を自動承認」（タスクペインの設定、既定はオフ）: 書き込みを含むすべての `officecli` コマンドを確認なしで実行します。エージェントがシェル経由で `officecli` だけを実行する場合（`echo '…' | officecli batch …` のようなパイプを含む）も対象です。他のコマンドの連結・リダイレクト・置換を含むシェルコマンドや、ネイティブレンダラーでのスクリーンショットは従来どおり確認します。現在のチャットにも即時反映されます。
- `model`: Copilot のモデル ID（省略時は Copilot CLI の既定）。タスクペインの設定からも選べます（新しいセッションから有効）。
- `copilotCliPath`: `copilot` が PATH にない場合の実行ファイルパス。
- `disabledMcpServers` / `disabledSkills`: タスクペインの「+」メニューで OFF にした Copilot CLI の MCP サーバーとスキル（後述）。

### アドイン: `%LOCALAPPDATA%\OfficeCliAgent\addin.json`

ポート、`node` のパス、ホスト/UI のフォルダ、自動起動の可否。省略時はアドイン DLL の位置から自動検出します（インストール版なら隣の `host\` と `ui\`、開発時はリポジトリ）。詳細は [vsto/README.md](vsto/README.md)。

## BYOK（自前の API キー / ローカルモデル）

タスクペインの「設定 → BYOK プロバイダー → 追加」から登録できます（プリセット: OpenAI / Anthropic / Azure OpenAI / Ollama / LM Studio）。登録内容はホストの `config.json` に保存され、API キーはタスクペインには返されません。直接書いてもかまいません。

自前キーで初めて使うときの手順:

1. Word / Excel / PowerPoint を開き、ホーム タブの **Agent** でタスクペインを開きます。
2. 歯車アイコン → **BYOK プロバイダー** → **追加** をクリックします。
3. プリセット（例: OpenAI）を選び、API キーを貼り付け、モデル ID（例: `gpt-6-luna`）を入力して保存します。
4. 設定に戻り、追加したプロバイダーを使用するプロバイダーとして選びます。次の依頼からそのモデルが使われます。

```json
{
  "defaultProvider": "ollama",
  "providers": [
    { "name": "openai", "type": "openai", "baseUrl": "https://api.openai.com/v1", "apiKeyEnv": "OPENAI_API_KEY", "model": "gpt-6-luna" },
    { "name": "anthropic", "type": "anthropic", "baseUrl": "https://api.anthropic.com", "apiKey": "sk-ant-…", "model": "claude-sonnet-5.5" },
    { "name": "azure", "type": "azure", "baseUrl": "", "resourceNameEnv": "AZURE_RESOURCE_NAME", "apiKeyEnv": "AZURE_OPENAI_API_KEY", "model": "gpt-6-luna", "azureApiVersion": "2024-10-21" },
    { "name": "ollama", "type": "openai", "baseUrl": "http://localhost:11434/v1", "model": "llama3.1", "modelProvider": "ollama" }
  ]
}
```

- `type`: `openai`（OpenAI 互換全般: OpenAI / Ollama / vLLM / LiteLLM / LM Studio / Foundry Local）、`azure`（Azure OpenAI ネイティブ）、`anthropic`。
- `wireApi`: 省略時は OpenAI（`api.openai.com`）と Azure OpenAI は `responses`（gpt-5.6 以降を前提）、それ以外の OpenAI 互換サーバーは `completions`。必要なら明示できます。Azure の `model` はデプロイ名です。
- `apiKeyEnv` で API キーを読む環境変数名を指定できます（タスクペインの「API キーの環境変数」）。`apiKey` を直接入力した場合はそちらが優先されます。ローカルモデルはキー不要。
- Azure は `resourceNameEnv` でリソース名の環境変数を指定でき、`baseUrl` が空なら `https://<リソース名>.openai.azure.com` を使います。`baseUrl` を入力した場合はそちらが優先されます。Azure プリセットは `AZURE_OPENAI_API_KEY` / `AZURE_RESOURCE_NAME` を既定で設定します。
- 環境変数はホスト起動時（Office 起動時）の値が使われます。設定・変更した後は Office を再起動してください。
- BYOK ではモデル ID が必須です（プロバイダーの既定 `model`、またはタスクペインで入力）。
- BYOK 時の利用量・レート制限はそのプロバイダー側のもので、Copilot のプレミアムリクエストは消費しません。ツール呼び出しを扱えるモデルを選んでください（Ollama なら Llama 3.1 以上、Qwen 2.5 系など）。

## 画像生成

タスクペインの「設定 → 画像生成 → 追加」でプロバイダーを設定します（プリセット: OpenAI / Google Gemini (Nano Banana 2) / Azure OpenAI）。チャット用のプロバイダーとは独立しているので、Copilot やローカルモデルでチャットしている場合も使えます。保存後、チャットで「灯台の水彩イラストを生成してカーソル位置に挿入して」のように依頼してください。エージェントが `office_generate_image` を呼び（画像はセッションの作業フォルダの `images\` に保存）、続けて `office_insert_image` で挿入します。保存した設定は実行中のチャットにも即時反映されます。

```jsonc
{
  "imageProvider": { "type": "openai", "baseUrl": "https://api.openai.com/v1", "model": "gpt-image-2.6-flare", "apiKeyEnv": "OPENAI_API_KEY" }
  // Google Gemini (Nano Banana 2)
  // "imageProvider": { "type": "gemini", "baseUrl": "https://generativelanguage.googleapis.com/v1beta", "model": "gemini-3.1-flash-image", "apiKeyEnv": "GEMINI_API_KEY" }
  // Azure OpenAI: "model" はデプロイ名
  // "imageProvider": { "type": "azure", "baseUrl": "https://<resource>.openai.azure.com", "model": "<deployment>", "apiKeyEnv": "AZURE_OPENAI_API_KEY", "azureApiVersion": "2025-04-01-preview" }
}
```

- `type: "openai"` は `POST <baseUrl>/images/generations` を呼ぶので、OpenAI Images API を実装した他のサーバーも使えます。`type: "azure"` は `<baseUrl>/openai/deployments/<model>/images/generations` を呼びます。`type: "gemini"` は `<baseUrl>/models/<model>:generateContent` を呼ぶので、`model` を変えれば他の Gemini 画像モデル（`gemini-3-pro-image` など）も使えます。
- `apiKey` / `apiKeyEnv` / `resourceNameEnv` の扱いは BYOK プロバイダーと同じです。キーがタスクペインに返されることはありません。
- OpenAI 互換と Gemini では、フォームがプロバイダーの画像モデル一覧を取得し（プリセットや種類を選んだとき、またはキー入力後に「モデルを取得」）、プルダウンから選べます。「その他（手入力）…」で任意の ID も指定できます。一覧はモデル名で絞り込んでいるので、変わった名前の新モデルは手入力が必要な場合があります。Azure のデプロイは API キーでは一覧できないため、デプロイ名を手入力します。
- 縦横比（正方形 / 横長 / 縦長）はエージェントが選びます。1 回の呼び出しで 1 枚です。画像のプロンプトはこのプロバイダーに送信され、利用料金もプロバイダー側で発生します。

## 入力欄のメニュー（「+」）

メッセージ入力欄の左の「+」ボタンから、Claude のデスクトップアドインに似たメニューを開けます。

- **ファイルや写真を追加** — ファイル選択ダイアログで添付します。エクスプローラーから入力欄へのドラッグ＆ドロップや、クリップボードの画像の貼り付けでも添付できます。1 メッセージにつき 5 ファイル・各 10 MB まで。画像（png/jpg/gif/webp/bmp）はモデルにそのまま見せ、Office ファイル・PDF・テキストはセッションの作業フォルダ（`attachments\`）に保存して、エージェントが officecli やファイルツールで読みます。添付した画像は `office_insert_image` で文書に挿入できます。
- **Web を検索** — 既定で ON。OFF にすると Copilot の `web_search` / `web_fetch` ツールをセッションから外し、シェル経由でもインターネットにアクセスしないようエージェントに指示します。チャットがまだ空のうちは即時に反映され、メッセージ送信後の変更は次の新しいチャットから有効です。
- **MCP サーバー** / **スキル** — GitHub Copilot CLI に設定済みの MCP サーバーとスキル（`~/.copilot/mcp-config.json`、`~/.copilot/skills`、ランタイム組み込みのスキル）をエージェントに読み込み、ここに一覧してスイッチで ON/OFF できます。OFF は実行中のチャットに即時反映され、以降のチャットにも記憶されます（ホストの `config.json` の `disabledMcpServers` / `disabledSkills`）。タスクペインが `~/.copilot` を書き換えることはありません。追加・削除は Copilot CLI 側で行ってください（`copilot mcp add …`、または `~/.copilot/skills` 配下に `SKILL.md` を含むフォルダを置く）。「Copilot CLI の設定を開く…」でその場所を Windows で開けます。

## 使い方の例

- 「この文書の構成を要約して」
- 「`C:\Users\me\Documents\売上.xlsx` の Sheet1 をこのブックの末尾に追加して」
- 「`提案書_旧.pptx` の 3〜5 枚目をこのプレゼンの 2 枚目の後ろに入れて」
- 「B2:B20 の合計を B21 に入れて、通貨書式にして」
- 「このプレゼンのレイアウト崩れ（テキストのはみ出しなど）を診断して直して」

## リポジトリ構成

```
packages/protocol   アドイン ⇄ ホスト間のメッセージ型 (WebSocket)。OfficeOp の定義もここ
packages/host       ローカルホスト (Node): Copilot SDK セッション、OfficeCLI ツール、Office ツール、BYOK
packages/ui         チャット UI (Vite + React)。WebView2 の postMessage とブラウザ用 WebSocket の両対応
vsto/               VSTO アドイン: 共有ライブラリ (Core) と Word / Excel / PowerPoint の各ソリューション
```

## 設計上の注意: OfficeCLI と起動中の Office

OfficeCLI の `view … screenshot` / `stats` は既定（`--render auto`）で Windows にインストール済みの Word / PowerPoint を COM で操作して描画します。アドインが動作中の Office に外部プロセスから接続すると PowerPoint がクラッシュするため、ホストは OfficeCLI を MCP サーバーではなく自前のツールとして実行し、これらのコマンドには常に `--render html`（内蔵レンダラー）を付けています。シェルから PowerShell 等で Office を COM 操作することもシステムプロンプトで禁止しています。

## セキュリティ上の注意

- エージェントはローカルファイルの読み取りと（Copilot CLI 組み込みの）Web アクセスの両方を持ちます。ファイルや Web から得た文章に埋め込まれた指示は「データ」として扱うようシステムプロンプトで指示していますが、シェル実行・書き込み・URL アクセスは必ずタスクペインで承認してください。
- ホストは `127.0.0.1` にのみバインドし、認証はありません。同一 PC 上の他プロセスからも接続できる点に留意してください。
- Office on the web / Mac / iPad では動作しません（VSTO・ローカルホスト前提）。

## リリース手順（メンテナー向け）

1. ルートの `package.json` の `version` を上げ、クリーンな状態で `main` にコミットします。
2. `pwsh scripts/release.ps1` を実行します。`pnpm install` / `pnpm build` → `pnpm deploy` でホストを、UI の dist をステージング → 3 つの VSTO ソリューションを MSBuild で Release ビルド → Inno Setup で `installer/OfficeCliAgent.iss` をコンパイルして `dist/installer/OfficeCliAgent-Setup-<version>.exe`（と `.sha256`）を生成 → タグ `v<version>` を作成して push → インストーラを添付した GitHub Release を公開、まで一気に行います。`-Draft` で下書き、`-NoRelease` でインストーラ作成のみ、`-AllowDirty` で任意のブランチからローカル確認用にビルドできます。
3. 必要なもの: Visual Studio 2022 + Office ワークロード（VSTO のマニフェストはビルド時にプロジェクトのテスト証明書で署名されます）、Inno Setup 6、pnpm、`gh auth login` 済みの GitHub CLI。

補足: インストーラは x64 専用で無署名です。VSTO プロジェクトを Release でビルドすると、自分の開発用アドイン登録が `bin\Release` に書き換わります。Visual Studio で F5 すれば Debug に戻ります。これまでのリリースはメンテナーの PC でのみ検証しており、クリーンな PC では未確認です。

## クレジット

このプロジェクトは次のオープンソースの上に成り立っています。

- **[OfficeCLI](https://github.com/iOfficeAI/OfficeCLI)** (iOfficeAI, Apache-2.0) — Word / Excel / PowerPoint ファイルの読み書き・レンダリング・診断を担う文書エンジン。本アドインの「高度な編集機能」はすべて OfficeCLI の CLI をホストから呼び出して実現しています。
- **[GitHub Copilot SDK](https://github.com/microsoft/copilot-sdk)** (Microsoft / GitHub, MIT) — エージェントランタイム。ツール呼び出しループ、MCP 接続、BYOK、権限制御は Copilot SDK / Copilot CLI の機能です。
- [office-agents](https://github.com/hewliyang/office-agents) (hewliyang, MIT) — Office アドインに BYOK エージェントを組み込むという設計の参考にしました。
- [Microsoft Edge WebView2](https://developer.microsoft.com/microsoft-edge/webview2/) — タスクペインの UI ホスト。

OfficeCLI は同梱しておらず、別途インストールが必要です。GitHub Copilot SDK とそのランタイムはホストの npm 依存としてインストーラに同梱されます。各プロジェクトのライセンスと利用規約に従ってください。

## ライセンス

本リポジトリのコードは MIT ライセンスです。
